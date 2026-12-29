using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Linq;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Web.Script.Serialization;

namespace OfficeTranslate.Core
{
    public sealed partial class TranslationClient : IDisposable
    {
        private readonly HttpClient _http;
        private readonly HttpClient _imageHttp;
        private readonly TimeSpan _imageRequestTimeout;
        internal const int ImageRequestTimeoutSeconds = 600;
        public TranslationClient() : this(new HttpClient(), new HttpClient(), TimeSpan.FromSeconds(ImageRequestTimeoutSeconds)) { }
        // Parallel text lanes have an explicit per-server limit so .NET Framework's
        // default connection limit cannot silently serialize the bounded batch.
        internal static TranslationClient CreateForParallelCells(int maxParallelCells) =>
            CreateForParallelText(maxParallelCells);
        internal static TranslationClient CreateForParallelText(int maxParallelTextBlocks) =>
            new TranslationClient(new HttpClient(new HttpClientHandler { MaxConnectionsPerServer = maxParallelTextBlocks }),
                  new HttpClient(), TimeSpan.FromSeconds(ImageRequestTimeoutSeconds));
        // A shared fake handler is owned exactly once (by the image client).
        internal TranslationClient(HttpMessageHandler handler, TimeSpan? imageRequestTimeout = null)
            : this(new HttpClient(handler, false), new HttpClient(handler), imageRequestTimeout ?? TimeSpan.FromSeconds(ImageRequestTimeoutSeconds)) { }
        private TranslationClient(HttpClient textHttp, HttpClient imageHttp, TimeSpan imageRequestTimeout)
        {
            if (imageRequestTimeout <= TimeSpan.Zero || imageRequestTimeout.TotalMilliseconds > int.MaxValue)
            { textHttp.Dispose(); imageHttp.Dispose(); throw new ArgumentOutOfRangeException(nameof(imageRequestTimeout)); }
            _http = textHttp; _imageHttp = imageHttp; _imageRequestTimeout = imageRequestTimeout;
            // Only this IMAGE transport is unlimited. Each image send below
            // has its own linked 600s deadline; text Configure stays unchanged.
            _imageHttp.Timeout = Timeout.InfiniteTimeSpan;
        }
        // Image OCR embeds a whole PNG as base64 in the request body, which can be
        // megabytes long. Raising MaxJsonLength removes the serializer as a
        // possible failure point for large payloads. (The exact default
        // threshold was not measured in the target .NET Framework 4.8 runtime;
        // verify there before quoting a number.)
        private readonly JavaScriptSerializer _json = new JavaScriptSerializer { MaxJsonLength = int.MaxValue };
        private static readonly ConcurrentDictionary<string, PromptDescriptor> PromptDescriptors =
            new ConcurrentDictionary<string, PromptDescriptor>(StringComparer.Ordinal);
        private static readonly ConcurrentDictionary<string, bool> PromptCacheKeySupport =
            new ConcurrentDictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
        private bool _configured;
        private readonly object _configureLock = new object();

        private object DeserializeJson(string raw)
        {
            lock (_json) return _json.DeserializeObject(raw);
        }

        private string SerializeJson(object value)
        {
            lock (_json) return _json.Serialize(value);
        }

        public async Task<string> TranslateAsync(string text, TranslationSettings settings, CancellationToken cancellationToken)
        {
            return (await TranslateDetailedAsync(text, settings, cancellationToken).ConfigureAwait(false)).Text;
        }

        public async Task<TranslationResult> TranslateDetailedAsync(string text, TranslationSettings settings, CancellationToken cancellationToken)
        {
            if (!HasLetters(text)) return TranslationResult.Skipped(text);
            settings.Validate();
            Configure(settings);
            var cacheKey = TranslationSessionCache.CreateKey(settings, text);
            if (TranslationSessionCache.TryGet(cacheKey, out var cached))
                return TranslationResult.Cached(cached);

            var glossary = new TextGlossary(settings.Glossary);
            var chunks = SplitTranslatableRuns(text, settings, glossary);
            var output = new StringBuilder();
            var anyChanged = false;
            var anyTranslated = false;
            var anySkipped = false;
            var needsReview = false;
            var fallbackTranslated = 0;
            var fallbackReview = 0;
            var echoReviews = 0;
            foreach (var chunk in chunks)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var result = await TranslateChunkAsync(chunk.Text, chunk.SourceLanguage, settings, glossary, cancellationToken).ConfigureAwait(false);
                output.Append(result.Text);
                anyChanged |= result.Changed;
                anyTranslated |= !result.SkippedNoSource;
                anySkipped |= result.SkippedNoSource;
                needsReview |= result.NeedsReview;
                fallbackTranslated += result.FallbackTranslatedParagraphs;
                fallbackReview += result.FallbackReviewParagraphs;
                echoReviews += result.PromptEchoReviews;
            }
            var completed = output.ToString();
            if (anyChanged && !needsReview)
            {
                TranslationSessionCache.Store(cacheKey, completed);
                return TranslationResult.Translated(completed, false, fallbackTranslated, fallbackReview);
            }
            if (anyChanged) return TranslationResult.Translated(completed, true, fallbackTranslated, fallbackReview, echoReviews);
            if (!anyTranslated && anySkipped) return TranslationResult.Skipped(text);
            return TranslationResult.Unchanged(text, fallbackReview, echoReviews);
        }

        public async Task<IReadOnlyList<string>> GetModelsAsync(TranslationSettings settings, CancellationToken cancellationToken)
        {
            settings.ValidateEndpoint();
            Configure(settings);
            var endpoint = settings.Provider == ProviderKind.Ollama
                ? settings.BaseUrl.TrimEnd('/') + "/api/tags"
                : settings.BaseUrl.TrimEnd('/') + "/models";
            using (var request = new HttpRequestMessage(HttpMethod.Get, endpoint))
            {
                if (!string.IsNullOrWhiteSpace(settings.ApiKey)) request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", settings.ApiKey);
                using (var response = await _http.SendAsync(request, cancellationToken).ConfigureAwait(false))
                {
                    var raw = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
                    if (!response.IsSuccessStatusCode) throw new InvalidOperationException($"获取模型列表失败 {(int)response.StatusCode}: {raw}");
                    var root = DeserializeJson(raw) as Dictionary<string, object>;
                    var arrayKey = settings.Provider == ProviderKind.Ollama ? "models" : "data";
                    var nameKey = settings.Provider == ProviderKind.Ollama ? "name" : "id";
                    if (root == null || !root.TryGetValue(arrayKey, out var value) || !(value is object[] items)) throw new InvalidOperationException("模型服务返回了无法识别的数据。");
                    return items.OfType<Dictionary<string, object>>()
                        .Select(item => item.TryGetValue(nameKey, out var name) ? Convert.ToString(name) : null)
                        .Where(name => !string.IsNullOrWhiteSpace(name)).Cast<string>()
                        .Distinct(StringComparer.OrdinalIgnoreCase).OrderBy(name => name, StringComparer.OrdinalIgnoreCase).ToArray();
                }
            }
        }

        public async Task<ImageRecognitionResult> TranslateImageAsync(byte[] imageBytes, TranslationSettings settings, CancellationToken token, string diagnosticHost = "Image", string captureSource = "unknown", string captureReason = "unknown")
        {
            var watch = System.Diagnostics.Stopwatch.StartNew();
            ImageRecognitionResult? result = null;
            var finishReason = "unknown";
            var truncated = false;
            var status = "failed";
            try
            {
                settings.Validate(); Configure(settings);
                token.ThrowIfCancellationRequested();
                var base64 = Convert.ToBase64String(imageBytes);
                var model = string.IsNullOrWhiteSpace(settings.ImageModel) ? settings.Model : settings.ImageModel;
                var automaticImageSource = SourceLanguageProtector.IsAutomatic(settings.SourceLanguage);
                var imageSource = automaticImageSource
                    ? "将图片中的全部文字翻译成目标语言"
                    : "图片可能包含多种语言。只翻译其中属于" + settings.SourceLanguage + "的文字；其他语言必须在 translation 字段中逐字原样保留，不得翻译、改写、调整大小写或删除";
                var imageGlossary = string.IsNullOrWhiteSpace(settings.Glossary) ? "" : " 必须遵循术语表：" + settings.Glossary;
                var prompt = "图片本身就是本次需要处理的内容，请立即同时完成 OCR 和翻译，不要要求用户再发送文字。" +
                    imageSource + "，目标语言是" + settings.TargetLanguage + "。" +
                    "每个文字区域必须同时填写 source 原文和 translation 译文，translation 不得留空。" +
                    "从上到下、逐行逐块扫描整张图片，完整枚举所有可辨识文字，包括小字、密集段落、表格各单元格、注释、标题、页脚及四周边缘文字。" +
                    "不得只返回主要段落，不得摘要、漏掉后半部分或合并后删减内容。邻近同一段可合为一个区域以节省重复坐标，但 source 和 translation 必须完整保留全部行。" +
                    "只返回严格 JSON，不要 Markdown：{\"regions\":[{\"bbox\":[x1,y1,x2,y2],\"source\":\"原文\",\"translation\":\"译文\"}]}。" +
                    "坐标必须是相对于图片宽高的 0 到 1000 整数；按阅读顺序返回；没有文字时返回 {\"regions\":[]}。" +
                    settings.CustomInstructions + imageGlossary;
                var endpoint = settings.Provider == ProviderKind.Ollama
                    ? settings.BaseUrl.TrimEnd('/') + "/api/chat"
                    : settings.BaseUrl.TrimEnd('/') + "/chat/completions";
                try
                {
                    result = await RequestImageRegionsAsync(endpoint, model, prompt, base64, settings, token, true, settings.TranslationParameters).ConfigureAwait(false);
                }
                catch (ImageFormatNotSupportedException)
                {
                    // Older compatible servers can reject structured output;
                    // fallback still has the SAME image token budget and prompt.
                    result = await RequestImageRegionsAsync(endpoint, model, prompt, base64, settings, token, false, settings.TranslationParameters).ConfigureAwait(false);
                }
                finishReason = result.FinishReason;
                truncated = result.Truncated;
                if (truncated)
                    throw new InvalidOperationException("图片模型输出因长度限制被截断，未写回部分结果。请分批识别或改用支持更长输出的图片模型。");
                status = "parsed";
                return result;
            }
            catch (ImageResponseParseException ex)
            {
                finishReason = ex.FinishReason; truncated = ex.Truncated;
                throw new InvalidOperationException("图片模型返回的 JSON 区域无法解析；未写回。请检查诊断中的截断标志或更换图片模型。", ex);
            }
            catch (ImageOcrTimeoutException) { status = "timeout"; throw; }
            catch (OperationCanceledException) when (token.IsCancellationRequested)
            { status = "cancelled"; token.ThrowIfCancellationRequested(); throw; }
            catch (OperationCanceledException ex)
            {
                throw new InvalidOperationException("图片识别请求被服务或网络中断（非用户取消），当前图片译文未写入。请重试或检查服务。", ex);
            }
            finally
            {
                PngDimensions.TryRead(imageBytes, out var width, out var height);
                ImageOverlayDiagnostics.LogOcrSummary(diagnosticHost, width, height, result?.Statistics,
                    finishReason, truncated, status, watch.ElapsedMilliseconds, captureSource, captureReason);
            }
        }

        private sealed class ImageFormatNotSupportedException : InvalidOperationException
        {
            public ImageFormatNotSupportedException(string message) : base(message) { }
        }

        private sealed class ImageResponseParseException : InvalidOperationException
        {
            public ImageResponseParseException(string finishReason, bool truncated, Exception inner) : base("Invalid image JSON", inner)
            { FinishReason = finishReason; Truncated = truncated; }
            public string FinishReason { get; }
            public bool Truncated { get; }
        }

        internal const int ImageMaxOutputTokens = 8192;

        private async Task<ImageRecognitionResult> RequestImageRegionsAsync(string endpoint, string model, string prompt, string base64, TranslationSettings settings, CancellationToken token, bool structuredOutput, FunctionParameters parameters, Action<string>? captureContent = null)
        {
            object body;
            if (settings.Provider == ProviderKind.Ollama)
            {
                var messages = new[] { new { role = "user", content = prompt, images = new[] { base64 } } };
                var options = new { temperature = 0.1, num_predict = ImageMaxOutputTokens };
                body = structuredOutput
                    ? (object)new { model, stream = false, format = "json", messages, options }
                    : new { model, stream = false, messages, options };
            }
            else
            {
                var messages = new object[] { new { role = "user", content = new object[] { new { type = "text", text = prompt }, new { type = "image_url", image_url = new { url = "data:image/png;base64," + base64 } } } } };
                var request = new Dictionary<string, object>
                {
                    ["model"] = model,
                    ["temperature"] = 0.1,
                    ["max_tokens"] = ImageMaxOutputTokens
                };
                if (structuredOutput) request["response_format"] = new { type = "json_object" };
                request["messages"] = messages;
                if (settings.UseFunctionParameters) ApplyFunctionParameters(request, parameters);
                body = request;
            }
            using (var response = await SendWithRetryAsync(() => CreateRequest(endpoint, body, settings.ApiKey), token, imageRequest: true).ConfigureAwait(false))
            {
                var raw = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
                if (!response.IsSuccessStatusCode)
                {
                    if (ShouldFallbackFromStructuredOutput((int)response.StatusCode, raw))
                        throw new ImageFormatNotSupportedException($"图片识别服务不支持结构化输出参数，已回退为纯提示词模式: {raw}");
                    throw new InvalidOperationException($"图片识别服务返回 {(int)response.StatusCode}: {raw}");
                }
                var root = new JavaScriptSerializer { MaxJsonLength = ResponseLimits.Image }.DeserializeObject(raw) as Dictionary<string, object>;
                var imageResponse = settings.Provider == ProviderKind.Ollama ? ReadOllama(root) : ReadOpenAi(root);
                var finish = ReadImageFinishReason(root, settings.Provider);
                try
                {
                    var result = ImageRegionParser.Parse(imageResponse.Content);
                    result.FinishReason = finish;
                    result.Truncated = imageResponse.Truncated;
                    captureContent?.Invoke(imageResponse.Content);
                    return result;
                }
                catch (Exception ex) { throw new ImageResponseParseException(finish, imageResponse.Truncated, ex); }
            }
        }

        private static string ReadImageFinishReason(Dictionary<string, object>? root, ProviderKind provider)
        {
            if (root == null) return "unknown";
            if (provider == ProviderKind.Ollama)
                return root.TryGetValue("done_reason", out var reason) ? Convert.ToString(reason) ?? "unknown" : "unknown";
            if (root.TryGetValue("choices", out var value) && value is object[] choices &&
                choices.FirstOrDefault() is Dictionary<string, object> choice && choice.TryGetValue("finish_reason", out var finish))
                return Convert.ToString(finish) ?? "unknown";
            return "unknown";
        }

        // Some OpenAI-compatible servers (e.g. vLLM front-ends) answer 422 instead
        // of 400 when they do not understand response_format.
        internal static bool ShouldFallbackFromStructuredOutput(int statusCode, string raw) =>
            (statusCode == 400 || statusCode == 422) && IsFormatRejection(raw);

        private static bool IsFormatRejection(string raw) =>
            raw != null && (raw.IndexOf("response_format", StringComparison.OrdinalIgnoreCase) >= 0 ||
                            raw.IndexOf("\"format\"", StringComparison.OrdinalIgnoreCase) >= 0);

        private void Configure(TranslationSettings settings)
        {
            lock (_configureLock)
            {
                if (_configured) return;
                _http.Timeout = TimeSpan.FromSeconds(settings.TimeoutSeconds);
                _configured = true;
            }
        }

        private async Task<TranslationResult> TranslateChunkAsync(string text, string? sourceLanguage, TranslationSettings settings,
            TextGlossary glossary, CancellationToken token)
        {
            if (sourceLanguage == null || !HasLetters(text)) return TranslationResult.Skipped(text);
            var terms = glossary.MatchTerms(text);
            var protectedText = SourceLanguageProtector.Protect(text, settings.SourceLanguage, terms);
            if (protectedText.HasGlossaryTerms)
                return await TranslateGlossaryChunkAsync(protectedText, sourceLanguage, settings, token).ConfigureAwait(false);
            if (protectedText.IsFullyProtected) return TranslationResult.Skipped(text);

            if (protectedText.HasProtectedSegments)
                return await TranslateMixedLanguageChunkAsync(text, protectedText, sourceLanguage, settings, token).ConfigureAwait(false);

            var prompt = GetPromptDescriptor(settings, sourceLanguage, PromptMode.Direct);
            var response = await SendTranslationRequestAsync(text, prompt, settings, token).ConfigureAwait(false);
            var translated = StripTranslationPrefix(response.Content);
            // A response cut off by the output token limit is never treated as a
            // complete translation; the strict retry below uses an expanded budget.
            if (!response.Truncated && !IsPromptEcho(text, translated, settings))
            {
                var accepted = AcceptTranslation(text, translated, settings);
                if (accepted != null) return accepted;
            }
            return await RetryUnchangedChunkAsync(text, protectedText, sourceLanguage, settings, token).ConfigureAwait(false);
        }

        private async Task<TranslationResult> TranslateGlossaryChunkAsync(ProtectedTranslationText text, string sourceLanguage,
            TranslationSettings settings, CancellationToken token, int firstAttempt = 0)
        {
            // Validate only the surrounding prose. The target can use a different script,
            // look like a translation label, or itself be another glossary source.
            var source = text.RestoreOriginal(omitGlossary: true);
            var local = text.RestoreOriginal(omitGlossary: false);
            if (!HasLetters(source) || SourceLanguageProtector.Protect(source, settings.SourceLanguage).IsFullyProtected)
                return TranslationResult.Translated(local);

            var prompt = GetPromptDescriptor(settings, sourceLanguage, PromptMode.Protected);
            var echo = false;
            for (var attempt = firstAttempt; attempt < 2; attempt++)
            {
                var response = await SendTranslationRequestAsync(text.Text, prompt, settings, token, attempt > 0).ConfigureAwait(false);
                var candidate = StripTranslationPrefix(response.Content);
                echo = IsPromptEcho(text.OriginalText, candidate, settings);
                if (echo || response.Truncated || string.IsNullOrWhiteSpace(candidate)) continue;
                var accepted = AcceptGlossaryTranslation(text, candidate, settings);
                if (accepted != null) return accepted;
            }
            // Keep the local terms even if the model failed to translate the rest.
            return TranslationResult.Translated(local, needsReview: true, promptEchoReviews: echo ? 1 : 0);
        }

        private static TranslationResult? AcceptGlossaryTranslation(ProtectedTranslationText text, string candidate,
            TranslationSettings settings)
        {
            var spacing = NeedsCjkLoanwordSpacing(settings);
            try
            {
                var restored = text.RestoreProtectedText(candidate, spacing);
                var prose = text.ApplyGlossary(restored, false, omitGlossary: true);
                if (IsCompleteTranslation(text.RestoreOriginal(omitGlossary: true), prose, settings))
                    return TranslationResult.Translated(text.ApplyGlossary(restored, spacing));
            }
            catch (ProtectedContentException) { }
            return null;
        }

        private async Task<TranslationResult> TranslateMixedLanguageChunkAsync(string original, ProtectedTranslationText protectedText, string sourceLanguage, TranslationSettings settings, CancellationToken token)
        {
            // Translating the intact paragraph gives the model enough context and is much faster than
            // translating dozens of tiny pieces. Protected foreign terms are then verified in order.
            var directPrompt = GetPromptDescriptor(settings, sourceLanguage, PromptMode.Direct);
            var directResponse = await SendTranslationRequestAsync(original, directPrompt, settings, token).ConfigureAwait(false);
            var direct = StripTranslationPrefix(directResponse.Content);
            if (!directResponse.Truncated && !IsPromptEcho(original, direct, settings) &&
                protectedText.PreservesProtectedSegmentsInOrder(direct))
            {
                var accepted = AcceptTranslation(original, direct, settings);
                if (accepted != null) return accepted;
            }

            // Retry at most once. The fallback protects foreign terms with placeholders while still
            // translating the whole paragraph, so it keeps context without multiplying API calls.
            var protectedPrompt = GetPromptDescriptor(settings, sourceLanguage, PromptMode.Protected);
            var protectedResponse = await SendTranslationRequestAsync(protectedText.Text, protectedPrompt, settings, token, true).ConfigureAwait(false);
            var protectedResult = StripTranslationPrefix(protectedResponse.Content);
            if (IsPromptEcho(original, protectedResult, settings))
                return TranslationResult.Unchanged(original, promptEchoReviews: 1);
            if (!protectedResponse.Truncated && !string.IsNullOrWhiteSpace(protectedResult))
            {
                try
                {
                    var restored = protectedText.Restore(protectedResult, NeedsCjkLoanwordSpacing(settings));
                    var accepted = AcceptTranslation(original, restored, settings);
                    if (accepted != null) return accepted;
                }
                catch (ProtectedContentException) { }
            }

            // Only after BOTH whole-chunk checks fail, reduce the all-or-nothing
            // protection scope for an explicit source language. Automatic mode
            // also protects layout separators, but its behavior must not change.
            // Single paragraphs keep the existing two calls.
            if (SourceLanguageProtector.IsAutomatic(settings.SourceLanguage)) return TranslationResult.Unchanged(original);
            return await TranslateMixedParagraphFallbackAsync(original, settings, token).ConfigureAwait(false);
        }

        private async Task<TranslationResult> TranslateMixedParagraphFallbackAsync(string original,
            TranslationSettings settings, CancellationToken token)
        {
            // Captured separators are appended verbatim (including CRLF, blank
            // paragraphs and Office's manual line break). Do not normalize them.
            var parts = ParagraphSeparators.Split(original);
            if (parts.Where((part, index) => index % 2 == 0).Count(part => !string.IsNullOrWhiteSpace(part)) < 2)
                return TranslationResult.Unchanged(original);

            var output = new StringBuilder();
            var translated = 0;
            var review = 0;
            var echoReviews = 0;
            var glossary = new TextGlossary(settings.Glossary);
            for (var i = 0; i < parts.Length; i++)
            {
                token.ThrowIfCancellationRequested();
                var part = parts[i];
                if (i % 2 != 0 || string.IsNullOrWhiteSpace(part)) { output.Append(part); continue; }
                var start = 0;
                var end = part.Length;
                while (start < end && char.IsWhiteSpace(part[start])) start++;
                while (end > start && char.IsWhiteSpace(part[end - 1])) end--;
                var paragraph = part.Substring(start, end - start);
                TranslationResult result;
                try { result = await TranslateChunkAsync(paragraph, settings.SourceLanguage, settings, glossary, token).ConfigureAwait(false); }
                catch (EmptyTranslationResponseException)
                {
                    // Keep a locally invalid paragraph, not an entire otherwise
                    // usable block. Never absorb a user cancellation or an HTTP
                    // / authentication / parsing error as a successful fallback.
                    token.ThrowIfCancellationRequested();
                    result = TranslationResult.Unchanged(paragraph);
                }
                if (result.Changed) translated++;
                if (result.NeedsReview) review++;
                echoReviews += result.PromptEchoReviews;
                output.Append(part.Substring(0, start));
                output.Append(result.Text);
                output.Append(part.Substring(end));
            }
            return translated > 0
                ? TranslationResult.Translated(output.ToString(), review > 0, translated, review, echoReviews)
                : TranslationResult.Unchanged(original, review, echoReviews);
        }

        private async Task<TranslationResult> RetryUnchangedChunkAsync(string original, ProtectedTranslationText protectedText, string sourceLanguage, TranslationSettings settings, CancellationToken token)
        {
            var strictPrompt = GetPromptDescriptor(settings, sourceLanguage, PromptMode.Strict);
            var response = await SendTranslationRequestAsync(protectedText.Text, strictPrompt, settings, token, true).ConfigureAwait(false);
            if (string.IsNullOrWhiteSpace(response.Content))
                throw new EmptyTranslationResponseException();
            var retried = StripTranslationPrefix(response.Content);
            if (string.IsNullOrWhiteSpace(retried))
                return TranslationResult.Unchanged(original);
            if (IsPromptEcho(original, retried, settings))
                return TranslationResult.Unchanged(original, promptEchoReviews: 1);
            string restored;
            try
            {
                restored = protectedText.Restore(retried, NeedsCjkLoanwordSpacing(settings));
            }
            catch (ProtectedContentException)
            {
                return TranslationResult.Unchanged(original);
            }
            // Even the expanded output budget can be exhausted by a very long chunk.
            // Never write back a truncated translation as if it were complete.
            if (response.Truncated) return TranslationResult.Unchanged(original);
            return AcceptTranslation(original, restored, settings) ?? TranslationResult.Unchanged(original);
        }

        private async Task<ModelResponse> SendTranslationRequestAsync(string text, PromptDescriptor prompt, TranslationSettings settings, CancellationToken token, bool expandedOutputBudget = false)
        {
            var endpoint = settings.Provider == ProviderKind.Ollama
                ? settings.BaseUrl.TrimEnd('/') + "/api/chat"
                : settings.BaseUrl.TrimEnd('/') + "/chat/completions";
            if (settings.Provider == ProviderKind.Ollama)
            {
                var body = new
                {
                    model = settings.Model,
                    stream = false,
                    messages = Messages(prompt.Text, text),
                    options = new { temperature = 0.1, num_predict = EstimateMaxOutputTokens(text, settings.TargetLanguage, expandedOutputBudget) }
                };
                using (var response = await SendWithRetryAsync(() => CreateRequest(endpoint, body, settings.ApiKey), token).ConfigureAwait(false))
                {
                    var raw = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
                    if (!response.IsSuccessStatusCode) throw new InvalidOperationException($"翻译服务返回 {(int)response.StatusCode}: {raw}");
                    return ReadOllama(DeserializeJson(raw) as Dictionary<string, object>);
                }
            }

            var capabilityKey = settings.BaseUrl.TrimEnd('/');
            var useCacheKey = IsOfficialOpenAiEndpoint(settings.BaseUrl) &&
                (!PromptCacheKeySupport.TryGetValue(capabilityKey, out var supported) || supported);
            for (var attempt = 0; attempt < 2; attempt++)
            {
                var body = new Dictionary<string, object>
                {
                    ["model"] = settings.Model,
                    ["temperature"] = 0.1,
                    ["max_tokens"] = EstimateMaxOutputTokens(text, settings.TargetLanguage, expandedOutputBudget),
                    ["messages"] = Messages(prompt.Text, text)
                };
                if (IsOfficialDeepSeekEndpoint(settings.BaseUrl))
                    body["thinking"] = new Dictionary<string, object> { ["type"] = "disabled" };
                if (useCacheKey) body["prompt_cache_key"] = prompt.CacheKey;
                if (settings.UseFunctionParameters) ApplyFunctionParameters(body, settings.TranslationParameters);
                using (var response = await SendWithRetryAsync(() => CreateRequest(endpoint, body, settings.ApiKey), token).ConfigureAwait(false))
                {
                    var raw = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
                    if (response.IsSuccessStatusCode)
                    {
                        if (useCacheKey) PromptCacheKeySupport[capabilityKey] = true;
                        return ReadOpenAi(DeserializeJson(raw) as Dictionary<string, object>);
                    }
                    if (useCacheKey && IsUnsupportedCacheKey(response.StatusCode, raw))
                    {
                        PromptCacheKeySupport[capabilityKey] = false;
                        useCacheKey = false;
                        continue;
                    }
                    throw new InvalidOperationException($"翻译服务返回 {(int)response.StatusCode}: {raw}");
                }
            }
            throw new InvalidOperationException("翻译服务不支持提示词缓存参数，兼容回退失败。");
        }

        // Retries transient failures (network errors, timeouts, 429 and 5xx) with
        // exponential backoff. User cancellation is never retried. A fresh
        // HttpRequestMessage is created per attempt because a sent request
        // cannot be re-sent.
        private async Task<HttpResponseMessage> SendImageAttemptAsync(HttpRequestMessage request, CancellationToken userToken)
        {
            using (var deadline = new CancellationTokenSource())
            using (var linked = CancellationTokenSource.CreateLinkedTokenSource(userToken, deadline.Token))
            {
                deadline.CancelAfter(_imageRequestTimeout);
                HttpResponseMessage? response = null;
                try
                {
                    // Bound the body before HttpClient can buffer it; keep the same deadline
                    // through the complete read, including chunked and error responses.
                    response = await _imageHttp.SendAsync(request, HttpCompletionOption.ResponseHeadersRead, linked.Token).ConfigureAwait(false);
                    await ResponseLimits.BufferImageAsync(response, linked.Token).ConfigureAwait(false);
                    userToken.ThrowIfCancellationRequested();
                    deadline.Token.ThrowIfCancellationRequested();
                    return response;
                }
                catch (OperationCanceledException) when (userToken.IsCancellationRequested)
                {
                    response?.Dispose();
                    userToken.ThrowIfCancellationRequested();
                    throw;
                }
                catch (OperationCanceledException ex) when (deadline.IsCancellationRequested)
                {
                    response?.Dispose();
                    // TimeoutException, NOT OperationCanceledException: it cannot
                    // enter either timeout retry or silent user-cancel handling.
                    throw new ImageOcrTimeoutException(_imageRequestTimeout, ex);
                }
                catch (OperationCanceledException ex)
                {
                    response?.Dispose();
                    // A transport may cancel without either token firing. Do not
                    // fabricate a 600s elapsed timeout or silently call it user cancel.
                    throw new InvalidOperationException("图片识别请求被服务或网络中断（非用户取消），当前图片译文未写入。请重试或检查服务。", ex);
                }
                catch (HttpRequestException) when (userToken.IsCancellationRequested)
                {
                    response?.Dispose(); userToken.ThrowIfCancellationRequested(); throw;
                }
                catch (HttpRequestException ex) when (deadline.IsCancellationRequested)
                {
                    response?.Dispose(); throw new ImageOcrTimeoutException(_imageRequestTimeout, ex);
                }
                catch (Exception ex) when ((ex is IOException || ex is ObjectDisposedException) && linked.IsCancellationRequested)
                {
                    response?.Dispose();
                    userToken.ThrowIfCancellationRequested();
                    throw new ImageOcrTimeoutException(_imageRequestTimeout, ex);
                }
                catch { response?.Dispose(); throw; }
            }
        }

        private async Task<HttpResponseMessage> SendWithRetryAsync(Func<HttpRequestMessage> requestFactory, CancellationToken token, bool imageRequest = false)
        {
            var backoff = new[] { TimeSpan.FromSeconds(1), TimeSpan.FromSeconds(3) };
            for (var attempt = 0; ; attempt++)
            {
                token.ThrowIfCancellationRequested();
                var lastAttempt = attempt >= backoff.Length;
                HttpResponseMessage? response = null;
                try
                {
                    using (var request = requestFactory())
                        response = imageRequest
                            ? await SendImageAttemptAsync(request, token).ConfigureAwait(false)
                            : await _http.SendAsync(request, token).ConfigureAwait(false);
                }
                catch (HttpRequestException) when (!lastAttempt)
                {
                    await Task.Delay(backoff[attempt], token).ConfigureAwait(false);
                    continue;
                }
                catch (TaskCanceledException) when (!imageRequest && !token.IsCancellationRequested && !lastAttempt)
                {
                    // HttpClient timeout, not user cancellation.
                    await Task.Delay(backoff[attempt], token).ConfigureAwait(false);
                    continue;
                }

                if (response != null && IsTransientStatusCode(response.StatusCode) && !lastAttempt)
                {
                    var wait = GetRetryDelay(response, backoff[attempt]);
                    response.Dispose();
                    await Task.Delay(wait, token).ConfigureAwait(false);
                    continue;
                }
                if (response == null)
                    throw new InvalidOperationException("翻译服务无响应。");
                return response;
            }
        }

        // Note: HttpStatusCode has no TooManyRequests member on .NET Framework 4.8
        // (CS0117); compare the numeric code instead.
        internal static bool IsTransientStatusCode(HttpStatusCode status)
        {
            var code = (int)status;
            return code == 429 ||
                status == HttpStatusCode.InternalServerError ||
                status == HttpStatusCode.BadGateway ||
                status == HttpStatusCode.ServiceUnavailable ||
                status == HttpStatusCode.GatewayTimeout;
        }

        private static TimeSpan GetRetryDelay(HttpResponseMessage response, TimeSpan fallback)
        {
            // Honor Retry-After when the server tells us how long to wait.
            if (response.Headers.RetryAfter != null)
            {
                if (response.Headers.RetryAfter.Delta is TimeSpan delta && delta > TimeSpan.Zero)
                    return delta > TimeSpan.FromSeconds(30) ? TimeSpan.FromSeconds(30) : delta;
                if (response.Headers.RetryAfter.Date is DateTimeOffset date)
                {
                    var wait = date - DateTimeOffset.UtcNow;
                    if (wait > TimeSpan.Zero)
                        return wait > TimeSpan.FromSeconds(30) ? TimeSpan.FromSeconds(30) : wait;
                }
            }
            return fallback;
        }

        private static void ApplyFunctionParameters(Dictionary<string, object> body, FunctionParameters parameters)
        {
            body["temperature"] = parameters.Temperature;
            body["extra_body"] = new
            {
                chat_template_kwargs = new
                {
                    preserve_thinking = parameters.PreserveThinking,
                    reasoning_effort = parameters.ReasoningEffort
                }
            };
        }

        private HttpRequestMessage CreateRequest(string endpoint, object body, string apiKey)
        {
            var request = new HttpRequestMessage(HttpMethod.Post, endpoint) {
                Content = new StringContent(SerializeJson(body), Encoding.UTF8, "application/json")
            };
            if (!string.IsNullOrWhiteSpace(apiKey)) request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", apiKey);
            return request;
        }

        private static bool IsUnsupportedCacheKey(HttpStatusCode statusCode, string response)
        {
            if ((int)statusCode != 400 && (int)statusCode != 422) return false;
            var raw = response ?? string.Empty;
            return raw.IndexOf("prompt_cache_key", StringComparison.OrdinalIgnoreCase) >= 0 ||
                raw.IndexOf("unknown field", StringComparison.OrdinalIgnoreCase) >= 0 ||
                raw.IndexOf("unrecognized", StringComparison.OrdinalIgnoreCase) >= 0 ||
                raw.IndexOf("extra input", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static bool IsOfficialOpenAiEndpoint(string baseUrl)
        {
            if (!Uri.TryCreate(baseUrl, UriKind.Absolute, out var uri)) return false;
            return uri.Host.Equals("api.openai.com", StringComparison.OrdinalIgnoreCase);
        }

        private static bool IsOfficialDeepSeekEndpoint(string baseUrl)
        {
            if (!Uri.TryCreate(baseUrl, UriKind.Absolute, out var uri)) return false;
            return uri.Host.Equals("api.deepseek.com", StringComparison.OrdinalIgnoreCase);
        }

        private static int EstimateMaxOutputTokens(string text, string targetLanguage, bool expanded)
        {
            var length = string.IsNullOrEmpty(text) ? 0 : text.Length;
            if (IsCjkTargetLanguage(targetLanguage))
                return expanded
                    ? Math.Max(512, Math.Min(8192, (int)Math.Ceiling(length * 2.25) + 256))
                    : Math.Max(256, Math.Min(4096, (int)Math.Ceiling(length * 1.25) + 128));
            return expanded
                ? Math.Max(512, Math.Min(12288, length * 3 + 256))
                : Math.Max(256, Math.Min(8192, length * 2 + 128));
        }

        private static bool IsCjkTargetLanguage(string language) =>
            language == "简体中文" || language == "繁體中文" || language == "日语" || language == "韩语";

        private static bool Equivalent(string source, string translated) =>
            string.Equals(NormalizeForComparison(source), NormalizeForComparison(translated), StringComparison.Ordinal);

        private static readonly Regex PromptInstructions = new Regex(
            @"你是(?:一名|一个)?专业翻译|自动识别输入的源语言|将输入中的.{0,24}内容翻译成|将输入完整翻译成|" +
            @"只输出(?:完整)?译文|仅(?:输出|返回)(?:完整)?译文|不附带原文或标题|保留换行(?:和编号|、编号)|" +
            @"已经是其他语言的单词|数字、单位、网址和代码保持原样|译文正文必须使用|必须原样、按原顺序|" +
            @"上一次结果没有完成翻译|不得原样返回输入|必须遵循以下术语表|不得返回空内容|" +
            @"(?:不要|禁止|不得)(?:输出|添加|提供)(?:任何)?(?:解释|说明)|(?:只|仅)(?:输出|返回)翻译(?:结果|后的文本)|" +
            @"\byou are (?:a |an )?(?:professional |expert )?translator\b|\b(?:only |just )?(?:return|output|provide) (?:only )?the (?:complete )?(?:translation|translated text)\b|" +
            @"\b(?:do not|don't) (?:add|include|provide) (?:any )?(?:explanations?|commentary)\b",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        private static readonly Regex TranslationRequest = new Regex(
            @"[请請]\s*(?:帮我|幫我|将|將|把)?(?:以下|下列|下面|上述|上面的|这段|這段|此处|此處)?(?:内容|內容|文本|文字|段落|句子|原文|输入|輸入)?\s*翻[译譯]|" +
            @"\b(?:please\s+translate|translate\s+(?:the\s+following|this\s+(?:text|sentence|paragraph)|into\s+\w+))\b",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        private static readonly Regex TranslationTopic = new Regex(
            @"翻[译譯]|译文|譯文|翻訳|번역|\btranslat\w*\b|\btradu\w*\b|übersetz",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        private static readonly Regex TranslationLabel = new Regex(
            @"(?:翻[译譯](?:结果|結果)?|[译譯]文|translation(?: result)?|translated text|翻訳結果|訳文|번역 결과|번역문)\s*[:：]\s*",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        private static readonly Regex SourcePreamble = new Regex(
            @"^\s*(?:(?<dialogue>用户提供的?原文[为是]|用戶提供的?原文[為是])|原文\s*[:：])\s*[:：]?\s*" +
            @"(?:“[^”]*”|「[^」]*」|""[^""]*"")?");

        private static string StripTranslationPrefix(string candidate)
        {
            // Skip quoted source text before looking for the label, even if the quote contains one.
            var preamble = SourcePreamble.Match(candidate);
            var label = TranslationLabel.Match(candidate, preamble.Length);
            if (!label.Success)
                return preamble.Groups["dialogue"].Success ? string.Empty : candidate;
            if (!preamble.Success && label.Index != 0 && !string.IsNullOrWhiteSpace(candidate.Substring(0, label.Index)))
                return candidate;

            return candidate.Substring(label.Index + label.Length).TrimEnd();
        }

        private static TranslationResult? AcceptTranslation(string source, string candidate, TranslationSettings settings)
        {
            // A short term followed by a gloss can legitimately remain in the source language.
            // Only this format can bypass the unchanged-text and target-script checks.
            var term = source.Trim();
            var output = candidate.Trim();
            if (output.Length > term.Length && output.StartsWith(term, StringComparison.Ordinal) &&
                !Regex.IsMatch(term, @"[\r\n。！？!?；;，,]|[.](?:\s|$)") &&
                term.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Length <= 3 &&
                Regex.IsMatch(output.Substring(term.Length), @"^\s*(?:（[^（）\r\n]+）|\([^()\r\n]+\))$"))
                return TranslationResult.Translated(source);

            return IsCompleteTranslation(source, candidate, settings) ? TranslationResult.Translated(candidate) : null;
        }

        private static bool IsPromptEcho(string source, string candidate, TranslationSettings settings)
        {
            // A document can itself contain a translation request or quote a prompt.
            // Match instruction phrases, never isolated words such as "translate".
            foreach (Match instruction in PromptInstructions.Matches(candidate))
                if (source.IndexOf(instruction.Value, StringComparison.OrdinalIgnoreCase) < 0) return true;
            if (TranslationRequest.IsMatch(candidate) && !TranslationTopic.IsMatch(source)) return true;
            var custom = settings.CustomInstructions?.Trim() ?? string.Empty;
            return custom.Length >= 12 &&
                candidate.IndexOf(custom, StringComparison.OrdinalIgnoreCase) >= 0 &&
                source.IndexOf(custom, StringComparison.OrdinalIgnoreCase) < 0;
        }

        private static bool IsCompleteTranslation(string source, string translated, TranslationSettings settings)
        {
            if (string.IsNullOrWhiteSpace(translated) || Equivalent(source, translated)) return false;
            var maximumLength = IsCjkTargetLanguage(settings.TargetLanguage)
                ? Math.Max(800, (int)Math.Ceiling(source.Length * 1.8))
                : Math.Max(1200, source.Length * 3);
            if (translated.Length > maximumLength || HasSuspiciousRepetition(translated)) return false;
            if (!HasRequiredTargetLanguageOutput(source, translated, settings)) return false;
            if (!ShouldCheckSourceResidual(settings.SourceLanguage, settings.TargetLanguage)) return true;
            var sourceLetters = SourceLanguageProtector.CountDistinctiveSourceLetters(source, settings.SourceLanguage);
            if (sourceLetters < 10) return true;
            var remainingLetters = SourceLanguageProtector.CountDistinctiveSourceLetters(translated, settings.SourceLanguage);
            var maximumRemaining = Math.Max(3, (int)Math.Ceiling(sourceLetters * 0.02));
            return remainingLetters <= maximumRemaining;
        }

        private static bool ShouldCheckSourceResidual(string sourceLanguage, string targetLanguage)
        {
            if (SourceLanguageProtector.IsAutomatic(sourceLanguage)) return false;
            switch (sourceLanguage)
            {
                case "英语":
                case "法语":
                case "德语":
                case "西班牙语":
                case "葡萄牙语":
                case "意大利语":
                    // These languages share the Latin writing system, and product names or
                    // abbreviations can legitimately remain in a correct translation.
                    return false;
                case "简体中文":
                case "繁體中文":
                    // Japanese and both Chinese variants legitimately retain Han characters.
                    return targetLanguage != "简体中文" && targetLanguage != "繁體中文" && targetLanguage != "日语";
                default:
                    return true;
            }
        }

        private static bool HasRequiredTargetLanguageOutput(string source, string translated, TranslationSettings settings)
        {
            var sourceLetterCount = source.Count(char.IsLetter);
            if (sourceLetterCount == 0) return true;

            var sourceTargetLetters = SourceLanguageProtector.CountDistinctiveSourceLetters(source, settings.TargetLanguage);
            var lettersNeedingConversion = Math.Max(0, sourceLetterCount - sourceTargetLetters);
            if (lettersNeedingConversion == 0) return true;

            // A result that contains no meaningful amount of the requested writing system is not a
            // translation. This catches, for example, a Chinese paragraph returned almost unchanged
            // when the target is Korean, even if punctuation or whitespace changed.
            var translatedTargetLetters = SourceLanguageProtector.CountDistinctiveSourceLetters(translated, settings.TargetLanguage);
            var requiredTargetLetters = lettersNeedingConversion < 8
                ? 1
                : Math.Max(2, Math.Min(12, (int)Math.Ceiling(lettersNeedingConversion * 0.05)));
            if (translatedTargetLetters < requiredTargetLetters) return false;

            if (!SourceLanguageProtector.IsAutomatic(settings.SourceLanguage)) return true;

            // Automatic detection has no explicit source script for the regular residual check.
            // Reject a result that still contains most of a clearly detectable non-target script.
            var detectableScripts = new[] { "简体中文", "日语", "韩语", "俄语", "阿拉伯语" };
            foreach (var script in detectableScripts)
            {
                if (script == settings.TargetLanguage ||
                    (settings.TargetLanguage == "繁體中文" && script == "简体中文") ||
                    (settings.TargetLanguage == "日语" && script == "简体中文")) continue;
                var originalCount = SourceLanguageProtector.CountDistinctiveSourceLetters(source, script);
                if (originalCount < 10) continue;
                var remainingCount = SourceLanguageProtector.CountDistinctiveSourceLetters(translated, script);
                var maximumRemaining = Math.Max(3, (int)Math.Ceiling(originalCount * 0.05));
                if (remainingCount > maximumRemaining) return false;
            }
            return true;
        }

        private static bool HasSuspiciousRepetition(string text)
        {
            const int sampleLength = 100;
            if (string.IsNullOrEmpty(text) || text.Length < sampleLength * 3) return false;
            for (var start = 0; start + sampleLength <= text.Length; start += sampleLength)
            {
                var sample = text.Substring(start, sampleLength);
                var second = text.IndexOf(sample, start + sampleLength, StringComparison.Ordinal);
                if (second < 0) continue;
                if (text.IndexOf(sample, second + sampleLength, StringComparison.Ordinal) >= 0) return true;
            }
            return false;
        }

        private static string NormalizeForComparison(string text) =>
            (text ?? string.Empty).Trim().Replace("\r\n", "\n").Replace('\r', '\n');

        private static object[] Messages(string prompt, string text) => new object[] {
            new { role = "system", content = prompt }, new { role = "user", content = text }
        };

        private static PromptDescriptor GetPromptDescriptor(TranslationSettings settings, string sourceLanguage, PromptMode mode)
        {
            var descriptorKey = string.Join("\u001F", new[]
            {
                mode.ToString(),
                sourceLanguage,
                settings.SourceLanguage ?? string.Empty,
                settings.TargetLanguage ?? string.Empty,
                settings.CustomInstructions ?? string.Empty,
                settings.Glossary ?? string.Empty
            });
            return PromptDescriptors.GetOrAdd(descriptorKey, _ =>
            {
                var prompt = BuildPrompt(settings, sourceLanguage, mode == PromptMode.Protected || mode == PromptMode.Context);
                if (mode == PromptMode.Context)
                    prompt += "\n以下是相邻的短片段，请结合上下文逐段翻译。每个分隔符（如 ⟦OT_SEG_01⟧）必须原样保留一次，顺序不变。每段译文对应原段，禁止合并、拆分、补充或提问。";
                if (mode == PromptMode.Strict)
                    prompt += "\n重要：上一次结果没有完成翻译。本次必须将输入中的源语言内容实际转换为目标语言；不得原样返回输入，不得返回空内容。";
                return new PromptDescriptor(prompt, "ot-" + TranslationSessionCache.Hash(prompt));
            });
        }

        private static string BuildPrompt(TranslationSettings s, string sourceLanguage, bool protectedPlaceholders)
        {
            var glossary = string.IsNullOrWhiteSpace(s.Glossary) ? "" : "\n必须遵循以下术语表（每行左侧为原词，右侧为译名）：\n" + s.Glossary;
            var spacing = CjkLoanwordSpacingInstruction(s);
            var targetOutput = TargetLanguageOutputInstruction(s.TargetLanguage);
            if (SourceLanguageProtector.IsAutomatic(s.SourceLanguage))
            {
                var automaticProtection = protectedPlaceholders
                    ? "形如 ⟦OT_KEEP_0001⟧ 的内容代表受保护的术语、换行或版式标记，必须原样、按原顺序和原位置保留。"
                    : string.Empty;
                return $"你是专业翻译。将输入中的{sourceLanguage}内容翻译成{s.TargetLanguage}。{automaticProtection}{targetOutput}只输出译文，不解释，不添加标题；保留换行、编号和占位符。{spacing}{s.CustomInstructions}{glossary}";
            }

            var protection = protectedPlaceholders
                ? "形如 ⟦OT_KEEP_0001⟧ 的内容是已保护原文，必须原样、按原顺序和原位置保留。"
                : "已经是其他语言的单词、缩写、型号、数字、单位、网址和代码保持原样。";
            return $"你是专业翻译。将输入中的{sourceLanguage}内容翻译成{s.TargetLanguage}；{protection}" +
                $"{targetOutput}只输出完整译文，不解释，不附带原文或标题；保留换行和编号。{spacing}{s.CustomInstructions}{glossary}";
        }

        private static string TargetLanguageOutputInstruction(string targetLanguage)
        {
            switch (targetLanguage)
            {
                case "韩语":
                    return "译文正文必须使用韩文（Hangul/한글）书写，不能继续使用中文充当韩语译文。";
                case "日语":
                    return "译文正文必须使用自然的日语书写，并包含必要的平假名或片假名，不能继续使用中文充当日语译文。";
                case "简体中文":
                    return "译文正文必须使用简体中文书写。";
                case "繁體中文":
                    return "译文正文必须使用繁體中文书写。";
                default:
                    return string.Empty;
            }
        }

        private static string CjkLoanwordSpacingInstruction(TranslationSettings settings)
        {
            return NeedsCjkLoanwordSpacing(settings)
                ? "翻译韩语或日语时，如果术语表或语义要求输出英文词，英文词与相邻的拉丁字母、英文缩写或数字之间必须保留一个空格，不能直接粘连。"
                : string.Empty;
        }

        private static bool NeedsCjkLoanwordSpacing(TranslationSettings settings)
        {
            return settings.SourceLanguage == "韩语" || settings.SourceLanguage == "日语";
        }

        private static void AppendWithBoundary(StringBuilder output, string value, bool enabled)
        {
            if (string.IsNullOrEmpty(value)) return;
            if (enabled && output.Length > 0 && ProtectedTranslationText.NeedsBoundarySpace(output[output.Length - 1], value[0]))
                output.Append(' ');
            output.Append(value);
        }

        private static ModelResponse ReadOllama(Dictionary<string, object>? root)
        {
            if (root != null && root.TryGetValue("message", out var m) && m is Dictionary<string, object> msg && msg.TryGetValue("content", out var c))
            {
                var doneReason = root.TryGetValue("done_reason", out var reason) ? Convert.ToString(reason) : string.Empty;
                return new ModelResponse(Convert.ToString(c) ?? "", IsLengthTruncation(doneReason));
            }
            throw new InvalidOperationException("无法解析 Ollama 响应。");
        }

        private static ModelResponse ReadOpenAi(Dictionary<string, object>? root)
        {
            if (root != null && root.TryGetValue("choices", out var value) && value is object[] choices &&
                choices.FirstOrDefault() is Dictionary<string, object> choice &&
                choice.TryGetValue("message", out var messageValue) && messageValue is Dictionary<string, object> msg)
            {
                var finishReason = choice.TryGetValue("finish_reason", out var reason) ? Convert.ToString(reason) : string.Empty;
                var content = msg.TryGetValue("content", out var c) ? Convert.ToString(c) ?? string.Empty : string.Empty;
                return new ModelResponse(content, IsLengthTruncation(finishReason));
            }
            throw new InvalidOperationException("无法解析 OpenAI-compatible 响应。");
        }

        private static bool IsLengthTruncation(string? reason) =>
            string.Equals(reason, "length", StringComparison.OrdinalIgnoreCase);

        private static readonly Regex ParagraphSeparators = new Regex(@"(\r\n|[\r\n\v\f\u2028\u2029])");

        private static bool HasLetters(string text)
        {
            if (string.IsNullOrEmpty(text)) return false;
            for (var i = 0; i < text.Length; i++)
                if (char.IsLetter(text, i)) return true;
            return false;
        }

        // Keep adjacent prose together for context. A skipped paragraph and its
        // surrounding separators must never be rewritten by the model.
        private static IEnumerable<(string Text, string? SourceLanguage)> SplitTranslatableRuns(
            string text, TranslationSettings settings, TextGlossary glossary)
        {
            var automatic = SourceLanguageProtector.IsAutomatic(settings.SourceLanguage);
            var parts = ParagraphSeparators.Split(text);
            var run = new StringBuilder();
            string? runLanguage = null;
            for (var i = 0; i < parts.Length; i += 2)
            {
                var language = automatic ? SourceLanguageProtector.DetectSourceLanguage(parts[i])
                    : HasLetters(parts[i]) ? settings.SourceLanguage : null;
                var wholeTerm = language != null && glossary.TargetFor(parts[i].Trim()) != null;
                if (run.Length > 0 && (language != runLanguage || wholeTerm))
                {
                    foreach (var chunk in Split(run.ToString(), settings.MaxCharactersPerChunk, glossary))
                        yield return (chunk, runLanguage);
                    run.Clear();
                }
                if (i > 0 && run.Length == 0) yield return (parts[i - 1], null);
                if (language == null || wholeTerm)
                {
                    yield return (parts[i], language);
                    continue;
                }
                runLanguage = language;
                if (run.Length > 0) run.Append(parts[i - 1]);
                run.Append(parts[i]);
            }
            if (run.Length > 0)
                foreach (var chunk in Split(run.ToString(), settings.MaxCharactersPerChunk, glossary))
                    yield return (chunk, runLanguage);
        }

        private static IEnumerable<string> Split(string text, int max, TextGlossary glossary)
        {
            var terms = text.Length > max ? glossary.MatchTerms(text) : null;
            var position = 0;
            while (position < text.Length)
            {
                var length = Math.Min(max, text.Length - position);
                if (position + length < text.Length)
                {
                    var breakAt = text.LastIndexOfAny(new[] { '\n', '。', '.', '！', '？' }, position + length - 1, length);
                    if (breakAt >= position + max / 2) length = breakAt - position + 1;
                    // A glossary match must stay intact across the normal chunk boundary.
                    if (terms != null)
                    {
                        foreach (var term in terms)
                        {
                            if (term.Key < position + length && term.Key + term.Value.Length > position + length)
                                length = term.Key == position ? term.Value.Length : term.Key - position;
                        }
                    }
                }
                yield return text.Substring(position, length);
                position += length;
            }
        }

        private sealed class PromptDescriptor
        {
            public PromptDescriptor(string text, string cacheKey) { Text = text; CacheKey = cacheKey; }
            public string Text { get; }
            public string CacheKey { get; }
        }

        private sealed class ModelResponse
        {
            public ModelResponse(string content, bool truncated) { Content = content; Truncated = truncated; }
            public string Content { get; }
            public bool Truncated { get; }
        }

        private enum PromptMode { Direct, Strict, Protected, Context }

        public void Dispose() { _http.Dispose(); _imageHttp.Dispose(); }
    }

    public sealed class ImageTranslationRegion
    {
        public float X1 { get; set; } public float Y1 { get; set; } public float X2 { get; set; } public float Y2 { get; set; }
        public string Source { get; set; } = string.Empty; public string Translation { get; set; } = string.Empty;
        public string ReviewReason { get; set; } = string.Empty;
        public bool RequiresReview => !string.IsNullOrEmpty(ReviewReason);
        public string DisplayText(bool bilingual) => string.IsNullOrWhiteSpace(Translation)
            ? "【未提供译文；以下为识别原文，待检查】\r" + Source
            : bilingual && !string.IsNullOrWhiteSpace(Source) ? Source + "\r" + Translation : Translation;
    }
}
