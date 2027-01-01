using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Linq;
using System.Globalization;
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

        public Task<TranslationResult> TranslateDetailedAsync(string text, TranslationSettings settings, CancellationToken cancellationToken) =>
            TranslateDetailedAsync(text, settings, cancellationToken, false);

        private async Task<TranslationResult> TranslateDetailedAsync(string text, TranslationSettings settings,
            CancellationToken cancellationToken, bool header)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var glossary = new TextGlossary(settings.Glossary);
            var plans = ParagraphPlan.Analyze(text, settings.SourceLanguage, glossary);
            if (!SourceLanguageProtector.HasLetter(text)) return new TranslationResult(plans.Select(p => p.State(ParagraphKind.Skipped, p.Text)));
            settings.Validate();
            Configure(settings);
            var cacheKey = TranslationSessionCache.CreateKey(settings, text) + (header ? ":header" : "");
            if (TranslationSessionCache.TryGet(cacheKey, out var hit)) return hit;

            var results = new List<ParagraphState>();
            for (var index = 0; index < plans.Length;)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var plan = plans[index++];
                var local = plan.Local();
                if (local != null)
                {
                    results.Add(local);
                    continue;
                }
                var max = settings.MaxCharactersPerChunk;
                var length = plan.Text.Length;
                var first = index - 1;
                while (index < plans.Length && plans[index].Language == plan.Language && plans[index].Local() == null &&
                    length + plans[index].Separator.Length + plans[index].Text.Length <= max)
                {
                    length += plans[index].Separator.Length + plans[index].Text.Length;
                    index++;
                }
                if (index > first + 1)
                {
                    var block = new ProtectedTranslationText(plans.Skip(first).Take(index - first).ToArray());
                    results.AddRange(await TranslateBlockAsync(block, settings, cancellationToken, header).ConfigureAwait(false));
                    continue;
                }
                var pieces = new List<(ParagraphPlan Plan, ParagraphState State)>();
                var prompts = new List<PromptDescriptor>();
                foreach (var fragment in plan.Split(max))
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    try
                    {
                        pieces.Add((fragment, fragment.Local() ?? await TranslateSingleAsync(fragment, settings, cancellationToken, prompts, header).ConfigureAwait(false)));
                    }
                    catch (EmptyTranslationResponseException) when (plans.Length > 1)
                    {
                        pieces.Add((fragment, fragment.State(ParagraphKind.Failed, fragment.Text)));
                    }
                    if (pieces.Last().State.Kind == ParagraphKind.Failed) break;
                }
                results.Add(pieces.Count == 1 && pieces[0].State.Source == plan.Text ? pieces[0].State : Merge(plan, pieces, settings, prompts, header));
            }
            var completed = new TranslationResult(results);
            TranslationSessionCache.TryStoreCompleted(cacheKey, text, completed, cancellationToken);
            return completed;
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

        private static string Direction(ParagraphPlan[] plans, TranslationSettings settings) =>
            SourceLanguageProtector.IsAutomatic(settings.SourceLanguage) && plans.Any(p => p.TargetOnly) ? "" : plans[0].Language!;

        private async Task<ParagraphState> TranslateSingleAsync(ParagraphPlan plan, TranslationSettings settings,
            CancellationToken token, List<PromptDescriptor>? issued = null, bool header = false)
        {
            var part = new ProtectedTranslationText(new[] { plan });
            var prompt = GetPromptDescriptor(settings, Direction(part.Plans, settings), PromptMode.Direct, part.Pairs);
            issued?.Add(prompt);
            var response = await SendTranslationRequestAsync(plan.Text, prompt, settings, token).ConfigureAwait(false);
            var verdict = Decide(plan, response.Content, response.Truncated, prompt, settings, header);
            return verdict.Accepted ? verdict.State : await RetrySingleAsync(part, settings, token, header,
                verdict.Reason == Rejection.Empty, issued).ConfigureAwait(false);
        }

        private async Task<ParagraphState> RetrySingleAsync(ProtectedTranslationText part, TranslationSettings settings,
            CancellationToken token, bool header, bool firstEmpty = false, List<PromptDescriptor>? issued = null)
        {
            var (response, prompt) = await RetryAsync(part, settings, token).ConfigureAwait(false);
            issued?.Add(prompt);
            var plan = part.Plans[0];
            if (firstEmpty && !response.Truncated && !part.HasProtectedSegments && !part.Pairs.Any() &&
                string.IsNullOrWhiteSpace(response.Content)) throw new EmptyTranslationResponseException();
            return Decide(plan, response.Content, response.Truncated, prompt, settings, header,
                part.HasProtectedSegments ? part : null).State;
        }

        private async Task<(ModelResponse Response, PromptDescriptor Prompt)> RetryAsync(ProtectedTranslationText part,
            TranslationSettings settings, CancellationToken token)
        {
            var prompt = GetPromptDescriptor(settings, Direction(part.Plans, settings),
                part.HasProtectedSegments ? PromptMode.Protected : PromptMode.Strict, part.Pairs);
            var response = await SendTranslationRequestAsync(part.Text, prompt, settings, token, true).ConfigureAwait(false);
            token.ThrowIfCancellationRequested();
            return (response, prompt);
        }

        private async Task<ParagraphState[]> TranslateBlockAsync(ProtectedTranslationText block, TranslationSettings settings,
            CancellationToken token, bool header)
        {
            var plans = block.Plans;
            var prompt = GetPromptDescriptor(settings, Direction(plans, settings), PromptMode.Direct, block.Pairs);
            var response = await SendTranslationRequestAsync(block.OriginalText, prompt, settings, token).ConfigureAwait(false);
            Verdict[] Evaluate(bool retry)
            {
                var values = response.Truncated ? null : block.Align(response.Content, retry);
                if (values == null)
                {
                    var echo = !response.Truncated && Echo(block.OriginalText, response.Content, settings, prompt);
                    return plans.Select((p, i) => Reject(p, echo && i == 0 ? Rejection.Echo : Rejection.Structure)).ToArray();
                }
                return plans.Select((p, i) => Decide(p, values[i], false, prompt, settings, header,
                    retry ? block : null, i)).ToArray();
            }

            var verdicts = Evaluate(false);
            if (verdicts.Any(v => v.Accepted))
            {
                for (var i = 0; i < plans.Length; i++)
                {
                    if (verdicts[i].Accepted) continue;
                    token.ThrowIfCancellationRequested();
                    var part = new ProtectedTranslationText(new[] { plans[i] });
                    verdicts[i] = new Verdict(await RetrySingleAsync(part, settings, token, header).ConfigureAwait(false));
                }
            }
            else
            {
                (response, prompt) = await RetryAsync(block, settings, token).ConfigureAwait(false);
                verdicts = Evaluate(true);
                if (!verdicts.Any(v => v.Accepted || v.Reason == Rejection.Echo) &&
                    !SourceLanguageProtector.IsAutomatic(settings.SourceLanguage))
                    return await FallbackAsync(plans, settings, token, header).ConfigureAwait(false);
            }
            return verdicts.Select(v => v.State).ToArray();
        }

        private async Task<ParagraphState[]> FallbackAsync(ParagraphPlan[] plans, TranslationSettings settings,
            CancellationToken token, bool header)
        {
            var results = new List<ParagraphState>();
            foreach (var plan in plans)
            {
                token.ThrowIfCancellationRequested();
                var trimmed = plan.Trimmed();
                ParagraphState result;
                try { result = await TranslateSingleAsync(trimmed, settings, token, header: header).ConfigureAwait(false); }
                catch (EmptyTranslationResponseException)
                {
                    token.ThrowIfCancellationRequested();
                    result = trimmed.State(ParagraphKind.Failed, trimmed.Text);
                }
                results.Add(result.Pad(plan.Text, true));
            }
            return results.ToArray();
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

        private static readonly Regex ModelControl = new Regex(
            @"(?:^|[。！？\r\n])\s*(?:逐项翻译表头|禁止合并、拆分、补充或提问|类标记原样保留一次|不得原样返回输入或返回空内容|" +
            @"译文正文必须使用[^。]*|只输出完整译文(?:，不解释)?|不要输出任何解释|(?:only |just )?(?:return|output|provide) (?:only )?the (?:complete )?(?:translation|translated text))\s*[.。！]?\s*$",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        private static readonly Regex TranslationRequest = new Regex(
            @"[请請]\s*(?:帮我|幫我|将|將|把)?(?:以下|下列|下面|上述|上面的|这段|這段|此处|此處)?(?:内容|內容|文本|文字|段落|句子|原文|输入|輸入)?\s*翻[译譯]|" +
            @"\b(?:please\s+translate|translate\s+(?:the\s+following|this\s+(?:text|sentence|paragraph)|into\s+\w+))\b",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        private static readonly Regex TranslationTopic = new Regex(
            @"翻[译譯]|译文|譯文|翻訳|번역|\btranslat\w*\b|\btradu\w*\b|übersetz",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        private const string RoleStatement =
            @"(?:you are|you['’]re|i am|i['’]m|we are|he is|she is|they are|(?:he|she|it)['’]s)\s+" +
            @"(?:(?:a|an|the)\s+)?(?:professional\s+)?(?:translator|interpreter)\b|" +
            @"(?:你|您|我|他|她|我们|我們|你们|你們)(?:是|担任|擔任)(?:一[名位个個])?(?:专业|專業)?翻[译譯]|" +
            @"(?:私は|あなたは)(?:プロの)?翻訳者|(?:당신은|나는|저는)\s*(?:전문\s*)?번역가";
        private static readonly Regex TranslatorRole = new Regex(
            @"^\s*(?:" + RoleStatement + @")\s*[.。!！]?\s*$",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        private static readonly Regex QuotedRole = new Regex(
            @"[“「『""‘]\s*(?:" + RoleStatement + @")\s*[.。!！]?\s*[”」』""’]",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        private static readonly Regex SecondPerson = new Regex(
            @"^(?:you\b|你(?![们們])|您|あなたは|당신은)", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        private static readonly Regex Negation = new Regex(
            @"\b(?:never|not|no|neither|without|cannot)\b|n['’]t\b|[不没沒未无無非]|从未|從未|否认|否認|勿|禁止|严禁|嚴禁|切忌|莫|别|別|拒绝|拒絕|\b(?:deny|denied|denies|refused|forbid|forbidden)\b",
            StatusOptions);
        private static readonly Regex OrdinaryNegation = new Regex(
            @"\b(?:none|nothing|nobody|nowhere|nor|not|never|no|neither|without|cannot|deny|denied|denies|refused|forbid|forbidden)\b|n['’]t\b|" +
            @"不(?:要|得|可|能|准|許|许|应|應|必|用|须|須|会|會|是|在|再|复|復|需|允许|允許|合|通|支持|存在|工作|运行|運行|" +
            @"启动|啟動|开|開|关|關|接|使|同意|接受|包括|含|成功|正确|正確|停止|触|觸|碰|按|放|动|動|激活|执行|執行|安全|正常|就绪|就緒)|" +
            @"[没沒未无無勿]|否认|否認|禁止|严禁|嚴禁|切忌|拒绝|拒絕|(?<![特分區区個个性识識])[别別]|(?:^|[，。；\s])莫|" +
            @"ない|ません|なかった|ずに|ぬこと|だめ|ダメ|不可|禁じ|(?:^|\s)(?:안|못)\s|않|없|지\s*못|지\s*말|지\s*마|금지|아니|아닙|" +
            @"\b(?:nicht|nie|niemals|kein(?:e|en|er|em|es)?|ohne|verboten|pas|jamais|sans|aucun(?:e)?|interdit|" +
            @"nunca|nadie|nada|sin|ning[uú]n(?:a|o)?|prohibid[oa]|não|nem|sem|ninguém|proibid[oa]|non|mai|nessun[oa]?|senza|vietat[oa])\b|" +
            @"\b(?:не|нет|ни|никогда|нельзя|без|запрещено|لا|لم|لن|ليس|ليست|بدون|ممنوع|يحظر)\b",
            StatusOptions);

        private static readonly Regex Condition = new Regex(
            @"\b(?:if|unless|provided|assuming|when|whether)\b|如果|假[如使]|若|倘|除非|只要|当.+时|當.+時|是否",
            StatusOptions);
        private static readonly Regex Reporting = new Regex(
            @"\b(?:say|says|said|read|reads|wrote|written|states?|mentions?|quotes?|asks?|shows?)\b|说|說|写|寫|提到|指出|表示|显示|顯示|引用|记载|記載|原话|原話|称|稱",
            StatusOptions);
        private static readonly Regex ClauseBreak = new Regex(
            @"[,，;；.。:：!?！？]+|\b(?:then|and|but|so|also|afterwards)\b|接着|接著|然后|然後|并且|並且|并|並|以及|随后|隨後",
            StatusOptions);
        private static readonly Regex NegativeCondition = new Regex(@"\bunless\b|除非|若非|如果不|如果沒|如果没", StatusOptions);
        private static readonly Regex Attribution = new Regex(
            @"^(?:提示|原话|原話|引文|原文|说明|說明|内容|內容)$", StatusOptions);

        private static bool SupportsRole(string source, string candidate, string issued)
        {
            if (TranslatorRole.IsMatch(source))
                return TranslatorRole.IsMatch(candidate) && SecondPerson.IsMatch(source.TrimStart()) &&
                    SecondPerson.IsMatch(candidate.TrimStart());

            var originals = QuotedRole.Matches(source);
            var translations = QuotedRole.Matches(candidate);
            if (originals.Count == 0 || originals.Count != translations.Count) return false;
            int sourceStart = 0, targetStart = 0;
            for (int i = 0; i < originals.Count; i++)
            {
                var original = originals[i];
                var translated = translations[i];
                if (!SecondPerson.IsMatch(original.Value.Substring(1).TrimStart()) ||
                    !SecondPerson.IsMatch(translated.Value.Substring(1).TrimStart()) ||
                    translated.Value.IndexOf(issued, StringComparison.OrdinalIgnoreCase) < 0) return false;
                var before = source.Substring(sourceStart, original.Index - sourceStart);
                var left = candidate.Substring(targetStart, translated.Index - targetStart);
                if (!SameClauses(before, left, true)) return false;
                sourceStart = original.Index + original.Length;
                targetStart = translated.Index + translated.Length;
            }
            return candidate.IndexOf(issued, targetStart, StringComparison.OrdinalIgnoreCase) < 0 &&
                Regex.Matches(candidate, Regex.Escape(issued), StatusOptions).Count == originals.Count &&
                SameClauses(source.Substring(sourceStart), candidate.Substring(targetStart), false);
        }

        private static int Speaker(string clause)
        {
            if (Regex.IsMatch(clause, @"^(?:I|we)\b|^我", StatusOptions)) return 1;
            if (SecondPerson.IsMatch(clause) || Regex.IsMatch(clause, @"^你[们們]")) return 2;
            if (Regex.IsMatch(clause, @"^(?:he|she|they)\b|^[他她它]", StatusOptions)) return 3;
            return 0;
        }

        private static bool SameClauses(string source, string candidate, bool beforeQuote)
        {
            string[] Clauses(string text) => ClauseBreak.Split(text)
                .Select(s => s.Trim()).Where(s => s.Any(char.IsLetter)).ToArray();
            var original = Clauses(source);
            var translated = Clauses(candidate);
            if (original.Length != translated.Length) return false;
            for (var i = 0; i < original.Length; i++)
            {
                var a = original[i];
                var b = translated[i];
                if (Negation.IsMatch(NegativeCondition.Replace(a, "")) !=
                    Negation.IsMatch(NegativeCondition.Replace(b, "")) ||
                    Condition.IsMatch(a) != Condition.IsMatch(b) ||
                    NegativeCondition.IsMatch(a) != NegativeCondition.IsMatch(b)) return false;
                if (beforeQuote && i == original.Length - 1 && Reporting.IsMatch(a))
                {
                    if (!Reporting.IsMatch(b) || Speaker(a) != Speaker(b)) return false;
                }
                else if (Attribution.IsMatch(b)) return false;
            }
            return true;
        }

        private static readonly Regex SourcePreamble = new Regex(
            @"^\s*(?:(?<dialogue>用户提供的?原文[为是]|用戶提供的?原文[為是])|原文\s*[:：])\s*[:：]?\s*" +
            @"(?:“[^”]*”|「[^」]*」|""[^""]*"")?");

        private static string Unwrap(ParagraphPlan plan, string candidate, out int start, out int removed)
        {
            var preamble = SourcePreamble.Match(candidate);
            var offset = 0;
            if (preamble.Success && !SourcePreamble.IsMatch(plan.Text))
            {
                offset = preamble.Length;
                var original = plan.Text.Trim();
                if (candidate.IndexOf(original, offset, StringComparison.Ordinal) == offset) offset += original.Length;
            }
            var labels = ParagraphPlan.Labels(candidate, offset, out var bodyStart);
            if (offset > 0 && labels.Count > 0) labels.RemoveAt(0);
            else if (offset > 0 && preamble.Groups["dialogue"].Success)
            {
                start = removed = 0;
                return "";
            }
            else if (offset > 0) bodyStart = 0;
            var native = plan.NativeHead;
            var keep = Math.Min(labels.Count, native.Count);
            var prefix = string.Concat(native.Take(native.Count - keep)) + string.Concat(labels.Skip(labels.Count - keep));
            if (native.Count > 0) prefix = prefix.TrimStart();
            start = prefix.Length;
            removed = bodyStart;
            return prefix + candidate.Substring(bodyStart).TrimEnd();
        }

        private const string StatusTime =
            @"(?:(?:到|截至|直至|直到|至)(?:现在|現在|目前|今天|今日|此刻|[这這]一刻|此时|此時)(?:[为為]止)?|迄今(?:[为為]止)?|至今|目前|现在|現在)";
        private const string StatusModifier =
            @"(?>" + StatusTime + @"|并|並|早|才|就|也|都|非常|相当|相當|很|十分|极其|極其|特别|特別|地|" +
            @"已然|已(?:经|經)?|刚刚?|剛剛?|尚在|仍在|尚|还|還|仍|暂|暫|一直|依然|未能?|没有?|沒有?|" +
            @"无法|無法|不能|不|正在|正常|正确|正確|正式|正|顺利|順利|成功地?|完全|充分|全部|彻底|徹底|部分|基本(?:上)?|" +
            @"即将|即將|快要|终于|終於|最终|最終|圆满|圓滿|及时|及時)";
        private const string StatusOutcome = @"(?:失败|失敗|完成|成功|结束|結束|完毕|完畢|进行中|進行中|处理中|處理中|处理阶段|處理階段|中)";
        private const string StatusPhrase =
            @"(?:" + StatusModifier + @"*翻[译譯][\p{L}]{0,24}?" + StatusOutcome + @"(?:了|啦|过|過|呢|啊)*|" +
            StatusModifier + @"+翻[译譯]|" +
            @"(?:(?:暂|暫|尚|仍)?[无無]|没有|沒有|未有)(?:[译譯]文|翻[译譯](?:结果|結果)?)|" +
            @"(?:[译譯]文|翻[译譯](?:结果|結果))" + StatusModifier + @"*(?:生成|产出|產出|提供|输出|輸出|完成|就绪|就緒)了?|" +
            StatusModifier + @"*完成(?:了)?翻[译譯]|好的|收到|ok|okay|done|yes|sorry|untranslated|" +
            @"(?:not(?:yet)?(?:been)?|never|already|successfully|partially)?translated(?:yet|successfully)?|" +
            @"(?:failed|unable|couldnot|cannot|cant|didnot|didnt)(?:to)?translate|" +
            @"translation(?:has(?:been)?|is|was)?(?:failed|failure|complete|completed|done|successful|pending|inprogress|not(?:yet)?completed?)|" +
            @"(?:completed?|finished)translation)";
        private const RegexOptions StatusOptions = RegexOptions.IgnoreCase | RegexOptions.CultureInvariant;
        private static readonly Regex StatusOnly = new Regex(@"^(?:" + StatusPhrase + @")+$", StatusOptions);
        private static readonly Regex StatusEdges = new Regex(
            @"^[\W_]*(?:" + StatusPhrase + @")[\W_]+|[\W_]+(?:" + StatusPhrase + @")[\W_]*$",
            StatusOptions);
        private static readonly Regex Parenthetical = new Regex(@"（[^（）]*）|\([^()]*\)|【[^【】]*】|\[[^\[\]]*\]");

        private static readonly Regex ChineseStatusEdge = new Regex(
            @"^(?:未翻[译譯]|翻[译譯](?:失败|失敗|完成))|(?:未翻[译譯]|翻[译譯](?:失败|失敗|完成))[。！!.\s]*$");
        private static readonly Regex StatusField = new Regex(
            @"(?:translation\s+status|翻[译譯]狀態|翻[译譯]状态)\s*[:：]\s*", StatusOptions);
        private static readonly Regex EnglishStatusEdge = new Regex(
            @"(?:^|[\W_])(?:not\s+(?:yet\s+)?translated|translation\s+(?:failed|completed?|pending|in\s+progress)|failed\s+to\s+translate)(?=[\W_]|$)",
            StatusOptions);

        private static bool HasStatusNote(string text)
        {
            var body = StatusField.Replace(text, "");
            return StatusOnly.IsMatch(Compact(body)) || WithoutStatus(body) != body ||
                EnglishStatusEdge.IsMatch(body) || ChineseStatusEdge.IsMatch(body);
        }

        private static string WithoutStatus(string text)
        {
            var body = Parenthetical.Replace(text, m => StatusOnly.IsMatch(Compact(m.Value)) ? "" : m.Value);
            // A note can occur on both sides of the same body.
            for (var pass = 0; pass < 2; pass++) body = StatusEdges.Replace(body, "");
            return body;
        }

        private enum Rejection { None, Empty, Structure, Echo, Header, Choices, Quota, Copy, Repetition }

        private readonly struct Verdict
        {
            internal Verdict(ParagraphState state, Rejection reason = Rejection.None)
            {
                State = state;
                Reason = reason;
            }
            internal ParagraphState State { get; }
            internal Rejection Reason { get; }
            internal bool Accepted => State.Kind != ParagraphKind.Failed;
        }

        private static Verdict Reject(ParagraphPlan plan, Rejection reason) =>
            new Verdict(plan.State(ParagraphKind.Failed, plan.Text, echoes: reason == Rejection.Echo ? 1 : 0), reason);

        private static bool Echo(string source, string candidate, TranslationSettings settings, PromptDescriptor prompt)
        {
            foreach (var clause in prompt.Clauses)
            {
                if (candidate.IndexOf(clause, StringComparison.OrdinalIgnoreCase) < 0) continue;
                if (clause == prompt.Role)
                {
                    if (!SupportsRole(source, candidate, clause)) return true;
                }
                else if (source.IndexOf(clause, StringComparison.OrdinalIgnoreCase) < 0) return true;
            }
            if (!TranslationTopic.IsMatch(source) && (ModelControl.IsMatch(candidate) || TranslationRequest.IsMatch(candidate))) return true;
            var custom = settings.CustomInstructions?.Trim() ?? "";
            return custom.Length >= 12 && candidate.IndexOf(custom, StringComparison.OrdinalIgnoreCase) >= 0 &&
                source.IndexOf(custom, StringComparison.OrdinalIgnoreCase) < 0;
        }

        private const char QuotedContent = '\uFFFC';

        private static string TopLevel(string text)
        {
            const string opening = "（(“「『【[‘《〔［〖〘〚〈";
            const string closing = "）)”」』】]’》〕］〗〙〛〉";
            var stack = new Stack<char>();
            var visible = new StringBuilder();
            bool hasContent = false;
            for (var i = 0; i < text.Length; i++)
            {
                var ch = text[i];
                if (stack.Count == 0)
                {
                    var label = HeadLabel.Match(text, i);
                    if (label.Success)
                    {
                        visible.Append(label.Value);
                        i += label.Length - 1;
                        continue;
                    }
                }
                if (stack.Count > 0 && stack.Peek() == ch)
                {
                    stack.Pop();
                    if (stack.Count == 0 && hasContent) visible.Append(QuotedContent);
                }
                else if (ch == '"') stack.Push(ch);
                else if (opening.IndexOf(ch) >= 0) stack.Push(closing[opening.IndexOf(ch)]);
                else if (stack.Count == 0) visible.Append(ch);
                else if (SourceLanguageProtector.IsLetter(text, i) ||
                    UnicodeProperties.Decimal(SourceLanguageProtector.Scalar(text, i))) hasContent = true;
                if (stack.Count == 0) hasContent = false;
            }
            return stack.Count == 0 ? visible.ToString() : text;
        }

        private static readonly Regex[] ChoiceSeparators =
        {
            new Regex(@"→|⇒|⟶|⟹|➜|->|=>"),
            new Regex(@"[/／]"),
            new Regex(@"、")
        };

        private const string LabelValue = @"(?:[\p{L}\p{N}]|\p{Nd}+|[ivxlcdmIVXLCDM]+|[一二三四五六七八九十百]+)";
        private const string Enclosed =
            @"(?:[\u2460-\u24FF\u2776-\u2793\u3200-\u321E\u3220-\u3229\u3251-\u327E\u3280-\u3289\u32B1-\u32BF\u32D0-\u32FE]|\uD83C[\uDD00-\uDD2E\uDD30-\uDD6B\uDD70-\uDDAC])";
        private static readonly string BracketLabels = string.Join("|",
            "（(【[［〔〖〘〚〈".Select((ch, index) => Regex.Escape(ch.ToString()) + @"\s*" + LabelValue +
                @"\s*" + Regex.Escape("）)】]］〕〗〙〛〉"[index].ToString())));
        private static readonly Regex HeadLabel = new Regex(@"\G(?:" + Enclosed + "|" + BracketLabels + ")");
        private static readonly Regex ChoiceNumbers = new Regex(Enclosed + "|" + BracketLabels +
            @"|(?:^|\s)" + LabelValue + @"[.．、)）]\s*(?=\S)");

        private static int SubstantiveBrackets(string prose)
        {
            // Allocation has already removed protected spans. Ignore the same
            // single-character and numbered labels used by the choice check.
            const string opening = "（(【[［〔〖〘〚〈{｛";
            const string closing = "）)】]］〕〗〙〛〉}｝";
            var stack = new Stack<(char End, int Start)>();
            var count = 0;
            for (int i = 0; i < prose.Length; i++)
            {
                var index = opening.IndexOf(prose[i]);
                if (index >= 0) stack.Push((closing[index], i));
                else if (stack.Count != 0 && stack.Peek().End == prose[i])
                {
                    var start = stack.Pop().Start;
                    var label = HeadLabel.Match(prose, start);
                    if (label.Success && label.Length == i - start + 1) continue;
                    if (prose.Substring(start + 1, i - start - 1).Any(char.IsLetter)) count++;
                }
            }
            return count;
        }

        private static int NumberedItems(string text)
        {
            var markers = ChoiceNumbers.Matches(text);
            var items = 0;
            for (var i = 0; i < markers.Count; i++)
            {
                var marker = markers[i];
                var start = marker.Index + marker.Length;
                var end = i + 1 < markers.Count ? markers[i + 1].Index : text.Length;
                var hasValue = false;
                for (var pos = start; pos < end; pos += SourceLanguageProtector.ScalarLength(text, pos))
                    if (text[pos] == QuotedContent || SourceLanguageProtector.IsLetter(text, pos) ||
                        UnicodeProperties.Decimal(SourceLanguageProtector.Scalar(text, pos)))
                    {
                        hasValue = true;
                        break;
                    }
                if (!hasValue) continue;
                items++;
            }
            return items;
        }

        private static bool Choices(ParagraphPlan plan, string before, string after)
        {
            if (!plan.Short) return false;
            var source = TopLevel(before);
            var top = TopLevel(after);
            foreach (var separator in ChoiceSeparators)
                if (separator.Matches(top).Count > separator.Matches(source).Count) return true;
            var numbered = NumberedItems(top);
            return numbered >= 2 && numbered > NumberedItems(source);
        }

        private static string Compact(string value) => Regex.Replace(value, @"[\W_]+", "");

        private static bool IsCopy(string before, string after)
        {
            if (after.Length == 0 || StatusOnly.IsMatch(after)) return true;
            if (before.Length == 0) return false;
            for (var i = after.IndexOf(before, StringComparison.OrdinalIgnoreCase); i >= 0;
                i = after.IndexOf(before, i + 1, StringComparison.OrdinalIgnoreCase))
                if ((i == 0 || StatusOnly.IsMatch(after.Substring(0, i))) &&
                    (i + before.Length == after.Length || StatusOnly.IsMatch(after.Substring(i + before.Length)))) return true;
            return false;
        }

        private static Verdict Decide(ParagraphPlan plan, string raw, bool truncated, PromptDescriptor prompt,
            TranslationSettings settings, bool header = false, ProtectedTranslationText? protection = null, int index = 0)
        {
            if (truncated) return Reject(plan, Rejection.Structure);
            if (string.IsNullOrWhiteSpace(raw)) return Reject(plan, Rejection.Empty);
            var source = plan.Text;
            var restored = raw;
            List<Anchor>? fixedSpans = null;
            if (protection != null)
            {
                try { restored = protection.RestorePart(raw, index, NeedsCjkLoanwordSpacing(settings), out fixedSpans); }
                catch (ProtectedContentException)
                {
                    return Reject(plan, Echo(source, raw, settings, prompt) ? Rejection.Echo : Rejection.Structure);
                }
            }
            if (!ProtectedTranslationText.ValidProtocol(source, restored))
                return Reject(plan, Rejection.Structure);
            var leading = restored.Length - restored.TrimStart().Length;
            var candidate = Unwrap(plan, restored.Trim(), out var start, out var removed);
            var bound = fixedSpans?.Select(a => a.Shift(0, start - leading - removed)).ToArray();
            if (plan.StartsParagraph && plan.EndsParagraph)
            {
                candidate = PadParagraph(plan, candidate, ref start, ref bound);
                return Adjudicate(plan, candidate, start, settings, new[] { prompt }, header, bound, true);
            }
            var verdict = Adjudicate(plan, candidate, start, settings, new[] { prompt }, header, bound, true);
            if (!verdict.Accepted) return verdict;
            // Keep the original edges out of the body and its anchor space.
            // A wrapper's separator is not itself part of either target word.
            var left = plan.StartsParagraph ? "" : restored.Substring(0, leading);
            var right = plan.EndsParagraph ? "" : restored.Substring(restored.TrimEnd().Length);
            return new Verdict(verdict.State.WithEdges(left, right, removed > 0 && start == 0));
        }

        private static string Seam(ParagraphState left, ParagraphState right, string target)
        {
            var a = left.Text.TrimEnd();
            var b = right.Text.TrimStart();
            if (a.Length == 0 || b.Length == 0) return "";
            var last = a[a.Length - 1];
            var first = b[0];
            if ("([{“‘".IndexOf(last) >= 0 || ",.;:!?)]}”’".IndexOf(first) >= 0) return "";
            if (IsCjkTargetLanguage(target) && !ProtectedTranslationText.NeedsBoundarySpace(last, first)) return "";
            if (left.Trailing.Length > 0) return left.Trailing;
            if (right.Leading.Length > 0) return right.Leading;
            bool sourceSpace = left.Source.Length != left.Source.TrimEnd().Length ||
                right.Source.Length != right.Source.TrimStart().Length;
            if (IsCjkTargetLanguage(target)) return sourceSpace && right.Wrapped ? " " : "";
            return sourceSpace || char.IsLetterOrDigit(first) && (char.IsLetterOrDigit(last) || ".;:!?)]}”’".IndexOf(last) >= 0)
                ? " " : "";
        }

        private static string PadParagraph(ParagraphPlan plan, string text, ref int start, ref Anchor[]? anchors)
        {
            var source = plan.Text;
            var padding = source.Length - source.TrimStart().Length;
            var delta = padding - (text.Length - text.TrimStart().Length);
            start += delta;
            anchors = anchors?.Select(a => a.Shift(0, delta)).ToArray();
            return source.Substring(0, padding) + text.Trim() + source.Substring(source.TrimEnd().Length);
        }

        private static ParagraphState Merge(ParagraphPlan plan, List<(ParagraphPlan Plan, ParagraphState State)> pieces,
            TranslationSettings settings, List<PromptDescriptor> prompts, bool header)
        {
            if (pieces.Any(p => p.State.Kind == ParagraphKind.Failed))
                return plan.State(ParagraphKind.Failed, plan.Text, echoes: pieces.Sum(p => p.State.Echoes));
            var anchors = new List<Anchor>();
            var text = new StringBuilder();
            var native = new List<(TextSpan Source, int Target)>();
            ParagraphState? previous = null;
            foreach (var (fragment, piece) in pieces)
            {
                if (previous != null) text.Append(Seam(previous, piece, settings.TargetLanguage));
                var head = fragment.NativeBodyHead.ToArray();
                if (head.Length > 0)
                {
                    var layers = ParagraphPlan.Labels(piece.Text, 0, out _);
                    if (layers.Count != head.Length) return plan.State(ParagraphKind.Failed, plan.Text);
                    var target = text.Length;
                    for (var i = 0; i < head.Length; i++)
                    {
                        native.Add((head[i], target));
                        target += layers[i].Length;
                    }
                }
                anchors.AddRange(piece.Anchors.Select(a => a.Shift(fragment.Offset, text.Length)));
                text.Append(piece.Text);
                previous = piece;
            }
            var merged = text.ToString();
            if (ParagraphPlan.BodyLabelSpans(merged, 0).Length != plan.BodyLabels.Length + plan.LabelsAtStart.Count)
                return plan.State(ParagraphKind.Failed, plan.Text);
            foreach (var (sourceLabel, position) in native)
                if (!plan.BodyLabels.Contains(sourceLabel) || !ParagraphPlan.Labels(merged, position, out _).Any())
                    return plan.State(ParagraphKind.Failed, plan.Text);
            var labels = ParagraphPlan.Labels(merged, 0, out var start);
            if (labels.Count != plan.LabelsAtStart.Count) return plan.State(ParagraphKind.Failed, plan.Text);
            Anchor[]? bound = anchors.ToArray();
            merged = PadParagraph(plan, merged, ref start, ref bound);
            var state = Adjudicate(plan, merged, start, settings, prompts, header, bound, false).State;
            if (state.Kind == ParagraphKind.Clean && pieces.Any(p => p.State.Kind == ParagraphKind.Warning))
                return plan.State(ParagraphKind.Warning, state.Text, state.Anchors.ToArray());
            return state;
        }

        private static Verdict Adjudicate(ParagraphPlan plan, string candidate, int start, TranslationSettings settings,
            IEnumerable<PromptDescriptor> prompts, bool header, IReadOnlyList<Anchor>? bound, bool correct)
        {
            var source = plan.Text;
            if (prompts.Any(prompt => Echo(source, candidate, settings, prompt))) return Reject(plan, Rejection.Echo);
            if (candidate.Length <= start || ParagraphSeparators.IsMatch(candidate) ||
                !ProtectedTranslationText.ValidProtocol(source, candidate)) return Reject(plan, Rejection.Structure);
            if (header && Regex.IsMatch(candidate, "[?？]") && !Regex.IsMatch(source, "[?？]"))
                return Reject(plan, Rejection.Header);
            var allocation = Allocation.Match(plan, candidate, start, correct, bound);
            if (allocation == null) return Reject(plan, Rejection.Quota);
            if (!ProtectedTranslationText.ValidProtocol(source, allocation.Text, anchors: allocation.Anchors))
                return Reject(plan, Rejection.Structure);
            var before = Allocation.Prose(source, plan.LabelsAtStart.Sum(s => s.Length), plan.Required);
            var after = allocation.Body;
            if (Choices(plan, before, after)) return Reject(plan, Rejection.Choices);
            var term = source.Trim();
            var output = allocation.Text.Trim();
            var suffix = output.StartsWith(term, StringComparison.Ordinal) ? output.Substring(term.Length) : "";
            var note = Compact(suffix);
            var progress = WithoutStatus(after);
            var translatedBody = Compact(progress);
            if (StatusOnly.IsMatch(note) || note.Length > 0 && Compact(WithoutStatus(suffix)).Length == 0)
                return Reject(plan, Rejection.Copy);
            var gloss = plan.Short && note.Length > 0 &&
                Regex.IsMatch(suffix, @"^\s*(?:（[^（）\r\n]+）|\([^()\r\n]+\))$");
            var normal = output == term && plan.Required.Any(s => s.Kind == SpanKind.Technical) &&
                !before.Any(char.IsLetter);
            var sourceBody = Compact(before);
            if ((gloss || normal) && !StatusOnly.IsMatch(translatedBody) && !plan.Terms.Any())
                return new Verdict(plan.State(ParagraphKind.ModelSame, source));
            if (sourceBody.Length > 0 ? IsCopy(sourceBody, translatedBody) ||
                IsCopy(sourceBody, Compact(after)) || translatedBody == sourceBody + sourceBody :
                StatusOnly.IsMatch(Compact(after)))
                return Reject(plan, Rejection.Copy);
            if (output == term) return Reject(plan, Rejection.Copy);
            // A stripped note must never survive in the allocated writeback text.
            if (HasStatusNote(after) && !HasStatusNote(before)) return Reject(plan, Rejection.Copy);
            if (OrdinaryNegation.IsMatch(NegativeCondition.Replace(before, "")) !=
                OrdinaryNegation.IsMatch(NegativeCondition.Replace(after, "")) ||
                SubstantiveBrackets(before) > SubstantiveBrackets(after))
                return Reject(plan, Rejection.Structure);
            if (after.Any(char.IsLetterOrDigit) && HasSuspiciousRepetition(after)) return Reject(plan, Rejection.Repetition);
            var kind = IsCompleteTranslation(before, progress, settings) ? ParagraphKind.Clean : ParagraphKind.Warning;
            return new Verdict(plan.State(kind, allocation.Text, allocation.Anchors));
        }

        private static bool IsCompleteTranslation(string source, string translated, TranslationSettings settings)
        {
            var maximumLength = IsCjkTargetLanguage(settings.TargetLanguage)
                ? Math.Max(800, (int)Math.Ceiling(source.Length * 1.8))
                : Math.Max(1200, source.Length * 3);
            if (translated.Length > maximumLength) return false;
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
            var sourceLetterCount = SourceLanguageProtector.CountLetters(source);
            if (sourceLetterCount == 0) return true;

            var sourceTargetLetters = SourceLanguageProtector.CountDistinctiveSourceLetters(source, settings.TargetLanguage);
            var lettersNeedingConversion = Math.Max(0, sourceLetterCount - sourceTargetLetters);
            if (lettersNeedingConversion == 0) return true;

            // Script proportions are review signals after hard validation.
            var translatedTargetLetters = SourceLanguageProtector.CountDistinctiveSourceLetters(translated, settings.TargetLanguage);
            var requiredTargetLetters = lettersNeedingConversion < 8
                ? 1
                : Math.Max(2, Math.Min(12, (int)Math.Ceiling(lettersNeedingConversion * 0.05)));
            if (translatedTargetLetters < requiredTargetLetters) return false;

            if (!SourceLanguageProtector.IsAutomatic(settings.SourceLanguage)) return true;

            // Automatic detection has no explicit source script for the regular residual check.
            // Flag retained non-target scripts for review.
            var detectableScripts = new[] { "简体中文", "日语", "韩语", "俄语", "阿拉伯语", "英语" };
            foreach (var script in detectableScripts)
            {
                if (script == settings.TargetLanguage ||
                    (settings.TargetLanguage == "繁體中文" && script == "简体中文") ||
                    (settings.TargetLanguage == "日语" && script == "简体中文")) continue;
                var originalCount = SourceLanguageProtector.CountDistinctiveSourceLetters(source, script);
                if (originalCount < 10) continue;
                var remainingCount = SourceLanguageProtector.CountDistinctiveSourceLetters(translated, script);
                var maximumRemaining = Math.Max(3, (int)Math.Ceiling(originalCount * 0.05));
                if (remainingCount > maximumRemaining)
                {
                    var prefix = source.Trim();
                    var output = translated.Trim();
                    if (script != "英语" || !output.StartsWith(prefix, StringComparison.Ordinal) ||
                        !Regex.IsMatch(output.Substring(prefix.Length), @"^\s*(?:（[^（）]+）|\([^()]+\))$") ||
                        SourceLanguageProtector.CountDistinctiveSourceLetters(output.Substring(prefix.Length),
                            settings.TargetLanguage) < requiredTargetLetters) return false;
                }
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

        private static object[] Messages(string prompt, string text) => new object[] {
            new { role = "system", content = prompt }, new { role = "user", content = text }
        };

        private static PromptDescriptor GetPromptDescriptor(TranslationSettings settings, string sourceLanguage, PromptMode mode,
            IEnumerable<(string Source, string Target)> pairs)
        {
            var text = new StringBuilder();
            var clauses = new List<string>();
            void Issue(string clause, string punctuation = "。")
            {
                clauses.Add(clause);
                text.Append(clause).Append(punctuation);
            }
            const string role = "你是专业翻译";
            Issue(role);
            Issue(sourceLanguage.Length == 0 ? $"将输入翻译成{settings.TargetLanguage}" :
                $"将输入中的{sourceLanguage}内容翻译成{settings.TargetLanguage}");
            Issue("按目标语言自然调整语序", "，");
            Issue("保留换行和编号", "、");
            Issue("型号、数字、单位、网址和代码");
            Issue("技术缩写和标识符保留完整拼写", "，");
            Issue("不展开斜杠两侧的字母");
            if (mode == PromptMode.Protected)
            {
                Issue("每个 ⟦OT_KEEP_0001⟧ 类标记原样保留一次", "，");
                clauses.Add("类标记原样保留一次");
                text.Append("不得跨段。");
            }
            Issue("只输出一个最合适的译文");
            Issue("单词也只给译文", "，");
            text.Append("不列备选，");
            Issue("不附原词、箭头或释义");
            if (NeedsCjkLoanwordSpacing(settings))
            {
                Issue("翻译韩语或日语时", "，");
                Issue("如果术语表或语义要求输出英文词", "，");
                Issue("英文词与相邻的拉丁字母", "、");
                Issue("英文缩写或数字之间必须保留一个空格", "，");
                text.Append("不能直接粘连。");
            }
            text.Append(settings.CustomInstructions);
            if (mode == PromptMode.Context)
            {
                text.Append('\n');
                Issue("逐项翻译表头", "，");
                Issue("分隔符（如 ⟦OT_SEG_01⟧）", "");
                Issue("须原样保留一次，顺序不变");
                Issue("禁止合并、拆分、补充或提问");
            }
            if (mode == PromptMode.Strict || mode == PromptMode.Protected)
            {
                text.Append('\n');
                Issue("上一次结果没有完成翻译");
                Issue("不得原样返回输入或返回空内容");
            }
            var terms = pairs.GroupBy(p => p.Source, StringComparer.OrdinalIgnoreCase)
                .OrderBy(g => g.Key, StringComparer.OrdinalIgnoreCase)
                .Select(g => g.Key + " → " + g.First().Target).ToArray();
            if (terms.Length > 0)
            {
                text.Append('\n');
                Issue("每处命中均逐字使用指定译名", "，");
                text.Append("保留大小写。\n");
                Issue("必须遵循以下术语表", "：\n");
                text.Append(string.Join("\n", terms));
            }
            return new PromptDescriptor(text.ToString(), clauses.ToArray(), role);
        }

        private static bool NeedsCjkLoanwordSpacing(TranslationSettings settings)
        {
            return settings.SourceLanguage == "韩语" || settings.SourceLanguage == "日语";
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

        internal static readonly Regex ParagraphSeparators = new Regex(@"(\r\n|[\r\n\v\f\u2028\u2029])");

        private sealed class PromptDescriptor
        {
            public PromptDescriptor(string text, string[] clauses, string role)
            {
                Text = text;
                CacheKey = "ot-" + TranslationSessionCache.Hash(text);
                Clauses = clauses;
                Role = role;
            }
            public string[] Clauses { get; }
            public string Role { get; }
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
