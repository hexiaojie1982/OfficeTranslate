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
            cancellationToken.ThrowIfCancellationRequested();
            if (!HasLetters(text)) return TranslationResult.Skipped(text);
            settings.Validate();
            Configure(settings);
            var cacheKey = TranslationSessionCache.CreateKey(settings, text);
            var glossary = new TextGlossary(settings.Glossary);
            if (TranslationSessionCache.TryGet(cacheKey, out var cached))
            {
                var hit = TranslationResult.Cached(cached, cached != text);
                hit.Glossary = glossary;
                hit.AlignParagraphs(text);
                return hit;
            }

            var results = new List<TranslationResult>();
            var hasMultipleParagraphs = ParagraphSeparators.IsMatch(text);
            foreach (var chunk in SplitTranslatableRuns(text, settings, glossary))
            {
                cancellationToken.ThrowIfCancellationRequested();
                var pieces = Split(chunk.Text, settings.MaxCharactersPerChunk, glossary).ToArray();
                var fragments = new List<TranslationResult>();
                foreach (var piece in pieces)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    try
                    {
                        fragments.Add(await TranslateChunkAsync(piece, chunk.SourceLanguage, settings, glossary, cancellationToken)
                            .ConfigureAwait(false));
                    }
                    catch (EmptyTranslationResponseException) when (hasMultipleParagraphs)
                    {
                        fragments.Add(TranslationResult.Unchanged(piece));
                    }
                    if (!fragments.Last().Changed && fragments.Last().NeedsReview) break;
                }
                var result = fragments.Count == 1 ? fragments[0] :
                    FormattedText.Combine(string.Concat(fragments.Select(r => r.Text)), fragments);
                if (pieces.Length > 1 && fragments.Any(r => !r.Changed && r.NeedsReview))
                    result = TranslationResult.Unchanged(chunk.Text, promptEchoReviews: fragments.Sum(r => r.PromptEchoReviews));
                results.Add(result);
            }
            var completed = FormattedText.Combine(string.Concat(results.Select(r => r.Text)), results);
            completed.AlignParagraphs(text);
            completed.Glossary = glossary;
            if (!completed.NeedsReview && (completed.Changed || results.Any(r => r.CacheableSame)))
                TranslationSessionCache.Store(cacheKey, completed.Text);
            return completed;
        }

        private static TranslationResult Assemble(string[] sources, List<TranslationResult> results)
        {
            var output = new StringBuilder();
            for (var i = 0; i < results.Count; i++)
            {
                if (i > 0) output.Append(sources[2 * i - 1]);
                output.Append(results[i].Text);
            }
            return FormattedText.Combine(output.ToString(), results);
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

        internal static readonly Regex Literals = new Regex(
            @"⟦OT_KEEP_\d+⟧|(?<![A-Za-z0-9_])(?=[A-Za-z0-9._/-]*[A-Za-z])(?=[A-Za-z0-9._/-]*\d)[A-Za-z0-9]+(?:[._/-][A-Za-z0-9]+)*(?![A-Za-z0-9_])|" +
            @"(?<![A-Za-z0-9_])\d+(?:[.,]\d+)*(?:[ \t]?(?:mA|A|mV|V|kV|ms|s|Hz|kHz|MHz|GHz|kg|g|mm|cm|m|km|W|kW|GB|MB|°C|%)(?![A-Za-z]))?");

        private static bool IsIdentifier(string text)
        {
            var value = text.Trim();
            var match = Literals.Match(value);
            return match.Success && match.Length == value.Length && value.Any(SourceLanguageProtector.IsLatin) &&
                value.Any(char.IsDigit) && !value.Any(char.IsWhiteSpace);
        }

        private async Task<TranslationResult> TranslateChunkAsync(string text, string? sourceLanguage, TranslationSettings settings,
            TextGlossary glossary, CancellationToken token)
        {
            if (sourceLanguage == null || !HasLetters(text)) return TranslationResult.Skipped(text);
            var trimmed = text.Trim();
            var local = glossary.TargetFor(trimmed);
            if (IsIdentifier(text) && local == null) return TranslationResult.Same(text);
            if (!SourceLanguageProtector.IsAutomatic(settings.SourceLanguage) &&
                !SourceLanguageProtector.ContainsSourceLetter(text, settings.SourceLanguage))
                return TranslationResult.Skipped(text);
            if (local != null)
                return local == trimmed ? TranslationResult.Same(text) :
                    TranslationResult.Translated(text.Substring(0, text.Length - text.TrimStart().Length) +
                        local + text.Substring(text.TrimEnd().Length));
            var part = SourceLanguageProtector.Protect(text, settings.SourceLanguage, glossary.MatchTerms(text));
            if (part.IsFullyProtected) return TranslationResult.Skipped(text);
            return await TranslateMixedLanguageChunkAsync(part, sourceLanguage, settings, glossary, token).ConfigureAwait(false);
        }

        private static TranslationResult? AcceptGlossaryTranslation(ProtectedTranslationText part, string candidate,
            TranslationSettings settings)
        {
            var original = part.OriginalText;
            var source = original;
            var prose = candidate;
            var replacements = new List<(int Start, int Length, string Value)>();
            var pairs = part.Pairs.GroupBy(p => p.Source, StringComparer.OrdinalIgnoreCase)
                .Select(g => (Source: g.Key, Target: g.First().Target, Count: g.Count())).ToArray();
            var required = pairs.GroupBy(p => p.Target).ToDictionary(g => g.Key, g => g.Sum(p => p.Count));
            var remaining = new Dictionary<string, int>(required);
            var available = pairs.ToDictionary(p => p.Source, p => p.Count, StringComparer.OrdinalIgnoreCase);
            var used = new bool[candidate.Length];
            foreach (Match literal in Literals.Matches(candidate))
                if (IsIdentifier(literal.Value) && !pairs.Any(p => p.Target == literal.Value ||
                    p.Source.Equals(literal.Value, StringComparison.OrdinalIgnoreCase)))
                    for (var i = literal.Index; i < literal.Index + literal.Length; i++) used[i] = true;

            // Allocate spans only on the original reply. A spelling can play both roles
            // in a chain, but each occurrence can satisfy just one target quota.
            var occurrences = new List<Match>();
            var names = pairs.SelectMany(p => new[] { p.Source, p.Target }).Distinct(StringComparer.OrdinalIgnoreCase);
            foreach (var name in names.OrderByDescending(n => n.Length))
                foreach (Match match in Regex.Matches(candidate, TextGlossary.Pattern(name),
                    RegexOptions.IgnoreCase | RegexOptions.CultureInvariant))
                {
                    if (used.Skip(match.Index).Take(match.Length).Any(x => x)) continue;
                    for (var i = match.Index; i < match.Index + match.Length; i++) used[i] = true;
                    occurrences.Add(match);
                }
            if (occurrences.Count != part.Pairs.Count()) return null;
            var pending = occurrences.GroupBy(m => m.Value, StringComparer.Ordinal).ToList();
            while (pending.Count > 0)
            {
                var allocated = false;
                foreach (var group in pending.ToArray())
                {
                    var pair = pairs.FirstOrDefault(p => p.Source.Equals(group.Key, StringComparison.OrdinalIgnoreCase));
                    var count = group.Count();
                    remaining.TryGetValue(group.Key, out var direct);
                    var canCorrect = pair.Source != null && available[pair.Source] >= count &&
                        remaining[pair.Target] >= count;
                    // Defer a spelling that could be either an original or a translation
                    // until other groups establish which quota it must fill.
                    if (direct > 0 && canCorrect && pair.Target != group.Key) continue;
                    var target = group.Key;
                    if (direct < count)
                    {
                        if (direct != 0 || !canCorrect) return null;
                        target = pair.Target!;
                        available[pair.Source] -= count;
                    }
                    remaining[target] -= count;
                    foreach (var match in group)
                        replacements.Add((match.Index, match.Length, target));
                    pending.Remove(group);
                    allocated = true;
                }
                if (allocated) continue;
                // A complete set of already translated terms (including a cycle)
                // needs no correction. Otherwise the positions are ambiguous.
                if (pending.Any(g => !remaining.TryGetValue(g.Key, out var count) || count != g.Count())) return null;
                foreach (var group in pending)
                {
                    remaining[group.Key] = 0;
                    foreach (var match in group)
                        replacements.Add((match.Index, match.Length, group.Key));
                }
                break;
            }
            if (remaining.Values.Any(count => count != 0)) return null;
            foreach (var item in replacements.OrderByDescending(r => r.Start))
            {
                candidate = candidate.Remove(item.Start, item.Length).Insert(item.Start, item.Value);
                prose = prose.Remove(item.Start, item.Length);
            }
            // Recheck the final spelling and boundaries, including newly adjacent terms.
            var verified = new bool[candidate.Length];
            var models = Literals.Matches(candidate).Cast<Match>().Where(m => IsIdentifier(m.Value)).ToArray();
            foreach (var model in models)
                if (!required.ContainsKey(model.Value))
                    for (var i = model.Index; i < model.Index + model.Length; i++) verified[i] = true;
            foreach (var target in required.Keys.OrderByDescending(t => t.Length))
            {
                var count = 0;
                foreach (Match match in Regex.Matches(candidate, TextGlossary.Pattern(target)))
                {
                    if (verified.Skip(match.Index).Take(match.Length).Any(x => x)) continue;
                    for (var i = match.Index; i < match.Index + match.Length; i++) verified[i] = true;
                    count++;
                }
                if (count != required[target]) return null;
            }
            foreach (var pair in pairs)
                foreach (Match match in Regex.Matches(candidate, TextGlossary.Pattern(pair.Source),
                    RegexOptions.IgnoreCase | RegexOptions.CultureInvariant))
                    if (!verified.Skip(match.Index).Take(match.Length).All(x => x))
                        return null;
            if (part.Terms != null)
                foreach (var term in part.Terms.OrderByDescending(t => t.Key))
                    source = source.Remove(term.Key, term.Value.Length);

            var literals = Literals.Matches(source).Cast<Match>().Select(m => m.Value).ToArray();
            if (!literals.OrderBy(x => x, StringComparer.Ordinal).SequenceEqual(
                Literals.Matches(prose).Cast<Match>().Select(m => m.Value).OrderBy(x => x, StringComparer.Ordinal)))
                return null;
            source = Literals.Replace(source, "");
            prose = Literals.Replace(prose, "");
            foreach (var segment in part.Segments)
            {
                source = source.Replace(segment.Value, "");
                prose = prose.Replace(segment.Value, "");
            }
            return AcceptTranslation(original, candidate, settings, source, prose);
        }

        private static TranslationResult? ValidateCandidate(ProtectedTranslationText part, string output, TranslationSettings settings)
        {
            var original = part.OriginalText;
            var candidate = StripTranslationPrefix(original, output);
            if (string.IsNullOrWhiteSpace(candidate) || IsPromptEcho(original, candidate, settings) ||
                (candidate.Contains("OT_KEEP") && !original.Contains("OT_KEEP")) ||
                !part.PreservesProtectedSegmentsInOrder(candidate)) return null;
            return AcceptGlossaryTranslation(part, candidate, settings);
        }

        private async Task<TranslationResult> TranslateMixedLanguageChunkAsync(ProtectedTranslationText part,
            string language, TranslationSettings settings, TextGlossary glossary, CancellationToken token)
        {
            var original = part.OriginalText;
            language = PromptLanguage(settings, language, original);
            var prompt = GetPromptDescriptor(settings, language, PromptMode.Direct, part.Pairs);
            var response = await SendTranslationRequestAsync(original, prompt, settings, token).ConfigureAwait(false);
            var sources = ParagraphSeparators.Split(original);
            if (sources.Length == 1)
            {
                var accepted = response.Truncated ? null : ValidateCandidate(part, response.Content, settings);
                return accepted ?? await RetryUnchangedChunkAsync(part, language, settings, token,
                    string.IsNullOrWhiteSpace(response.Content)).ConfigureAwait(false);
            }

            var candidates = response.Truncated ? null : Align(sources, response.Content);
            var parts = sources.Where((_, i) => i % 2 == 0)
                .Select(s => SourceLanguageProtector.Protect(s, settings.SourceLanguage, glossary.MatchTerms(s))).ToArray();
            var results = new TranslationResult?[parts.Length];
            void Validate(string[] values)
            {
                for (var i = 0; i < parts.Length; i++)
                    results[i] = ValidateCandidate(parts[i], values[2 * i], settings);
            }
            if (candidates != null) Validate(candidates);
            if (!results.Any(r => r != null))
            {
                response = await RetryAsync(part, language, settings, token).ConfigureAwait(false);
                if (!response.Truncated && IsPromptEcho(original, response.Content, settings))
                    return TranslationResult.Unchanged(original, promptEchoReviews: 1);
                candidates = response.Truncated ? null : Align(sources, response.Content);
                if (candidates != null) Validate(candidates);
                if (!results.Any(r => r != null))
                {
                    if (SourceLanguageProtector.IsAutomatic(settings.SourceLanguage))
                        return TranslationResult.Unchanged(original);
                    return await TranslateMixedParagraphFallbackAsync(sources, settings, glossary, token).ConfigureAwait(false);
                }
                for (var i = 0; i < parts.Length; i++)
                    if (results[i] == null) results[i] = TranslationResult.Unchanged(parts[i].OriginalText);
            }
            for (var i = 0; i < parts.Length; i++)
                if (results[i] == null)
                {
                    token.ThrowIfCancellationRequested();
                    results[i] = await RetryUnchangedChunkAsync(parts[i], language, settings, token).ConfigureAwait(false);
                }
            return Assemble(sources, results.Select(r => r!).ToList());
        }

        private static string[]? Align(string[] sources, string output)
        {
            var values = ParagraphSeparators.Split(output);
            if (values.Length != sources.Length) return null;
            for (var i = 1; i < sources.Length; i += 2)
                if (sources[i] != values[i]) return null;
            return values;
        }

        private async Task<TranslationResult> TranslateMixedParagraphFallbackAsync(string[] sources,
            TranslationSettings settings, TextGlossary glossary, CancellationToken token)
        {
            var results = new List<TranslationResult>();
            for (var i = 0; i < sources.Length; i += 2)
            {
                token.ThrowIfCancellationRequested();
                var original = sources[i];
                var text = original.Trim();
                TranslationResult result;
                try { result = await TranslateChunkAsync(text, settings.SourceLanguage, settings, glossary, token).ConfigureAwait(false); }
                catch (EmptyTranslationResponseException)
                {
                    token.ThrowIfCancellationRequested();
                    result = TranslationResult.Unchanged(text);
                }
                var padded = original.Substring(0, original.Length - original.TrimStart().Length) +
                    result.Text + original.Substring(original.TrimEnd().Length);
                results.Add(new TranslationResult(padded, result.Changed, false, result.SkippedNoSource, result.NeedsReview,
                    result.Changed ? 1 : 0, !result.Changed && result.NeedsReview ? 1 : 0, result.PromptEchoReviews));
            }
            return Assemble(sources, results);
        }

        private async Task<ModelResponse> RetryAsync(ProtectedTranslationText part, string language,
            TranslationSettings settings, CancellationToken token)
        {
            var prompt = GetPromptDescriptor(settings, language, part.HasProtectedSegments ? PromptMode.Protected :
                PromptMode.Strict, part.Pairs);
            var response = await SendTranslationRequestAsync(part.Text, prompt, settings, token, true).ConfigureAwait(false);
            token.ThrowIfCancellationRequested();
            if (!response.Truncated && part.HasProtectedSegments)
            {
                try
                {
                    response = new ModelResponse(part.RestoreProtectedText(response.Content, NeedsCjkLoanwordSpacing(settings)), false);
                }
                catch (ProtectedContentException)
                {
                    if (!IsPromptEcho(part.OriginalText, response.Content, settings))
                        response = new ModelResponse("", true);
                }
            }
            return response;
        }

        private async Task<TranslationResult> RetryUnchangedChunkAsync(ProtectedTranslationText part, string language,
            TranslationSettings settings, CancellationToken token, bool firstEmpty = false)
        {
            var response = await RetryAsync(part, language, settings, token).ConfigureAwait(false);
            if (firstEmpty && !response.Truncated && !part.HasProtectedSegments && part.Terms == null &&
                string.IsNullOrWhiteSpace(response.Content)) throw new EmptyTranslationResponseException();
            if (!response.Truncated && IsPromptEcho(part.OriginalText, response.Content, settings))
                return TranslationResult.Unchanged(part.OriginalText, promptEchoReviews: 1);
            return (response.Truncated ? null : ValidateCandidate(part, response.Content, settings)) ??
                TranslationResult.Unchanged(part.OriginalText);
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
            @"按目标语言自然调整语序|将输入翻译成[^。\r\n]{1,16}(?:。|$)|保留换行和编号、型号|型号、数字、单位、网址和代码|" +
            @"类标记原样保留一次|不得跨段|逐项翻译表头|分隔符（如 ⟦OT_SEG_01⟧）|须原样保留一次，顺序不变|禁止合并、拆分、补充或提问|" +
            @"不得原样返回输入或返回空内容|翻译韩语或日语时|英文词与相邻的拉丁字母|英文缩写或数字之间必须保留一个空格|不能直接粘连|" +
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

        private static string StripTranslationPrefix(string source, string candidate)
        {
            var preamble = SourcePreamble.Match(candidate);
            if (preamble.Success && SourcePreamble.IsMatch(source)) return candidate;
            var original = TranslationLabel.Match(source);
            var keep = original.Success && original.Index == source.Length - source.TrimStart().Length;
            var start = preamble.Length;
            if (preamble.Success)
            {
                var quoted = source.Trim();
                if (candidate.IndexOf(quoted, start, StringComparison.Ordinal) == start)
                    start += quoted.Length;
            }

            var wrappers = 0;
            string? innermost = null;
            while (true)
            {
                var label = TranslationLabel.Match(candidate, start);
                if (!label.Success || !string.IsNullOrWhiteSpace(candidate.Substring(start, label.Index - start))) break;
                wrappers++;
                innermost = label.Value;
                start = label.Index + label.Length;
            }
            if (preamble.Groups["dialogue"].Success && innermost == null) return string.Empty;
            var body = innermost == null ? candidate : candidate.Substring(start).TrimEnd();
            if (!keep) return body;
            if (preamble.Success && wrappers == 1) innermost = null;
            return (innermost ?? source.Substring(0, original.Index + original.Length)) + body;
        }

        private static readonly Regex StatusOnly = new Regex(
            @"^(?:(?:未翻译|尚未翻译|没有翻译|无法翻译|翻译失败|翻译完成|已翻译|好的|收到|ok|okay|done|yes|nottranslated|untranslated|translationfailed|translated|sorry))+$",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        private static TranslationResult? AcceptTranslation(string source, string candidate, TranslationSettings settings,
            string sourceProse, string translatedProse)
        {
            if (ParagraphSeparators.IsMatch(candidate) || (candidate.Contains("⟦OT_SEG_") && !source.Contains("⟦OT_SEG_")))
                return null;
            var sourceBody = Regex.Replace(source, @"[\W_]+", "");
            var outputBody = Regex.Replace(candidate, @"[\W_]+", "");
            if (sourceBody.Length > 0 && outputBody.StartsWith(sourceBody, StringComparison.OrdinalIgnoreCase) &&
                StatusOnly.IsMatch(outputBody.Substring(sourceBody.Length))) return null;
            // A short term followed by a gloss can legitimately remain in the source language.
            // Only this format can bypass the unchanged-text and target-script checks.
            var term = source.Trim();
            var output = candidate.Trim();
            if (output.Length > term.Length && output.StartsWith(term, StringComparison.Ordinal) &&
                !Regex.IsMatch(term, @"[\r\n。！？!?；;，,]|[.](?:\s|$)") &&
                term.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Length <= 3 &&
                Regex.IsMatch(output.Substring(term.Length), @"^\s*(?:（[^（）\r\n]+）|\([^()\r\n]+\))$"))
                return TranslationResult.Same(source, cacheable: true);

            if (Equivalent(source, candidate)) return null;
            var label = TranslationLabel.Match(source);
            if (label.Success && label.Index == source.Length - source.TrimStart().Length)
            {
                sourceProse = TranslationLabel.Replace(sourceProse, "", 1);
                translatedProse = TranslationLabel.Replace(translatedProse, "", 1);
            }
            var before = Regex.Replace(sourceProse, @"[\W_]+", "");
            var after = Regex.Replace(translatedProse, @"[\W_]+", "");
            if (before.Length > 0 && (after.Length == 0 || before.Equals(after, StringComparison.OrdinalIgnoreCase)))
                return null;
            if (HasSuspiciousRepetition(candidate)) return null;
            return TranslationResult.Translated(candidate, !IsCompleteTranslation(sourceProse, translatedProse, settings));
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
            var sourceLetterCount = source.Count(char.IsLetter);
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

        private static string NormalizeForComparison(string text) =>
            (text ?? string.Empty).Trim().Replace("\r\n", "\n").Replace('\r', '\n');

        private static object[] Messages(string prompt, string text) => new object[] {
            new { role = "system", content = prompt }, new { role = "user", content = text }
        };

        private static string PromptLanguage(TranslationSettings settings, string detected, string text) =>
            SourceLanguageProtector.IsAutomatic(settings.SourceLanguage) && text.Length < 20 &&
            Literals.Matches(text).Cast<Match>().Any(m => IsIdentifier(m.Value)) &&
            text.Any(c => char.IsLetter(c) && !SourceLanguageProtector.IsLatin(c)) ? "" : detected;

        private static PromptDescriptor GetPromptDescriptor(TranslationSettings settings, string sourceLanguage, PromptMode mode,
            IEnumerable<(string Source, string Target)> pairs)
        {
            var descriptorKey = string.Join("\u001F", mode, sourceLanguage, settings.SourceLanguage,
                settings.TargetLanguage, settings.CustomInstructions);
            var template = PromptDescriptors.GetOrAdd(descriptorKey, _ =>
            {
                var prompt = BuildPrompt(settings, sourceLanguage, mode == PromptMode.Protected);
                if (mode == PromptMode.Context)
                    prompt += "\n逐项翻译表头，分隔符（如 ⟦OT_SEG_01⟧）须原样保留一次，顺序不变。禁止合并、拆分、补充或提问。";
                if (mode == PromptMode.Strict || mode == PromptMode.Protected)
                    prompt += "\n上一次结果没有完成翻译。不得原样返回输入或返回空内容。";
                return new PromptDescriptor(prompt, "ot-" + TranslationSessionCache.Hash(prompt));
            });
            var terms = pairs.GroupBy(p => p.Source, StringComparer.OrdinalIgnoreCase)
                .OrderBy(g => g.Key, StringComparer.OrdinalIgnoreCase)
                .Select(g => g.Key + " → " + g.First().Target).ToArray();
            if (terms.Length == 0) return template;
            var full = template.Text + "\n必须遵循以下术语表：\n" + string.Join("\n", terms);
            return new PromptDescriptor(full, "ot-" + TranslationSessionCache.Hash(full));
        }

        private static string BuildPrompt(TranslationSettings s, string sourceLanguage, bool protectedPlaceholders)
        {
            var direction = sourceLanguage.Length == 0 ? $"将输入翻译成{s.TargetLanguage}。" :
                $"将输入中的{sourceLanguage}内容翻译成{s.TargetLanguage}。";
            var protection = protectedPlaceholders
                ? "每个 ⟦OT_KEEP_0001⟧ 类标记原样保留一次，不得跨段。"
                : "";
            return "你是专业翻译。" + direction + "按目标语言自然调整语序，保留换行和编号、型号、数字、单位、网址和代码。" +
                protection + "只输出完整译文，不解释，不附带原文或标题。" + CjkLoanwordSpacingInstruction(s) + s.CustomInstructions;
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
                var paragraph = parts[i];
                var language = automatic ? SourceLanguageProtector.DetectSourceLanguage(paragraph)
                    : HasLetters(paragraph) ? settings.SourceLanguage : null;
                var separate = language == null || glossary.TargetFor(paragraph.Trim()) != null ||
                    IsIdentifier(paragraph) || paragraph.Length > settings.MaxCharactersPerChunk ||
                    !automatic && !SourceLanguageProtector.ContainsSourceLetter(paragraph, settings.SourceLanguage);
                if (run.Length > 0 && (separate || language != runLanguage ||
                    run.Length + parts[i - 1].Length + paragraph.Length > settings.MaxCharactersPerChunk))
                {
                    yield return (run.ToString(), runLanguage);
                    run.Clear();
                }
                if (i > 0 && run.Length == 0) yield return (parts[i - 1], null);
                if (separate)
                {
                    yield return (paragraph, language);
                    continue;
                }
                runLanguage = language;
                if (run.Length > 0) run.Append(parts[i - 1]);
                run.Append(paragraph);
            }
            if (run.Length > 0) yield return (run.ToString(), runLanguage);
        }

        private static IEnumerable<string> Split(string text, int max, TextGlossary glossary)
        {
            if (text.Length <= max)
            {
                yield return text;
                yield break;
            }
            var boundaries = new HashSet<int>(StringInfo.ParseCombiningCharacters(text));
            boundaries.Add(text.Length);
            var terms = glossary.MatchTerms(text);
            if (terms != null)
                foreach (var term in terms)
                    for (var i = 1; i < term.Value.Length; i++) boundaries.Remove(term.Key + i);
            foreach (Match literal in Literals.Matches(text))
                for (var i = 1; i < literal.Length; i++) boundaries.Remove(literal.Index + i);

            var position = 0;
            while (position < text.Length)
            {
                var end = Math.Min(position + max, text.Length);
                if (end < text.Length)
                {
                    var breakAt = text.LastIndexOfAny(new[] { '。', '.', '！', '？' }, end - 1, end - position);
                    if (breakAt >= position + max / 2) end = breakAt + 1;
                    while (end > position && !boundaries.Contains(end)) end--;
                    if (end == position)
                        do { end++; } while (!boundaries.Contains(end));
                }
                yield return text.Substring(position, end - position);
                position = end;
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
