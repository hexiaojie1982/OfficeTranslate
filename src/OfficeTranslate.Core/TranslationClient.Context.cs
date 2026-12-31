using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;

namespace OfficeTranslate.Core
{
    public sealed partial class TranslationClient
    {
        // One immutable planner per document, shared by the bounded worker lanes.
        internal sealed class ContextTranslator
        {
            private const int MaxSegments = 8;
            private const int MaxLength = 160;
            private readonly TranslationClient _client;
            private readonly TranslationSettings _settings;
            private readonly TextGlossary _glossary;

            internal ContextTranslator(TranslationClient client, TranslationSettings settings)
            {
                _client = client;
                _settings = settings;
                _glossary = new TextGlossary(settings.Glossary);
            }

            private static string Marker(int index) => $"⟦OT_SEG_{index:D2}⟧";

            internal Dictionary<int, (int Length, string Target)>? MatchTerms(string text)
            {
                var matches = _glossary.MatchTerms(text);
                if (matches != null && !SourceLanguageProtector.IsAutomatic(_settings.SourceLanguage) &&
                    !SourceLanguageProtector.ContainsSourceLetter(text, _settings.SourceLanguage))
                    return null;
                return matches;
            }

            private string? Language(string? text, out int length)
            {
                length = 0;
                if (text == null || text.Length >= 20 || text.Contains("OT_SEG") ||
                    ParagraphSeparators.IsMatch(text) || Regex.IsMatch(text, @"[。！？!?；;]|\.(?:\s|$)") || IsIdentifier(text) || _glossary.TargetFor(text.Trim()) != null)
                    return null;

                var detected = SourceLanguageProtector.DetectSourceLanguage(text);
                if (detected == null || !SourceLanguageProtector.IsAutomatic(_settings.SourceLanguage) &&
                    detected != _settings.SourceLanguage) return null;

                var part = Protect(text.Trim(), detected);
                if (part.IsFullyProtected) return null;
                length = RequestText(part).Length;
                return detected;
            }

            internal Task<TranslationResult> TranslateTextAsync(string text, CancellationToken token) =>
                _client.TranslateDetailedAsync(text, _settings, token);

            private ProtectedTranslationText Protect(string text, string language) =>
                SourceLanguageProtector.Protect(text, language, _glossary.MatchTerms(text));

            internal int GroupSize(int start, int count, Func<int, string?> read, Func<int, bool>? adjacent = null)
            {
                var language = Language(read(start), out var length);
                if (language == null) return 1;
                var size = 1;
                while (size < MaxSegments && start + size < count)
                {
                    if (adjacent != null && !adjacent(start + size)) break;
                    if (Language(read(start + size), out var nextLength) != language) break;
                    length += Marker(size).Length + 2 + nextLength;
                    if (length > MaxLength) break;
                    size++;
                }
                return size;
            }

            internal async Task<TranslationResult[]> TranslateGroupAsync(string[] texts, CancellationToken token)
            {
                token.ThrowIfCancellationRequested();
                if (texts.Length == 1)
                    return new[] { await _client.TranslateDetailedAsync(texts[0], _settings, token).ConfigureAwait(false) };
                _settings.Validate();
                _client.Configure(_settings);
                var language = Language(texts[0], out _)!;
                if (GroupSize(0, texts.Length, i => texts[i]) != texts.Length)
                {
                    var separate = new TranslationResult[texts.Length];
                    for (var i = 0; i < texts.Length; i++)
                        separate[i] = await TranslateTextAsync(texts[i], token).ConfigureAwait(false);
                    return separate;
                }
                var parts = texts.Select(text => Protect(text.Trim(), language)).ToArray();
                var input = new StringBuilder(RequestText(parts[0]));
                for (var i = 1; i < parts.Length; i++)
                    input.Append('\n').Append(Marker(i)).Append('\n').Append(RequestText(parts[i]));

                var direction = parts.Any(p => PromptLanguage(_settings, language, p.OriginalText).Length == 0) ? "" : language;
                var prompt = GetPromptDescriptor(_settings, direction, PromptMode.Context, parts.SelectMany(p => p.Pairs));
                var response = await _client.SendTranslationRequestAsync(input.ToString(), prompt, _settings, token)
                    .ConfigureAwait(false);
                var candidates = response.Truncated ? null : SplitResponse(response.Content, parts.Length);
                var results = new TranslationResult[parts.Length];
                for (var i = 0; i < parts.Length; i++)
                {
                    token.ThrowIfCancellationRequested();
                    if (candidates == null)
                        results[i] = await _client.TranslateDetailedAsync(texts[i], _settings, token).ConfigureAwait(false);
                    else
                        results[i] = await ValidatePartAsync(parts[i], candidates[i], language, token).ConfigureAwait(false);
                    if (candidates != null && texts[i].Length != parts[i].OriginalText.Length)
                    {
                        var result = results[i];
                        var leading = texts[i].Length - texts[i].TrimStart().Length;
                        var trailing = leading + parts[i].OriginalText.Length;
                        var padded = texts[i].Substring(0, leading) + result.Text + texts[i].Substring(trailing);
                        results[i] = FormattedText.Combine(padded, new List<TranslationResult> { result });
                    }
                }
                return results;
            }

            private static string RequestText(ProtectedTranslationText part) =>
                part.OriginalText;

            private static string[]? SplitResponse(string output, int count)
            {
                var pieces = Regex.Split(output, @"(⟦OT_SEG_[0-9]{2}⟧)");
                if (pieces.Length != 2 * count - 1) return null;
                var result = new string[count];
                for (var i = 0; i < count; i++)
                {
                    if (i > 0 && pieces[2 * i - 1] != Marker(i)) return null;
                    var part = pieces[2 * i].Trim();
                    if (part.Length == 0 || part.Contains("OT_SEG") || ParagraphSeparators.IsMatch(part)) return null;
                    result[i] = part;
                }
                return result;
            }

            private async Task<TranslationResult> ValidatePartAsync(ProtectedTranslationText part, string output,
                string language, CancellationToken token)
            {
                var original = part.OriginalText;
                var accepted = ValidateCandidate(part, output, _settings);
                if (accepted != null && !AddsQuestion(original, accepted.Text)) return accepted;
                var retried = await _client.RetryUnchangedChunkAsync(part, PromptLanguage(_settings, language, original), _settings, token)
                    .ConfigureAwait(false);
                return AddsQuestion(original, retried.Text) ? TranslationResult.Unchanged(original) : retried;
            }

            private static bool AddsQuestion(string original, string candidate) =>
                (candidate.Contains("?") || candidate.Contains("？")) &&
                !original.Contains("?") && !original.Contains("？");
        }
    }
}
