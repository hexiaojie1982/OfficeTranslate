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

            private string? Language(string? text, out int length)
            {
                length = 0;
                if (text == null || text.Length >= 20 || text.Contains("OT_SEG") ||
                    ParagraphSeparators.IsMatch(text) || Regex.IsMatch(text, @"[。！？!?；;]|\.(?:\s|$)")) return null;
                var plan = Plan(text);
                if (plan.Local() != null) return null;
                var detected = plan.Detected;
                if (detected == null || !SourceLanguageProtector.IsAutomatic(_settings.SourceLanguage) &&
                    detected != _settings.SourceLanguage) return null;
                length = plan.Text.Length;
                return detected;
            }

            private ParagraphPlan Plan(string text) => new ParagraphPlan(text.Trim(), _settings.SourceLanguage, _glossary);

            internal Task<TranslationResult> TranslateTextAsync(string text, CancellationToken token) =>
                _client.TranslateDetailedAsync(text, _settings, token);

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
                if (GroupSize(0, texts.Length, i => texts[i]) != texts.Length)
                {
                    var separate = new TranslationResult[texts.Length];
                    for (var i = 0; i < texts.Length; i++)
                        separate[i] = await TranslateTextAsync(texts[i], token).ConfigureAwait(false);
                    return separate;
                }
                var parts = texts.Select(text => new ProtectedTranslationText(new[] { Plan(text) })).ToArray();
                var input = new StringBuilder(RequestText(parts[0]));
                for (var i = 1; i < parts.Length; i++)
                    input.Append('\n').Append(Marker(i)).Append('\n').Append(RequestText(parts[i]));

                var direction = Direction(parts.SelectMany(p => p.Plans).ToArray(), _settings);
                var prompt = GetPromptDescriptor(_settings, direction, PromptMode.Context, parts.SelectMany(p => p.Pairs));
                var response = await _client.SendTranslationRequestAsync(input.ToString(), prompt, _settings, token)
                    .ConfigureAwait(false);
                var candidates = response.Truncated ? null : SplitResponse(response.Content, parts.Length);
                var results = new TranslationResult[parts.Length];
                for (var i = 0; i < parts.Length; i++)
                {
                    token.ThrowIfCancellationRequested();
                    if (candidates == null)
                        results[i] = await _client.TranslateDetailedAsync(texts[i], _settings, token, true).ConfigureAwait(false);
                    else
                    {
                        var plan = parts[i].Plans[0];
                        var verdict = Decide(plan, candidates[i], false, prompt, _settings, true);
                        var state = verdict.Accepted ? verdict.State :
                            await _client.RetrySingleAsync(parts[i], _settings, token, true).ConfigureAwait(false);
                        results[i] = new TranslationResult(new[] { state.Pad(texts[i], false) });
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

        }
    }
}
