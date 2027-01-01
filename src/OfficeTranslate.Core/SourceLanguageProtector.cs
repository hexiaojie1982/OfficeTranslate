using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeTranslate.Core
{
    internal sealed class ProtectedContentException : InvalidOperationException
    {
        public ProtectedContentException(string message) : base(message) { }
    }

    public sealed class ProtectedTranslationText
    {
        private readonly List<KeyValuePair<string, string>> _segments = new List<KeyValuePair<string, string>>();
        private readonly List<int> _owners = new List<int>();
        private readonly Dictionary<string, TextSpan> _sources = new Dictionary<string, TextSpan>();
        internal ParagraphPlan[] Plans { get; }
        public string OriginalText { get; }
        public string Text { get; }
        public bool HasProtectedSegments => _segments.Count > 0;
        public bool IsFullyProtected => _segments.Count == 1 && Text == _segments[0].Key;
        internal IEnumerable<(string Source, string Target)> Pairs => Plans.SelectMany(p => p.Required)
            .Where(s => s.Kind == SpanKind.Term).Select(s => (s.Value, s.Target));

        internal ProtectedTranslationText(ParagraphPlan[] plans, bool whole = false)
        {
            Plans = plans;
            OriginalText = string.Concat(plans.Select((p, i) => (i == 0 ? "" : p.Separator) + p.Text));
            var output = new StringBuilder();
            void Emit(string value, int owner, TextSpan? source = null)
            {
                var marker = SourceLanguageProtector.CreateUniqueToken(OriginalText, _segments, _segments.Count + 1);
                _segments.Add(new KeyValuePair<string, string>(marker, value));
                _owners.Add(owner);
                if (source != null) _sources.Add(marker, source);
                output.Append(marker);
            }
            if (whole) Emit(OriginalText, 0);
            else for (var i = 0; i < plans.Length; i++)
            {
                if (i > 0) Emit(plans[i].Separator, -1);
                foreach (var span in plans[i].Spans)
                    if (span.Protect) Emit(span.Value, i, span);
                    else output.Append(span.Value);
            }
            Text = output.ToString();
        }

        internal bool PreservesProtectedSegmentsInOrder(string candidate)
        {
            var parts = TranslationClient.ParagraphSeparators.Split(candidate);
            if (parts.Length != Plans.Length * 2 - 1) return false;
            for (var i = 0; i < Plans.Length; i++)
            {
                if (i > 0 && parts[2 * i - 1] != Plans[i].Separator) return false;
                if (Allocation.Match(Plans[i], parts[2 * i], 0, false) == null) return false;
            }
            return true;
        }

        public string Restore(string translatedText)
        {
            return Restore(translatedText, false);
        }

        public string Restore(string translatedText, bool separateLatinWordBoundaries)
        {
            return RestoreProtectedText(translatedText, separateLatinWordBoundaries);
        }

        internal string RestoreProtectedText(string translatedText, bool separateLatinWordBoundaries)
        {
            var aligned = Align(translatedText ?? "", true);
            if (aligned == null) throw new ProtectedContentException("翻译模型移动了段落标记。");
            return string.Concat(aligned.Select((value, i) => (i == 0 ? "" : Plans[i].Separator) +
                RestorePart(value, i, separateLatinWordBoundaries, out _)));
        }

        internal string[]? Align(string raw, bool retry)
        {
            if (retry)
            {
                var previous = -1;
                for (var i = 0; i < _segments.Count; i++)
                {
                    if (_owners[i] != -1) continue;
                    var segment = _segments[i];
                    if (!TryNormalize(raw, segment.Key, out raw)) return null;
                    var position = raw.IndexOf(segment.Key, StringComparison.Ordinal);
                    if (position <= previous || raw.IndexOf(segment.Key, position + segment.Key.Length, StringComparison.Ordinal) >= 0)
                        return null;
                    previous = position;
                    raw = raw.Remove(position, segment.Key.Length).Insert(position, segment.Value);
                }
            }
            var parts = TranslationClient.ParagraphSeparators.Split(raw);
            if (parts.Length != Plans.Length * 2 - 1) return null;
            for (var i = 1; i < Plans.Length; i++)
                if (parts[2 * i - 1] != Plans[i].Separator) return null;
            return parts.Where((_, i) => i % 2 == 0).ToArray();
        }

        internal string RestorePart(string raw, int owner, bool separateLatinWordBoundaries, out List<Anchor> fixedSpans)
        {
            var restored = raw;
            var segments = _segments.Where((_, i) => _owners[i] == owner).ToArray();
            foreach (var segment in segments)
                if (!TryNormalize(restored, segment.Key, out restored))
                    throw new ProtectedContentException("翻译模型返回了不匹配的保护标记定界符。");
            if (!ValidProtocol(Plans[owner].Text, restored, segments.Select(s => s.Key)))
                throw new ProtectedContentException("翻译模型返回了无法识别的保护标记。");
            var ordered = segments.Select(s => (Segment: s, Index: restored.IndexOf(s.Key, StringComparison.Ordinal)))
                .OrderBy(x => x.Index);
            var output = new StringBuilder();
            var position = 0;
            fixedSpans = new List<Anchor>();
            foreach (var item in ordered)
            {
                var token = item.Segment.Key;
                var value = item.Segment.Value;
                if (item.Index < position || restored.IndexOf(token, item.Index + token.Length, StringComparison.Ordinal) >= 0)
                    throw new ProtectedContentException("翻译模型未正确保留保护标记。");
                output.Append(restored, position, item.Index - position);
                position = item.Index + token.Length;
                if (separateLatinWordBoundaries && output.Length > 0 && NeedsBoundarySpace(output[output.Length - 1], value[0]))
                    output.Append(' ');
                if (_sources.TryGetValue(token, out var source))
                    fixedSpans.Add(new Anchor(source.Start, value.Length, output.Length, value.Length));
                output.Append(value);
                if (separateLatinWordBoundaries && position < restored.Length && NeedsBoundarySpace(value[value.Length - 1], restored[position]))
                    output.Append(' ');
            }
            output.Append(restored, position, restored.Length - position);
            var result = output.ToString();
            if (!ValidProtocol(Plans[owner].Text, result, anchors: fixedSpans))
                throw new ProtectedContentException("翻译模型改变了原文标记结构。");
            foreach (var span in fixedSpans)
                if (!ParagraphPlan.Whole(result, span.TargetStart, span.TargetLength))
                    throw new ProtectedContentException("翻译模型将保护标记合并到其他标识符中。");
            return result;
        }

        internal static bool NeedsBoundarySpace(char left, char right)
        {
            return IsLatinOrDigit(left) && IsLatinOrDigit(right);
        }

        private static bool IsLatinOrDigit(char value)
        {
            return char.IsDigit(value) ||
                (value >= '\u0041' && value <= '\u024F') ||
                (value >= '\u1E00' && value <= '\u1EFF') ||
                (value >= '\uFF21' && value <= '\uFF5A');
        }

        private enum MarkerKind { Canonical, Compatible, Broken }

        private static (int Start, int Length, MarkerKind Kind) ParseMarker(Match match, string canonical)
        {
            if (match.Value == canonical) return (match.Index, match.Length, MarkerKind.Canonical);
            const string opening = "⟦[［(（【<＜{｛";
            const string closing = "⟧]］)）】>＞}｝";
            var left = match.Groups["left"].Value;
            var right = match.Groups["right"].Value;
            var pair = left.Length == 0 ? -1 : opening.IndexOf(left[0]);
            var valid = pair >= 0 && right.Length > 0 && pair == closing.IndexOf(right[right.Length - 1]);
            return (match.Index, match.Length, valid ? MarkerKind.Compatible : MarkerKind.Broken);
        }

        private static bool TryNormalize(string text, string canonical, out string result)
        {
            result = text;
            var sequence = int.Parse(Regex.Match(canonical, @"\d+").Value);
            var separator = MarkerSeparator;
            var pattern = @"(?<left>[\p{Ps}<＜]\s*)?[OＯ]" + separator + @"[TＴ]" + separator +
                @"[KＫ]" + separator + @"[EＥ]" + separator + @"[EＥ]" + separator + @"[PＰ]" +
                separator + @"[0０]*" + BuildDigitPattern(sequence) + @"(?!\d)(?<right>\s*[\p{Pe}>＞])?";
            var matches = Regex.Matches(text, pattern, RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
            foreach (Match match in matches.Cast<Match>().Reverse())
            {
                var marker = ParseMarker(match, canonical);
                if (marker.Kind == MarkerKind.Broken) return false;
                if (marker.Kind == MarkerKind.Compatible)
                    result = result.Remove(marker.Start, marker.Length).Insert(marker.Start, canonical);
            }
            return true;
        }

        private static string BuildDigitPattern(int value)
        {
            var result = new StringBuilder();
            foreach (var digit in value.ToString())
                result.Append('[').Append(digit).Append((char)('０' + digit - '0')).Append(']');
            return result.ToString();
        }

        private const string MarkerSeparator = @"[\s_\-:：.．＿－\u200B-\u200D\uFEFF]*";
        private const string WordEdge = @"[A-Za-zＡ-Ｚａ-ｚ0-9０-９]";
        private const string Strong = @"[_＿:：.．\-－\u200B-\u200D\uFEFF]";
        private const string Stem = @"(?:[KＫ](?:" + MarkerSeparator + @"[EＥ](?:" + MarkerSeparator +
            @"[EＥ](?:" + MarkerSeparator + @"[PＰ])?)?)?|[SＳ](?:" + MarkerSeparator +
            @"[EＥ](?:" + MarkerSeparator + @"[GＧ])?)?)";
        private static readonly Regex Protocol = new Regex(
            @"⟦OT_KEEP_\d+⟧|[⟦⟧]|(?<!" + WordEdge + @")[OＯ]" + MarkerSeparator +
            @"[TＴ](?![.．]\s)" + MarkerSeparator + @"(?:" + Stem + @"(?!" + WordEdge + @")|" +
            @"(?<=" + Strong + @")[A-Za-zＡ-Ｚａ-ｚ]+(?=" + Strong + @"|\d|\s*[]］)）】>＞}｝]))" +
            @"(?:\s*" + Strong + @"\s*" + WordEdge + @"*|\s*\d+)?",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        private static readonly Regex Signal = new Regex(Strong + @"|\d");
        private static IEnumerable<Match> ProtocolTokens(string text)
        {
            const string opening = "[［(（【<＜{｛";
            const string closing = "]］)）】>＞}｝";
            foreach (Match match in Protocol.Matches(text))
            {
                if (match.Value[0] == '⟦' || match.Value[0] == '⟧' || Signal.IsMatch(match.Value))
                {
                    yield return match;
                    continue;
                }
                var left = match.Index - 1;
                var right = match.Index + match.Length;
                while (left >= 0 && char.IsWhiteSpace(text[left])) left--;
                while (right < text.Length && char.IsWhiteSpace(text[right])) right++;
                if (left >= 0 && right < text.Length && opening.IndexOf(text[left]) >= 0 &&
                    opening.IndexOf(text[left]) == closing.IndexOf(text[right])) yield return match;
            }
        }

        private static bool Visible(string text, int first, int end)
        {
            for (var index = first; index < end; index += SourceLanguageProtector.ScalarLength(text, index))
            {
                var value = SourceLanguageProtector.Scalar(text, index);
                if (value == 0x115F || value == 0x1160 || value == 0x3164 || value == 0xFFA0) continue;
                if (SourceLanguageProtector.IsLetter(text, index) || UnicodeProperties.Decimal(value) ||
                    char.GetUnicodeCategory(text, index) == System.Globalization.UnicodeCategory.OtherSymbol && value != 0x2800)
                    return true;
            }
            return false;
        }

        // Track only direct content. A nested pair cannot supply the
        // missing text of its parent, and issued tokens count as content.
        private static List<Match>? LiteralStructure(string text, HashSet<string> issued, out List<bool> emptyPairs)
        {
            var literals = new List<Match>();
            emptyPairs = new List<bool>();
            var open = new Stack<bool>();
            int start = 0;
            bool visible = false;
            foreach (var token in ProtocolTokens(text))
            {
                visible |= Visible(text, start, token.Index);
                start = token.Index + token.Length;
                if (issued.Remove(token.Value))
                {
                    visible = true;
                    continue;
                }
                if (token.Value == "⟦")
                {
                    open.Push(visible);
                    visible = false;
                }
                else if (token.Value == "⟧")
                {
                    if (open.Count == 0) return null;
                    emptyPairs.Add(!visible);
                    visible = open.Pop();
                }
                else visible = true;
                literals.Add(token);
            }
            return open.Count == 0 && issued.Count == 0 ? literals : null;
        }

        // Each opening has a stable ordinal in the validated literal stream.
        // An interval belongs to its innermost opening, or to the root.
        internal static int[] Owners(string text, TextSpan[] spans)
        {
            var owners = new int[spans.Length];
            var path = new Stack<int>();
            path.Push(0);
            int index = 0, ordinal = 0;
            foreach (var token in ProtocolTokens(text))
            {
                if (token.Value != "⟦" && token.Value != "⟧") continue;
                while (index < spans.Length && spans[index].Start < token.Index)
                    owners[index++] = path.Peek();
                if (token.Value == "⟦") path.Push(++ordinal);
                else if (path.Count > 1) path.Pop();
            }
            while (index < spans.Length) owners[index++] = path.Peek();
            return owners;
        }

        internal static bool ValidProtocol(string source, string candidate, IEnumerable<string>? issued = null,
            IReadOnlyList<Anchor>? anchors = null)
        {
            var pending = new HashSet<string>(issued ?? Enumerable.Empty<string>(), StringComparer.Ordinal);
            var expected = LiteralStructure(source, new HashSet<string>(), out var sourceEmpty);
            var actual = LiteralStructure(candidate, pending, out var candidateEmpty);
            if (expected == null || actual == null || expected.Count != actual.Count ||
                !sourceEmpty.SequenceEqual(candidateEmpty)) return false;
            for (var i = 0; i < expected.Count; i++)
            {
                if (expected[i].Value != actual[i].Value) return false;
                if (anchors == null || expected[i].Value != "⟦" && expected[i].Value != "⟧") continue;
                foreach (var anchor in anchors)
                    if ((anchor.Start < expected[i].Index) != (anchor.TargetStart < actual[i].Index))
                        return false;
            }
            return true;
        }
    }

    public static class SourceLanguageProtector
    {
        public static ProtectedTranslationText Protect(string text, string sourceLanguage) =>
            new ProtectedTranslationText(ParagraphPlan.Analyze(text ?? "", sourceLanguage, new TextGlossary("")),
                !string.IsNullOrEmpty(text) && !IsAutomatic(sourceLanguage) && !ContainsSourceLetter(text!, sourceLanguage));

        internal static string? DetectSourceLanguage(string text)
        {
            int hangul = 0, kana = 0, han = 0, latin = 0, cyrillic = 0, arabic = 0;
            for (var i = 0; i < text.Length; i += ScalarLength(text, i))
            {
                switch (ScriptAt(text, i))
                {
                    case Script.Hangul: hangul++; break;
                    case Script.Hiragana:
                    case Script.Katakana: kana++; break;
                    case Script.Han:
                    case Script.Bopomofo: han++; break;
                    case Script.Latin: latin++; break;
                    case Script.Cyrillic: cyrillic++; break;
                    case Script.Arabic: arabic++; break;
                }
            }

            // Kanji and Hanja share Han characters. Attribute them to the
            // stronger accompanying script, even in a short heading like 設定する.
            if (kana > 0 && kana >= hangul) kana += han;
            else if (hangul > 0) hangul += han;
            var dominant = Math.Max(Math.Max(hangul, kana), Math.Max(han, latin));
            dominant = Math.Max(dominant, Math.Max(cyrillic, arabic));
            if (dominant == 0) return null;
            // Technical headings such as DRAM 억 Gb contain more Latin
            // letters than Hangul, but only the Korean part is prose.
            if (latin == dominant && hangul > 0 && text.Length < 20 && !Regex.IsMatch(text, "[a-z]{2,}"))
                return "韩语";
            if (hangul == dominant) return "韩语";
            if (kana == dominant) return "日语";
            if (han == dominant) return "简体中文";
            if (latin == dominant) return "英语";
            return cyrillic == dominant ? "俄语" : "阿拉伯语";
        }

        public static bool IsAutomatic(string sourceLanguage)
        {
            return string.IsNullOrWhiteSpace(sourceLanguage) || sourceLanguage == "自动检测";
        }

        internal static string CreateUniqueToken(string originalText, IReadOnlyList<KeyValuePair<string, string>> existing, int sequence)
        {
            var token = "⟦OT_KEEP_" + sequence.ToString("D4") + "⟧";
            while (originalText.IndexOf(token, StringComparison.Ordinal) >= 0 || ContainsToken(existing, token))
            {
                sequence++;
                token = "⟦OT_KEEP_" + sequence.ToString("D4") + "⟧";
            }
            return token;
        }

        private static bool ContainsToken(IReadOnlyList<KeyValuePair<string, string>> existing, string token)
        {
            for (var i = 0; i < existing.Count; i++)
                if (existing[i].Key == token) return true;
            return false;
        }

        internal static int ScalarLength(string text, int index) => char.IsSurrogatePair(text, index) ? 2 : 1;

        internal static int Scalar(string text, int index) => char.IsSurrogatePair(text, index)
            ? char.ConvertToUtf32(text, index) : text[index];

        internal static Script ScriptAt(string text, int index) => UnicodeProperties.Of(Scalar(text, index));
        internal static bool IsMark(string text, int index) => ScriptAt(text, index) == Script.Mark;
        internal static bool IsLetter(string text, int index) => ScriptAt(text, index) > Script.Mark;

        internal static bool HasLetter(string text)
        {
            for (var i = 0; i < text.Length; i += ScalarLength(text, i))
                if (IsLetter(text, i)) return true;
            return false;
        }

        internal static bool ContainsSourceLetter(string text, string sourceLanguage)
        {
            for (var i = 0; i < text.Length; i += ScalarLength(text, i))
                if (IsSourceLetter(text, i, sourceLanguage)) return true;
            return false;
        }

        internal static bool IsSourceLetter(string text, int index, string language) =>
            MatchesLanguage(ScriptAt(text, index), language, false);

        internal static bool IsWordConnector(char character)
        {
            switch (character)
            {
                case '-': case '_': case '/': case '\\': case '.': case '@': case '+':
                case '#': case '%': case '&': case '=': case ':':
                    return true;
                default:
                    return false;
            }
        }

        internal static int CountLetters(string text)
        {
            var count = 0;
            for (var i = 0; i < text.Length; i += ScalarLength(text, i))
                if (IsLetter(text, i)) count++;
            return count;
        }

        internal static int CountDistinctiveSourceLetters(string text, string sourceLanguage)
        {
            if (string.IsNullOrEmpty(text)) return 0;
            var count = 0;
            for (var i = 0; i < text.Length; i += ScalarLength(text, i))
                if (MatchesLanguage(ScriptAt(text, i), sourceLanguage, true)) count++;
            return count;
        }

        private static bool MatchesLanguage(Script script, string language, bool distinctive)
        {
            switch (language)
            {
                case "简体中文":
                case "繁體中文":
                    return script == Script.Han || script == Script.Bopomofo;
                case "日语":
                    return script == Script.Hiragana || script == Script.Katakana || !distinctive && script == Script.Han;
                case "韩语":
                    return script == Script.Hangul || !distinctive && script == Script.Han;
                case "俄语": return script == Script.Cyrillic;
                case "阿拉伯语": return script == Script.Arabic;
                case "英语":
                case "法语":
                case "德语":
                case "西班牙语":
                case "葡萄牙语":
                case "意大利语": return script == Script.Latin;
                default: return !distinctive && script > Script.Mark;
            }
        }

    }
}
