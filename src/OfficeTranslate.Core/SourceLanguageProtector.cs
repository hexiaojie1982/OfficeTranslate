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
        private static readonly Regex Protocol = new Regex(
            @"⟦OT_KEEP_\d+⟧|[⟦⟧]|[OＯ]" + MarkerSeparator + @"[TＴ]" + MarkerSeparator +
            @"(?:[KＫ]" + MarkerSeparator + @"[EＥ]" + MarkerSeparator + @"[EＥ]" + MarkerSeparator +
            @"[PＰ]|[SＳ]" + MarkerSeparator + @"[EＥ]" + MarkerSeparator + @"[GＧ])" +
            @"(?:[_＿:：.\-－]\s*[\p{L}\d]+|\d+)?",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        internal static bool ValidProtocol(string source, string candidate, IEnumerable<string>? issued = null)
        {
            var allowed = Protocol.Matches(source).Cast<Match>().Select(m => m.Value)
                .Concat(issued ?? Enumerable.Empty<string>())
                .GroupBy(value => value).ToDictionary(g => g.Key, g => g.Count());
            foreach (Match marker in Protocol.Matches(candidate))
            {
                if (!allowed.TryGetValue(marker.Value, out var count) || count == 0) return false;
                allowed[marker.Value]--;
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
            foreach (var character in text)
            {
                if (!char.IsLetter(character) && !IsExtendedLetter(character)) continue;
                if (IsHangul(character)) hangul++;
                else if (IsHiragana(character) || IsKatakana(character)) kana++;
                else if (IsHan(character) || IsBopomofo(character)) han++;
                else if (IsLatin(character)) latin++;
                else if (IsCyrillic(character)) cyrillic++;
                else if (IsArabic(character)) arabic++;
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

        internal static bool IsMark(string text, int index)
        {
            var category = char.GetUnicodeCategory(text, index);
            return category == System.Globalization.UnicodeCategory.NonSpacingMark ||
                category == System.Globalization.UnicodeCategory.SpacingCombiningMark ||
                category == System.Globalization.UnicodeCategory.EnclosingMark;
        }

        // .NET Framework 4.8 predates these script extensions. Keep the
        // ranges here so detection, protection and splitting use the same data.
        internal static bool IsLetter(string text, int index)
        {
            if (char.IsLetter(text, index)) return true;
            return IsExtendedLetter(Scalar(text, index));
        }

        internal static int Scalar(string text, int index) => char.IsSurrogatePair(text, index)
            ? char.ConvertToUtf32(text, index) : text[index];

        private static bool IsExtendedLetter(int scalar)
        {
            return scalar >= 0x1C80 && scalar <= 0x1C8A ||
                scalar >= 0x1E030 && scalar <= 0x1E06D ||
                scalar >= 0x0870 && scalar <= 0x0887 ||
                scalar >= 0x08A0 && scalar <= 0x08C9 ||
                scalar >= 0xA7B0 && scalar <= 0xA7CA ||
                scalar >= 0x1DF00 && scalar <= 0x1DF1E ||
                scalar >= 0x20000 && scalar <= 0x2A6DF ||
                scalar >= 0x2A700 && scalar <= 0x2EBE0 ||
                scalar >= 0x30000 && scalar <= 0x323AF;
        }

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

        internal static bool IsSourceLetter(string text, int index, string language)
        {
            if (!IsLetter(text, index)) return false;
            var scalar = Scalar(text, index);
            if (scalar >= 0x1E030 && scalar <= 0x1E06D) return language == "俄语";
            if (scalar >= 0x20000) return language == "简体中文" || language == "繁體中文" ||
                language == "日语" || language == "韩语";
            if (scalar >= 0x1DF00 && scalar <= 0x1DF1E) return IsSourceLetter('A', language);
            return IsSourceLetter(text[index], language);
        }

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

        internal static bool IsCombiningMark(char character)
        {
            var category = char.GetUnicodeCategory(character);
            return category == System.Globalization.UnicodeCategory.NonSpacingMark ||
                category == System.Globalization.UnicodeCategory.SpacingCombiningMark ||
                category == System.Globalization.UnicodeCategory.EnclosingMark;
        }

        internal static int CountDistinctiveSourceLetters(string text, string sourceLanguage)
        {
            if (string.IsNullOrEmpty(text)) return 0;
            var count = 0;
            foreach (var character in text)
            {
                switch (sourceLanguage)
                {
                    case "简体中文":
                    case "繁體中文":
                        if (IsHan(character) || IsBopomofo(character)) count++;
                        break;
                    case "韩语":
                        if (IsHangul(character)) count++;
                        break;
                    case "日语":
                        if (IsHiragana(character) || IsKatakana(character)) count++;
                        break;
                    case "俄语":
                        if (IsCyrillic(character)) count++;
                        break;
                    case "阿拉伯语":
                        if (IsArabic(character)) count++;
                        break;
                    case "英语":
                    case "法语":
                    case "德语":
                    case "西班牙语":
                    case "葡萄牙语":
                    case "意大利语":
                        if (IsLatin(character)) count++;
                        break;
                }
            }
            return count;
        }

        internal static bool IsSourceLetter(char character, string sourceLanguage)
        {
            if (!char.IsLetter(character) && !IsExtendedLetter(character)) return false;
            switch (sourceLanguage)
            {
                case "简体中文":
                case "繁體中文":
                    return IsHan(character) || IsBopomofo(character);
                case "日语":
                    return IsHan(character) || IsHiragana(character) || IsKatakana(character);
                case "韩语":
                    // Hanja can be part of Korean prose, so keep it available to
                    // the translator together with Hangul.
                    return IsHangul(character) || IsHan(character);
                case "俄语":
                    return IsCyrillic(character);
                case "阿拉伯语":
                    return IsArabic(character);
                case "英语":
                case "法语":
                case "德语":
                case "西班牙语":
                case "葡萄牙语":
                case "意大利语":
                    return IsLatin(character);
                default:
                    return true;
            }
        }

        internal static bool IsLatin(char c) =>
            (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || (c >= '\u00C0' && c <= '\u024F') || (c >= '\u1E00' && c <= '\u1EFF') ||
            (c >= '\uA7B0' && c <= '\uA7CA') || (c >= '\uFF21' && c <= '\uFF5A');

        internal static bool IsHan(char c) =>
            (c >= '\u3400' && c <= '\u4DBF') || (c >= '\u4E00' && c <= '\u9FFF') ||
            (c >= '\uF900' && c <= '\uFAFF');

        private static bool IsBopomofo(char c) => c >= '\u3100' && c <= '\u312F';
        internal static bool IsHiragana(char c) => c >= '\u3040' && c <= '\u309F';
        internal static bool IsKatakana(char c) =>
            (c >= '\u30A0' && c <= '\u30FF') || (c >= '\u31F0' && c <= '\u31FF') ||
            (c >= '\uFF66' && c <= '\uFF9D');

        internal static bool IsHangul(char c) =>
            (c >= '\u1100' && c <= '\u11FF') || (c >= '\u3130' && c <= '\u318F') ||
            (c >= '\uA960' && c <= '\uA97F') || (c >= '\uAC00' && c <= '\uD7AF') ||
            (c >= '\uD7B0' && c <= '\uD7FF');

        internal static bool IsCyrillic(char c) =>
            (c >= '\u1C80' && c <= '\u1C8A') || (c >= '\u0400' && c <= '\u052F') || (c >= '\u2DE0' && c <= '\u2DFF') ||
            (c >= '\uA640' && c <= '\uA69F');

        internal static bool IsArabic(char c) =>
            (c >= '\u0870' && c <= '\u0887') || (c >= '\u0600' && c <= '\u06FF') || (c >= '\u0750' && c <= '\u077F') ||
            (c >= '\u08A0' && c <= '\u08FF') || (c >= '\uFB50' && c <= '\uFDFF') ||
            (c >= '\uFE70' && c <= '\uFEFF');
    }
}
