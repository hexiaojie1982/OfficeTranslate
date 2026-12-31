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

    internal sealed class ProtectedTranslationPart
    {
        public ProtectedTranslationPart(string text, bool shouldTranslate)
        {
            Text = text;
            ShouldTranslate = shouldTranslate;
        }

        public string Text { get; }
        public bool ShouldTranslate { get; }
    }

    public sealed class ProtectedTranslationText
    {
        private readonly string _originalText;
        private readonly IReadOnlyList<KeyValuePair<string, string>> _segments;
        internal ProtectedTranslationText(string originalText, string text, IReadOnlyList<KeyValuePair<string, string>> segments,
            Dictionary<int, (int Length, string Target)>? terms = null)
        {
            Terms = terms;
            _originalText = originalText;
            Text = text;
            _segments = segments;
        }

        public string OriginalText => _originalText;
        public string Text { get; }
        internal IReadOnlyList<KeyValuePair<string, string>> Segments => _segments;
        public bool HasProtectedSegments => _segments.Count > 0;
        internal Dictionary<int, (int Length, string Target)>? Terms { get; }
        internal IEnumerable<(string Source, string Target)> Pairs =>
            Terms?.Select(t => (OriginalText.Substring(t.Key, t.Value.Length), t.Value.Target)) ??
            Enumerable.Empty<(string, string)>();
        public bool IsFullyProtected => _segments.Count == 1 && Text == _segments[0].Key;

        internal bool PreservesProtectedSegmentsInOrder(string candidate)
        {
            if (candidate == null) return false;
            var source = TranslationClient.ParagraphSeparators.Split(OriginalText);
            var output = TranslationClient.ParagraphSeparators.Split(candidate);
            if (source.Length != output.Length) return false;
            var paragraph = 0;
            var literals = new List<(int Paragraph, string Value)>();
            foreach (var segment in _segments)
            {
                if (TranslationClient.ParagraphSeparators.IsMatch(segment.Value))
                {
                    if (paragraph + 1 >= output.Length || output[paragraph + 1] != segment.Value) return false;
                    paragraph += 2;
                }
                else literals.Add((paragraph, segment.Value));
            }
            var used = output.Select(p => new bool[p.Length]).ToArray();
            foreach (var group in literals.GroupBy(p => p.Value).OrderByDescending(g => g.Key.Length))
            {
                var pattern = TextGlossary.Pattern(group.Key);
                for (var i = 0; i < output.Length; i += 2)
                {
                    var count = 0;
                    foreach (Match match in Regex.Matches(output[i], pattern))
                    {
                        if (used[i].Skip(match.Index).Take(match.Length).Any(taken => taken)) continue;
                        for (var j = match.Index; j < match.Index + match.Length; j++) used[i][j] = true;
                        count++;
                    }
                    if (count != group.Count(p => p.Paragraph == i)) return false;
                }
            }
            return true;
        }

        internal IReadOnlyList<ProtectedTranslationPart> GetParts()
        {
            var parts = new List<ProtectedTranslationPart>();
            var position = 0;
            foreach (var segment in _segments)
            {
                var tokenPosition = Text.IndexOf(segment.Key, position, StringComparison.Ordinal);
                if (tokenPosition < 0)
                    throw new ProtectedContentException("无法重建受保护的混合语言文本。");
                if (tokenPosition > position)
                    parts.Add(new ProtectedTranslationPart(Text.Substring(position, tokenPosition - position), true));
                parts.Add(new ProtectedTranslationPart(segment.Value, false));
                position = tokenPosition + segment.Key.Length;
            }
            if (position < Text.Length)
                parts.Add(new ProtectedTranslationPart(Text.Substring(position), true));
            return parts;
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
            var restored = translatedText ?? string.Empty;
            foreach (var segment in _segments)
                restored = NormalizeTokenVariant(restored, segment.Key);

            EnsureNoUnknownTokenFragments(restored);

            // A literal may move within its paragraph, but not across a layout marker.
            var paragraph = 0;
            foreach (var segment in _segments)
            {
                var index = restored.IndexOf(segment.Key, StringComparison.Ordinal);
                if (index < 0) throw new ProtectedContentException("翻译模型丢失了保护标记。");
                var actual = _segments.Count(s => TranslationClient.ParagraphSeparators.IsMatch(s.Value) &&
                    restored.IndexOf(s.Key, StringComparison.Ordinal) < index);
                if (paragraph != actual) throw new ProtectedContentException("翻译模型移动了段落标记。");
                if (TranslationClient.ParagraphSeparators.IsMatch(segment.Value)) paragraph++;
            }

            foreach (var segment in _segments)
            {
                var index = restored.IndexOf(segment.Key, StringComparison.Ordinal);
                if (index < 0 || restored.IndexOf(segment.Key, index + segment.Key.Length, StringComparison.Ordinal) >= 0)
                    throw new ProtectedContentException("翻译模型未正确保留保护标记。");
                restored = ReplaceToken(restored, segment.Key, segment.Value, separateLatinWordBoundaries);
            }
            return restored;
        }

        private static string ReplaceToken(string text, string token, string value, bool separateLatinWordBoundaries)
        {
            var position = 0;
            while ((position = text.IndexOf(token, position, StringComparison.Ordinal)) >= 0)
            {
                var replacement = value;
                if (separateLatinWordBoundaries && replacement.Length > 0)
                {
                    if (position > 0 && NeedsBoundarySpace(text[position - 1], replacement[0]))
                        replacement = " " + replacement;
                    var afterToken = position + token.Length;
                    if (afterToken < text.Length && NeedsBoundarySpace(replacement[replacement.Length - 1], text[afterToken]))
                        replacement += " ";
                }
                text = text.Remove(position, token.Length).Insert(position, replacement);
                position += replacement.Length;
            }
            return text;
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

        private static string NormalizeTokenVariant(string text, string canonicalToken)
        {
            var numberMatch = Regex.Match(canonicalToken, @"\d+");
            if (!numberMatch.Success) return text;
            var sequence = int.Parse(numberMatch.Value);
            var separator = @"[\s_\-:：.．＿－\u200B-\u200D\uFEFF]*";
            var pattern = @"(?:[\p{Ps}\p{Pi}<＜]+\s*)?[OＯ]" + separator + @"[TＴ]" + separator +
                @"[KＫ]" + separator + @"[EＥ]" + separator + @"[EＥ]" + separator + @"[PＰ]" +
                separator + @"[0０]*" + BuildDigitPattern(sequence) + @"(?!\d)(?:\s*[\p{Pe}\p{Pf}>＞]+)?";
            return Regex.Replace(text, pattern, canonicalToken, RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        }

        private static string BuildDigitPattern(int value)
        {
            var result = new StringBuilder();
            foreach (var digit in value.ToString())
                result.Append('[').Append(digit).Append((char)('０' + digit - '0')).Append(']');
            return result.ToString();
        }

        private void EnsureNoUnknownTokenFragments(string text)
        {
            if (_segments.Count == 0 && !text.Contains("KEEP")) return;

            var withoutKnownTokens = text;
            foreach (Match literal in Regex.Matches(OriginalText, @"⟦OT_KEEP_\d+⟧"))
            {
                var position = withoutKnownTokens.IndexOf(literal.Value, StringComparison.Ordinal);
                if (position >= 0) withoutKnownTokens = withoutKnownTokens.Remove(position, literal.Length);
            }
            foreach (var segment in _segments)
                withoutKnownTokens = withoutKnownTokens.Replace(segment.Key, string.Empty);

            var separator = @"[\s_\-:：.．＿－\u200B-\u200D\uFEFF]*";
            var markerName = @"[OＯ]" + separator + @"[TＴ]" + separator +
                @"[KＫ]" + separator + @"[EＥ]" + separator + @"[EＥ]" + separator + @"[PＰ]";
            var bracketedFragment = @"[\p{Ps}\p{Pi}<＜]\s*" + markerName;
            var numberedFragment = markerName + separator + @"\d+";
            if (Regex.IsMatch(withoutKnownTokens, bracketedFragment + "|" + numberedFragment,
                RegexOptions.IgnoreCase | RegexOptions.CultureInvariant))
                throw new ProtectedContentException("翻译模型返回了无法识别的保护标记。");
        }
    }

    public static class SourceLanguageProtector
    {
        public static ProtectedTranslationText Protect(string text, string sourceLanguage) =>
            Protect(text, sourceLanguage, null);

        internal static ProtectedTranslationText Protect(string text, string sourceLanguage,
            Dictionary<int, (int Length, string Target)>? glossary)
        {
            if (string.IsNullOrEmpty(text))
                return new ProtectedTranslationText(text ?? string.Empty, text ?? string.Empty, new KeyValuePair<string, string>[0]);

            var automatic = IsAutomatic(sourceLanguage);
            if (!automatic && !ContainsSourceLetter(text, sourceLanguage))
            {
                var wholeToken = CreateUniqueToken(text, new KeyValuePair<string, string>[0], 1);
                return new ProtectedTranslationText(text, wholeToken,
                    new[] { new KeyValuePair<string, string>(wholeToken, text) });
            }

            var output = new StringBuilder(text.Length);
            var protectedSegments = new List<KeyValuePair<string, string>>();
            var position = 0;
            while (position < text.Length)
            {
                if (glossary != null && glossary.TryGetValue(position, out var term))
                {
                    output.Append(text, position, term.Length);
                    position += term.Length;
                    continue;
                }
                if (TryReadLayoutSeparator(text, position, out var separator))
                {
                    var layoutToken = CreateUniqueToken(text, protectedSegments, protectedSegments.Count + 1);
                    protectedSegments.Add(new KeyValuePair<string, string>(layoutToken, separator));
                    output.Append(layoutToken);
                    position += separator.Length;
                    continue;
                }

                if (text[position] == '⟦')
                {
                    var literal = Regex.Match(text.Substring(position), @"^⟦OT_KEEP_\d+⟧");
                    if (literal.Success)
                    {
                        output.Append(literal.Value);
                        position += literal.Length;
                        continue;
                    }
                }
                if (automatic || IsSourceLetter(text[position], sourceLanguage))
                {
                    output.Append(text[position]);
                    position++;
                    continue;
                }

                if (!char.IsLetterOrDigit(text[position]))
                {
                    output.Append(text[position]);
                    position++;
                    continue;
                }

                var start = position;
                var containsForeignLetter = false;
                while (position < text.Length && IsForeignTokenCharacter(text, position, sourceLanguage))
                {
                    if (glossary != null && glossary.ContainsKey(position)) break;
                    if (char.IsLetter(text[position]) && !IsSourceLetter(text[position], sourceLanguage))
                        containsForeignLetter = true;
                    position++;
                }
                var segment = text.Substring(start, position - start);
                if (!containsForeignLetter)
                {
                    output.Append(segment);
                    continue;
                }

                var token = CreateUniqueToken(text, protectedSegments, protectedSegments.Count + 1);
                protectedSegments.Add(new KeyValuePair<string, string>(token, segment));
                output.Append(token);
            }

            return new ProtectedTranslationText(text, output.ToString(), protectedSegments, glossary);
        }

        private static bool TryReadLayoutSeparator(string text, int position, out string separator)
        {
            separator = string.Empty;
            if (position < 0 || position >= text.Length) return false;
            var character = text[position];
            if (character == '\r')
            {
                separator = position + 1 < text.Length && text[position + 1] == '\n' ? "\r\n" : "\r";
                return true;
            }
            if (character == '\n' || character == '\v' || character == '\f' ||
                character == '\u2028' || character == '\u2029')
            {
                separator = character.ToString();
                return true;
            }
            return false;
        }

        internal static string? DetectSourceLanguage(string text)
        {
            int hangul = 0, kana = 0, han = 0, latin = 0, cyrillic = 0, arabic = 0;
            foreach (var character in text)
            {
                if (!char.IsLetter(character)) continue;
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

        private static string CreateUniqueToken(string originalText, IReadOnlyList<KeyValuePair<string, string>> existing, int sequence)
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

        internal static bool ContainsSourceLetter(string text, string sourceLanguage)
        {
            foreach (var character in text)
                if (IsSourceLetter(character, sourceLanguage)) return true;
            return false;
        }

        private static bool IsForeignTokenCharacter(string text, int position, string sourceLanguage)
        {
            var character = text[position];
            if (IsSourceLetter(character, sourceLanguage) || char.IsWhiteSpace(character)) return false;
            if (char.IsLetterOrDigit(character) || IsCombiningMark(character)) return true;
            if (!IsWordConnector(character) || position + 1 >= text.Length) return false;
            var next = text[position + 1];
            return !IsSourceLetter(next, sourceLanguage) &&
                (char.IsLetterOrDigit(next) || IsCombiningMark(next));
        }

        private static bool IsWordConnector(char character)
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

        private static bool IsCombiningMark(char character)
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

        private static bool IsSourceLetter(char character, string sourceLanguage)
        {
            if (!char.IsLetter(character)) return false;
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
            (c >= '\uFF21' && c <= '\uFF5A');

        private static bool IsHan(char c) =>
            (c >= '\u3400' && c <= '\u4DBF') || (c >= '\u4E00' && c <= '\u9FFF') ||
            (c >= '\uF900' && c <= '\uFAFF');

        private static bool IsBopomofo(char c) => c >= '\u3100' && c <= '\u312F';
        private static bool IsHiragana(char c) => c >= '\u3040' && c <= '\u309F';
        private static bool IsKatakana(char c) =>
            (c >= '\u30A0' && c <= '\u30FF') || (c >= '\u31F0' && c <= '\u31FF') ||
            (c >= '\uFF66' && c <= '\uFF9D');

        private static bool IsHangul(char c) =>
            (c >= '\u1100' && c <= '\u11FF') || (c >= '\u3130' && c <= '\u318F') ||
            (c >= '\uA960' && c <= '\uA97F') || (c >= '\uAC00' && c <= '\uD7AF') ||
            (c >= '\uD7B0' && c <= '\uD7FF');

        private static bool IsCyrillic(char c) =>
            (c >= '\u0400' && c <= '\u052F') || (c >= '\u2DE0' && c <= '\u2DFF') ||
            (c >= '\uA640' && c <= '\uA69F');

        private static bool IsArabic(char c) =>
            (c >= '\u0600' && c <= '\u06FF') || (c >= '\u0750' && c <= '\u077F') ||
            (c >= '\u08A0' && c <= '\u08FF') || (c >= '\uFB50' && c <= '\uFDFF') ||
            (c >= '\uFE70' && c <= '\uFEFF');
    }
}
