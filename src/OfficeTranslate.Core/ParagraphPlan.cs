using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using static OfficeTranslate.Core.SourceLanguageProtector;

namespace OfficeTranslate.Core
{
    internal enum SpanKind { Body, Label, Term, Model, Technical, Quantity, Marker, Foreign }

    internal sealed class TextSpan
    {
        internal TextSpan(int start, string value, SpanKind kind, string? target = null)
        {
            Start = start;
            Value = value;
            Kind = kind;
            Target = target ?? value;
        }
        internal int Start { get; }
        internal int End => Start + Value.Length;
        internal string Value { get; }
        internal SpanKind Kind { get; }
        internal string Target { get; }
        internal bool Required => Kind != SpanKind.Body && Kind != SpanKind.Label;
        internal bool Protect => Kind == SpanKind.Foreign || Kind == SpanKind.Technical;
        internal TextSpan Shift(int offset) => new TextSpan(Start + offset, Value, Kind, Target);
    }

    internal sealed class ParagraphPlan
    {
        private static readonly Regex Label = new Regex(
            @"\G\s*(?:翻[译譯](?:结果|結果)?|[译譯]文|translation(?: result)?|translated text|翻訳結果|訳文|번역 결과|번역문)\s*[:：]\s*",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        private static readonly Regex Quantity = new Regex(
            @"\G(?:[+\-−±][\t\p{Zs}]*)?\d+(?:[.,/]\d+)*");
        private static readonly Regex Unit = new Regex(
            @"\G[\t\p{Zs}]*(?:mA|mV|kV|ms|kHz|MHz|GHz|kg|mm|cm|km|kW|GB|MB|°C|Hz|A|V|s|g|m|W|%)");
        private static readonly Regex Marker = new Regex(@"\G⟦OT_KEEP_\d+⟧");
        private static readonly Regex Technical = new Regex(@"^[A-Z]{1,4}(?:/[A-Z][A-Za-z0-9]*)+$");
        private static readonly Regex ShortWord = new Regex(@"[\r\n。！？!?；;，,]|[.](?:\s|$)");

        internal static List<string> Labels(string text, int start, out int end)
        {
            var values = new List<string>();
            end = start;
            for (var match = Label.Match(text, start); match.Success; match = match.NextMatch())
            {
                values.Add(match.Value);
                end += match.Length;
            }
            return values;
        }

        private static bool IsSign(char ch) => "+-−±".IndexOf(ch) >= 0;
        private static bool Word(char ch) => IsLatin(ch) || char.IsDigit(ch) || ch == '_' || IsCombiningMark(ch);
        private static bool Connected(string text, int index) =>
            index > 0 && index + 1 < text.Length && IsWordConnector(text[index]) &&
            Word(text[index - 1]) && Word(text[index + 1]);

        internal static bool Whole(string text, int start, int length) =>
            Edge(text, start, start + length) && ForeignEdges(text, start, start + length);

        private static bool SameScript(string text, int first, int second)
        {
            if (!char.IsLetter(text, first) || !char.IsLetter(text, second)) return false;
            var a = text[first];
            var b = text[second];
            if (IsLatin(a) || IsLatin(b)) return IsLatin(a) && IsLatin(b);
            if (IsHangul(a) || IsHangul(b)) return IsHangul(a) && IsHangul(b);
            if (IsHan(a) || IsHan(b)) return IsHan(a) && IsHan(b);
            if (IsCyrillic(a) || IsCyrillic(b)) return IsCyrillic(a) && IsCyrillic(b);
            if (IsArabic(a) || IsArabic(b)) return IsArabic(a) && IsArabic(b);
            if (IsHiragana(a) || IsKatakana(a) || IsHiragana(b) || IsKatakana(b))
                return (IsHiragana(a) || IsKatakana(a)) && (IsHiragana(b) || IsKatakana(b));
            // Unclassified letters must not become independent one-character tokens.
            return true;
        }

        private static int BaseIndex(string text, int index)
        {
            while (index > 0 && IsCombiningMark(text[index])) index--;
            if (index > 0 && char.IsSurrogatePair(text, index - 1)) index--;
            return index;
        }

        private static bool ForeignEdges(string text, int start, int end)
        {
            bool Extended(int edge, int index, int step)
            {
                if (index < 0 || index >= text.Length) return false;
                if (step > 0 && IsCombiningMark(text[index])) return true;
                if (IsWordConnector(text[index])) index += step;
                return index >= 0 && index < text.Length &&
                    SameScript(text, BaseIndex(text, edge), BaseIndex(text, index));
            }
            return !Extended(start, start - 1, -1) && !Extended(end - 1, end, 1);
        }

        private static bool Edge(string text, int start, int end)
        {
            if (start > 0 && char.IsDigit(text[start]) && IsSign(text[start - 1])) return false;
            if (Word(text[start]) && start > 0 && (Word(text[start - 1]) || Connected(text, start - 1))) return false;
            return !Word(text[end - 1]) || end == text.Length || !Word(text[end]) && !Connected(text, end);
        }

        internal static IEnumerable<TextSpan> Tokens(string text, int offset, string language)
        {
            var automatic = IsAutomatic(language);
            for (var i = offset; i < text.Length;)
            {
                var start = i;
                var ch = text[i++];
                if (ch == '⟦')
                {
                    var marker = Marker.Match(text, start);
                    if (marker.Success)
                    {
                        yield return new TextSpan(start, marker.Value, SpanKind.Marker);
                        i = start + marker.Length;
                        continue;
                    }
                }
                if (char.IsDigit(ch) || IsSign(ch) && (start == offset || !Word(text[start - 1])))
                {
                    var number = Quantity.Match(text, start);
                    if (number.Success)
                    {
                        var end = start + number.Length;
                        var unit = Unit.Match(text, end);
                        if (unit.Success)
                        {
                            var next = end + unit.Length;
                            // A failed prefix of an ordinary word belongs to that word.
                            // A connector or a symbol-ending unit still binds an extension.
                            var symbol = unit.Value.EndsWith("%", StringComparison.Ordinal);
                            bool Continues(int index) => index < text.Length && (Word(text[index]) ||
                                symbol && char.IsLetter(text, index) && !IsHan(text[index]) &&
                                !IsHangul(text[index]) && !IsHiragana(text[index]) && !IsKatakana(text[index]));
                            var extended = Continues(next) || next < text.Length &&
                                IsWordConnector(text[next]) && Continues(next + 1);
                            if (!extended) end = next;
                            else if (symbol || !IsLatin(text[next]) || !char.IsWhiteSpace(text[end]))
                            {
                                end = next;
                                while (end < text.Length && (Continues(end) || Connected(text, end) ||
                                    end == next && IsWordConnector(text[end])))
                                    end += char.IsSurrogatePair(text, end) ? 2 : 1;
                            }
                        }
                        if (Edge(text, start, end) || !char.IsDigit(ch))
                        {
                            yield return new TextSpan(start, text.Substring(start, end - start), SpanKind.Quantity);
                            i = end;
                            continue;
                        }
                    }
                }
                if (Word(ch))
                {
                    while (i < text.Length && (Word(text[i]) || Connected(text, i))) i++;
                    var word = text.Substring(start, i - start);
                    var latin = word.Any(IsLatin);
                    var foreign = !automatic && latin && !ContainsSourceLetter(word, language);
                    var kind = SpanKind.Body;
                    if (word.Any(char.IsDigit)) kind = latin ? SpanKind.Model : SpanKind.Quantity;
                    else if (Technical.IsMatch(word)) kind = SpanKind.Technical;
                    else if (foreign) kind = SpanKind.Foreign;
                    yield return new TextSpan(start, word, kind);
                }
                else if (char.IsLetter(text, start))
                {
                    if (char.IsSurrogatePair(text, start)) i++;
                    while (i < text.Length && (SameScript(text, start, i) || IsCombiningMark(text[i]) ||
                        IsWordConnector(text[i]) && i + 1 < text.Length && SameScript(text, start, i + 1)))
                        i += char.IsSurrogatePair(text, i) ? 2 : 1;
                    var foreign = !automatic && !IsSourceLetter(ch, language);
                    // Spaced scripts have natural words even when no protection is required.
                    if (foreign || !IsHan(ch) && !IsHiragana(ch) && !IsKatakana(ch))
                        yield return new TextSpan(start, text.Substring(start, i - start),
                            foreign ? SpanKind.Foreign : SpanKind.Body);
                }
            }
        }

        internal static TextSpan[] Scan(string text, int offset, TextSpan[] tokens, IEnumerable<string> names,
            Func<string, string?> lookup, ISet<string>? foreign = null)
        {
            var patterns = names.OrderByDescending(n => n.Length).ToLookup(n => char.ToUpperInvariant(n[0]));
            var spans = new List<TextSpan>();
            var index = 0;
            for (var pos = offset; pos < text.Length;)
            {
                while (index < tokens.Length && tokens[index].End <= pos) index++;
                var token = index < tokens.Length ? tokens[index] : null;
                var name = patterns[char.ToUpperInvariant(text[pos])].FirstOrDefault(n =>
                {
                    var end = pos + n.Length;
                    if (end > text.Length || string.Compare(text, pos, n, 0, n.Length, StringComparison.OrdinalIgnoreCase) != 0 ||
                        !Edge(text, pos, end) || foreign != null && foreign.Contains(n) && !ForeignEdges(text, pos, end)) return false;
                    for (var j = index; j < tokens.Length && tokens[j].Start < end; j++)
                    {
                        var item = tokens[j];
                        if (!item.Required || item.Kind == SpanKind.Foreign && item.Start >= pos && item.End <= end) continue;
                        if (item.Start < pos || item.End > end || foreign == null &&
                            (item.Kind == SpanKind.Quantity || item.Kind == SpanKind.Marker ||
                            item.Start != pos || item.End != end)) return false;
                    }
                    return true;
                });
                if (name != null)
                {
                    var value = text.Substring(pos, name.Length);
                    spans.Add(new TextSpan(pos, value, SpanKind.Term, lookup(value)));
                    pos += name.Length;
                }
                else if (token != null && token.Start == pos && token.Required)
                {
                    spans.Add(token);
                    pos = token.End;
                }
                else pos++;
            }
            return spans.ToArray();
        }

        internal ParagraphPlan(string text, string language, TextGlossary glossary, int number = 0, string separator = "")
        {
            Text = text;
            Number = number;
            Separator = separator;
            Detected = DetectSourceLanguage(text);
            Language = IsAutomatic(language) ? Detected : language;
            LabelsAtStart = Labels(text, 0, out var bodyStart);
            var spans = new List<TextSpan>();
            var offset = 0;
            foreach (var label in LabelsAtStart)
            {
                spans.Add(new TextSpan(offset, label, SpanKind.Label));
                offset += label.Length;
            }
            var applicable = IsAutomatic(language) || ContainsSourceLetter(text, language);
            var names = applicable ? glossary.Sources : Enumerable.Empty<string>();
            var tokens = Tokens(text, bodyStart, language).ToArray();
            foreach (var item in Scan(text, bodyStart, tokens, names, glossary.TargetFor))
            {
                if (offset < item.Start) spans.Add(new TextSpan(offset, text.Substring(offset, item.Start - offset), SpanKind.Body));
                spans.Add(item);
                offset = item.End;
            }
            if (offset < text.Length) spans.Add(new TextSpan(offset, text.Substring(offset), SpanKind.Body));
            Spans = spans.ToArray();
            Boundaries = new HashSet<int>(StringInfo.ParseCombiningCharacters(text)) { text.Length };
            // Explicit terms can partition a continuous source word, but
            // cannot introduce a boundary inside a Unicode text element.
            var termEdges = new HashSet<int>(Spans.Where(s => s.Kind == SpanKind.Term)
                .SelectMany(s => new[] { s.Start, s.End }));
            foreach (var span in tokens)
                for (var i = span.Start + 1; i < span.End; i++)
                    if (!termEdges.Contains(i)) Boundaries.Remove(i);
            foreach (var span in Spans.Where(s => s.Kind != SpanKind.Body))
                for (var i = span.Start + 1; i < span.End; i++) Boundaries.Remove(i);
            if (!applicable || !text.Any(char.IsLetter))
                Language = null;
        }

        private ParagraphPlan(ParagraphPlan parent, int start, int end)
        {
            Boundaries = parent.Boundaries;
            StartsParagraph = start == 0;
            EndsParagraph = end == parent.Text.Length;
            Number = parent.Number;
            Offset = start;
            Text = parent.Text.Substring(start, end - start);
            Language = parent.Language;
            Detected = parent.Detected;
            Separator = parent.Separator;

            Spans = parent.Spans.Where(s => s.Start < end && s.End > start).Select(s =>
            {
                if (s.Kind != SpanKind.Body && s.Kind != SpanKind.Label) return s.Shift(-start);
                var first = Math.Max(s.Start, start);
                return new TextSpan(first - start, parent.Text.Substring(first, Math.Min(end, s.End) - first), s.Kind);
            }).ToArray();
            LabelsAtStart = Spans.Where(s => s.Kind == SpanKind.Label).Select(s => s.Value).ToList();
        }

        private HashSet<int> Boundaries { get; }
        internal string Text { get; }
        internal int Number { get; }
        internal int Offset { get; }
        internal bool StartsParagraph { get; } = true;
        internal bool EndsParagraph { get; } = true;
        internal string Separator { get; }
        internal string? Language { get; }
        internal string? Detected { get; }
        internal List<string> LabelsAtStart { get; }
        internal TextSpan[] Spans { get; }
        internal IEnumerable<TextSpan> Required => Spans.Where(s => s.Required);
        internal Dictionary<int, (int Length, string Target)> Terms => Spans.Where(s => s.Kind == SpanKind.Term)
            .ToDictionary(s => s.Start, s => (s.Value.Length, s.Target));
        internal bool Short => !ShortWord.IsMatch(Text) && Text.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Length <= 3;
        internal bool TargetOnly => Text.Length < 20 && Spans.Any(s => s.Kind == SpanKind.Model) &&
            Text.Any(ch => char.IsLetter(ch) && !IsLatin(ch));

        internal ParagraphPlan Trimmed()
        {
            var start = Text.Length - Text.TrimStart().Length;
            return new ParagraphPlan(this, start, Text.TrimEnd().Length);
        }

        internal ParagraphState? Local()
        {
            var trimmed = Text.Trim();
            var single = Required.FirstOrDefault(s => s.Value == trimmed);
            if (single?.Kind == SpanKind.Model) return State(ParagraphKind.LocalSame, Text);
            if (Language == null || !Text.Any(char.IsLetter)) return State(ParagraphKind.Skipped, Text);
            if (single?.Kind != SpanKind.Term) return null;
            if (single.Target == single.Value) return State(ParagraphKind.LocalSame, Text);
            return State(ParagraphKind.Clean, Text.Remove(single.Start, single.Value.Length).Insert(single.Start, single.Target),
                new[] { new Anchor(single.Start, single.Value.Length, single.Start, single.Target.Length) });
        }

        internal ParagraphState State(ParagraphKind kind, string value, Anchor[]? anchors = null, int echoes = 0) =>
            new ParagraphState(Number, Separator, Text, value, kind, anchors, echoes);

        internal IEnumerable<ParagraphPlan> Split(int max)
        {
            if (Text.Length <= max)
            {
                yield return this;
                yield break;
            }
            var start = 0;
            while (start < Text.Length)
            {
                var end = Math.Min(start + max, Text.Length);
                if (end < Text.Length)
                {
                    var stop = Text.LastIndexOfAny(new[] { '。', '.', '！', '？' }, end - 1, end - start);
                    if (stop >= start + max / 2 && Boundaries.Contains(stop + 1)) end = stop + 1;
                    while (end > start && !Boundaries.Contains(end)) end--;
                    if (end == start) do { end++; } while (!Boundaries.Contains(end));
                }
                yield return new ParagraphPlan(this, start, end);
                start = end;
            }
        }

        internal static ParagraphPlan[] Analyze(string text, string language, TextGlossary glossary)
        {
            var parts = TranslationClient.ParagraphSeparators.Split(text);
            return Enumerable.Range(0, (parts.Length + 1) / 2)
                .Select(i => new ParagraphPlan(parts[2 * i], language, glossary, i, i == 0 ? "" : parts[2 * i - 1])).ToArray();
        }
    }
}
