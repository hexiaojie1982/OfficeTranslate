using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using static OfficeTranslate.Core.SourceLanguageProtector;

namespace OfficeTranslate.Core
{
    internal enum SpanKind { Body, Label, Term, Model, Technical, Quantity, Marker, Foreign, Symbol }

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
        private const string LabelPattern = @"(?:翻[译譯](?:结果|結果)?|[译譯]文|translation(?: result)?|translated text|翻訳結果|訳文|번역 결과|번역문)\s*[:：]\s*";
        private static readonly Regex Label = new Regex(@"\G\s*" + LabelPattern,
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        private static readonly Regex BodyLabel = new Regex(LabelPattern,
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        private static readonly Regex Unit = new Regex(@"\G(?:[pnumkMGTµμ]?(?:Ah|Wh|Hz|Pa|mol|rad|[AVWsgmJFNCLHΩ])|[kmc]?m|GB|MB|°[CF]|%|h)");
        private static readonly Regex Exponent = new Regex(@"\G(?:[⁺⁻]?[⁰¹²³⁴⁵⁶⁷⁸⁹]+|\^[+−-]?\d+)");
        private static readonly Regex Marker = new Regex(@"\G⟦OT_KEEP_\d+⟧");
        private static readonly Regex Technical = new Regex(@"^[A-Z]{1,4}(?:/[A-Z][A-Za-z0-9]*)+$");
        private static readonly Regex ShortWord = new Regex(@"[\r\n。！？!?；;，,]|[.](?:\s|$)");

        internal static TextSpan[] BodyLabelSpans(string text, int start) => BodyLabel.Matches(text, start).Cast<Match>()
            .Select(match => new TextSpan(match.Index, match.Value, SpanKind.Body)).ToArray();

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

        private static bool IsSign(char ch) => "+-−±＋－﹢﹣".IndexOf(ch) >= 0;
        private static bool Digit(string text, int index) => UnicodeProperties.Decimal(Scalar(text, index));
        private static bool ContainsDigit(string text, int start, int end)
        {
            for (var i = start; i < end; i += ScalarLength(text, i))
                if (Digit(text, i)) return true;
            return false;
        }

        private static bool Transparent(string text, int index) =>
            IsMark(text, index) || UnicodeProperties.Format(Scalar(text, index));

        private static int NumberEnd(string text, int start)
        {
            var pos = start;
            while (pos < text.Length && IsSign(text[pos])) pos = SkipUnitSpace(text, pos + 1);
            if (pos < text.Length && ".,．，".IndexOf(text[pos]) >= 0) pos++;
            if (pos == text.Length || !Digit(text, pos)) return start;
            do
            {
                while (pos < text.Length && Digit(text, pos)) pos += ScalarLength(text, pos);
                if (pos + 1 >= text.Length || ".,．，/／".IndexOf(text[pos]) < 0 || !Digit(text, pos + 1))
                    return pos;
                pos++;
            } while (true);
        }

        private static bool WordAt(string text, int index) =>
            Latin(text, index) || Digit(text, index) || text[index] == '_' || IsMark(text, index);

        private static int Across(string text, int index, int step)
        {
            int Advance(int pos) => step > 0 ? pos + ScalarLength(text, pos) : Previous(text, pos);
            bool connector = false;
            while (index >= 0 && index < text.Length)
            {
                if (!Transparent(text, index))
                {
                    if (connector || !IsWordConnector(text[index])) break;
                    connector = true;
                }
                index = Advance(index);
            }
            return index;
        }

        private static bool Connected(string text, int index)
        {
            if (!Transparent(text, index) && !IsWordConnector(text[index])) return false;
            var next = Across(text, index, 1);
            return next < text.Length && WordAt(text, next);
        }

        private static int Previous(string text, int index) =>
            index >= 2 && char.IsSurrogatePair(text, index - 2) ? index - 2 : index - 1;

        private static int BaseIndex(string text, int index)
        {
            while (index > 0 && Transparent(text, index)) index = Previous(text, index);
            return index;
        }

        private static bool Cjk(string text, int index)
        {
            var script = ScriptAt(text, index);
            return script == Script.Han || script == Script.Hangul || script == Script.Hiragana ||
                script == Script.Katakana || script == Script.Bopomofo;
        }

        private static bool Latin(string text, int index) => ScriptAt(text, index) == Script.Latin;

        private static bool UnitPart(string text, int index) =>
            index < text.Length && (IsMark(text, index) || Digit(text, index) ||
                text[index] == '_' || IsLetter(text, index) && !Cjk(text, index));

        private static int SkipUnitSpace(string text, int index)
        {
            while (index < text.Length && (text[index] == '\t' || char.GetUnicodeCategory(text[index]) ==
                System.Globalization.UnicodeCategory.SpaceSeparator)) index++;
            return index;
        }

        private static int UnitEnd(string text, string view, int numberEnd)
        {
            var pos = SkipUnitSpace(view, numberEnd);
            var initial = Unit.Match(view, pos);
            if (!initial.Success) return numberEnd;
            var end = pos + initial.Length;
            if (pos != numberEnd && end < text.Length && Latin(text, end) &&
                !initial.Value.EndsWith("%", StringComparison.Ordinal)) return numberEnd;
            int depth = 0;
            while (end < text.Length)
            {
                var exponent = Exponent.Match(view, end);
                if (exponent.Success) { end += exponent.Length; continue; }
                if (UnitPart(text, end) || Transparent(text, end))
                {
                    end += ScalarLength(text, end);
                    continue;
                }
                var connector = SkipUnitSpace(view, end);
                if (connector == text.Length) break;
                var ch = view[connector];
                if (depth > 0 && ch == ')') { depth--; end = connector + 1; continue; }
                var compound = "/∕⁄÷·⋅∙・×*∗⨉⨯".IndexOf(ch) >= 0;
                var next = compound ? SkipUnitSpace(view, connector + 1) : connector;
                if (compound || depth > 0)
                {
                    while (next < view.Length && view[next] == '(')
                    {
                        depth++;
                        next = SkipUnitSpace(view, next + 1);
                    }
                    if (!UnitPart(text, next)) { if (depth > 0) end = next; break; }
                }
                else if (connector != end)
                {
                    var factor = Unit.Match(view, next);
                    var after = next + factor.Length;
                    if (!factor.Success || after < text.Length && Latin(text, after)) break;
                    // A unit-shaped prefix of a separate identifier (e.g. F/Chip) is not a factor.
                    if (after < text.Length && view[after] == '/' && after + 1 < text.Length && Latin(text, after + 1))
                    {
                        var denominator = Unit.Match(view, after + 1);
                        var limit = after + 1 + denominator.Length;
                        if (!denominator.Success || limit < text.Length && Latin(text, limit)) break;
                    }
                }
                else if (!IsWordConnector(ch) && !IsSign(ch) || !UnitPart(text, ++next)) break;
                end = next;
            }
            return end;
        }

        internal static bool Whole(string text, int start, int length) =>
            Edge(text, start, start + length) && ForeignEdges(text, start, start + length);

        private static bool SameScript(string text, int first, int second)
        {
            var a = ScriptAt(text, first);
            var b = ScriptAt(text, second);
            if (a <= Script.Mark || b <= Script.Mark) return false;
            return a == b || (a == Script.Hiragana || a == Script.Katakana) &&
                (b == Script.Hiragana || b == Script.Katakana);
        }

        private static bool ForeignEdges(string text, int start, int end)
        {
            bool Extended(int edge, int index, int step)
            {
                index = Across(text, index, step);
                return index >= 0 && index < text.Length &&
                    SameScript(text, BaseIndex(text, edge), BaseIndex(text, index));
            }
            return !Extended(start, Previous(text, start), -1) && !Extended(Previous(text, end), end, 1);
        }

        private static bool Edge(string text, int start, int end)
        {
            if (start > 0 && Digit(text, start) && IsSign(text[start - 1])) return false;
            if (end < text.Length && IsMark(text, end)) return false;
            var left = Across(text, Previous(text, start), -1);
            var right = Across(text, end, 1);
            if (WordAt(text, start) && left >= 0 && WordAt(text, left)) return false;
            return !WordAt(text, BaseIndex(text, Previous(text, end))) || right == text.Length || !WordAt(text, right);
        }

        internal static IEnumerable<TextSpan> Tokens(string text, int offset, string language)
        {
            var automatic = IsAutomatic(language);
            var elements = UnicodeProperties.TextElements(text);
            var view = new string(text.Select(ch => ch >= '！' && ch <= '～' ? (char)(ch - 0xFEE0) : ch).ToArray());
            var elementIndex = 0;
            for (var i = offset; i < text.Length;)
            {
                var start = i;
                var ch = text[i];
                i += ScalarLength(text, start);
                while (elementIndex < elements.Length && elements[elementIndex] <= start) elementIndex++;
                var elementEnd = elementIndex < elements.Length ? elements[elementIndex] : text.Length;
                if (elementEnd > i && UnicodeProperties.CompoundSymbol(text, start, elementEnd))
                {
                    yield return new TextSpan(start, text.Substring(start, elementEnd - start), SpanKind.Symbol);
                    i = elementEnd;
                    continue;
                }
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
                var boundary = start == offset || !WordAt(text, Previous(text, start));
                var decimalPoint = ".,．".IndexOf(ch) >= 0 ||
                    ch == '，' && (start == offset || char.IsWhiteSpace(text[start - 1]));
                if (Digit(text, start) || boundary && (IsSign(ch) || decimalPoint))
                {
                    var numberEnd = NumberEnd(text, start);
                    if (numberEnd > start)
                    {
                        var end = UnitEnd(text, view, numberEnd);
                        if (Edge(text, start, end) || !Digit(text, start))
                        {
                            yield return new TextSpan(start, text.Substring(start, end - start), SpanKind.Quantity);
                            i = end;
                            continue;
                        }
                    }
                }
                if (WordAt(text, start))
                {
                    i = start + ScalarLength(text, start);
                    while (i < text.Length && (WordAt(text, i) || Connected(text, i)))
                        i += ScalarLength(text, i);
                    var word = text.Substring(start, i - start);
                    var latin = ContainsSourceLetter(word, "英语");
                    var foreign = !automatic && latin && !ContainsSourceLetter(word, language);
                    var kind = SpanKind.Body;
                    if (ContainsDigit(text, start, i)) kind = latin ? SpanKind.Model : SpanKind.Quantity;
                    else if (Technical.IsMatch(word)) kind = SpanKind.Technical;
                    else if (foreign) kind = SpanKind.Foreign;
                    yield return new TextSpan(start, word, kind);
                }
                else if (IsLetter(text, start))
                {
                    while (i < text.Length)
                    {
                        if (IsMark(text, i) || SameScript(text, start, i))
                        {
                            i += ScalarLength(text, i);
                            continue;
                        }
                        if (!IsWordConnector(text[i]) && !Transparent(text, i)) break;
                        var next = Across(text, i, 1);
                        if (next == text.Length || !SameScript(text, start, next)) break;
                        i = next + ScalarLength(text, next);
                    }
                    var foreign = !automatic && !IsSourceLetter(text, start, language);
                    // Spaced scripts have natural words even when no protection is required.
                    if (foreign || !Cjk(text, start) || ScriptAt(text, start) == Script.Hangul)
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
            BodyLabels = BodyLabelSpans(text, bodyStart);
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
            Boundaries = new HashSet<int>(UnicodeProperties.TextElements(text)) { text.Length };
            // Explicit terms can partition a continuous source word, but
            // cannot introduce a boundary inside a Unicode text element.
            var termEdges = new HashSet<int>(Spans.Where(s => s.Kind == SpanKind.Term)
                .SelectMany(s => new[] { s.Start, s.End }));
            foreach (var span in tokens)
                for (var i = span.Start + 1; i < span.End; i++)
                    if (!termEdges.Contains(i)) Boundaries.Remove(i);
            foreach (var span in Spans.Where(s => s.Kind != SpanKind.Body))
                for (var i = span.Start + 1; i < span.End; i++) Boundaries.Remove(i);
            foreach (var label in BodyLabels)
            {
                var end = label.End;
                while (end < text.Length && !IsLetter(text, end) && !Digit(text, end)) end += ScalarLength(text, end);
                for (var index = label.Start + 1; index <= end; index++) Boundaries.Remove(index);
            }
            Boundaries.Add(text.Length);
            // A source literal pair belongs to a single request. A canonical
            // marker is already an indivisible token in the same plan.
            var open = new Stack<int>();
            for (var i = 0; i < text.Length; i++)
            {
                if (text[i] == '⟦') open.Push(i);
                if (text[i] != '⟧' || open.Count == 0) continue;
                var first = open.Pop();
                if (open.Count == 0)
                    for (var j = first + 1; j <= i; j++) Boundaries.Remove(j);
            }
            if (!applicable || !HasLetter(text))
                Language = null;
        }

        private ParagraphPlan(ParagraphPlan parent, int start, int end, bool trimPadding = false)
        {
            Boundaries = parent.Boundaries;
            StartsParagraph = trimPadding || start == 0;
            EndsParagraph = trimPadding || end == parent.Text.Length;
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
            BodyLabels = parent.BodyLabels.Where(label => label.Start >= start && label.End <= end).ToArray();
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
        internal TextSpan[] BodyLabels { get; }
        internal IEnumerable<TextSpan> NativeBodyHead
        {
            get
            {
                var position = Offset + Math.Max(LabelsAtStart.Sum(s => s.Length), Text.Length - Text.TrimStart().Length);
                foreach (var label in BodyLabels)
                {
                    if (label.Start != position) yield break;
                    yield return label;
                    position = label.End;
                }
            }
        }

        internal List<string> NativeHead => LabelsAtStart.Concat(NativeBodyHead.Select(s => s.Value)).ToList();
        internal List<string> LabelsAtStart { get; }
        internal TextSpan[] Spans { get; }
        internal IEnumerable<TextSpan> Required => Spans.Where(s => s.Required);
        internal Dictionary<int, (int Length, string Target)> Terms => Spans.Where(s => s.Kind == SpanKind.Term)
            .ToDictionary(s => s.Start, s => (s.Value.Length, s.Target));
        internal bool Short => !ShortWord.IsMatch(Text) && Text.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Length <= 3;
        internal bool TargetOnly => Text.Length < 20 && Spans.Any(s => s.Kind == SpanKind.Model) &&
            CountLetters(Text) > CountDistinctiveSourceLetters(Text, "英语");

        internal ParagraphPlan Trimmed()
        {
            var start = Text.Length - Text.TrimStart().Length;
            return new ParagraphPlan(this, start, Text.TrimEnd().Length, trimPadding: true);
        }

        internal ParagraphState? Local()
        {
            var trimmed = Text.Trim();
            var single = Required.FirstOrDefault(s => s.Value == trimmed);
            if (single?.Kind == SpanKind.Model) return State(ParagraphKind.LocalSame, Text);
            if (Language == null || !HasLetter(Text)) return State(ParagraphKind.Skipped, Text);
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
                    // Keep a complete labelled tail together when it fits in the next request.
                    foreach (var label in BodyLabels)
                        if (label.Start > start && label.Start < end && Text.Length - label.Start <= max)
                            end = label.Start;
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
