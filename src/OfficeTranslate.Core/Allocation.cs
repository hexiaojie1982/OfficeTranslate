using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace OfficeTranslate.Core
{
    internal sealed class Allocation
    {
        private Allocation(string text, string body, Anchor[] anchors)
        {
            Text = text;
            Body = body;
            Anchors = anchors;
        }
        internal string Text { get; }
        internal string Body { get; }
        internal Anchor[] Anchors { get; }

        internal static string Prose(string text, int start, IEnumerable<TextSpan> spans)
        {
            var result = new StringBuilder();
            foreach (var span in spans)
            {
                result.Append(text, start, span.Start - start);
                start = span.End;
            }
            return result.Append(text, start, text.Length - start).ToString();
        }

        private static TextSpan[] Occurrences(ParagraphPlan plan, string text, int start)
        {
            var required = plan.Required.ToArray();
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var foreign = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var span in required)
            {
                names.Add(span.Target);
                if (span.Kind == SpanKind.Term) names.Add(span.Value);
                if (span.Kind == SpanKind.Foreign) foreign.Add(span.Value);
            }

            var separators = 0;
            for (var i = 1; i < required.Length; i++)
            {
                var left = required[i - 1];
                var right = required[i];
                if (plan.Text.Substring(left.End, right.Start - left.End).Trim() == "/") separators++;
            }
            var tokens = ParagraphPlan.Tokens(text, start, "").ToArray();
            var spans = ParagraphPlan.Scan(text, start, tokens, names, _ => null, foreign);
            if (separators == 0) return spans;
            var output = spans.ToList();
            var quotas = required.GroupBy(s => s.Target).ToDictionary(g => g.Key, g => g.Count());
            foreach (var span in spans)
                if (quotas.ContainsKey(span.Value)) quotas[span.Value]--;

            foreach (var token in tokens)
            {
                if (!token.Value.Contains("/") || names.Contains(token.Value) ||
                    output.Any(s => s.Start < token.End && s.End > token.Start &&
                        (s.Start != token.Start || s.End != token.End))) continue;
                var available = names.Where(name => !quotas.TryGetValue(name, out var count) || count > 0).ToArray();
                var parts = SplitList(token, available, separators);
                if (parts == null || parts.GroupBy(s => s.Value).Any(g =>
                    quotas.TryGetValue(g.Key, out var count) && count < g.Count())) continue;
                output.RemoveAll(s => s.Start == token.Start);
                output.AddRange(parts);
                foreach (var part in parts)
                    if (quotas.ContainsKey(part.Value)) quotas[part.Value]--;
                separators -= parts.Count - 1;
            }
            return output.OrderBy(s => s.Start).ToArray();
        }

        // A slash inside a complete spelling is part of that item. Find a
        // unique path between separators without enumerating permutations.
        private static List<TextSpan>? SplitList(TextSpan token, IEnumerable<string> names, int separators)
        {
            var text = token.Value;
            var paths = new int[text.Length + 1];
            var ends = new int[text.Length];
            paths[text.Length] = 1;
            for (var i = text.Length - 1; i >= 0; i--)
            {
                if (i != 0 && text[i - 1] != '/') continue;
                foreach (var name in names)
                {
                    var end = i + name.Length;
                    if (end > text.Length || end < text.Length && text[end] != '/' ||
                        string.Compare(text, i, name, 0, name.Length, StringComparison.OrdinalIgnoreCase) != 0) continue;
                    var next = end == text.Length ? end : end + 1;
                    if (next == text.Length && end != text.Length || paths[next] == 0) continue;
                    ends[i] = end;
                    paths[i] = Math.Min(2, paths[i] + paths[next]);
                }
            }
            if (paths[0] != 1) return null;
            var parts = new List<TextSpan>();
            for (var i = 0; i < text.Length; i = ends[i] + 1)
            {
                if (parts.Count > separators) return null;
                parts.Add(new TextSpan(token.Start + i, text.Substring(i, ends[i] - i), SpanKind.Term));
            }
            return parts;
        }

        internal static Allocation? Match(ParagraphPlan plan, string text, int start, bool correct = true, IReadOnlyList<Anchor>? fixedSpans = null)
        {
            var source = plan.Required.ToArray();
            var all = Occurrences(plan, text, start);
            var output = all;
            if (source.Length != output.Length) return null;
            // The slash between list items may be spaced. Count only the
            // separators outside complete spellings, including dangling ones.
            var body = Prose(text, start, all);
            if (body.Contains("/") && plan.Text.Contains("/"))
            {
                var original = Prose(plan.Text, plan.LabelsAtStart.Sum(s => s.Length), source);
                if (original.Contains("/") && !original.Any(char.IsLetterOrDigit) &&
                    body.Count(ch => ch == '/') > original.Count(ch => ch == '/')) return null;
            }
            var anchors = new List<Anchor>();
            if (fixedSpans != null)
            {
                var inputs = source.ToDictionary(s => s.Start);
                var positions = output.ToDictionary(s => s.Start);
                foreach (var anchor in fixedSpans)
                {
                    if (!inputs.TryGetValue(anchor.Start, out var input) || input.Value.Length != anchor.Length ||
                        !positions.TryGetValue(anchor.TargetStart, out var span) || span.Value.Length != anchor.TargetLength ||
                        input.Target != span.Value) return null;
                    inputs.Remove(anchor.Start);
                    positions.Remove(anchor.TargetStart);
                    anchors.Add(anchor);
                }
                source = inputs.Values.ToArray();
                output = positions.Values.ToArray();
            }
            var required = source.GroupBy(s => s.Target).ToDictionary(g => g.Key, g => g.ToArray());
            var groups = output.GroupBy(s => s.Value).ToDictionary(g => g.Key, g => g.ToArray());
            if (required.All(g => groups.TryGetValue(g.Key, out var values) && values.Length == g.Value.Length))
            {
                anchors.AddRange(required.Where(g => g.Value.Length == 1).Select(g =>
                {
                    var input = g.Value[0];
                    var target = groups[g.Key][0];
                    return new Anchor(input.Start, input.Value.Length, target.Start, target.Value.Length);
                }));
                return new Allocation(text, body, anchors.ToArray());
            }
            if (!correct) return null;

            // A spelling group can be consumed intact or corrected in full.
            // A split between different outputs would leave the positions ambiguous.
            var quota = required.ToDictionary(g => g.Key, g => g.Value.Length);
            var originals = source.Where(s => s.Kind == SpanKind.Term)
                .GroupBy(s => s.Value, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(g => g.Key, g => g.ToArray(), StringComparer.OrdinalIgnoreCase);
            var edits = new List<(TextSpan Span, string Target, TextSpan? Source)>();
            while (groups.Count > 0)
            {
                var progress = false;
                foreach (var group in groups.ToArray())
                {
                    var count = group.Value.Length;
                    var direct = quota.TryGetValue(group.Key, out var available) && available >= count;
                    var replacement = originals.TryGetValue(group.Key, out var terms) && terms.Length >= count &&
                        quota[terms[0].Target] >= count && terms[0].Target != group.Key;
                    if (direct && replacement) continue;
                    if (!direct && !replacement) return null;
                    var target = direct ? group.Key : terms![0].Target;
                    quota[target] -= count;
                    if (!direct)
                    {
                        originals[group.Key] = terms!.Skip(count).ToArray();
                        var unique = terms.Length == 1 ? terms[0] : null;
                        edits.AddRange(group.Value.Select(s => (s, target, unique)));
                    }
                    groups.Remove(group.Key);
                    progress = true;
                }
                if (!progress) return null;
            }
            if (quota.Values.Any(n => n != 0)) return null;
            var builder = new StringBuilder(text);
            foreach (var edit in edits.OrderByDescending(e => e.Span.Start))
                builder.Remove(edit.Span.Start, edit.Span.Value.Length).Insert(edit.Span.Start, edit.Target);
            // Keep the origin of each uniquely identified edit through the
            // second pass, including earlier edits that changed the offsets.
            var moved = new List<Anchor>();
            var pending = new Queue<Anchor>(anchors.OrderBy(a => a.TargetStart));
            var delta = 0;
            foreach (var edit in edits.OrderBy(e => e.Span.Start))
            {
                while (pending.Count > 0 && pending.Peek().TargetStart < edit.Span.Start)
                    moved.Add(pending.Dequeue().Shift(0, delta));
                if (edit.Source != null)
                    moved.Add(new Anchor(edit.Source.Start, edit.Source.Value.Length,
                        edit.Span.Start + delta, edit.Target.Length));
                delta += edit.Target.Length - edit.Span.Value.Length;
            }
            while (pending.Count > 0) moved.Add(pending.Dequeue().Shift(0, delta));
            return Match(plan, builder.ToString(), start, false, moved);
        }
    }
}
