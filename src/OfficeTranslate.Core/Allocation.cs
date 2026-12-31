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

        // A slash joining two configured terms licenses their two target spans,
        // even when the combined spelling looks like a single Latin token.
        private static TextSpan[] Occurrences(ParagraphPlan plan, string text, int start)
        {
            var required = plan.Required.ToArray();
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var joined = new Dictionary<string, TextSpan[]>(StringComparer.Ordinal);
            foreach (var span in required)
            {
                names.Add(span.Target);
                if (span.Kind == SpanKind.Term) names.Add(span.Value);
            }
            for (var i = 1; i < required.Length; i++)
            {
                var left = required[i - 1];
                var right = required[i];
                if (left.Kind != SpanKind.Term || right.Kind != SpanKind.Term || right.Start != left.End + 1 ||
                    plan.Text[left.End] != '/') continue;
                var pair = left.Target + "/" + right.Target;
                if (names.Contains(pair)) continue;
                joined[pair] = new[] { new TextSpan(0, left.Target, SpanKind.Term),
                    new TextSpan(left.Target.Length + 1, right.Target, SpanKind.Term) };
                names.Add(pair);
            }
            return ParagraphPlan.Scan(text, start, ParagraphPlan.Tokens(text, start, "").ToArray(), names, _ => null, true)
                .SelectMany(s => joined.TryGetValue(s.Value, out var pair) ?
                    pair.Select(item => item.Shift(s.Start)) : new[] { s }).ToArray();
        }

        internal static Allocation? Match(ParagraphPlan plan, string text, int start, bool correct = true, IReadOnlyList<Anchor>? fixedSpans = null)
        {
            var source = plan.Required.ToArray();
            var output = Occurrences(plan, text, start);
            if (source.Length != output.Length) return null;
            if (fixedSpans != null)
            {
                var positions = output.ToDictionary(s => s.Start);
                foreach (var anchor in fixedSpans)
                    if (!positions.TryGetValue(anchor.TargetStart, out var span) || span.Value.Length != anchor.TargetLength ||
                        plan.Text.Substring(anchor.Start, anchor.Length) != span.Value) return null;
            }
            var required = source.GroupBy(s => s.Target).ToDictionary(g => g.Key, g => g.ToArray());
            var groups = output.GroupBy(s => s.Value).ToDictionary(g => g.Key, g => g.ToArray());
            if (required.All(g => groups.TryGetValue(g.Key, out var values) && values.Length == g.Value.Length))
            {
                var anchors = required.Where(g => g.Value.Length == 1).Select(g =>
                {
                    var input = g.Value[0];
                    var target = groups[g.Key][0];
                    return new Anchor(input.Start, input.Value.Length, target.Start, target.Value.Length);
                }).ToArray();
                return new Allocation(text, Prose(text, start, output), anchors);
            }
            if (!correct) return null;

            // A spelling group can be consumed intact or corrected in full.
            // A split between different outputs would leave the positions ambiguous.
            var quota = required.ToDictionary(g => g.Key, g => g.Value.Length);
            var originals = source.Where(s => s.Kind == SpanKind.Term)
                .GroupBy(s => s.Value, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(g => g.Key, g => g.ToArray(), StringComparer.OrdinalIgnoreCase);
            var edits = new List<(TextSpan Span, string Target)>();
            while (groups.Count > 0)
            {
                var progress = false;
                foreach (var group in groups.ToArray())
                {
                    var count = group.Value.Length;
                    var direct = quota.TryGetValue(group.Key, out var available) && available >= count;
                    var replacement = originals.TryGetValue(group.Key, out var terms) && terms.Length >= count &&
                        (fixedSpans == null || !fixedSpans.Any(a => group.Value.Any(s => s.Start == a.TargetStart))) &&
                        quota[terms[0].Target] >= count && terms[0].Target != group.Key;
                    if (direct && replacement) continue;
                    if (!direct && !replacement) return null;
                    var target = direct ? group.Key : terms![0].Target;
                    quota[target] -= count;
                    if (!direct)
                    {
                        originals[group.Key] = terms!.Skip(count).ToArray();
                        edits.AddRange(group.Value.Select(s => (s, target)));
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
            var moved = fixedSpans?.Select(a => a.Shift(0, edits.Where(e => e.Span.Start < a.TargetStart)
                .Sum(e => e.Target.Length - e.Span.Value.Length))).ToArray();
            return Match(plan, builder.ToString(), start, false, moved);
        }
    }
}
