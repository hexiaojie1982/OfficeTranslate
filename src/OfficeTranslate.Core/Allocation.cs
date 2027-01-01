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
            var quotas = required.GroupBy(s => s.Target).ToDictionary(g => g.Key, g => g.Count());
            // A complete list has a fixed item count. Parse the entire candidate
            // including spaced separators before a greedy token can hide a path.
            if (separators == required.Length - 1 &&
                !Prose(plan.Text, plan.LabelsAtStart.Sum(s => s.Length), required).Any(char.IsLetterOrDigit))
            {
                var list = SplitList(text, start, quotas, separators, true);
                if (list != null) return list;
                // Preserve the ordinary one-pass correction path for source
                // spellings. Never fall back to a greedy target-only parse.
                if (!spans.Any(s => !quotas.ContainsKey(s.Value) && required.Any(r =>
                    r.Kind == SpanKind.Term && string.Equals(r.Value, s.Value, StringComparison.OrdinalIgnoreCase))))
                    return Array.Empty<TextSpan>();
                return spans;
            }

            var output = spans.ToList();
            foreach (var span in spans)
                if (quotas.ContainsKey(span.Value)) quotas[span.Value]--;

            foreach (var token in tokens)
            {
                if (!token.Value.Contains("/") || names.Contains(token.Value) ||
                    output.Any(s => s.Start < token.End && s.End > token.Start &&
                        (s.Start != token.Start || s.End != token.End))) continue;
                var parts = SplitList(token.Value, 0, quotas, separators, false);
                if (parts == null) continue;
                output.RemoveAll(s => s.Start == token.Start);
                output.AddRange(parts.Select(s => s.Shift(token.Start)));
                foreach (var part in parts) quotas[part.Value]--;
                separators -= parts.Length - 1;
            }
            return output.OrderBy(s => s.Start).ToArray();
        }

        private sealed class ListPath
        {
            internal ListPath(int[] remaining, int count, int length, ListPath? previous = null, TextSpan? item = null)
            {
                Remaining = remaining;
                Count = count;
                Length = length;
                Previous = previous;
                Item = item;
            }

            internal int[] Remaining { get; }
            internal int Count { get; }
            internal int Length { get; }
            internal ListPath? Previous { get; }
            internal TextSpan? Item { get; }
            internal int Ways { get; set; } = 1;
        }

        private static TextSpan[]? SplitList(string text, int start, Dictionary<string, int> quotas,
            int separators, bool complete)
        {
            var end = text.TrimEnd().Length;
            while (start < end && char.IsWhiteSpace(text[start])) start++;
            if (start == end) return null;
            var names = quotas.Keys.Where(name => quotas[name] > 0).ToArray();
            var byFirst = Enumerable.Range(0, names.Length).ToLookup(i => names[i][0]);
            var counts = names.Select(name => quotas[name]).ToArray();
            var requiredLength = names.Select((name, i) => name.Length * counts[i]).Sum();
            var slots = separators + 1;
            if (complete && counts.Sum() != slots) return null;

            // A slash which no available spelling can cover is a mandatory
            // separator. Count those in each suffix before exploring paths.
            var covered = new bool[end];
            for (var pos = start; pos < end; pos++)
                foreach (var i in byFirst[text[pos]])
                {
                    var name = names[i];
                    if (pos + name.Length > end || string.CompareOrdinal(text, pos, name, 0, name.Length) != 0)
                        continue;
                    for (var j = 0; j < name.Length; j++)
                        if (name[j] == '/') covered[pos + j] = true;
                }
            var forced = new int[end + 1];
            for (var pos = end - 1; pos >= start; pos--)
                forced[pos] = forced[pos + 1] + (text[pos] == '/' && !covered[pos] ? 1 : 0);

            // Process positions in increasing order. All paths to a state
            // have arrived before it is expanded. Keep only one predecessor
            // and saturate the number of parses at two.
            var states = new Dictionary<string, ListPath>[end];
            states[start] = new Dictionary<string, ListPath> { [""] = new ListPath(counts, slots, requiredLength) };
            ListPath? solution = null;
            for (var pos = start; pos < end; pos++)
            {
                if (states[pos] == null) continue;
                foreach (var path in states[pos].Values)
                {
                    if (forced[pos] >= path.Count || complete && end - pos < path.Length + path.Count - 1) continue;
                    foreach (var i in byFirst[text[pos]])
                    {
                        var name = names[i];
                        var next = pos + name.Length;
                        if (path.Remaining[i] == 0 || next > end ||
                            string.CompareOrdinal(text, pos, name, 0, name.Length) != 0) continue;
                        while (next < end && char.IsWhiteSpace(text[next])) next++;
                        var item = new TextSpan(pos, name, SpanKind.Term);
                        if (next == end)
                        {
                            if (path.Previous == null || complete && path.Count != 1) continue;
                            if (solution != null || path.Ways > 1) return null;
                            solution = new ListPath(path.Remaining, 0, 0, path, item);
                            continue;
                        }
                        if (path.Count <= 1 || text[next++] != '/') continue;
                        while (next < end && char.IsWhiteSpace(text[next])) next++;
                        if (next == end) continue;
                        var remaining = (int[])path.Remaining.Clone();
                        remaining[i]--;
                        var key = string.Join(",", remaining);
                        var bucket = states[next] ?? (states[next] = new Dictionary<string, ListPath>());
                        if (bucket.TryGetValue(key, out var existing)) existing.Ways = 2;
                        else bucket.Add(key, new ListPath(remaining, path.Count - 1, path.Length - name.Length,
                            path, item) { Ways = path.Ways });
                    }
                }
                states[pos] = null!;
            }
            if (solution == null) return null;
            var result = new List<TextSpan>();
            for (var path = solution; path.Item != null; path = path.Previous!) result.Add(path.Item);
            result.Reverse();
            return result.ToArray();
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
            // The complete allocation, including fixed positions, must
            // conserve the multiset for each literal pair and its parent.
            var originalSpans = source;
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
                if (plan.Text.Contains("⟦") || text.Contains("⟦"))
                {
                    var from = ProtectedTranslationText.Owners(plan.Text, originalSpans);
                    var to = ProtectedTranslationText.Owners(text, all);
                    var counts = originalSpans.Select((s, i) => (Owner: from[i], Value: s.Target))
                        .GroupBy(k => k).ToDictionary(g => g.Key, g => g.Count());
                    foreach (var key in all.Select((s, i) => (Owner: to[i], s.Value)))
                    {
                        if (!counts.TryGetValue(key, out var count) || count == 0) return null;
                        counts[key]--;
                    }
                }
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
