using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;

namespace OfficeTranslate.Core
{
    // Capture on the Office STA. Workers only read strings and boundaries.
    // The callbacks are used on the STA after the entire translation succeeds.
    internal sealed class FormattedText
    {
        private readonly List<(int End, Action<int, int> Apply)> _runs =
            new List<(int, Action<int, int>)>();

        public FormattedText(string text) => Text = text;
        public string Text { get; }
        internal string? MergeableText => _runs.Count <= 1 ? Text : null;

        public void AddRun(int end, Action<int, int> apply)
        {
            var start = _runs.Count == 0 ? 0 : _runs[_runs.Count - 1].End;
            if (end <= start || end > Text.Length ||
                (end < Text.Length && char.IsSurrogatePair(Text, end - 1)))
                throw new InvalidOperationException("Invalid character formatting boundary.");
            _runs.Add((end, apply));
        }

        public async Task<TranslationResult> TranslateAsync(
            Func<string, CancellationToken, Task<TranslationResult>> translate, CancellationToken token,
            TranslationClient.ContextTranslator? context = null)
        {
            if (_runs.Count != 0 && _runs[_runs.Count - 1].End != Text.Length)
                throw new InvalidOperationException("Incomplete character formatting.");
            var result = await (context == null ? translate(Text, token) :
                context.TranslateTextAsync(Text, token)).ConfigureAwait(false);
            if (result.Changed && string.IsNullOrWhiteSpace(result.Text))
                return TranslationResult.Unchanged(Text);
            if (result.Changed && result.Paragraphs.Count == 1 && result.Paragraphs[0].Source != Text)
            {
                // Injected translators supply only text. Bind any unambiguous
                // literal positions through the same allocator as model replies.
                var plan = new ParagraphPlan(Text, "", new TextGlossary(""));
                var allocation = TranslationClient.ParagraphSeparators.IsMatch(Text) || TranslationClient.ParagraphSeparators.IsMatch(result.Text)
                    ? null : Allocation.Match(plan, result.Text, 0, false);
                result = new TranslationResult(new[] { plan.State(result.Paragraphs[0].Kind, result.Text, allocation?.Anchors) },
                    result.FromCache);
            }
            if (result.Changed && _runs.Count > 0)
            {
                result.Ranges = SplitRuns(result, false);
                if (result.Paragraphs.Any(p => !p.Writable))
                    result.BilingualRanges = SplitRuns(result, true);
            }
            return result;
        }

        private (int Start, int Length, int Run)[] SplitRuns(TranslationResult result,
            bool bilingual)
        {
            var ranges = new List<(int Start, int Length, int Run)>();
            var sourceStart = 0;
            var targetStart = 0;
            var selected = bilingual ? new HashSet<int>(result.BilingualParts()) : null;
            for (var i = 0; i < result.Paragraphs.Count; i++)
            {
                var state = result.Paragraphs[i];
                if (i > 0 && (selected == null || selected.Contains(2 * i - 1)))
                {
                    MapParagraph(state.Separator, state.Separator, sourceStart, targetStart, Array.Empty<Anchor>(), ranges);
                    targetStart += state.Separator.Length;
                }
                sourceStart += state.Separator.Length;
                if (selected == null || selected.Contains(2 * i))
                {
                    MapParagraph(state.Source, state.Text, sourceStart, targetStart, state.Anchors, ranges);
                    targetStart += state.Text.Length;
                }
                sourceStart += state.Source.Length;
            }
            return ranges.ToArray();
        }

        private void MapParagraph(string source, string target, int sourceStart, int targetStart,
            IReadOnlyList<Anchor> anchors, List<(int Start, int Length, int Run)> ranges)
        {
            var from = StringInfo.ParseCombiningCharacters(source);
            var to = StringInfo.ParseCombiningCharacters(target);
            var styles = new int[from.Length];
            var run = _runs.FindIndex(r => r.End > sourceStart);
            for (var i = 0; i < from.Length; i++)
            {
                while (_runs[run].End <= sourceStart + from[i]) run++;
                styles[i] = run;
            }
            var mapped = Enumerable.Repeat(-1, to.Length).ToArray();
            if (source == target) mapped = styles;
            else
            {
                var used = new bool[from.Length];
                void Project(int[] left, int[] right)
                {
                    if (left.Length == 0) return;
                    var previous = 0;
                    for (var i = 0; i < left.Length; i++)
                    {
                        var end = (int)Math.Round((i + 1d) * right.Length / left.Length);
                        while (previous < end) mapped[right[previous++]] = styles[left[i]];
                    }
                }

                foreach (var anchor in anchors)
                {
                    var left = Enumerable.Range(0, from.Length).Where(i =>
                        from[i] >= anchor.Start && from[i] < anchor.Start + anchor.Length).ToArray();
                    var right = Enumerable.Range(0, to.Length).Where(i =>
                        to[i] >= anchor.TargetStart && to[i] < anchor.TargetStart + anchor.TargetLength).ToArray();
                    if (left.Any(i => used[i]) || right.Any(i => mapped[i] >= 0)) continue;
                    Project(left, right);
                    foreach (var i in left) used[i] = true;
                }
                Project(Enumerable.Range(0, from.Length).Where(i => !used[i]).ToArray(),
                    Enumerable.Range(0, to.Length).Where(i => mapped[i] < 0).ToArray());
                for (var i = 0; i < mapped.Length; i++)
                {
                    if (mapped[i] >= 0) continue;
                    var next = i;
                    while (next < mapped.Length && mapped[next] < 0) next++;
                    var left = i > 0 ? mapped[i - 1] : next < mapped.Length ? mapped[next] : run;
                    for (var j = i; j < next; j++)
                        mapped[j] = next == mapped.Length || j - i + 1 <= next - j ? left : mapped[next];
                    i = next - 1;
                }
            }
            for (var i = 0; i < to.Length;)
            {
                var start = i++;
                while (i < to.Length && mapped[i] == mapped[start]) i++;
                var offset = targetStart + to[start];
                var length = (i == to.Length ? target.Length : to[i]) - to[start];
                if (ranges.Count > 0 && ranges.Last().Run == mapped[start])
                {
                    var previous = ranges.Last();
                    ranges[ranges.Count - 1] = (previous.Start, previous.Length + length, previous.Run);
                }
                else ranges.Add((offset, length, mapped[start]));
            }
        }

        internal static TranslationResult Combine(string text, List<TranslationResult> results)
        {
            var parts = TranslationClient.ParagraphSeparators.Split(text);
            var states = results.SelectMany(r => r.Paragraphs).Select((p, i) =>
                new ParagraphState(i, i == 0 ? "" : parts[2 * i - 1], p.Source, p.Text, p.Kind,
                    p.Anchors.ToArray(), p.Echoes, p.Fallback)).ToArray();
            var result = new TranslationResult(states, results.All(r => r.FromCache));
            if (result.Text != text) throw new InvalidOperationException("Inconsistent translation paragraph boundaries.");
            return result;
        }

        public void Apply(TranslationResult result, int length, int offset = 0, bool restoreSource = true)
        {
            if (!result.Changed || _runs.Count == 0) return;
            if (offset > 0 && restoreSource)
            {
                var start = 0;
                foreach (var run in _runs)
                {
                    run.Apply(start, run.End - start);
                    start = run.End;
                }
            }
            var ranges = offset > 0 ? result.BilingualRanges ?? result.Ranges : result.Ranges;
            if (ranges == null)
            {
                if (length > 0) _runs[0].Apply(offset, length);
                return;
            }
            foreach (var range in ranges)
            {
                var count = Math.Min(length - range.Start, range.Length);
                if (count > 0) _runs[range.Run].Apply(offset + range.Start, count);
            }
        }
    }
}
