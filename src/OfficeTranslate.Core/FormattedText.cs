using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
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
            if (result.Changed && _runs.Count > 0)
            {
                result.Ranges = SplitRuns(result, context, false);
                if (result.ChangedParagraphs != null && result.ChangedParagraphs.Any(changed => !changed))
                    result.BilingualRanges = SplitRuns(result, context, true);
            }
            return result;
        }

        private (int Start, int Length, int Run)[] SplitRuns(TranslationResult result,
            TranslationClient.ContextTranslator? context, bool bilingual)
        {
            var source = TranslationClient.ParagraphSeparators.Split(Text);
            var target = TranslationClient.ParagraphSeparators.Split(result.Text);
            if (source.Length != target.Length)
            {
                source = new[] { Text };
                target = new[] { result.Text };
            }
            var ranges = new List<(int Start, int Length, int Run)>();
            var sourceStart = 0;
            var targetStart = 0;
            for (var i = 0; i < source.Length; i++)
            {
                var include = !bilingual || (i % 2 == 0 ? result.ChangedParagraphs![i / 2] :
                    targetStart > 0 && result.ChangedParagraphs![(i + 1) / 2]);
                if (include)
                {
                    var terms = context == null ? result.Glossary?.MatchTerms(source[i]) : context.MatchTerms(source[i]);
                    MapParagraph(source[i], target[i], sourceStart, targetStart, terms, ranges);
                    targetStart += target[i].Length;
                }
                sourceStart += source[i].Length;
            }
            return ranges.ToArray();
        }

        private void MapParagraph(string source, string target, int sourceStart, int targetStart,
            Dictionary<int, (int Length, string Target)>? terms, List<(int Start, int Length, int Run)> ranges)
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

                var anchors = new List<(int Start, int Length, string Value)>();
                if (terms != null)
                    anchors.AddRange(terms.Select(t => (t.Key, t.Value.Length, t.Value.Target)));
                foreach (Match literal in TranslationClient.Literals.Matches(source))
                    anchors.Add((literal.Index, literal.Length, literal.Value));

                foreach (var anchor in anchors.OrderByDescending(a => a.Length + a.Value.Length))
                {
                    var name = source.Substring(anchor.Start, anchor.Length);
                    var found = Regex.Matches(target, TextGlossary.Pattern(anchor.Value));
                    if (found.Count != 1 || Regex.Matches(source, TextGlossary.Pattern(name),
                        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant).Count != 1) continue;
                    var left = Enumerable.Range(0, from.Length).Where(i =>
                        from[i] >= anchor.Start && from[i] < anchor.Start + anchor.Length).ToArray();
                    var right = Enumerable.Range(0, to.Length).Where(i =>
                        to[i] >= found[0].Index && to[i] < found[0].Index + found[0].Length).ToArray();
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
            var changed = results.Any(r => r.Changed);
            var review = results.Any(r => r.NeedsReview);
            return new TranslationResult(text, changed,
                changed && !review && results.Where(r => r.Changed).All(r => r.FromCache),
                results.All(r => r.SkippedNoSource), review,
                results.Sum(r => r.FallbackTranslatedParagraphs),
                results.Sum(r => r.FallbackReviewParagraphs),
                results.Sum(r => r.PromptEchoReviews),
                changed && results.Any(r => r.Partial || !r.Changed && r.NeedsReview));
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
