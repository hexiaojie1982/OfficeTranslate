using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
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

        public void AddRun(int end, Action<int, int> apply)
        {
            var start = _runs.Count == 0 ? 0 : _runs[_runs.Count - 1].End;
            if (end <= start || end > Text.Length ||
                (end < Text.Length && char.IsSurrogatePair(Text, end - 1)))
                throw new InvalidOperationException("Invalid character formatting boundary.");
            _runs.Add((end, apply));
        }

        public async Task<TranslationResult> TranslateAsync(
            Func<string, CancellationToken, Task<TranslationResult>> translate, CancellationToken token)
        {
            if (_runs.Count != 0 && _runs[_runs.Count - 1].End != Text.Length)
                throw new InvalidOperationException("Incomplete character formatting.");
            if (_runs.Count <= 1) return await translate(Text, token).ConfigureAwait(false);

            var output = new StringBuilder();
            var ends = new int[_runs.Count];
            var results = new List<TranslationResult>();
            var start = 0;
            for (var i = 0; i < _runs.Count; i++)
            {
                token.ThrowIfCancellationRequested();
                var end = _runs[i].End;
                var source = Text.Substring(start, end - start);
                // Keep layout outside the model request, including spaces at style changes.
                var core = source.Trim();
                if (core.Length == 0) output.Append(source);
                else
                {
                    var result = await translate(core, token).ConfigureAwait(false);
                    if (result.Changed && string.IsNullOrWhiteSpace(result.Text))
                        result = TranslationResult.Unchanged(core);
                    results.Add(result);
                    var leading = source.Length - source.TrimStart().Length;
                    output.Append(source, 0, leading);
                    output.Append(result.Changed ? result.Text.Trim() : core);
                    var trailing = leading + core.Length;
                    output.Append(source, trailing, source.Length - trailing);
                }
                ends[i] = output.Length;
                start = end;
            }

            var changed = results.Any(r => r.Changed);
            var review = results.Any(r => r.NeedsReview);
            return new TranslationResult(output.ToString(), changed,
                changed && !review && results.Where(r => r.Changed).All(r => r.FromCache),
                results.All(r => r.SkippedNoSource), review,
                results.Sum(r => r.FallbackTranslatedParagraphs),
                results.Sum(r => r.FallbackReviewParagraphs),
                results.Sum(r => r.PromptEchoReviews), ends);
        }

        // The host can trim terminal paragraph marks or prepend the original.
        // Only the final boundary is clipped, never redistributed by length.
        public void Apply(TranslationResult result, int length, int offset = 0)
        {
            // Replacing a whole cell or shape also resets the bilingual original.
            if (offset > 0 && result.RunEnds != null)
            {
                var sourceStart = 0;
                foreach (var run in _runs)
                {
                    run.Apply(sourceStart, run.End - sourceStart);
                    sourceStart = run.End;
                }
            }

            var start = 0;
            for (var i = 0; i < _runs.Count && start < length; i++)
            {
                var end = Math.Min(length, result.RunEnds?[i] ?? length);
                if (end > start) _runs[i].Apply(offset + start, end - start);
                start = end;
            }
        }
    }
}
