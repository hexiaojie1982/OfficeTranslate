using System;
using System.Collections.Generic;
using System.Globalization;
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
            if (_runs.Count <= 1)
                return await TranslateTextAsync(Text).ConfigureAwait(false);

            Task<TranslationResult> TranslateTextAsync(string text) =>
                context == null ? translate(text, token) : context.TranslateTextAsync(text, token);

            var pieces = SplitRuns(context);
            var cores = pieces.Select(p => p.Local == null ? p.Source.Trim() : string.Empty).ToArray();

            var output = new StringBuilder();
            var ends = new int[_runs.Count];
            var results = new List<TranslationResult>();
            TranslationResult[] group = Array.Empty<TranslationResult>();
            var groupStart = 0;
            for (var i = 0; i < pieces.Count; i++)
            {
                token.ThrowIfCancellationRequested();
                var piece = pieces[i];
                var source = piece.Source;
                // Keep layout outside the model request, including spaces at style changes.
                var core = cores[i];
                if (piece.Local != null)
                {
                    output.Append(piece.Local);
                    results.Add(TranslationResult.Translated(piece.Local));
                }
                else if (core.Length == 0) output.Append(source);
                else
                {
                    if (i >= groupStart + group.Length)
                    {
                        groupStart = i;
                        var count = context?.GroupSize(i, cores.Length, index => cores[index]) ?? 1;
                        group = count == 1
                            ? new[] { await TranslateTextAsync(core).ConfigureAwait(false) }
                            : await context!.TranslateGroupAsync(cores.Skip(i).Take(count).ToArray(), token).ConfigureAwait(false);
                    }
                    var result = group[i - groupStart];
                    if (result.Changed && string.IsNullOrWhiteSpace(result.Text))
                        result = TranslationResult.Unchanged(core);
                    results.Add(result);
                    var leading = source.Length - source.TrimStart().Length;
                    output.Append(source, 0, leading);
                    output.Append(result.Changed ? result.Text.Trim() : core);
                    var trailing = leading + core.Length;
                    output.Append(source, trailing, source.Length - trailing);
                }
                ends[piece.Run] = output.Length;
            }

            return Combine(output.ToString(), results, ends);
        }

        // Match before cutting at style boundaries. Only terms spanning a
        // boundary need special handling. Keep ordinary runs on the normal path.
        private List<(int Run, string Source, string? Local)> SplitRuns(TranslationClient.ContextTranslator? context)
        {
            var pieces = new List<(int Run, string Source, string? Local)>();
            var matches = context?.MatchTerms(Text);
            var run = 0;
            var position = 0;
            void AddUntil(int end, string? target = null)
            {
                var start = position;
                var elements = target == null ? null : StringInfo.ParseCombiningCharacters(target);
                var previous = 0;
                while (position < end)
                {
                    var next = Math.Min(end, _runs[run].End);
                    string? local = null;
                    if (target != null && elements != null)
                    {
                        // Project each style onto the same fraction of the
                        // replacement, without cutting a Unicode text element.
                        var index = (int)Math.Round((double)(next - start) * elements.Length / (end - start));
                        var boundary = index == elements.Length ? target.Length : elements[index];
                        local = target.Substring(previous, boundary - previous);
                        previous = boundary;
                    }
                    pieces.Add((run, Text.Substring(position, next - position), local));
                    position = next;
                    if (position == _runs[run].End) run++;
                }
            }

            if (matches != null)
            {
                foreach (var match in matches.OrderBy(m => m.Key))
                {
                    var end = match.Key + match.Value.Length;
                    var containingRun = run;
                    while (_runs[containingRun].End <= match.Key) containingRun++;
                    if (end <= _runs[containingRun].End) continue;
                    AddUntil(match.Key);
                    AddUntil(end, match.Value.Target);
                }
            }
            AddUntil(Text.Length);
            return pieces;
        }

        internal static TranslationResult Combine(string text, List<TranslationResult> results, int[]? ends = null)
        {
            var changed = results.Any(r => r.Changed);
            var review = results.Any(r => r.NeedsReview);
            return new TranslationResult(text, changed,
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
