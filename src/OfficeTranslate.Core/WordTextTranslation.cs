using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;

namespace OfficeTranslate.Core
{
    internal readonly struct HeaderPosition
    {
        private readonly object _region;
        private readonly int _column;

        internal HeaderPosition(object region, int column)
        {
            _region = region;
            _column = column;
        }

        internal bool Follows(HeaderPosition previous) =>
            _region != null && Equals(_region, previous._region) && _column == previous._column + 1;
    }

    // Text is a snapshot; the write delegate is invoked only on the Office STA.
    internal sealed class WordTextTarget
    {
        public WordTextTarget(string text, Action<string> write)
            : this(new FormattedText(text), result => write(result.Text.TrimEnd('\r', '\a'))) { }
        public WordTextTarget(FormattedText content, Action<TranslationResult> write, HeaderPosition header = default)
        { Content = content; Write = write; Header = header; }
        public HeaderPosition Header { get; }
        public FormattedText Content { get; }
        public Action<TranslationResult> Write { get; }
    }

    internal static class WordTextTranslation
    {
        internal static async Task RunAsync(IReadOnlyList<WordTextTarget> targets,
            TranslationSettings settings, TranslationTaskSummary summary, int imageCount,
            Func<string, CancellationToken, Task<TranslationResult>> translate,
            CancellationToken token, Action<string> progress, OfficeUiDispatcher ui,
            Func<string, int, int, string> formatProgress, TranslationClient.ContextTranslator? context = null)
        {
            settings.ValidateParallelTextBlocks();
            // A bounded rolling window limits both requests and buffered results.
            // Only this consumer commits, in source order. No worker touches COM.
            var pending = new Queue<Task<Outcome[]>>();
            var next = 0;
            using (var stop = CancellationTokenSource.CreateLinkedTokenSource(token))
            {
                var workToken = stop.Token;
                async Task<Outcome[]> StartAsync(int index, int count)
                {
                    workToken.ThrowIfCancellationRequested();
                    await ui.InvokeAsync(() =>
                    {
                        workToken.ThrowIfCancellationRequested();
                        for (var i = 0; i < count; i++)
                            progress(formatProgress("TextTranslating", imageCount + index + i + 1, summary.Total));
                    }).ConfigureAwait(false);
                    workToken.ThrowIfCancellationRequested();
                    try
                    {
                        if (count > 1)
                        {
                            var texts = targets.Skip(index).Take(count).Select(t => t.Content.Text).ToArray();
                            var results = await context!.TranslateGroupAsync(texts, workToken).ConfigureAwait(false);
                            return results.Select(result => new Outcome(result, null)).ToArray();
                        }
                        var text = targets[index].Content.Text;
                        var hasText = false;
                        foreach (var c in text) if (char.IsLetterOrDigit(c)) { hasText = true; break; }
                        var result = hasText
                            ? await targets[index].Content.TranslateAsync(translate, workToken, context).ConfigureAwait(false)
                            : TranslationResult.Skipped(text);
                        workToken.ThrowIfCancellationRequested();
                        return new[] { new Outcome(result, null) };
                    }
                    catch (OperationCanceledException) when (workToken.IsCancellationRequested) { throw; }
                    catch (Exception ex) { return Enumerable.Repeat(new Outcome(null, ex), count).ToArray(); }
                }

                try
                {
                    var index = 0;
                    while (index < targets.Count)
                    {
                        token.ThrowIfCancellationRequested();
                        while (next < targets.Count && pending.Count < settings.MaxParallelTextBlocks)
                        {
                            var count = context?.GroupSize(next, targets.Count, i => targets[i].Content.MergeableText,
                                i => targets[i].Header.Follows(targets[i - 1].Header)) ?? 1;
                            pending.Enqueue(StartAsync(next, count));
                            next += count;
                        }
                        // Keep the head in the queue until consumed so finally drains it too.
                        var outcomes = await pending.Peek().ConfigureAwait(false);
                        foreach (var outcome in outcomes)
                        {
                            var currentIndex = index++;
                            await ui.InvokeAsync(() =>
                            {
                                token.ThrowIfCancellationRequested();
                                if (outcome.Error != null)
                                    summary.RecordTextFailure(currentIndex + 1, false, outcome.Error);
                                else
                                {
                                    var result = outcome.Result!;
                                    if (result.Changed)
                                    {
                                        progress(formatProgress("TextWriting", currentIndex + 1, targets.Count));
                                        // A progress subscriber can cancel synchronously too.
                                        token.ThrowIfCancellationRequested();
                                        try { targets[currentIndex].Write(result); }
                                        catch (Exception ex) when (!(ex is OperationCanceledException && token.IsCancellationRequested))
                                        {
                                            summary.RecordTextFailure(currentIndex + 1, true, ex);
                                            progress(formatProgress("TextCompleted", imageCount + currentIndex + 1, summary.Total));
                                            return;
                                        }
                                    }
                                    // Record only after the entire write has committed, even if
                                    // cancellation arrives during that synchronous commit.
                                    summary.Record(result);
                                }
                                progress(formatProgress("TextCompleted", imageCount + currentIndex + 1, summary.Total));
                            }).ConfigureAwait(false);
                        }
                        _ = pending.Dequeue(); // Already awaited and committed above.
                    }
                    token.ThrowIfCancellationRequested();
                }
                finally
                {
                    stop.Cancel();
                    // Observe every worker before disposing the client / exposing Summary.
                    // Worker faults here are induced cancellation or a callback failure;
                    // the original exception from the consumer is preserved.
                    try { await Task.WhenAll(pending).ConfigureAwait(false); }
                    // Every task is consumed on success. If any remain here, the
                    // consumer already failed/canceled; secondary worker/callback
                    // errors must not replace that original exception.
                    catch (Exception) { }
                }
            }
        }

        private sealed class Outcome
        {
            public Outcome(TranslationResult? result, Exception? error) { Result = result; Error = error; }
            public TranslationResult? Result { get; }
            public Exception? Error { get; }
        }
    }
}
