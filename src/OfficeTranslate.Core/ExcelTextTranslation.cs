using System;
using System.Collections.Generic;
using System.Runtime.ExceptionServices;
using System.Threading;
using System.Threading.Tasks;

namespace OfficeTranslate.Core
{
    // Capture and write run on the Office STA, within the bounded cell window.
    internal sealed class ExcelTextTarget
    {
        private readonly Action<string, bool> _write;
        public ExcelTextTarget(string text, Action<string, bool> write, Func<FormattedText>? capture = null, HeaderPosition header = default)
        {
            Text = text;
            Header = header;
            _write = write;
            Capture = capture ?? (() => new FormattedText(text));
        }
        public Func<FormattedText> Capture { get; }
        public string Text { get; }
        public HeaderPosition Header { get; }
        public void Write(string value, bool bilingual) => _write(value, bilingual);
    }

    internal static class ExcelTextTranslation
    {
        internal static async Task RunAsync(IReadOnlyList<ExcelTextTarget> targets,
            TranslationSettings settings, TranslationTaskSummary summary,
            Func<string, CancellationToken, Task<TranslationResult>> translate,
            CancellationToken token, Action<string> progress, OfficeUiDispatcher ui,
            TranslationClient.ContextTranslator? context = null)
        {
            settings.ValidateParallelCells();
            var completed = 0;
            ExceptionDispatchInfo? failure = null;
            using (var stop = CancellationTokenSource.CreateLinkedTokenSource(token))
            using (var slots = new SemaphoreSlim(settings.MaxParallelCells, settings.MaxParallelCells))
            {
                var pending = new List<Task>();
                var workToken = stop.Token;
                async Task TranslateGroupAsync(int start, int count)
                {
                    try
                    {
                        workToken.ThrowIfCancellationRequested();
                        var contents = await ui.InvokeAsync(() =>
                        {
                            var captured = new FormattedText[count];
                            for (var i = 0; i < count; i++)
                            {
                                workToken.ThrowIfCancellationRequested();
                                captured[i] = targets[start + i].Capture();
                            }
                            return captured;
                        }).ConfigureAwait(false);
                        TranslationResult[] results;
                        if (count > 1 && Array.TrueForAll(contents, c => c.MergeableText != null))
                            results = await context!.TranslateGroupAsync(Array.ConvertAll(contents, c => c.Text), workToken)
                                .ConfigureAwait(false);
                        else
                        {
                            results = new TranslationResult[count];
                            for (var i = 0; i < count; i++)
                                results[i] = await contents[i].TranslateAsync(translate, workToken, context).ConfigureAwait(false);
                        }
                        await ui.InvokeAsync(() =>
                        {
                            for (var i = 0; i < count; i++)
                            {
                                workToken.ThrowIfCancellationRequested();
                                var target = targets[start + i];
                                var content = contents[i];
                                var result = results[i];
                                if (result.Changed)
                                {
                                    var translated = (settings.BilingualMode ? result.BilingualText : result.Text).TrimEnd('\r', '\n');
                                    var prefix = settings.BilingualMode ? target.Text + Environment.NewLine : "";
                                    target.Write(prefix + translated, settings.BilingualMode);
                                    content.Apply(result, translated.Length, prefix.Length);
                                }
                                summary.Record(result);
                                // Increment and report on the same UI queue so progress never regresses.
                                var current = Interlocked.Increment(ref completed);
                                progress($"OfficeTranslate：已完成 {current}/{summary.Total}");
                            }
                        }).ConfigureAwait(false);
                    }
                    catch (Exception ex)
                    {
                        // Retain the original failure, not a sibling's induced cancellation.
                        Interlocked.CompareExchange(ref failure, ExceptionDispatchInfo.Capture(ex), null);
                        stop.Cancel();
                    }
                    finally { slots.Release(); }
                }

                try
                {
                    if (targets.Count > 0)
                        await ui.InvokeAsync(() =>
                        {
                            workToken.ThrowIfCancellationRequested();
                            progress($"OfficeTranslate：正在翻译（已完成 0/{summary.Total}）");
                        }).ConfigureAwait(false);
                    for (var start = 0; start < targets.Count;)
                    {
                        await slots.WaitAsync(workToken).ConfigureAwait(false);
                        // Retain only in-flight tasks, even for very large worksheets.
                        pending.RemoveAll(task => task.IsCompleted);
                        var count = context?.GroupSize(start, targets.Count, i => targets[i].Text,
                            i => targets[i].Header.Follows(targets[i - 1].Header)) ?? 1;
                        pending.Add(TranslateGroupAsync(start, count));
                        start += count;
                    }
                }
                catch (OperationCanceledException) when (workToken.IsCancellationRequested) { }
                finally
                {
                    // Do not dispose the semaphore/client or expose Summary while workers can write.
                    await Task.WhenAll(pending).ConfigureAwait(false);
                }
                failure?.Throw();
                token.ThrowIfCancellationRequested();
            }
        }
    }
}
