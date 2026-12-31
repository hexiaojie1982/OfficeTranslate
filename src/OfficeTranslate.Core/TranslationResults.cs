using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Linq;
using System.Security.Cryptography;
using System.Text;

namespace OfficeTranslate.Core
{
    internal enum ParagraphKind { Clean, Warning, Failed, ModelSame, LocalSame, Skipped }

    internal readonly struct Anchor
    {
        internal Anchor(int start, int length, int targetStart, int targetLength)
        {
            Start = start;
            Length = length;
            TargetStart = targetStart;
            TargetLength = targetLength;
        }
        internal int Start { get; }
        internal int Length { get; }
        internal int TargetStart { get; }
        internal int TargetLength { get; }
        internal Anchor Shift(int source, int target) => new Anchor(Start + source, Length, TargetStart + target, TargetLength);
    }

    internal sealed class ParagraphState
    {
        internal ParagraphState(int number, string separator, string source, string text, ParagraphKind kind,
            Anchor[]? anchors = null, int echoes = 0, bool fallback = false)
        {
            Number = number;
            Separator = separator;
            Source = source;
            Text = text;
            Kind = kind;
            Anchors = Array.AsReadOnly(anchors ?? Array.Empty<Anchor>());
            Echoes = echoes;
            Fallback = fallback;
        }
        internal int Number { get; }
        internal string Separator { get; }
        internal string Source { get; }
        internal string Text { get; }
        internal ParagraphKind Kind { get; }
        internal IReadOnlyList<Anchor> Anchors { get; }
        internal int Echoes { get; }
        internal bool Fallback { get; }
        internal bool Writable => Kind == ParagraphKind.Clean || Kind == ParagraphKind.Warning;
        internal bool Review => Kind == ParagraphKind.Failed || Kind == ParagraphKind.Warning;

        internal ParagraphState Pad(string original, bool fallback)
        {
            var offset = original.Length - original.TrimStart().Length;
            var padded = original.Substring(0, offset) + Text + original.Substring(offset + Source.Length);
            return new ParagraphState(Number, Separator, original, padded, Kind,
                Anchors.Select(a => a.Shift(offset, offset)).ToArray(), Echoes, fallback);
        }

        internal static ParagraphState Merge(ParagraphPlan plan, List<ParagraphState> pieces)
        {
            if (pieces.Any(p => p.Kind == ParagraphKind.Failed))
                return plan.State(ParagraphKind.Failed, plan.Text, echoes: pieces.Sum(p => p.Echoes));
            var anchors = new List<Anchor>();
            var source = 0;
            var target = 0;
            foreach (var piece in pieces)
            {
                anchors.AddRange(piece.Anchors.Select(a => a.Shift(source, target)));
                source += piece.Source.Length;
                target += piece.Text.Length;
            }
            // A fragment boundary can disappear in the translation. Validate
            // against the original paragraph before exposing any writable state.
            var text = string.Concat(pieces.Select(p => p.Text));
            var allocation = Allocation.Match(plan, text, plan.LabelsAtStart.Sum(s => s.Length), false, anchors);
            if (allocation == null) return plan.State(ParagraphKind.Failed, plan.Text);
            var kind = pieces.Any(p => p.Review) ? ParagraphKind.Warning :
                pieces.Any(p => p.Writable) ? ParagraphKind.Clean :
                pieces.Any(p => p.Kind == ParagraphKind.ModelSame) ? ParagraphKind.ModelSame : ParagraphKind.LocalSame;
            return plan.State(kind, text, allocation.Anchors);
        }
    }

    public sealed class TranslationResult
    {
        internal TranslationResult(IEnumerable<ParagraphState> states, bool fromCache = false)
        {
            Paragraphs = Array.AsReadOnly(states.ToArray());
            FromCache = fromCache;
            Text = string.Concat(Paragraphs.Select(p => p.Separator + p.Text));
            Changed = Paragraphs.Any(p => p.Writable);
            NeedsReview = Paragraphs.Any(p => p.Review);
            Partial = Changed && Paragraphs.Any(p => p.Kind == ParagraphKind.Failed);
            SkippedNoSource = Paragraphs.All(p => p.Kind == ParagraphKind.Skipped);
            if (!fromCache)
            {
                PromptEchoReviews = Paragraphs.Sum(p => p.Echoes);
                FallbackTranslatedParagraphs = Paragraphs.Count(p => p.Fallback && p.Writable);
                FallbackReviewParagraphs = Paragraphs.Count(p => p.Fallback && p.Kind == ParagraphKind.Failed);
            }
        }

        internal IReadOnlyList<ParagraphState> Paragraphs { get; }
        internal bool Partial { get; }
        internal bool[] ChangedParagraphs => Paragraphs.Select(p => p.Writable).ToArray();

        // Both the text and the formatting use these indices into the split text.
        internal IEnumerable<int> BilingualParts()
        {
            var previous = false;
            for (var i = 0; i < Paragraphs.Count; i++)
            {
                if (!Paragraphs[i].Writable) continue;
                if (previous) yield return 2 * i - 1;
                yield return 2 * i;
                previous = true;
            }
        }
        internal (int Start, int Length, int Run)[]? Ranges { get; set; }
        internal (int Start, int Length, int Run)[]? BilingualRanges { get; set; }

        internal string BilingualText
        {
            get
            {
                if (!Changed) return string.Empty;
                return string.Concat(BilingualParts().Select(index => index % 2 == 0 ?
                    Paragraphs[index / 2].Text : Paragraphs[index / 2 + 1].Separator));
            }
        }

        public string Text { get; }
        public bool Changed { get; }
        public bool FromCache { get; }
        public bool SkippedNoSource { get; }
        public bool NeedsReview { get; }
        public int FallbackTranslatedParagraphs { get; }
        public int PromptEchoReviews { get; }
        public int FallbackReviewParagraphs { get; }

        // Adapters for injected translators and host-local skips.
        private static TranslationResult Single(string text, ParagraphKind kind, bool cached = false) =>
            new TranslationResult(new[] { new ParagraphState(0, "", text, text, kind) }, cached);
        internal static TranslationResult Translated(string text, bool needsReview = false,
            int fallbackTranslatedParagraphs = 0, int fallbackReviewParagraphs = 0, int promptEchoReviews = 0) =>
            fallbackReviewParagraphs == 0 ? Single(text, needsReview ? ParagraphKind.Warning : ParagraphKind.Clean) :
            new TranslationResult(Enumerable.Range(0, fallbackTranslatedParagraphs + fallbackReviewParagraphs)
                .Select(i => new ParagraphState(i, "", i == 0 ? text : "", i == 0 ? text : "",
                    i < fallbackTranslatedParagraphs ? ParagraphKind.Clean : ParagraphKind.Failed,
                    echoes: i == 0 ? promptEchoReviews : 0, fallback: true)));
        internal static TranslationResult Cached(string text, bool changed = true) =>
            Single(text, changed ? ParagraphKind.Clean : ParagraphKind.ModelSame, true);
        internal static TranslationResult Skipped(string text) => Single(text, ParagraphKind.Skipped);
        internal static TranslationResult Unchanged(string text, int fallbackReviewParagraphs = 0, int promptEchoReviews = 0) =>
            new TranslationResult(Enumerable.Range(0, Math.Max(1, fallbackReviewParagraphs))
                .Select(i => new ParagraphState(i, "", i == 0 ? text : "", i == 0 ? text : "",
                    ParagraphKind.Failed, echoes: i == 0 ? promptEchoReviews : 0, fallback: fallbackReviewParagraphs > 0)));
    }

    public sealed class TextBlockFailure
    {
        internal TextBlockFailure(int blockNumber, bool duringWrite, Exception error)
        { BlockNumber = blockNumber; DuringWrite = duringWrite; ErrorType = error.GetType().Name; }
        public int BlockNumber { get; }
        public bool DuringWrite { get; }
        // Exception messages can contain provider echoes of document text or secrets.
        public string ErrorType { get; }
    }

    public sealed class TranslationTaskSummary
    {
        private readonly object _recordLock = new object();
        private readonly List<string> _unplacedImageNotes = new List<string>();
        private readonly List<TextBlockFailure> _textBlockFailures = new List<TextBlockFailure>();
        public IReadOnlyList<TextBlockFailure> TextBlockFailures => _textBlockFailures.AsReadOnly();
        public void RecordTextFailure(int blockNumber, bool duringWrite, Exception error)
        {
            lock (_recordLock)
            {
                _textBlockFailures.Add(new TextBlockFailure(blockNumber, duringWrite, error));
                NeedsReview++; TextNeedsReview++;
            }
        }
        public TranslationTaskSummary(int total) => Total = total;

        public int Total { get; }
        public int Translated { get; private set; }
        public int CacheHits { get; private set; }
        public int SkippedNoSource { get; private set; }
        public int NeedsReview { get; private set; }
        public int OcrNoText { get; private set; }
        public int TextNeedsReview { get; private set; }
        public int TextUnchangedNeedsReview { get; private set; }
        public int TextTranslatedNeedsReview { get; private set; }
        public int TextPartiallyTranslated { get; private set; }
        public int FallbackTranslatedParagraphs { get; private set; }
        public int PromptEchoReviews { get; private set; }
        public int FallbackReviewParagraphs { get; private set; }
        public int ImageNeedsReview { get; private set; }
        public int OcrImages { get; private set; }
        public int OcrRawRegions { get; private set; }
        public int OcrKeptRegions { get; private set; }
        public int OcrDroppedRegions { get; private set; }
        public int OcrRegionLimitDropped { get; private set; }
        public int OcrBboxNotes { get; private set; }
        public int OcrEmptyTranslations { get; private set; }
        public IReadOnlyList<string> UnplacedImageNotes => _unplacedImageNotes.AsReadOnly();

        public void Record(TranslationResult result)
        {
            // Text workers may complete concurrently. Image recording stays
            // sequential and starts only after all text workers have drained.
            lock (_recordLock)
            {
                FallbackTranslatedParagraphs += result.FallbackTranslatedParagraphs;
                FallbackReviewParagraphs += result.FallbackReviewParagraphs;
                PromptEchoReviews += result.PromptEchoReviews;
                if (result.FromCache) CacheHits++;
                else if (result.SkippedNoSource) SkippedNoSource++;
                else if (result.NeedsReview)
                {
                    NeedsReview++; TextNeedsReview++;
                    if (result.Changed)
                    {
                        Translated++;
                        if (result.Partial) TextPartiallyTranslated++;
                        else TextTranslatedNeedsReview++;
                    }
                    else TextUnchangedNeedsReview++;
                }
                else if (result.Changed) Translated++;
            }
        }

        public void RecordSkipped() => SkippedNoSource++;

        public void RecordImage(bool recognized)
        {
            if (recognized) Translated++;
            else OcrNoText++;
        }

        public void RecordImageNeedsReview() { NeedsReview++; ImageNeedsReview++; }

        public void RecordImageRecognition(ImageRecognitionResult result)
        {
            OcrImages++;
            OcrRawRegions += result.Statistics.RawCount;
            OcrKeptRegions += result.Statistics.RetainedCount;
            OcrDroppedRegions += result.Statistics.DroppedCount;
            OcrRegionLimitDropped += result.Statistics.RegionLimitDroppedCount;
            OcrBboxNotes += result.Statistics.InvalidBboxDowngradedCount;
            OcrEmptyTranslations += result.Statistics.EmptyTranslationCount;
            if (result.RegionsTruncated) RecordImageNeedsReview();
            if (result.Regions.Count == 0) OcrNoText++;
            else if (result.Regions.Any(r => !string.IsNullOrWhiteSpace(r.Translation))) Translated++;
            // A source-only result is NOT a translated image or empty OCR.
            // Its forced side-note is counted by the normal host review path.
        }

        // Complete, recoverable text in the result window, never OCR text in
        // metadata-only diagnostic logs or silently truncated content.
        public void RecordImageNoteFailure(string ownerId, string noteText, string reason) =>
            _unplacedImageNotes.Add("图片 " + ownerId + "\r\n" + reason + "\r\n" + noteText);
    }

    internal static class TranslationSessionCache
    {
        private const int MaximumEntries = 2000;
        private static readonly ConcurrentDictionary<string, ParagraphState[]> Entries =
            new ConcurrentDictionary<string, ParagraphState[]>(StringComparer.Ordinal);
        private static readonly ConcurrentQueue<string> InsertionOrder = new ConcurrentQueue<string>();

        public static string CreateKey(TranslationSettings settings, string text)
        {
            var material = string.Join("\u001F", new[]
            {
                settings.Provider.ToString(),
                (settings.BaseUrl ?? string.Empty).TrimEnd('/').ToLowerInvariant(),
                settings.Model ?? string.Empty,
                settings.SourceLanguage ?? string.Empty,
                settings.TargetLanguage ?? string.Empty,
                settings.TranslationStyle ?? string.Empty,
                settings.CustomInstructions ?? string.Empty,
                settings.Glossary ?? string.Empty,
                settings.MaxCharactersPerChunk.ToString(),
                text ?? string.Empty
            });
            if (settings.UseFunctionParameters) material += "\u001F" + settings.TranslationParameters.CacheKey;
            return Hash(material);
        }

        public static bool TryGet(string key, out TranslationResult result)
        {
            if (Entries.TryGetValue(key, out var states))
            {
                result = new TranslationResult(states, true);
                return true;
            }
            result = null!;
            return false;
        }

        public static void TryStoreCompleted(string key, string source, TranslationResult completed,
            System.Threading.CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            var states = completed.Paragraphs;
            if (states.Any(p => p.Kind != ParagraphKind.Clean && p.Kind != ParagraphKind.ModelSame &&
                p.Kind != ParagraphKind.LocalSame && p.Kind != ParagraphKind.Skipped) ||
                !states.Any(p => p.Kind == ParagraphKind.Clean || p.Kind == ParagraphKind.ModelSame))
                return;
            var parts = TranslationClient.ParagraphSeparators.Split(source);
            if (parts.Length != 2 * states.Count - 1) return;
            for (var i = 0; i < states.Count; i++)
                if (states[i].Number != i || states[i].Source != parts[2 * i] ||
                    (i == 0 && states[i].Separator.Length != 0) ||
                    (i > 0 && states[i].Separator != parts[2 * i - 1]) ||
                    TranslationClient.ParagraphSeparators.IsMatch(states[i].Text)) return;
            token.ThrowIfCancellationRequested();
            if (!Entries.TryAdd(key, states.ToArray())) return;
            InsertionOrder.Enqueue(key);
            while (Entries.Count > MaximumEntries && InsertionOrder.TryDequeue(out var oldest))
                Entries.TryRemove(oldest, out _);
        }

        public static string Hash(string value)
        {
            using (var sha = SHA256.Create())
            {
                var bytes = sha.ComputeHash(Encoding.UTF8.GetBytes(value ?? string.Empty));
                return Convert.ToBase64String(bytes).TrimEnd('=').Replace('+', '-').Replace('/', '_');
            }
        }
    }
}
