using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Linq;
using System.Security.Cryptography;
using System.Text;

namespace OfficeTranslate.Core
{
    public sealed class TranslationResult
    {
        internal TranslationResult(string text, bool changed, bool fromCache, bool skippedNoSource, bool needsReview,
            int fallbackTranslatedParagraphs = 0, int fallbackReviewParagraphs = 0, int promptEchoReviews = 0, bool partial = false)
        {
            Partial = partial;
            Text = text;
            Changed = changed;
            FromCache = fromCache;
            SkippedNoSource = skippedNoSource;
            NeedsReview = needsReview;
            FallbackTranslatedParagraphs = fallbackTranslatedParagraphs;
            FallbackReviewParagraphs = fallbackReviewParagraphs;
            PromptEchoReviews = promptEchoReviews;
        }

        internal bool Partial { get; }
        internal TextGlossary? Glossary { get; set; }
        internal bool[]? ChangedParagraphs { get; private set; }
        internal bool CacheableSame { get; private set; }

        internal void AlignParagraphs(string source)
        {
            var original = TranslationClient.ParagraphSeparators.Split(source);
            var translated = TranslationClient.ParagraphSeparators.Split(Text);
            if (original.Length != translated.Length)
                throw new InvalidOperationException("Inconsistent translation paragraph boundaries.");
            ChangedParagraphs = original.Where((_, i) => i % 2 == 0)
                .Select((value, i) => value != translated[2 * i]).ToArray();
        }

        // Both the text and the formatting use these indices into the split text.
        internal IEnumerable<int> BilingualParts()
        {
            var previous = false;
            for (var i = 0; i < ChangedParagraphs!.Length; i++)
            {
                if (!ChangedParagraphs[i]) continue;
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
                if (ChangedParagraphs == null) return Text;
                var parts = TranslationClient.ParagraphSeparators.Split(Text);
                return string.Concat(BilingualParts().Select(index => parts[index]));
            }
        }

        internal static TranslationResult Same(string text, bool cacheable = false) =>
            new TranslationResult(text, false, false, false, false) { CacheableSame = cacheable };
        public string Text { get; }
        public bool Changed { get; }
        public bool FromCache { get; }
        public bool SkippedNoSource { get; }
        public bool NeedsReview { get; }
        public int FallbackTranslatedParagraphs { get; }
        public int PromptEchoReviews { get; }
        public int FallbackReviewParagraphs { get; }

        internal static TranslationResult Translated(string text, bool needsReview = false,
            int fallbackTranslatedParagraphs = 0, int fallbackReviewParagraphs = 0, int promptEchoReviews = 0) =>
            new TranslationResult(text, true, false, false, needsReview, fallbackTranslatedParagraphs, fallbackReviewParagraphs, promptEchoReviews, fallbackReviewParagraphs > 0);

        internal static TranslationResult Cached(string text, bool changed = true) =>
            new TranslationResult(text, changed, true, false, false);

        internal static TranslationResult Skipped(string text) =>
            new TranslationResult(text, false, false, true, false);

        internal static TranslationResult Unchanged(string text, int fallbackReviewParagraphs = 0, int promptEchoReviews = 0) =>
            new TranslationResult(text, false, false, false, true, 0, fallbackReviewParagraphs, promptEchoReviews, fallbackReviewParagraphs > 0);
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
        private static readonly ConcurrentDictionary<string, string> Entries =
            new ConcurrentDictionary<string, string>(StringComparer.Ordinal);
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

        public static bool TryGet(string key, out string translated) => Entries.TryGetValue(key, out translated);

        public static void Store(string key, string translated)
        {
            if (!Entries.TryAdd(key, translated))
            {
                Entries[key] = translated;
                return;
            }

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
