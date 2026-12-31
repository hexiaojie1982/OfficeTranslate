using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace OfficeTranslate.Core
{
    internal sealed class TextGlossary
    {
        private readonly Dictionary<string, string> _targets = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        internal IEnumerable<string> Sources => _targets.Keys;
        private static readonly Regex Separator = new Regex(@"=>|->|→|[=＝\t:：,，]");

        public TextGlossary(string entries)
        {
            foreach (var line in TranslationClient.ParagraphSeparators.Split(entries ?? string.Empty))
            {
                var row = line.Trim().TrimStart('\uFEFF').Trim();
                var separator = Separator.Match(row);
                if (!separator.Success) continue;
                var source = row.Substring(0, separator.Index).Trim();
                var target = row.Substring(separator.Index + separator.Length).Trim();
                // Pasted tables must have exactly two columns. Never guess a
                // direction from a language tag or reverse a user's mapping.
                if (separator.Value == "\t" && target.Contains("\t") ||
                    (separator.Value == "," || separator.Value == "，") && target.IndexOfAny(new[] { ',', '，' }) >= 0)
                    continue;
                if ((source.Equals("source", StringComparison.OrdinalIgnoreCase) &&
                     target.Equals("target", StringComparison.OrdinalIgnoreCase)) ||
                    (source == "原词" && target == "译名")) continue;
                if (source.Length > 0 && target.Length > 0)
                    _targets[source] = target;
            }
        }

        public string? TargetFor(string source) =>
            _targets.TryGetValue(source, out var target) ? target : null;

        public Dictionary<int, (int Length, string Target)>? MatchTerms(string text)
        {
            var matches = new ParagraphPlan(text, "", this).Terms;
            return matches.Count == 0 ? null : matches;
        }
    }
}
