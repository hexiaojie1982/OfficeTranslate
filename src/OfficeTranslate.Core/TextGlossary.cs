using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace OfficeTranslate.Core
{
    internal sealed class TextGlossary
    {
        private readonly Dictionary<string, string> _targets = new Dictionary<string, string>(StringComparer.Ordinal);
        private readonly Regex? _terms;
        private static readonly Regex EqualsSeparator = new Regex(@"=>|[=＝]");
        private static readonly Regex AlternateSeparator = new Regex(@"->|→|\t|[：:]|[,，]");

        public TextGlossary(string entries)
        {
            foreach (var line in (entries ?? string.Empty).Split('\r', '\n'))
            {
                var row = line.Trim().TrimStart('\uFEFF').Trim();
                var separator = EqualsSeparator.Match(row);
                if (!separator.Success) separator = AlternateSeparator.Match(row);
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
                if (source.Length > 0 && target.Length > 0 && !_targets.ContainsKey(source))
                    _targets.Add(source, target);
            }
            if (_targets.Count > 0)
                _terms = new Regex(string.Join("|", _targets.Keys.OrderByDescending(s => s.Length).Select(Regex.Escape)));
        }

        public string? TargetFor(string source) =>
            _targets.TryGetValue(source, out var target) ? target : null;

        public Dictionary<int, (int Length, string Target)>? MatchTerms(string text)
        {
            if (_terms == null) return null;
            var matches = new Dictionary<int, (int Length, string Target)>();
            foreach (Match match in _terms.Matches(text))
                matches.Add(match.Index, (match.Length, _targets[match.Value]));
            return matches.Count == 0 ? null : matches;
        }
    }
}
