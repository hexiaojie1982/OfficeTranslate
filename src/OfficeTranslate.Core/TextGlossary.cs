using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace OfficeTranslate.Core
{
    internal sealed class TextGlossary
    {
        private readonly Dictionary<string, string> _targets = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        private readonly Regex? _terms;
        private static readonly Regex Separator = new Regex(@"=>|->|→|[=＝\t:：,，]");

        public TextGlossary(string entries)
        {
            foreach (var line in (entries ?? string.Empty).Split('\r', '\n'))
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
            if (_targets.Count > 0)
                _terms = new Regex(string.Join("|", _targets.Keys.OrderByDescending(s => s.Length).Select(Pattern)),
                    RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        }

        private static bool Word(char c) => char.IsDigit(c) || c == '_' || SourceLanguageProtector.IsLatin(c);

        internal static string Pattern(string term)
        {
            const string word = @"[\p{Nd}_A-Za-z\u00C0-\u024F\u1E00-\u1EFF\uFF21-\uFF3A\uFF41-\uFF5A]";
            return (Word(term[0]) ? "(?<!" + word + ")" : "") + Regex.Escape(term) +
                (Word(term[term.Length - 1]) ? "(?!" + word + ")" : "");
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
