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

        public TextGlossary(string entries)
        {
            foreach (var line in (entries ?? string.Empty).Split('\r', '\n'))
            {
                var separator = line.IndexOf('=');
                if (separator < 0) continue;
                var source = line.Substring(0, separator).Trim();
                var target = line.Substring(separator + 1).Trim();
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
