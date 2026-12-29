using System;
using OfficeTranslate.Core;
using Office = Microsoft.Office.Core;

namespace OfficeTranslate.AddInShared
{
    internal static class ShapeTextFormatting
    {
        public static FormattedText Capture(Office.TextRange2 range, string text)
        {
            var content = new FormattedText(text);
            // Count on a TextRange2 is not the number of formatting runs.
            var end = 0;
            for (var i = 1; end < text.Length; i++)
            {
                var run = range.Runs[i, 1];
                if (i == 1 && run.Text.Length >= text.Length) return content;
                var font = run.Font;
                var color = font.Fill.ForeColor.RGB;
                var size = font.Size;
                var bold = font.Bold;
                var name = font.Name;
                var italic = font.Italic;
                var underline = font.UnderlineStyle;
                end += run.Text.Length;
                content.AddRun(Math.Min(text.Length, end), (start, length) =>
                {
                    var target = range.Characters[start + 1, length].Font;
                    target.Name = name;
                    target.Size = size;
                    target.Bold = bold;
                    target.Italic = italic;
                    target.UnderlineStyle = underline;
                    target.Fill.ForeColor.RGB = color;
                });
            }
            return content;
        }
    }
}
