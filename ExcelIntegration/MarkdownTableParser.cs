using System;
using System.Collections.Generic;
using System.Linq;

namespace ExcelCopilotAI.ExcelIntegration
{
    /// <summary>
    /// Markdown 表格解析器：将 Markdown 管道表格和 TSV 文本解析为二维数组
    /// </summary>
    public static class MarkdownTableParser
    {
        public static bool TryParse(string text, out object[,] table)
        {
            table = null;
            if (string.IsNullOrWhiteSpace(text)) return false;

            if (TryParseMarkdownTable(text, out table)) return true;
            if (TryParseTsv(text, out table)) return true;
            return false;
        }

        private static bool TryParseMarkdownTable(string text, out object[,] table)
        {
            table = null;
            var lines = text.Split(new[] { "\r\n", "\n" }, StringSplitOptions.None);
            for (int i = 0; i < lines.Length - 2; i++)
            {
                string header = lines[i];
                string sep = lines[i + 1];
                if (!header.Contains("|")) continue;
                if (!IsSeparatorLine(sep)) continue;

                var headCells = SplitPipeRow(header);
                if (headCells.Count < 2) continue;

                var rows = new List<List<string>>();
                int j = i + 2;
                while (j < lines.Length && lines[j].Contains("|"))
                {
                    var r = SplitPipeRow(lines[j]);
                    if (r.Count == 0) break;
                    while (r.Count < headCells.Count) r.Add("");
                    rows.Add(r);
                    j++;
                }
                if (rows.Count == 0) continue;

                int rCount = rows.Count + 1;
                int cCount = headCells.Count;
                table = new object[rCount + 1, cCount + 1];
                for (int c = 1; c <= cCount; c++) table[1, c] = headCells[c - 1];
                for (int r = 2; r <= rCount; r++)
                {
                    var rr = rows[r - 2];
                    for (int c = 1; c <= cCount; c++) table[r, c] = rr[c - 1];
                }
                return true;
            }
            return false;
        }

        private static bool TryParseTsv(string text, out object[,] table)
        {
            table = null;
            var lines = text.Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries);
            if (lines.Length < 2) return false;
            if (!lines[0].Contains("\t")) return false;

            var rows = lines.Take(1000).Select(l => l.Split('\t')).ToList();
            int cols = rows.Max(r => r.Length);
            int rCount = rows.Count;
            table = new object[rCount + 1, cols + 1];
            for (int r = 1; r <= rCount; r++)
            {
                var rr = rows[r - 1];
                for (int c = 1; c <= cols; c++)
                    table[r, c] = c <= rr.Length ? rr[c - 1] : "";
            }
            return true;
        }

        private static bool IsSeparatorLine(string s)
        {
            if (string.IsNullOrWhiteSpace(s)) return false;
            s = s.Trim();
            if (!s.Contains("-")) return false;
            foreach (char ch in s)
            {
                if (!(ch == '|' || ch == '-' || ch == ':' || char.IsWhiteSpace(ch))) return false;
            }
            return true;
        }

        private static List<string> SplitPipeRow(string s)
        {
            if (string.IsNullOrWhiteSpace(s)) return new List<string>();
            s = s.Trim();
            if (s.StartsWith("|")) s = s.Substring(1);
            if (s.EndsWith("|")) s = s.Substring(0, s.Length - 1);
            return s.Split('|').Select(x => x.Trim()).ToList();
        }
    }
}