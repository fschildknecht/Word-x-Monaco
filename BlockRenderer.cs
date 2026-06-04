using System;
using System.Globalization;
using Word = NetOffice.WordApi;
using NetOffice.WordApi.Enums;

namespace WordxMonaco
{
    /// <summary>
    /// Renders a Monaco code block into the Word document as a two-row table
    /// (a dark header bar + the code), wrapped in a locked rich-text content
    /// control. Per-token colors are applied as character-run formatting so the
    /// block looks like a VSCode snippet right inside the document.
    /// </summary>
    internal class BlockRenderer
    {
        // VSCode "Dark+" palette.
        private const string HeaderBg = "#323233";
        private const string CodeBg   = "#1e1e1e";
        private const string HeaderFg = "#cccccc";
        private const string CodeFg   = "#d4d4d4";
        private const string MonoFont = "Cascadia Code";
        private const float  FontSize = 10.5f;
        // Word manual line break (Shift+Enter) — keeps multi-line code in one paragraph.
        private static readonly string LineBreak = ((char)11).ToString();

        public Word.ContentControl InsertBlock(Word.Document doc, Word.Selection sel,
            string id, string language, string theme, string code, Segment[] segments)
        {
            var range = sel.Range;
            range.Collapse(WdCollapseDirection.wdCollapseStart);

            var cc = doc.ContentControls.Add(WdContentControlType.wdContentControlRichText, range);
            cc.Tag = BlockMeta.Tag(id);
            cc.Title = BlockMeta.Title(language, theme);

            var table = doc.Tables.Add(cc.Range, 2, 1);
            StyleTable(table);
            Render(doc, table, language, theme, code, segments);

            cc.LockContents = true;
            cc.LockContentControl = true;
            return cc;
        }

        public void UpdateBlock(Word.Document doc, Word.ContentControl cc,
            string language, string theme, string code, Segment[] segments)
        {
            // Unlock so we can rewrite the contents, then re-lock.
            cc.LockContents = false;

            cc.Title = BlockMeta.Title(language, theme);

            Word.Table table = (cc.Range.Tables.Count >= 1) ? cc.Range.Tables[1] : null;
            if (table == null)
            {
                // No table yet (shouldn't happen) — rebuild from scratch.
                cc.Range.Delete();
                table = doc.Tables.Add(cc.Range, 2, 1);
                StyleTable(table);
            }

            Render(doc, table, language, theme, code, segments);
            cc.LockContents = true;
        }

        // ----- core render ------------------------------------------------

        private void Render(Word.Document doc, Word.Table table,
            string language, string theme, string code, Segment[] segments)
        {
            // Header row.
            var header = table.Cell(1, 1);
            header.Shading.BackgroundPatternColor = (WdColor)Hex(HeaderBg);
            var hr = header.Range;
            hr.Text = "● ● ●    " + language;
            var hr2 = header.Range;
            hr2.Font.Name = MonoFont;
            hr2.Font.Size = 9f;
            hr2.Font.Bold = -1; // wdToggle true
            hr2.Font.Color = (WdColor)Hex(HeaderFg);

            // Code row.
            var codeCell = table.Cell(2, 1);
            codeCell.Shading.BackgroundPatternColor = (WdColor)Hex(CodeBg);
            FillCodeCell(doc, codeCell, code, segments);
        }

        private void FillCodeCell(Word.Document doc, Word.Cell cell, string code, Segment[] segments)
        {
            string[] lines = (code ?? string.Empty)
                .Replace("\r\n", "\n").Replace("\r", "\n").Split('\n');
            // Join with the manual-line-break char (Chr 11) so the snippet stays
            // one paragraph. Each break is exactly one character, keeping token
            // offsets aligned with the editor's offsets.
            string text = string.Join(LineBreak, lines);

            var r = cell.Range;
            r.Text = text;

            // Base formatting for the whole cell.
            var all = cell.Range;
            all.Font.Name = MonoFont;
            all.Font.Size = FontSize;
            all.Font.Color = (WdColor)Hex(CodeFg);
            all.ParagraphFormat.SpaceAfter = 0f;
            all.ParagraphFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;

            // Per-token coloring. Offsets are relative to the joined text and
            // match Word's character positions (each line break is one char).
            if (segments != null)
            {
                int baseStart = cell.Range.Start;
                foreach (var s in segments)
                {
                    if (s == null || s.Length <= 0) continue;
                    var seg = doc.Range(baseStart + s.Start, baseStart + s.Start + s.Length);
                    seg.Font.Color = (WdColor)Hex(s.Color);
                }
            }
        }

        // ----- styling helpers --------------------------------------------

        private void StyleTable(Word.Table table)
        {
            table.Borders.Enable = 0;
            table.AllowAutoFit = false;
            try { table.PreferredWidthType = WdPreferredWidthType.wdPreferredWidthPercent; table.PreferredWidth = 100f; }
            catch { /* best effort */ }
        }

        /// <summary>#RRGGBB -> Word color (R + G*256 + B*65536).</summary>
        private static int Hex(string hex)
        {
            if (string.IsNullOrEmpty(hex)) return 0xD4D4D4;
            hex = hex.TrimStart('#');
            if (hex.Length != 6) return 0xD4D4D4;
            int r = int.Parse(hex.Substring(0, 2), NumberStyles.HexNumber);
            int g = int.Parse(hex.Substring(2, 2), NumberStyles.HexNumber);
            int b = int.Parse(hex.Substring(4, 2), NumberStyles.HexNumber);
            return r + (g << 8) + (b << 16);
        }
    }
}
