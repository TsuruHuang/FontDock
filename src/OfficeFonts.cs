using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using Microsoft.CSharp.RuntimeBinder;

namespace FontDock
{
    internal static partial class OfficeFonts
    {
        private const int PowerPointShapeSelection = 2;
        private const int PowerPointTextSelection = 3;
        private const int ExcelCellLimit = 5000;
        private const int ExcelRunLimit = 15000;

        public static string Apply(string host, dynamic application, Favorite favorite)
        {
            switch (host)
            {
                case "WINWORD":
                    if (application.Documents.Count == 0) throw new FontDockException("请先打开 Word 文档。");
                    dynamic selection = application.Selection;
                    int selectionType = selection.Type;
                    if (selectionType == 0 || selectionType == 3 || selectionType == 7 || selectionType == 8)
                        throw new FontDockException("请先选中文字，或把光标放在正文或文本框内。");
                    dynamic undo = application.UndoRecord;
                    undo.StartCustomRecord("FontDock 字体收藏");
                    try { SetScriptFonts(selection.Font, favorite); }
                    finally { undo.EndCustomRecord(); }
                    return null;
                case "POWERPNT":
                    ApplyPowerPoint(application, favorite);
                    return null;
                case "EXCEL":
                    return ApplyExcel((object)application, favorite, null);
                default:
                    throw new FontDockException("此 Office 应用不支持 FontDock。");
            }
        }

        private static void SetScriptFonts(dynamic font, Favorite favorite)
        {
            if (favorite.English.Length > 0) font.NameAscii = favorite.English;
            if (favorite.Chinese.Length > 0) font.NameFarEast = favorite.Chinese;
        }

        private static void ApplyPowerPoint(dynamic application, Favorite favorite)
        {
            if (application.Windows.Count == 0) throw new FontDockException("请先打开 PowerPoint 演示文稿。");
            dynamic selection = application.ActiveWindow.Selection;
            int type = selection.Type;
            if (type == PowerPointTextSelection)
            {
                SetScriptFonts(selection.TextRange.Font, favorite);
                return;
            }
            if (type == PowerPointShapeSelection)
            {
                int count = 0;
                foreach (object font in ShapeFonts((object)selection))
                {
                    SetScriptFonts(font, favorite);
                    count++;
                }
                if (count > 0) return;
            }
            throw new FontDockException("请先选择幻灯片上的文字或文本框。");
        }

        private static IEnumerable<object> ShapeFonts(dynamic selection)
        {
            dynamic shapes = selection.HasChildShapeRange ? selection.ChildShapeRange : selection.ShapeRange;
            foreach (object shape in shapes)
                foreach (object font in FontsInShape(shape, false)) yield return font;
        }

        private static IEnumerable<object> FontsInShape(dynamic shape, bool inGroup)
        {
            const int GroupShape = 6;
            if (shape.Type == GroupShape)
            {
                for (int i = 1; i <= shape.GroupItems.Count; i++)
                    foreach (object font in FontsInShape((object)shape.GroupItems.Item(i), true))
                        yield return font;
                yield break;
            }
            if (shape.HasTable == -1)
            {
                dynamic table = shape.Table;
                int rows = table.Rows.Count, columns = table.Columns.Count;
                var selected = new List<object>();
                var all = new List<object>();
                for (int r = 1; r <= rows; r++)
                    for (int c = 1; c <= columns; c++)
                    {
                        dynamic cell = table.Cell(r, c);
                        all.Add(cell);
                        if (!inGroup && cell.Selected) selected.Add(cell);
                    }
                // A row or column selection also reports ppSelectionShapes.
                foreach (dynamic cell in selected.Count > 0 ? selected : all)
                    yield return cell.Shape.TextFrame.TextRange.Font;
                yield break;
            }
            if (shape.HasTextFrame == -1) yield return shape.TextFrame.TextRange.Font;
        }

        internal static string ApplyExcel(dynamic application, Favorite favorite, Func<string, bool?> confirmFallback)
        {
            if (application.Workbooks.Count == 0) throw new FontDockException("请先打开 Excel 工作簿。");
            dynamic range = application.Selection;
            double selectedCells;
            try { selectedCells = Convert.ToDouble(range.CountLarge, CultureInfo.InvariantCulture); }
            catch (RuntimeBinderException) { throw new FontDockException("请先选择工作表上的单元格。"); }
            catch (COMException error)
            {
                if (error.ErrorCode != unchecked((int)0x80020003)) throw;
                throw new FontDockException("请先选择工作表上的单元格。");
            }
            if (range.Worksheet.ProtectContents && !range.Worksheet.Protection.AllowFormattingCells)
                throw new FontDockException("当前工作表的保护设置不允许设置单元格格式。");
            if (string.Equals(favorite.Chinese, favorite.English, StringComparison.OrdinalIgnoreCase))
            {
                range.Font.Name = favorite.English;
                return null;
            }
            if (selectedCells > ExcelCellLimit)
                throw new FontDockException("按中英文字分段设置时，每次最多可选 5,000 个单元格。");

            var edits = new List<CellEdit>();
            var merged = new HashSet<string>(StringComparer.Ordinal);
            int mixedFormulas = 0, skipped = 0, requestedRuns = 0;
            var skippedAddresses = new List<string>();
            var coverage = new FontCoverage();
            var alternatives = new List<CellEdit>();
            int alternativeCells = 0;
            bool replaceChinese = false, replaceEnglish = false;
            foreach (object item in range.Cells)
            {
                dynamic cell = item;
                if (cell.MergeCells)
                {
                    cell = cell.MergeArea.Cells[1, 1];
                    string address = cell.Address;
                    if (!merged.Add(address)) continue;
                }
                string value = cell.Value2 as string;
                if (string.IsNullOrEmpty(value))
                {
                    AddEdit(edits, cell, favorite.English, 0, 0);
                    continue;
                }
                List<TextRun> runs = SplitText(value);
                if (cell.HasFormula)
                {
                    bool chinese = runs.Exists(run => run.Script == Script.Chinese);
                    bool english = runs.Exists(run => run.Script == Script.English);
                    bool other = runs.Exists(run => run.Script == Script.Other);
                    if ((chinese && english) || (other && (chinese || english))) mixedFormulas++;
                    else if (!other) AddEdit(edits, cell, chinese ? favorite.Chinese : favorite.English, 0, 0);
                    continue;
                }

                if (runs.Count == 1)
                {
                    if (runs[0].Script != Script.Other)
                        AddEdit(edits, cell, runs[0].Script == Script.Chinese ? favorite.Chinese : favorite.English, 0, 0);
                    continue;
                }

                // With some CJK fallbacks, Excel can serialize broken rich text even
                // when Value2 still reads correctly. Never start an unsafe cell.
                bool missingChinese = false, missingEnglish = false;
                foreach (var run in runs)
                {
                    if (run.Script == Script.Other) continue;
                    string face = run.Script == Script.Chinese ? favorite.Chinese : favorite.English;
                    if (face.Length == 0) continue;
                    if (++requestedRuns > ExcelRunLimit)
                        throw new FontDockException("所选单元格包含过多字体分段，请缩小选区。");
                    if (coverage.Supports(face, value, run.Start, run.Length)) continue;
                    if (run.Script == Script.Chinese) missingChinese = true; else missingEnglish = true;
                }
                bool fallback = missingChinese || missingEnglish;
                string cn = missingChinese ? "DengXian" : favorite.Chinese;
                string en = missingEnglish ? "Arial" : favorite.English;
                if (fallback && (confirmFallback == null || runs.Exists(run =>
                    (run.Script == Script.Chinese && missingChinese && !coverage.Supports(cn, value, run.Start, run.Length)) ||
                    (run.Script == Script.English && missingEnglish && !coverage.Supports(en, value, run.Start, run.Length)))))
                {
                    skipped++;
                    if (skippedAddresses.Count < 5) skippedAddresses.Add(((string)cell.Address).Replace("$", ""));
                    continue;
                }
                if (fallback)
                {
                    alternativeCells++;
                    replaceChinese |= missingChinese;
                    replaceEnglish |= missingEnglish;
                }
                for (int i = runs.Count - 1; i >= 0; i--)
                {
                    TextRun run = runs[i];
                    if (run.Script == Script.Other) continue;
                    AddEdit(fallback ? alternatives : edits, (object)cell,
                        coverage.ExcelName(run.Script == Script.Chinese ? cn : en), run.Start + 1, run.Length);
                }
            }
            if (alternativeCells != 0)
            {
                if (alternatives.Count + edits.Count > ExcelRunLimit)
                    throw new FontDockException("所选单元格包含过多字体分段，请缩小选区。");
                string names = replaceChinese ? (replaceEnglish ? "中文用等线，英文用 Arial" : "中文用等线") : "英文用 Arial";
                bool? answer = confirmFallback(string.Format(CultureInfo.CurrentCulture,
                    "有 {0} 个混排单元格无法安全使用所选字体。是否仅在这些单元格中临时替换缺字的字体？\n\n是：{1}。不会修改收藏或首选项。\n否：保留这些单元格的原格式，继续处理其他单元格。\n取消：不修改整次选区。",
                    alternativeCells, names));
                if (answer == null) return null;
                if (answer.Value) edits.AddRange(alternatives);
            }
            if (edits.Count == 0 && mixedFormulas == 0 && skipped == 0 && alternativeCells == 0)
                return "所选单元格中没有与收藏匹配的文字。空白和数字单元格使用所设的英文字体。";
            try { foreach (CellEdit edit in edits) edit.Apply(); }
            catch (COMException)
            {
                throw new FontDockException("Excel 中途停止，部分字体可能已更改。请保留原文件，另存副本并重新打开核对。");
            }
            var notes = new List<string>();
            if (skipped > 0)
                notes.Add(string.Format(CultureInfo.CurrentCulture,
                    "保留了 {0} 个混排单元格的原格式（{1}{2}）。所选字体缺字或无法确认字形覆盖，分段写入可能损坏工作簿。请改选覆盖这些字符的字体再试。",
                    skipped, string.Join("、", skippedAddresses), skipped > 5 ? " 等" : ""));
            if (mixedFormulas > 0)
                notes.Add(string.Format(CultureInfo.CurrentCulture, "已跳过 {0} 个包含多种文字的公式结果。Excel 仅支持为这类结果设置整格字体。", mixedFormulas));
            return notes.Count == 0 ? null : string.Join(Environment.NewLine, notes);
        }

        private static void AddEdit(List<CellEdit> edits, object cell, string name, int start, int length)
        {
            if (name.Length == 0) return;
            if (edits.Count == ExcelRunLimit)
                throw new FontDockException("所选单元格包含过多字体分段，请缩小选区。");
            edits.Add(new CellEdit { Cell = cell, Name = name, Start = start, Length = length });
        }

        private sealed class CellEdit
        {
            public dynamic Cell;
            public string Name;
            public int Start;
            public int Length;

            public void Apply()
            {
                if (Start == 0) Cell.Font.Name = Name;
                else Cell.Characters[Start, Length].Font.Name = Name;
            }
        }

        private enum Script { Neutral, Chinese, English, Other }

        private sealed class TextRun
        {
            public Script Script;
            public int Start;
            public int Length;
        }

        private static List<TextRun> SplitText(string value)
        {
            // Treat a grapheme as one unit, while using Excel's UTF-16 offsets.
            var runs = new List<TextRun>();
            var elements = StringInfo.GetTextElementEnumerator(value);
            Script current = Script.Neutral;
            int start = 0;
            while (elements.MoveNext())
            {
                int index = elements.ElementIndex;
                Script script = Classify(value, index);
                if (script == Script.Neutral || script == current) continue;
                if (current != Script.Neutral)
                {
                    runs.Add(new TextRun { Script = current, Start = start, Length = index - start });
                    start = index;
                }
                current = script;
            }
            runs.Add(new TextRun { Script = current == Script.Neutral ? Script.English : current,
                Start = start, Length = value.Length - start });
            return runs;
        }

        private static Script Classify(string text, int index)
        {
            int ch = char.IsSurrogatePair(text, index) ? char.ConvertToUtf32(text, index) : text[index];
            if ((ch >= 0x2e80 && ch <= 0x31ff) || (ch >= 0x3400 && ch <= 0x9fff)
                || (ch >= 0xac00 && ch <= 0xd7af) || (ch >= 0xf900 && ch <= 0xfaff)
                || (ch >= 0xff01 && ch <= 0xffef) || (ch >= 0x20000 && ch <= 0x323af))
                return Script.Chinese;
            if ((ch >= '0' && ch <= '9') || (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z')
                || (ch >= 0xc0 && ch <= 0x24f && char.IsLetter(text, index))
                || (ch >= 0x1e00 && ch <= 0x1eff))
                return Script.English;
            return char.IsLetter(text, index) || ch >= 0x1f000 ? Script.Other : Script.Neutral;
        }
    }
}
