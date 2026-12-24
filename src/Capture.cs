using System;
using System.Linq;

namespace FontDock
{
    internal static partial class OfficeFonts
    {
        public static Favorite Capture(string host, dynamic application)
        {
            var result = new Favorite { Chinese = "", English = "" };
            dynamic font = null;
            if (host == "WINWORD" && application.Documents.Count > 0)
            {
                int type = application.Selection.Type;
                if (type != 0 && type != 3 && type != 7 && type != 8) font = application.Selection.Font;
            }
            else if (host == "POWERPNT" && application.Windows.Count > 0)
            {
                dynamic sel = application.ActiveWindow.Selection;
                if (sel.Type == PowerPointTextSelection) font = sel.TextRange.Font;
                else if (sel.Type == PowerPointShapeSelection)
                {
                    var fonts = ShapeFonts((object)sel).Take(2).ToList();
                    if (fonts.Count > 1) throw new FontDockException("请选择一个文本框、一处文字或一个单元格，再收藏字体。");
                    if (fonts.Count == 1) font = fonts[0];
                }
            }
            else if (host == "EXCEL" && application.Workbooks.Count > 0)
            {
                dynamic cell = application.ActiveCell;
                if (cell == null) throw new FontDockException("请先选中单元格。");
                if (cell.MergeCells) cell = cell.MergeArea.Cells[1, 1];
                string text = cell.Value2 as string;
                if (string.IsNullOrEmpty(text))
                    result.English = cell.Font.Name as string ?? "";
                else
                {
                    bool hasChinese = false, hasEnglish = false;
                    foreach (TextRun run in SplitText(text))
                    {
                        if (run.Script == Script.Other) continue;
                        string name = cell.HasFormula ? cell.Font.Name as string :
                            cell.Characters[run.Start + 1, run.Length].Font.Name as string;
                        if (string.IsNullOrEmpty(name))
                            throw new FontDockException("同一语言使用了多款字体，请选取格式一致的单元格。");
                        if (run.Script == Script.Chinese)
                        {
                            if (hasChinese && result.Chinese != name) result.Chinese = "";
                            else if (!hasChinese) result.Chinese = name;
                            hasChinese = true;
                        }
                        else
                        {
                            if (hasEnglish && result.English != name) result.English = "";
                            else if (!hasEnglish) result.English = name;
                            hasEnglish = true;
                        }
                    }
                }
            }
            if (font != null)
            {
                result.Chinese = font.NameFarEast as string ?? "";
                result.English = font.NameAscii as string ?? "";
                if (host == "POWERPNT")
                {
                    result.Chinese = ResolveTheme(application, result.Chinese);
                    result.English = ResolveTheme(application, result.English);
                }
            }
            if (result.Chinese.Length == 0 && result.English.Length == 0)
                throw new FontDockException("未读到统一的字体。请选取一处文字、文本框或单元格后再试。");
            return result;
        }

        private static string ResolveTheme(dynamic app, string name)
        {
            if (!name.StartsWith("+mj-", StringComparison.OrdinalIgnoreCase) &&
                !name.StartsWith("+mn-", StringComparison.OrdinalIgnoreCase)) return name;
            try
            {
                dynamic theme = app.ActiveWindow.View.Slide.Design.SlideMaster.Theme.ThemeFontScheme;
                int script = name.EndsWith("-ea", StringComparison.OrdinalIgnoreCase) ? 2 : 1;
                string resolved = name.StartsWith("+mj-") ? theme.MajorFont(script).Name : theme.MinorFont(script).Name;
                return string.IsNullOrEmpty(resolved) ? "" : resolved;
            }
            catch (Exception) { return ""; }
        }
    }
}
