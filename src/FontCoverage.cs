using System;
using System.Collections.Generic;
using System.Windows.Media;

namespace FontDock
{
    // One cache per operation. Check actual cmap entries, never the result of
    // drawing with automatic font substitution. No user paths are resolved.
    internal sealed class FontCoverage
    {
        private readonly Dictionary<string, IList<IDictionary<int, ushort>>> maps =
            new Dictionary<string, IList<IDictionary<int, ushort>>>(StringComparer.OrdinalIgnoreCase);

        private readonly Dictionary<string, string> excelNames =
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        // Excel can silently skip a later CJK run on the first Characters
        // write with an English alias. Prefer the installed local family name.
        public string ExcelName(string name)
        {
            string local;
            return excelNames.TryGetValue(name, out local) ? local : name;
        }

        public bool Supports(string name, string text, int start, int length)
        {
            IList<IDictionary<int, ushort>> faces;
            if (!maps.TryGetValue(name, out faces))
                maps[name] = faces = Load(name);
            if (faces == null || faces.Count == 0) return false;
            int end = start + length;
            for (int i = start; i < end; i++)
            {
                if (text[i] == '\n' || text[i] == '\r' || text[i] == '\t') continue;
                int code = char.ConvertToUtf32(text, i);
                if (code > 0xffff) i++;
                foreach (var face in faces)
                {
                    ushort glyph;
                    if (!face.TryGetValue(code, out glyph) || glyph == 0) return false;
                }
            }
            return true;
        }

        private IList<IDictionary<int, ushort>> Load(string name)
        {
            try
            {
                foreach (FontFamily family in Fonts.SystemFontFamilies)
                {
                    bool match = false;
                    foreach (var alias in family.FamilyNames.Values)
                        if (string.Equals(name, alias, StringComparison.OrdinalIgnoreCase)) { match = true; break; }
                    if (!match) continue;
                    var result = new List<IDictionary<int, ushort>>();
                    foreach (Typeface typeface in family.GetTypefaces())
                    {
                        GlyphTypeface glyphs;
                        if (!typeface.TryGetGlyphTypeface(out glyphs)) return null;
                        result.Add(glyphs.CharacterToGlyphMap);
                    }
                    string local;
                    var language = System.Windows.Markup.XmlLanguage.GetLanguage(
                        System.Globalization.CultureInfo.CurrentUICulture.IetfLanguageTag);
                    if (family.FamilyNames.TryGetValue(language, out local)) excelNames[name] = local;
                    return result;
                }
            }
            catch (Exception error) { System.Diagnostics.Trace.TraceError("FontDock: {0}", error); }
            return null;
        }
    }
}
