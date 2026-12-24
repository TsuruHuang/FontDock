using System;
using System.Drawing;
using System.Windows.Forms;

namespace FontDock
{
    internal sealed class FontPreview : Label
    {
        private Font sample;
        private readonly string example;
        private readonly FontCatalog catalog;
        public FontPreview(FontCatalog fonts, ComboBox input, bool chinese)
        {
            example = chinese ? "中文 · 山川日月" : "Aa Bb Cc · 0123";
            catalog = fonts;
            Dock = DockStyle.Fill;
            TextAlign = ContentAlignment.MiddleLeft;
            Padding = new Padding(12, 0, 8, 0);
            BackColor = SystemColors.Window;
            BorderStyle = BorderStyle.FixedSingle;
            AutoEllipsis = true;
            AccessibleName = chinese ? "中文预览" : "英文预览";
            input.TextChanged += delegate { Render(input.Text); };
            Render(input.Text);
        }

        private void Render(string text)
        {
            Font previous = sample;
            sample = null;
            string caption = "沿用当前字体";
            if (!string.IsNullOrWhiteSpace(text))
            {
                try
                {
                    sample = new Font(catalog.Resolve(text), 16);
                    caption = example;
                }
                catch (FontDockException) { caption = "未找到此字体，请从列表选择"; }
                catch (ArgumentException) { caption = "此字体无法预览"; }
            }
            Font = sample ?? SystemFonts.MessageBoxFont;
            ForeColor = sample == null ? SystemColors.GrayText : SystemColors.WindowText;
            Text = caption;
            if (previous != null) previous.Dispose();
        }
        protected override void Dispose(bool disposing)
        {
            base.Dispose(disposing);
            if (disposing && sample != null) { sample.Dispose(); sample = null; }
        }
    }
}
