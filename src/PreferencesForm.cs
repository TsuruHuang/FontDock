using System;
using System.Diagnostics;
using System.Drawing;
using System.Windows.Forms;

namespace FontDock
{
    internal sealed class PreferencesForm : Form
    {
        private readonly FontCatalog catalog = new FontCatalog();
        private readonly PreferredFonts original;
        private readonly ComboBox chinese;
        private readonly ComboBox english;
        private readonly Label status = new Label { AutoSize = true, Dock = DockStyle.Fill };

        public PreferencesForm()
        {
            original = FavoriteStore.ReadPreferences();
            Text = "FontDock · 首选字体";
            StartPosition = FormStartPosition.CenterParent;
            ShowInTaskbar = false;
            ShowIcon = false;
            MinimizeBox = false;
            MaximizeBox = false;
            Font = SystemFonts.MessageBoxFont;
            AutoScaleMode = AutoScaleMode.Dpi;
            AutoScaleDimensions = CurrentAutoScaleDimensions;
            ClientSize = new Size(560, 416);
            MinimumSize = new Size(470, 400);

            var layout = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(18),
                ColumnCount = 1, RowCount = 9 };
            for (int row = 0; row < 9; row++) layout.RowStyles.Add(row == 2 || row == 5
                ? new RowStyle(SizeType.Percent, 50) : new RowStyle(SizeType.AutoSize));
            Controls.Add(layout);

            string[] choices = catalog.Choices();
            chinese = new FontPicker("中文首选", choices) { Text = original.Chinese };
            english = new FontPicker("英文首选", choices) { Text = original.English };
            layout.Controls.Add(new Label { Text = "中文首选", AutoSize = true }, 0, 0);
            layout.Controls.Add(chinese, 0, 1);
            layout.Controls.Add(new FontPreview(catalog, chinese, true), 0, 2);
            layout.Controls.Add(new Label { Text = "英文首选", AutoSize = true, Margin = new Padding(3, 10, 3, 3) }, 0, 3);
            layout.Controls.Add(english, 0, 4);
            layout.Controls.Add(new FontPreview(catalog, english, false), 0, 5);
            layout.Controls.Add(new Label { Text = "留空的一项沿用当前字体。", AutoSize = true }, 0, 6);
            status.Margin = new Padding(3, 6, 3, 0);
            status.ForeColor = Color.Firebrick;
            status.MaximumSize = new Size(400, 0);
            layout.Controls.Add(status, 0, 7);

            var footer = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true,
                FlowDirection = FlowDirection.RightToLeft, WrapContents = false };
            var cancel = new Button { Text = "取消", DialogResult = DialogResult.Cancel, AutoSize = true };
            var save = new Button { Text = "保存", AutoSize = true };
            save.Click += delegate { Save(); };
            CancelButton = cancel;
            AcceptButton = save;
            footer.Controls.AddRange(new Control[] { cancel, save });
            layout.Controls.Add(footer, 0, 8);
        }

        private void Save()
        {
            try
            {
                var edited = new PreferredFonts { Chinese = chinese.Text.Trim(), English = english.Text.Trim() };
                catalog.Resolve(edited.Chinese);
                catalog.Resolve(edited.English);
                FavoriteStore.SavePreferences(original, edited);
                DialogResult = DialogResult.OK;
            }
            catch (FontDockException error) { status.Text = error.Message; }
            catch (Exception error)
            {
                Trace.TraceError("FontDock: {0}", error);
                status.Text = "无法保存本地首选字体。";
            }
        }
    }

    internal sealed class FontPicker : ComboBox
    {
        public FontPicker(string label, string[] choices)
        {
            Dock = DockStyle.Top;
            AccessibleName = label;
            DropDownStyle = ComboBoxStyle.DropDown;
            AutoCompleteMode = AutoCompleteMode.SuggestAppend;
            AutoCompleteSource = AutoCompleteSource.ListItems;
            MaxLength = 128;
            MaxDropDownItems = 14;
            Items.Add(string.Empty);
            Items.AddRange(choices);
        }
    }
}
