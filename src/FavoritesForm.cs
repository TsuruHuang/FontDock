using System;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace FontDock
{
    internal sealed class FavoritesForm : Form
    {
        private readonly FontCatalog catalog = new FontCatalog();
        private readonly ListBox list = new ListBox();
        private readonly ComboBox chinese;
        private readonly ComboBox english;
        private readonly TextBox name = new TextBox { MaxLength = 40, Dock = DockStyle.Top, AccessibleName = "收藏名称" };
        private Favorite editing;
        private bool switching;
        private bool confirmed;
        private readonly Button remove;
        private readonly Button earlier;
        private readonly Button later;
        private Point dragStart;
        private Favorite dragItem;
        private int dropIndex = -1;

        public FavoritesForm() : this(null) { }

        public FavoritesForm(Favorite capture)
        {
            Text = capture == null ? "FontDock · 管理收藏" : "FontDock · 收藏当前字体";
            StartPosition = FormStartPosition.CenterParent;
            ShowInTaskbar = false;
            ShowIcon = false;
            MinimizeBox = false;
            MaximizeBox = false;
            Font = SystemFonts.MessageBoxFont;
            AutoScaleMode = AutoScaleMode.Dpi;
            AutoScaleDimensions = CurrentAutoScaleDimensions;
            ClientSize = new Size(805, 570);
            MinimumSize = new Size(710, 525);

            var layout = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(16), ColumnCount = 2, RowCount = 2 };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 44));
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 56));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            Controls.Add(layout);

            var left = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 4,
                Margin = new Padding(0, 0, 12, 0) };
            left.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            left.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            left.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            left.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.Controls.Add(left, 0, 0);
            left.Controls.Add(Caption("收藏"), 0, 0);
            list.AccessibleName = "收藏列表";
            list.Dock = DockStyle.Fill;
            list.DisplayMember = "Description";
            list.IntegralHeight = false;
            list.HorizontalScrollbar = true;
            list.DrawMode = DrawMode.OwnerDrawFixed;
            list.ItemHeight = Math.Max(24, Font.Height + 8);
            list.AllowDrop = true;
            list.DrawItem += DrawFavorite;
            list.SelectedIndexChanged += delegate { if (!switching) Run(ChangeSelection); };
            list.MouseDown += delegate(object sender, MouseEventArgs e)
            {
                int index = list.IndexFromPoint(e.Location);
                dragItem = e.Button == MouseButtons.Left && index >= 0 ? (Favorite)list.Items[index] : null;
                dragStart = e.Location;
            };
            list.MouseMove += StartDrag;
            list.DragOver += DragOverFavorite;
            list.DragLeave += delegate { SetDropIndex(-1); };
            list.DragDrop += DropFavorite;
            left.Controls.Add(list, 0, 1);
            left.Controls.Add(Caption("拖动排序，或使用上移和下移。"), 0, 2);
            var editList = new TableLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 2 };
            editList.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            editList.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            var create = Command("新建", delegate
            {
                if (!FinishDraft(false)) return;
                Reload(null);
                name.Focus();
            });
            remove = Command("删除", delegate
            {
                if (Current != null && MessageBox.Show(this, "删除「" + Current.Caption + "」及未保存的修改？", Text,
                    MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) == DialogResult.Yes)
                    RemoveFavorite();
            });
            earlier = Command("上移", delegate { MoveOne(-1); });
            later = Command("下移", delegate { MoveOne(1); });
            foreach (Control button in new Control[] { create, remove, earlier, later })
            {
                button.Dock = DockStyle.Fill;
                editList.Controls.Add(button);
            }
            left.Controls.Add(editList, 0, 3);

            var right = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 9, Margin = new Padding(6, 0, 0, 0) };
            for (int row = 0; row < 7; row++) right.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            right.RowStyles.Add(new RowStyle(SizeType.Percent, 50));
            right.RowStyles.Add(new RowStyle(SizeType.Percent, 50));
            layout.Controls.Add(right, 1, 0);
            string[] choices = catalog.Choices();
            chinese = new FontPicker("中文字体", choices);
            english = new FontPicker("英文字体", choices);
            right.Controls.Add(Caption("收藏名称（可选）"), 0, 0);
            right.Controls.Add(name, 0, 1);
            right.Controls.Add(Caption("中文字体"), 0, 2);
            right.Controls.Add(chinese, 0, 3);
            right.Controls.Add(Caption("英文字体"), 0, 4);
            right.Controls.Add(english, 0, 5);
            right.Controls.Add(Caption("字体预览 · 留空的一项沿用当前字体"), 0, 6);
            right.Controls.Add(new FontPreview(catalog, chinese, true), 0, 7);
            right.Controls.Add(new FontPreview(catalog, english, false), 0, 8);

            var footer = Toolbar(FlowDirection.RightToLeft);
            footer.Dock = DockStyle.Fill;
            footer.Padding = new Padding(0, 8, 0, 0);
            var close = new Button { Text = "关闭", DialogResult = DialogResult.Cancel, AutoSize = true };
            CancelButton = close;
            footer.Controls.Add(close);
            footer.Controls.Add(Command("应用到选区", delegate
            {
                SelectedFavorite = EditorFavorite();
                if (!FinishDraft(true)) return;
                confirmed = true;
                DialogResult = DialogResult.OK;
            }));
            var save = Command(capture == null ? "保存收藏" : "保存并关闭", delegate
            {
                SaveFavorite();
                if (capture != null) { confirmed = true; DialogResult = DialogResult.Cancel; }
            });
            footer.Controls.Add(save);
            AcceptButton = save;
            layout.Controls.Add(footer, 0, 1);
            layout.SetColumnSpan(footer, 2);

            Reload(null);
            if (capture != null)
            {
                chinese.Text = capture.Chinese;
                english.Text = capture.English;
                ActiveControl = name;
            }
            else if (list.Items.Count > 0) list.SelectedIndex = 0;
        }

        public Favorite SelectedFavorite { get; private set; }
        private Favorite Current { get { return list.SelectedItem as Favorite; } }

        private static Label Caption(string text)
        {
            return new Label { Text = text, AutoSize = true, Margin = new Padding(3, 7, 3, 5) };
        }

        private static FlowLayoutPanel Toolbar(FlowDirection direction)
        {
            return new FlowLayoutPanel { FlowDirection = direction, AutoSize = true, WrapContents = false };
        }

        private Button Command(string text, Action action)
        {
            var button = new Button { Text = text, AutoSize = true, UseVisualStyleBackColor = true };
            button.Click += delegate { Run(action); };
            return button;
        }

        private bool Dirty
        {
            get
            {
                return name.Text.Trim() != (editing == null ? "" : editing.Name ?? "")
                    || chinese.Text != (editing == null ? "" : editing.Chinese)
                    || english.Text != (editing == null ? "" : editing.English);
            }
        }

        private bool FinishDraft(bool applying)
        {
            if (!Dirty) return true;
            var answer = MessageBox.Show(this, applying ? "要把当前修改保存到收藏吗？选择“否”将仅应用到选区。"
                : "是否保存对当前收藏的修改？选择“否”将放弃修改。", Text, MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
            if (answer == DialogResult.Cancel) return false;
            if (answer == DialogResult.Yes) SaveFavorite();
            return true;
        }

        private void ChangeSelection()
        {
            var target = Current;
            if (target == editing) return;
            if (Dirty)
            {
                switching = true;
                try { list.SelectedItem = editing; }
                finally { switching = false; }
                if (!FinishDraft(false)) return;
                Reload(target == null ? null : target.Id);
            }
            else LoadEditor();
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            if (!confirmed && Dirty)
            {
                bool close = false;
                Run(delegate { close = FinishDraft(false); });
                if (!close) { e.Cancel = true; DialogResult = DialogResult.None; }
            }
            base.OnFormClosing(e);
        }

        private void LoadEditor()
        {
            Favorite favorite = editing = Current;
            name.Text = favorite == null ? "" : favorite.Name ?? "";
            chinese.Text = favorite == null ? "" : favorite.Chinese;
            english.Text = favorite == null ? "" : favorite.English;
            remove.Enabled = favorite != null;
            earlier.Enabled = list.SelectedIndex > 0;
            later.Enabled = favorite != null && list.SelectedIndex < list.Items.Count - 1;
        }

        private Favorite EditorFavorite()
        {
            var value = new Favorite
            {
                Id = Current == null ? Guid.NewGuid().ToString("N") : Current.Id,
                Name = name.Text.Trim().Length == 0 ? null : name.Text.Trim(),
                Chinese = catalog.Resolve(chinese.Text),
                English = catalog.Resolve(english.Text)
            };
            if (value.Chinese.Length == 0 && value.English.Length == 0)
                throw new FontDockException("请选择至少一种字体。");
            return value;
        }

        private void Reload(string selectedId)
        {
            var favorites = FavoriteStore.Read();
            switching = true;
            list.BeginUpdate();
            try
            {
                list.Items.Clear();
                list.Items.AddRange(favorites.ToArray());
                list.HorizontalExtent = favorites.Count == 0 ? 0 : favorites.Max(item =>
                    TextRenderer.MeasureText(item.Description, list.Font).Width + 16);
                list.SelectedIndex = favorites.FindIndex(item => item.Id == selectedId);
            }
            finally { list.EndUpdate(); switching = false; }
            LoadEditor();
        }

        private void SaveFavorite()
        {
            Favorite previous = Current;
            Favorite value = EditorFavorite();
            FavoriteStore.Change(items =>
            {
                if (items.Any(item => item.Id != value.Id && SameFonts(item, value)))
                    throw new FontDockException("这组字体已在收藏列表中。");
                if (previous == null)
                {
                    if (items.Count >= FavoriteStore.Limit)
                        throw new FontDockException("收藏列表已满，请先删除一项。");
                    items.Add(value);
                    return;
                }
                int index = items.FindIndex(item => item.Id == value.Id);
                if (index < 0 || !SameFonts(previous, items[index]) || previous.Name != items[index].Name)
                    throw new FontDockException("该收藏已在另一个 Office 窗口中修改。请关闭并重新打开管理窗口。");
                items[index] = value;
            });
            Reload(value.Id);
        }

        private bool SameFonts(Favorite first, Favorite second)
        {
            return catalog.SameName(first.Chinese, second.Chinese)
                && catalog.SameName(first.English, second.English);
        }

        private void RemoveFavorite()
        {
            Favorite favorite = Current;
            if (favorite == null) return;
            FavoriteStore.Remove(favorite);
            Reload(null);
        }

        private void MoveOne(int direction)
        {
            int index = list.SelectedIndex;
            int target = index + direction;
            if (index < 0 || target < 0 || target >= list.Items.Count) return;
            MoveFavorite(Current, ((Favorite)list.Items[target]).Id, direction > 0);
        }

        private void MoveFavorite(Favorite favorite, string anchorId, bool after)
        {
            if (favorite.Id == anchorId) return;
            FavoriteStore.Change(items =>
            {
                Favorite item = items.Find(entry => entry.Id == favorite.Id);
                if (item == null || (anchorId != null && !items.Any(entry => entry.Id == anchorId)))
                    throw new FontDockException("收藏列表已在另一个 Office 窗口中修改。请重新打开管理窗口。");
                if (!SameFonts(favorite, item) || item.Name != favorite.Name)
                    throw new FontDockException("此收藏已在其他窗口修改，请重新打开管理窗口。");
                items.Remove(item);
                int index = anchorId == null ? items.Count : items.FindIndex(entry => entry.Id == anchorId);
                items.Insert(after ? index + 1 : index, item);
            });
            bool preserve = Dirty;
            string draftName = name.Text, draftChinese = chinese.Text, draftEnglish = english.Text;
            Reload(favorite.Id);
            if (preserve)
            {
                name.Text = draftName;
                chinese.Text = draftChinese;
                english.Text = draftEnglish;
            }
        }

        private void StartDrag(object sender, MouseEventArgs e)
        {
            if (dragItem == null || e.Button != MouseButtons.Left) return;
            Size threshold = SystemInformation.DragSize;
            var stationary = new Rectangle(dragStart.X - threshold.Width / 2,
                dragStart.Y - threshold.Height / 2, threshold.Width, threshold.Height);
            if (stationary.Contains(e.Location)) return;
            Favorite item = dragItem;
            dragItem = null;
            list.DoDragDrop(item.Id, DragDropEffects.Move);
            SetDropIndex(-1);
        }

        private void DragOverFavorite(object sender, DragEventArgs e)
        {
            string id = e.Data.GetData(DataFormats.UnicodeText) as string;
            if (id == null || !list.Items.Cast<Favorite>().Any(item => item.Id == id)) return;
            Point point = list.PointToClient(new Point(e.X, e.Y));
            int index = list.IndexFromPoint(point);
            if (index < 0) index = point.Y < 0 ? list.TopIndex : list.Items.Count;
            else
            {
                Rectangle row = list.GetItemRectangle(index);
                if (point.Y >= row.Top + row.Height / 2) index++;
            }
            e.Effect = DragDropEffects.Move;
            SetDropIndex(index);
        }

        private void DropFavorite(object sender, DragEventArgs e)
        {
            string id = e.Data.GetData(DataFormats.UnicodeText) as string;
            int index = dropIndex;
            SetDropIndex(-1);
            if (id == null || index < 0) return;
            Favorite favorite = list.Items.Cast<Favorite>().FirstOrDefault(item => item.Id == id);
            if (favorite == null) return;
            string anchor = index < list.Items.Count ? ((Favorite)list.Items[index]).Id : null;
            Run(delegate { MoveFavorite(favorite, anchor, false); });
        }

        private void SetDropIndex(int index)
        {
            if (dropIndex == index) return;
            dropIndex = index;
            list.Invalidate();
        }

        private void DrawFavorite(object sender, DrawItemEventArgs e)
        {
            if (e.Index < 0) return;
            e.DrawBackground();
            string label = ((Favorite)list.Items[e.Index]).Description;
            Rectangle bounds = Rectangle.Inflate(e.Bounds, -6, 0);
            TextRenderer.DrawText(e.Graphics, label, e.Font, bounds, e.ForeColor,
                TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
            e.DrawFocusRectangle();
            if (dropIndex == e.Index || (dropIndex == list.Items.Count && e.Index == list.Items.Count - 1))
            {
                int y = dropIndex == e.Index ? e.Bounds.Top + 1 : e.Bounds.Bottom - 2;
                using (var pen = new Pen(SystemColors.HotTrack, 2))
                    e.Graphics.DrawLine(pen, bounds.Left, y, bounds.Right, y);
            }
        }

        private void Run(Action action)
        {
            try { action(); }
            catch (FontDockException error)
            {
                MessageBox.Show(this, error.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception error)
            {
                System.Diagnostics.Trace.TraceError("FontDock: {0}", error);
                MessageBox.Show(this, "无法更新本地收藏配置。", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

    }
}
