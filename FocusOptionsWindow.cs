using System;
using System.Drawing;
using System.Windows.Forms;

namespace ExcelCrosshair
{
    internal sealed class FocusOptionsForm : Form
    {
        private readonly Font _bodyFont, _headingFont, _sectionFont;
        private readonly ToolTip _tips = new ToolTip();
        private readonly RadioButton _cross, _horizontal, _vertical;
        private readonly RadioButton _wide, _hollow, _line;
        private readonly ComboBox _thickness;
        private readonly Label _thicknessLabel, _styleHint, _colorHint;
        private readonly CheckBox _active, _editing, _enable;
        private readonly HighlightPreview _preview;
        private bool _synchronizing, _resourcesDisposed;

        internal HighlightAppearance Appearance { get; private set; }
        internal bool HighlightEnabled { get { return _enable.Checked; } }
        internal event Action<HighlightAppearance> AppearanceChanged;
        internal event Action<bool> EnableChanged;

        internal FocusOptionsForm(HighlightAppearance appearance, bool enabled)
        {
            if (appearance == null) throw new ArgumentNullException("appearance");
            Appearance = appearance;
            Name = "FocusOptionsWindow";
            Text = "十字高亮选项";
            AutoScaleDimensions = new SizeF(96, 96);
            AutoScaleMode = AutoScaleMode.Dpi;
            _bodyFont = new Font("Microsoft YaHei UI", 9f);
            _headingFont = new Font(_bodyFont.FontFamily, 13f, FontStyle.Bold);
            _sectionFont = new Font(_bodyFont, FontStyle.Bold);
            Font = _bodyFont;
            BackColor = Color.FromArgb(248, 250, 248);
            ForeColor = Color.FromArgb(36, 53, 44);
            ClientSize = new Size(592, 520);
            MinimumSize = new Size(580, 540);
            StartPosition = FormStartPosition.CenterParent;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;

            TableLayoutPanel root = new TableLayoutPanel {
                Name = "FocusOptionsLayout", Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 4,
                Padding = new Padding(20, 16, 20, 16)
            };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            Controls.Add(root);

            TableLayoutPanel header = new TableLayoutPanel {
                Name = "FocusOptionsHeader", Dock = DockStyle.Top, AutoSize = true,
                ColumnCount = 2, RowCount = 2, Margin = new Padding(0, 0, 0, 14)
            };
            header.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            header.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 112));
            header.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            header.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            Label title = TextLabel("形状与阅读样式", "FocusOptionsTitle");
            title.Font = _headingFont; title.Margin = new Padding(0, 0, 0, 5);
            header.Controls.Add(title, 0, 0);
            Label subtitle = TextLabel("调整即时生效，取消可还原本次修改。", "FocusOptionsSubtitle");
            subtitle.ForeColor = Color.FromArgb(100, 116, 105);
            header.Controls.Add(subtitle, 0, 1);
            _enable = new CheckBox {
                Name = "FocusEnabled", Appearance = System.Windows.Forms.Appearance.Button,
                Dock = DockStyle.Top, Height = 36, TextAlign = ContentAlignment.MiddleCenter,
                FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand, Margin = new Padding(8, 2, 0, 0),
                AccessibleName = "启用十字高亮"
            };
            _enable.FlatAppearance.BorderSize = 0;
            _enable.CheckedChanged += delegate {
                UpdateEnableStyle();
                if (!_synchronizing && EnableChanged != null) EnableChanged(_enable.Checked);
            };
            header.Controls.Add(_enable, 1, 0); header.SetRowSpan(_enable, 2);
            root.Controls.Add(header, 0, 0);

            Panel scroll = new Panel {
                Name = "FocusOptionsScroll", Dock = DockStyle.Fill, AutoScroll = true,
                Margin = Padding.Empty
            };
            TableLayoutPanel body = new TableLayoutPanel {
                Name = "FocusOptionsBody", Dock = DockStyle.Top, AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink, ColumnCount = 2, RowCount = 1,
                Margin = Padding.Empty
            };
            body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 58));
            body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 42));
            body.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            scroll.Controls.Add(body); root.Controls.Add(scroll, 0, 1);

            TableLayoutPanel options = new TableLayoutPanel {
                Name = "FocusChoiceGroups", Dock = DockStyle.Top, AutoSize = true,
                ColumnCount = 1, RowCount = 4, Margin = new Padding(0, 0, 16, 0)
            };
            options.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            for (int row = 0; row < 4; row++) options.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            body.Controls.Add(options, 0, 0);

            TableLayoutPanel shapes = ChoiceRow("FocusShapeChoices");
            _cross = Choice("十字", "FocusShapeCross");
            _horizontal = Choice("横向", "FocusShapeHorizontal");
            _vertical = Choice("纵向", "FocusShapeVertical");
            shapes.Controls.AddRange(new Control[] { _cross, _horizontal, _vertical });
            options.Controls.Add(Section("形状", "FocusShapeGroup", shapes), 0, 0);

            TableLayoutPanel styles = ChoiceRow("FocusStyleChoices");
            _wide = Choice("宽条", "FocusStyleWideStripe");
            _hollow = Choice("空心", "FocusStyleHollow");
            _line = Choice("线条", "FocusStyleLine");
            styles.Controls.AddRange(new Control[] { _wide, _hollow, _line });
            options.Controls.Add(Section("样式", "FocusStyleGroup", styles), 0, 1);

            TableLayoutPanel weight = new TableLayoutPanel {
                Name = "FocusThicknessRow", Dock = DockStyle.Top, AutoSize = true,
                ColumnCount = 2, RowCount = 1, MinimumSize = new Size(0, 32), Margin = new Padding(1, 2, 0, 12)
            };
            weight.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            weight.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 130));
            weight.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            _thicknessLabel = TextLabel("线条粗细", "FocusThicknessLabel");
            _thickness = new ComboBox {
                Name = "FocusThickness", Dock = DockStyle.Top, DropDownStyle = ComboBoxStyle.DropDownList,
                Margin = Padding.Empty, AccessibleName = "线条粗细"
            };
            _thickness.Items.AddRange(new object[] { "细  ·  1", "中  ·  2", "粗  ·  3" });
            _thickness.SelectedIndexChanged += delegate { ReadOptions(); };
            weight.Controls.Add(_thicknessLabel, 0, 0); weight.Controls.Add(_thickness, 1, 0);
            options.Controls.Add(weight, 0, 2);

            TableLayoutPanel areas = new TableLayoutPanel {
                Name = "FocusAreaChoices", Dock = DockStyle.Top, AutoSize = true,
                ColumnCount = 1, RowCount = 3, Margin = Padding.Empty
            };
            areas.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            for (int row = 0; row < 3; row++) areas.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            _active = Check("高亮活动单元格或选区", "FocusActiveArea");
            _editing = Check("高亮正在编辑的单元格区域", "FocusEditingArea");
            _active.CheckedChanged += delegate { ReadOptions(); };
            _editing.CheckedChanged += delegate { ReadOptions(); };
            areas.Controls.Add(_active, 0, 0); areas.Controls.Add(_editing, 0, 1);
            Label areaHint = TextLabel("编辑区域选项仅在宽条且未高亮活动区域时可用。", "FocusAreaHint");
            areaHint.ForeColor = Color.FromArgb(100, 116, 105);
            areaHint.Margin = new Padding(1, 5, 0, 0);
            areas.Controls.Add(areaHint, 0, 2);
            options.Controls.Add(Section("高亮范围", "FocusAreaGroup", areas), 0, 3);

            TableLayoutPanel previewPanel = new TableLayoutPanel {
                Name = "FocusPreviewPanel", Dock = DockStyle.Top, AutoSize = true,
                ColumnCount = 1, RowCount = 4, Margin = Padding.Empty
            };
            previewPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            previewPanel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            previewPanel.RowStyles.Add(new RowStyle(SizeType.Absolute, 196));
            previewPanel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            previewPanel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            Label previewTitle = TextLabel("效果预览", "FocusPreviewTitle"); previewTitle.Font = _sectionFont;
            previewPanel.Controls.Add(previewTitle, 0, 0);
            _preview = new HighlightPreview { Name = "FocusPreview" };
            previewPanel.Controls.Add(_preview, 0, 1);
            _styleHint = TextLabel("", "FocusStyleHint");
            _styleHint.ForeColor = Color.FromArgb(78, 105, 88);
            _styleHint.Margin = new Padding(0, 10, 0, 0);
            previewPanel.Controls.Add(_styleHint, 0, 2);
            _colorHint = TextLabel("", "FocusColorHint");
            _colorHint.ForeColor = Color.FromArgb(100, 116, 105);
            _colorHint.Margin = new Padding(0, 10, 0, 0);
            previewPanel.Controls.Add(_colorHint, 0, 3);
            body.Controls.Add(previewPanel, 1, 0);

            Label defaultHint = TextLabel("参考预设采用黄色、约 66% 透明度；保留编辑区域与启用状态。", "FocusDefaultHint");
            defaultHint.ForeColor = Color.FromArgb(100, 116, 105);
            defaultHint.Margin = new Padding(0, 12, 0, 10);
            root.Controls.Add(defaultHint, 0, 2);

            TableLayoutPanel footer = new TableLayoutPanel {
                Name = "FocusOptionsFooter", Dock = DockStyle.Top, AutoSize = true,
                ColumnCount = 3, RowCount = 1, Margin = Padding.Empty
            };
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 88));
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 88));
            Button reference = ActionButton("参考默认设置", "FocusReferenceDefaults");
            reference.Anchor = AnchorStyles.Left; reference.Width = 142;
            reference.Click += delegate {
                ApplyAppearance(new HighlightAppearance(Color.FromArgb(255, 192, 0), 86,
                    FocusShape.Cross, FocusStyle.WideStripe, 2, false, Appearance.HighlightEditingArea), true);
            };
            Button accept = ActionButton("确定", "FocusAccept");
            accept.Dock = DockStyle.Fill; accept.DialogResult = DialogResult.OK;
            accept.BackColor = Color.FromArgb(36, 106, 73); accept.ForeColor = Color.White;
            accept.FlatAppearance.BorderColor = accept.BackColor;
            accept.FlatAppearance.MouseOverBackColor = Color.FromArgb(43, 120, 83);
            Button cancel = ActionButton("取消", "FocusCancel");
            cancel.Dock = DockStyle.Fill; cancel.DialogResult = DialogResult.Cancel;
            footer.Controls.Add(reference, 0, 0); footer.Controls.Add(accept, 1, 0); footer.Controls.Add(cancel, 2, 0);
            root.Controls.Add(footer, 0, 3);
            AcceptButton = accept; CancelButton = cancel;
            _tips.SetToolTip(reference, "采用参考安装包 Default Settings 的透明度 66% 与中等线宽；不会更改启用和编辑区域选项。");
            _tips.SetToolTip(_thickness, "仅线条样式使用粗细；宽条和空心保留这个值供切回线条时使用。");

            _synchronizing = true;
            try { _enable.Checked = enabled; }
            finally { _synchronizing = false; }
            ApplyAppearance(appearance, false);
            UpdateEnableStyle();
        }

        private static Label TextLabel(string text, string name)
        {
            return new Label { Name = name, Text = text, AutoSize = true, Dock = DockStyle.Fill,
                UseMnemonic = false, Margin = Padding.Empty, TextAlign = ContentAlignment.MiddleLeft };
        }
        private static TableLayoutPanel ChoiceRow(string name)
        {
            TableLayoutPanel choices = new TableLayoutPanel { Name = name, AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink, Dock = DockStyle.Top,
                ColumnCount = 3, RowCount = 1, Margin = Padding.Empty };
            for (int column = 0; column < 3; column++) choices.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f / 3));
            choices.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            return choices;
        }
        private RadioButton Choice(string text, string name)
        {
            RadioButton choice = new RadioButton { Name = name, Text = text, AutoSize = true,
                Margin = new Padding(0, 3, 14, 3), MinimumSize = new Size(0, 24), Cursor = Cursors.Hand };
            choice.CheckedChanged += delegate { if (choice.Checked) ReadOptions(); };
            return choice;
        }
        private static CheckBox Check(string text, string name)
        {
            return new CheckBox { Name = name, Text = text, AutoSize = true, Dock = DockStyle.Top,
                Margin = new Padding(0, 3, 0, 4), MinimumSize = new Size(0, 24), Cursor = Cursors.Hand };
        }
        private TableLayoutPanel Section(string text, string name, Control content)
        {
            TableLayoutPanel box = new TableLayoutPanel { Name = name, Dock = DockStyle.Top, AutoSize = true,
                ColumnCount = 1, RowCount = 2, BorderStyle = BorderStyle.FixedSingle,
                AutoSizeMode = AutoSizeMode.GrowAndShrink, Padding = new Padding(10, 8, 10, 9),
                Margin = new Padding(0, 0, 0, 10) };
            box.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            box.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            box.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            Label title = TextLabel(text, name + "Title"); title.Font = _sectionFont;
            title.Margin = new Padding(0, 0, 0, 4);
            content.Dock = DockStyle.Top;
            box.Controls.Add(title, 0, 0); box.Controls.Add(content, 0, 1); return box;
        }
        private static Button ActionButton(string text, string name)
        {
            Button button = new Button { Name = name, Text = text, Height = 34, FlatStyle = FlatStyle.Flat,
                BackColor = Color.FromArgb(249, 251, 249), Margin = new Padding(6, 0, 0, 0),
                Cursor = Cursors.Hand, UseVisualStyleBackColor = false };
            button.FlatAppearance.BorderColor = Color.FromArgb(205, 216, 208);
            button.FlatAppearance.MouseOverBackColor = Color.FromArgb(232, 240, 234);
            return button;
        }
        private void ReadOptions()
        {
            if (_synchronizing || _thickness.SelectedIndex < 0) return;
            FocusShape shape = _horizontal.Checked ? FocusShape.Horizontal : _vertical.Checked ? FocusShape.Vertical : FocusShape.Cross;
            FocusStyle style = _hollow.Checked ? FocusStyle.Hollow : _line.Checked ? FocusStyle.Line : FocusStyle.WideStripe;
            ApplyAppearance(Appearance.WithOptions(shape, style, _thickness.SelectedIndex + 1, _active.Checked, _editing.Checked), true);
        }
        private void ApplyAppearance(HighlightAppearance appearance, bool notify)
        {
            bool changed = !Appearance.SameAs(appearance);
            Appearance = appearance;
            _synchronizing = true;
            try
            {
                _cross.Checked = appearance.Shape == FocusShape.Cross;
                _horizontal.Checked = appearance.Shape == FocusShape.Horizontal;
                _vertical.Checked = appearance.Shape == FocusShape.Vertical;
                _wide.Checked = appearance.Style == FocusStyle.WideStripe;
                _hollow.Checked = appearance.Style == FocusStyle.Hollow;
                _line.Checked = appearance.Style == FocusStyle.Line;
                _thickness.SelectedIndex = appearance.Thickness - 1;
                _active.Checked = appearance.HighlightActiveArea;
                _editing.Checked = appearance.HighlightEditingArea;
                _thicknessLabel.Enabled = _thickness.Enabled = appearance.Style == FocusStyle.Line;
                _active.Enabled = appearance.Style == FocusStyle.WideStripe;
                _editing.Enabled = appearance.Style == FocusStyle.WideStripe && !appearance.HighlightActiveArea;
                _styleHint.Text = appearance.Style == FocusStyle.WideStripe
                    ? "宽条深浅由主面板控制，条带按单元格或选区的行高、列宽延伸。"
                    : appearance.Style == FocusStyle.Hollow
                        ? "空心只绘制不透明轮廓，主面板的深浅和线条粗细不参与此样式。"
                        : "线条使用不透明颜色，可选择细、中、粗。";
                _colorHint.Text = "当前颜色 " + appearance.Hex + "\r\n颜色与宽条深浅请在主面板调整。";
                _preview.Appearance = appearance; _preview.Invalidate();
            }
            finally { _synchronizing = false; }
            if (changed && notify && AppearanceChanged != null) AppearanceChanged(appearance);
        }
        private void UpdateEnableStyle()
        {
            bool enabled = _enable.Checked;
            _enable.Text = enabled ? "高亮已开启" : "高亮已暂停";
            _enable.BackColor = enabled ? Color.FromArgb(36, 106, 73) : Color.FromArgb(223, 230, 225);
            _enable.ForeColor = enabled ? Color.White : ForeColor;
            _enable.FlatAppearance.CheckedBackColor = _enable.BackColor;
            _enable.FlatAppearance.MouseOverBackColor = enabled ? Color.FromArgb(43, 120, 83) : Color.FromArgb(208, 220, 212);
        }
        internal void SynchronizeEnabled(bool enabled)
        {
            _synchronizing = true;
            try { _enable.Checked = enabled; UpdateEnableStyle(); }
            finally { _synchronizing = false; }
        }
        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            if (DialogResult == DialogResult.None) DialogResult = DialogResult.Cancel;
            base.OnFormClosing(e);
        }
        protected override void Dispose(bool disposing)
        {
            bool release = disposing && !_resourcesDisposed;
            if (release) { _resourcesDisposed = true; _tips.Dispose(); }
            base.Dispose(disposing);
            if (release) { _headingFont.Dispose(); _sectionFont.Dispose(); _bodyFont.Dispose(); }
        }
    }
}
