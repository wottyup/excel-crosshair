using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace ExcelCrosshair
{
    internal sealed class ColorSwatch : Button
    {
        internal Color SwatchColor { get; private set; }
        internal bool Selected;
        internal Action<ColorSwatch, Keys> Navigate;
        internal ColorSwatch(Color color, string description)
        {
            SwatchColor = color;
            AccessibleName = description;
            AccessibleRole = AccessibleRole.PushButton;
            FlatStyle = FlatStyle.Flat;
            FlatAppearance.BorderSize = 0;
            Cursor = Cursors.Hand;
            Dock = DockStyle.Fill;
            Margin = new Padding(2, 1, 2, 1);
            MinimumSize = new Size(18, 18);
            TabStop = false;
        }
        protected override bool IsInputKey(Keys keyData)
        {
            Keys key = keyData & Keys.KeyCode;
            return key == Keys.Left || key == Keys.Right || key == Keys.Up || key == Keys.Down || base.IsInputKey(keyData);
        }
        protected override void OnKeyDown(KeyEventArgs e)
        {
            if (Navigate != null && (e.KeyCode == Keys.Left || e.KeyCode == Keys.Right || e.KeyCode == Keys.Up || e.KeyCode == Keys.Down))
            {
                Navigate(this, e.KeyCode); e.Handled = true; e.SuppressKeyPress = true;
            }
            else base.OnKeyDown(e);
        }
        protected override void OnPaint(PaintEventArgs e)
        {
            Rectangle rect = new Rectangle(2, 2, Math.Max(1, Width - 5), Math.Max(1, Height - 5));
            e.Graphics.Clear(BackColor);
            using (Brush brush = new SolidBrush(SwatchColor)) e.Graphics.FillRectangle(brush, rect);
            using (Pen border = new Pen(Color.FromArgb(192, 200, 201))) e.Graphics.DrawRectangle(border, rect);
            if (Selected)
            {
                using (Pen ring = new Pen(Color.FromArgb(31, 101, 72), 2))
                    e.Graphics.DrawRectangle(ring, 1, 1, Math.Max(1, Width - 3), Math.Max(1, Height - 3));
                Color ink = SwatchColor.GetBrightness() > .58 ? Color.FromArgb(25, 43, 35) : Color.White;
                using (Pen tick = new Pen(ink, 2))
                {
                    float x = Width * .5f, y = Height * .5f;
                    e.Graphics.DrawLines(tick, new[] { new PointF(x - 4, y), new PointF(x - 1, y + 3), new PointF(x + 5, y - 4) });
                }
            }
            if (Focused) ControlPaint.DrawFocusRectangle(e.Graphics, ClientRectangle);
        }
        protected override void OnGotFocus(EventArgs e) { base.OnGotFocus(e); Invalidate(); }
        protected override void OnLostFocus(EventArgs e) { base.OnLostFocus(e); Invalidate(); }
    }

    internal sealed class ColorPalette : TableLayoutPanel
    {
        private readonly List<ColorSwatch> _swatches = new List<ColorSwatch>();
        private readonly ToolTip _tips;
        internal event Action<Color> ColorChosen;
        internal ColorPalette(bool theme, ToolTip tips)
        {
            _tips = tips;
            Dock = DockStyle.Fill;
            Margin = Padding.Empty;
            ColumnCount = 10; RowCount = theme ? 6 : 1;
            for (int col = 0; col < 10; col++) ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 10));
            for (int row = 0; row < RowCount; row++)
            {
                RowStyles.Add(new RowStyle(SizeType.Percent, 100f / RowCount));
                for (int col = 0; col < 10; col++)
                {
                    Color color = theme ? HighlightPalette.Tone(col, row) : HighlightPalette.Standard[col];
                    string description = theme ? HighlightPalette.Names[col] + (row == 0 ? "，基色" : "，色阶 " + row) : "标准颜色 " + (col + 1);
                    ColorSwatch swatch = new ColorSwatch(color, description + "，" + new HighlightAppearance(color, 55).Hex);
                    swatch.Name = (theme ? "Theme" : "Standard") + row + "_" + col;
                    if (theme && row == 0) swatch.Margin = new Padding(2, 1, 2, 7);
                    swatch.Navigate = Navigate;
                    swatch.Click += delegate(object sender, EventArgs args)
                    {
                        if (ColorChosen != null) ColorChosen(((ColorSwatch)sender).SwatchColor);
                    };
                    _tips.SetToolTip(swatch, swatch.AccessibleName);
                    Controls.Add(swatch, col, row); _swatches.Add(swatch);
                }
            }
            _swatches[0].TabStop = true;
        }
        internal void SelectColor(Color color)
        {
            bool tabSet = false;
            foreach (ColorSwatch swatch in _swatches)
            {
                swatch.Selected = swatch.SwatchColor.ToArgb() == color.ToArgb();
                swatch.AccessibleDescription = swatch.Selected ? "当前颜色" : null;
                swatch.TabStop = swatch.Selected && !tabSet;
                if (swatch.TabStop) tabSet = true;
                swatch.Invalidate();
            }
            if (!tabSet) _swatches[0].TabStop = true;
        }
        private void Navigate(ColorSwatch from, Keys key)
        {
            int offset = key == Keys.Left ? -1 : key == Keys.Right ? 1 : key == Keys.Up ? -10 : 10;
            int index = (_swatches.IndexOf(from) + offset + _swatches.Count) % _swatches.Count;
            _swatches[index].Focus(); _swatches[index].PerformClick();
        }
    }

    internal sealed class HighlightPreview : Control
    {
        internal HighlightAppearance Appearance = HighlightAppearance.Default;
        internal HighlightPreview()
        {
            DoubleBuffered = true;
            Dock = DockStyle.Fill;
            Margin = new Padding(0, 4, 0, 0);
            AccessibleName = "高亮效果预览：选区内部留空，行列向外延伸";
            BackColor = Color.FromArgb(252, 253, 252);
        }
        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            if (Width < 80 || Height < 80) return;
            float scale = Math.Max(1, Font.Size / 9f);
            int header = (int)(24 * scale), left = (int)(28 * scale);
            int cw = (Width - left - 2) / 5, ch = (Height - header - 2) / 6;
            Rectangle grid = new Rectangle(left, header, cw * 5, ch * 6);
            Rectangle selected = new Rectangle(left + cw, header + ch * 2, cw * 2, ch * 2);
            using (Brush headers = new SolidBrush(Color.FromArgb(236, 242, 238)))
            using (Brush selection = new SolidBrush(Color.FromArgb(227, 233, 229)))
            using (Pen line = new Pen(Color.FromArgb(217, 224, 220)))
            using (Pen border = new Pen(Color.FromArgb(32, 115, 70), 2))
            {
                e.Graphics.FillRectangle(headers, 0, 0, Width, header);
                e.Graphics.FillRectangle(headers, 0, 0, left, Height);
                e.Graphics.FillRectangle(selection, selected);
                e.Graphics.FillRectangle(Brushes.White, selected.X, selected.Y, cw, ch);
                for (int col = 0; col <= 5; col++) e.Graphics.DrawLine(line, left + cw * col, 0, left + cw * col, grid.Bottom);
                for (int row = 0; row <= 6; row++) e.Graphics.DrawLine(line, 0, header + ch * row, grid.Right, header + ch * row);
                for (int col = 0; col < 5; col++)
                    TextRenderer.DrawText(e.Graphics, ((char)('A' + col)).ToString(), Font,
                        new Rectangle(left + cw * col, 0, cw, header), Color.FromArgb(85, 105, 94), TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
                for (int row = 0; row < 6; row++)
                    TextRenderer.DrawText(e.Graphics, (row + 1).ToString(), Font,
                        new Rectangle(0, header + ch * row, left, ch), Color.FromArgb(85, 105, 94), TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
                for (int row = 0; row < 6; row++)
                    for (int col = 0; col < 5; col++)
                        TextRenderer.DrawText(e.Graphics, ((row + 1) * 12 + col * 7).ToString(), Font,
                            new Rectangle(left + cw * col, header + ch * row, cw - 6, ch), Color.FromArgb(68, 82, 74), TextFormatFlags.Right | TextFormatFlags.VerticalCenter);
                Frame frame = new Frame { Bounds = new Rectangle(0, 0, Width, Height) };
                frame.Bands.Add(new Band(grid, selected));
                using (Bitmap overlay = OverlayWindow.Draw(frame, Appearance)) e.Graphics.DrawImageUnscaled(overlay, 0, 0);
                e.Graphics.DrawRectangle(border, selected);
                e.Graphics.DrawRectangle(line, 0, 0, Width - 1, Height - 1);
            }
        }
    }

    internal sealed class SettingsForm : Form
    {
        private readonly ToolTip _tips = new ToolTip();
        private readonly Font _bodyFont, _headingFont, _sectionFont;
        private readonly CheckBox _enable;
        private readonly ColorPalette _theme, _standard;
        private readonly HighlightPreview _preview;
        private readonly TrackBar _strength;
        private readonly Label _strengthValue, _hex, _status, _notice;
        private readonly Panel _chip;
        private bool _synchronizing, _closing;
        private bool _resourcesDisposed;
        internal bool PreviewOnly;
        protected override bool ShowWithoutActivation { get { return PreviewOnly || base.ShowWithoutActivation; } }
        internal HighlightAppearance Appearance { get; private set; }
        internal event Action<HighlightAppearance> AppearanceChanged;
        internal event Action<bool> EnableChanged;
        internal event Action HideRequested, ExitRequested;

        internal SettingsForm(UserSettings settings)
        {
            Text = "Excel 十字光标";
            Name = "CrosshairSettings";
            AutoScaleDimensions = new SizeF(96, 96);
            AutoScaleMode = AutoScaleMode.Dpi;
            _bodyFont = new Font("Microsoft YaHei UI", 9f);
            _headingFont = new Font(_bodyFont.FontFamily, 17f, FontStyle.Bold);
            _sectionFont = new Font(_bodyFont, FontStyle.Bold);
            Font = _bodyFont;
            BackColor = Color.FromArgb(248, 250, 248);
            ForeColor = Color.FromArgb(36, 53, 44);
            ClientSize = new Size(712, 548);
            MinimumSize = new Size(680, 587);
            StartPosition = FormStartPosition.CenterScreen;
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch (ArgumentException) { }

            TableLayoutPanel root = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(24, 18, 24, 14), ColumnCount = 1, RowCount = 4 };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 68));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 55));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 49));
            Controls.Add(root);

            TableLayoutPanel header = new TableLayoutPanel { Dock = DockStyle.Fill, Margin = Padding.Empty, ColumnCount = 2, RowCount = 2 };
            header.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            header.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 136));
            header.RowStyles.Add(new RowStyle(SizeType.Absolute, 35)); header.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            Label title = Label("十字光标", _headingFont); title.TextAlign = ContentAlignment.MiddleLeft;
            header.Controls.Add(title, 0, 0);
            Label subtitle = Label("Excel 阅读辅助  /  颜色与深浅", null); subtitle.ForeColor = Color.FromArgb(100, 116, 105);
            header.Controls.Add(subtitle, 0, 1);
            _enable = new CheckBox { Name = "EnableCrosshair", Appearance = System.Windows.Forms.Appearance.Button, Dock = DockStyle.Top,
                Height = 39, TextAlign = ContentAlignment.MiddleCenter, FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand, Margin = new Padding(8, 3, 0, 0) };
            _enable.FlatAppearance.BorderSize = 0;
            _enable.CheckedChanged += delegate { if (!_synchronizing && EnableChanged != null) EnableChanged(_enable.Checked); };
            header.Controls.Add(_enable, 1, 0); header.SetRowSpan(_enable, 2); root.Controls.Add(header, 0, 0);

            TableLayoutPanel body = new TableLayoutPanel { Dock = DockStyle.Fill, Margin = Padding.Empty, ColumnCount = 2, RowCount = 1 };
            body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 53)); body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 47));
            root.Controls.Add(body, 0, 1);
            TableLayoutPanel colors = new TableLayoutPanel { Dock = DockStyle.Fill, Margin = new Padding(0, 0, 28, 4), ColumnCount = 1, RowCount = 7 };
            colors.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            foreach (int height in new[] { 25, 174, 30, 29, 42, 29 }) colors.RowStyles.Add(new RowStyle(SizeType.Absolute, height));
            colors.RowStyles.Add(new RowStyle(SizeType.Percent, 100)); body.Controls.Add(colors, 0, 0);
            colors.Controls.Add(Label("主题颜色", _sectionFont), 0, 0);
            _theme = new ColorPalette(true, _tips); colors.Controls.Add(_theme, 0, 1);
            colors.Controls.Add(Label("标准颜色", _sectionFont), 0, 2);
            _standard = new ColorPalette(false, _tips); colors.Controls.Add(_standard, 0, 3);
            _theme.ColorChosen += ChooseColor; _standard.ColorChosen += ChooseColor;

            TableLayoutPanel custom = new TableLayoutPanel { Dock = DockStyle.Fill, Margin = new Padding(2, 7, 0, 0), ColumnCount = 3 };
            custom.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 24)); custom.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100)); custom.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 112));
            _chip = new Panel { Size = new Size(19, 19), Anchor = AnchorStyles.Left, BorderStyle = BorderStyle.FixedSingle, Margin = Padding.Empty };
            _hex = Label("", null); _hex.Margin = new Padding(7, 0, 0, 0); _hex.Name = "CurrentColorHex";
            Button other = Button("其他颜色…", "CustomColor"); other.Click += delegate { PickCustomColor(); };
            custom.Controls.Add(_chip, 0, 0); custom.Controls.Add(_hex, 1, 0); custom.Controls.Add(other, 2, 0);
            colors.Controls.Add(custom, 0, 4);
            LinkLabel defaults = new LinkLabel { Name = "RestoreDefaults", Text = "恢复默认颜色与深浅", Dock = DockStyle.Fill, Margin = new Padding(2, 5, 0, 0),
                LinkColor = Color.FromArgb(39, 111, 78), ActiveLinkColor = Color.FromArgb(25, 81, 54), LinkBehavior = LinkBehavior.HoverUnderline };
            defaults.LinkClicked += delegate {
                ApplyAppearance(new HighlightAppearance(HighlightAppearance.Default.Color, HighlightAppearance.Default.Alpha,
                    Appearance.Shape, Appearance.Style, Appearance.Thickness, Appearance.HighlightActiveArea, Appearance.HighlightEditingArea), true);
            };
            colors.Controls.Add(defaults, 0, 5);

            TableLayoutPanel effect = new TableLayoutPanel { Dock = DockStyle.Fill, Margin = Padding.Empty, ColumnCount = 1, RowCount = 7 };
            effect.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            foreach (int height in new[] { 25, 176, 39, 42, 23, 36 }) effect.RowStyles.Add(new RowStyle(SizeType.Absolute, height));
            effect.RowStyles.Add(new RowStyle(SizeType.Percent, 100)); body.Controls.Add(effect, 1, 0);
            effect.Controls.Add(Label("效果预览", _sectionFont), 0, 0);
            _preview = new HighlightPreview(); effect.Controls.Add(_preview, 0, 1);
            TableLayoutPanel strengthHeading = new TableLayoutPanel { Dock = DockStyle.Fill, Margin = new Padding(0, 7, 0, 0), ColumnCount = 2 };
            strengthHeading.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100)); strengthHeading.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 58));
            strengthHeading.Controls.Add(Label("深浅", _sectionFont), 0, 0);
            _strengthValue = Label("", _sectionFont); _strengthValue.Name = "StrengthValue"; _strengthValue.TextAlign = ContentAlignment.MiddleRight;
            strengthHeading.Controls.Add(_strengthValue, 1, 0); effect.Controls.Add(strengthHeading, 0, 2);
            _strength = new TrackBar { Name = "StrengthSlider", Minimum = 0, Maximum = 100, SmallChange = 1, LargeChange = 5, TickStyle = TickStyle.None,
                Dock = DockStyle.Fill, Margin = new Padding(0), AccessibleName = "宽条高亮深浅，0% 最浅，100% 最深" };
            _strength.ValueChanged += delegate { if (!_synchronizing) ApplyAppearance(Appearance.WithStrength(_strength.Value), true); };
            effect.Controls.Add(_strength, 0, 3);
            TableLayoutPanel ends = new TableLayoutPanel { Dock = DockStyle.Fill, Margin = Padding.Empty, ColumnCount = 2 };
            ends.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50)); ends.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            Label lighter = Label("浅", null), darker = Label("深", null); darker.TextAlign = ContentAlignment.MiddleRight;
            lighter.ForeColor = darker.ForeColor = Color.FromArgb(104, 117, 109);
            ends.Controls.Add(lighter, 0, 0); ends.Controls.Add(darker, 1, 0); effect.Controls.Add(ends, 0, 4);
            LinkLabel hint = new LinkLabel { Text = "高亮设置…  形状、样式与范围", Name = "OpenFocusOptions", Dock = DockStyle.Fill,
                Margin = Padding.Empty, TextAlign = ContentAlignment.MiddleLeft, LinkColor = Color.FromArgb(39, 111, 78),
                LinkBehavior = LinkBehavior.HoverUnderline };
            hint.LinkClicked += delegate { ShowFocusOptions(); };
            effect.Controls.Add(hint, 0, 5);

            _status = Label("等待 Excel 工作表…", null); _status.Name = "ConnectionStatus";
            _status.BackColor = Color.FromArgb(233, 240, 234); _status.Padding = new Padding(12, 5, 12, 5); _status.Margin = new Padding(0, 8, 0, 3);
            _status.AutoEllipsis = true; root.Controls.Add(_status, 0, 2);
            TableLayoutPanel footer = new TableLayoutPanel { Dock = DockStyle.Fill, Margin = new Padding(0, 10, 0, 0), ColumnCount = 4 };
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100)); footer.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 76));
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 66)); footer.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 124));
            _notice = Label("设置自动保存", null); _notice.AutoEllipsis = true; _notice.ForeColor = Color.FromArgb(104, 117, 109);
            footer.Controls.Add(_notice, 0, 0);
            Button about = Button("关于", "OpenAbout");
            about.Click += delegate { using (AboutForm dialog = new AboutForm()) dialog.ShowDialog(this); };
            Button exit = Button("退出", "ExitApplication"); exit.Click += delegate { if (ExitRequested != null) ExitRequested(); };
            Button hide = Button("收起到托盘", "HideToTray"); hide.Click += delegate { if (HideRequested != null) HideRequested(); };
            footer.Controls.Add(about, 1, 0); footer.Controls.Add(exit, 2, 0); footer.Controls.Add(hide, 3, 0); root.Controls.Add(footer, 0, 3);
            _tips.SetToolTip(hide, "关闭面板后继续高亮；从托盘可以打开设置或退出程序。");
            ApplyAppearance(settings.Appearance, false);
            SetState(settings.Enabled, "等待 Excel：请打开微软 Excel 工作表。", true);
        }
        private static Label Label(string text, Font font)
        {
            Label label = new Label { Text = text, Dock = DockStyle.Fill, Margin = Padding.Empty, TextAlign = ContentAlignment.MiddleLeft, UseMnemonic = false };
            if (font != null) label.Font = font;
            return label;
        }
        private static Button Button(string text, string name)
        {
            Button button = new Button { Text = text, Name = name, Dock = DockStyle.Fill, FlatStyle = FlatStyle.Flat, BackColor = Color.FromArgb(249, 251, 249),
                Margin = new Padding(3, 0, 0, 0), Cursor = Cursors.Hand, UseVisualStyleBackColor = false };
            button.FlatAppearance.BorderColor = Color.FromArgb(205, 216, 208);
            button.FlatAppearance.MouseOverBackColor = Color.FromArgb(232, 240, 234);
            return button;
        }
        private void ChooseColor(Color color)
        {
            ApplyAppearance(Appearance.WithColor(color), true);
        }
        internal void ShowFocusOptions(Func<FocusOptionsForm> create = null)
        {
            HighlightAppearance before = Appearance; bool enabled = _enable.Checked;
            using (FocusOptionsForm dialog = create == null ? new FocusOptionsForm(Appearance, enabled) : create())
            {
                EventHandler syncEnabled = delegate { dialog.SynchronizeEnabled(_enable.Checked); };
                _enable.CheckedChanged += syncEnabled;
                dialog.AppearanceChanged += delegate(HighlightAppearance appearance) { ApplyAppearance(appearance, true); };
                dialog.EnableChanged += delegate(bool value) { if (EnableChanged != null) EnableChanged(value); };
                try
                {
                    if (dialog.ShowDialog(this) != DialogResult.OK)
                    {
                        ApplyAppearance(before, true);
                        if (EnableChanged != null) EnableChanged(enabled);
                    }
                }
                finally { _enable.CheckedChanged -= syncEnabled; }
            }
        }
        private void PickCustomColor()
        {
            using (ColorDialog dialog = new ColorDialog { Color = Appearance.Color, FullOpen = true, SolidColorOnly = true })
                if (dialog.ShowDialog(this) == DialogResult.OK) ChooseColor(dialog.Color);
        }
        internal void ApplyAppearance(HighlightAppearance appearance, bool notify)
        {
            bool changed = Appearance == null || !Appearance.SameAs(appearance);
            Appearance = appearance;
            _synchronizing = true;
            try
            {
                _theme.SelectColor(appearance.Color); _standard.SelectColor(appearance.Color);
                _chip.BackColor = appearance.Color; _hex.Text = appearance.Hex;
                _strength.Value = appearance.Strength; _strengthValue.Text = appearance.Strength + "%";
                _strength.Enabled = appearance.Style == FocusStyle.WideStripe;
                _tips.SetToolTip(_strength, _strength.Enabled ? "调整宽条填充深浅；轮廓始终保持清晰。" : "空心和线条为不透明样式，深浅仅对宽条填充生效。");
                _preview.Appearance = appearance; _preview.Invalidate();
            }
            finally { _synchronizing = false; }
            if (changed && notify && AppearanceChanged != null) AppearanceChanged(appearance);
        }
        internal void SetState(bool enabled, string status, bool hotkey)
        {
            _synchronizing = true;
            try
            {
                _enable.Checked = enabled;
                _enable.Text = (enabled ? "已开启" : "已暂停") + (hotkey ? "  ·  F9" : "");
                _enable.BackColor = enabled ? Color.FromArgb(36, 106, 73) : Color.FromArgb(223, 230, 225);
                _enable.FlatAppearance.CheckedBackColor = _enable.BackColor;
                _enable.FlatAppearance.MouseOverBackColor = enabled ? Color.FromArgb(43, 120, 83) : Color.FromArgb(208, 220, 212);
                _enable.FlatAppearance.MouseDownBackColor = enabled ? Color.FromArgb(28, 85, 57) : Color.FromArgb(196, 210, 201);
                _enable.ForeColor = enabled ? Color.White : ForeColor;
            }
            finally { _synchronizing = false; }
            _status.Text = enabled ? (status ?? "等待 Excel 工作表…") : "已暂停高亮，点击上方开关可恢复。";
            if (!hotkey) _status.Text += "  F9 已被占用，可使用面板开关。";
            _tips.SetToolTip(_status, _status.Text);
        }
        internal void SetNotice(string notice)
        {
            _notice.Text = notice ?? "设置自动保存";
            _notice.ForeColor = notice == null ? Color.FromArgb(104, 117, 109) : Color.FromArgb(159, 79, 35);
            _tips.SetToolTip(_notice, _notice.Text);
        }
        internal void RestoreForUser()
        {
            if (IsDisposed) return;
            WindowState = FormWindowState.Normal;
            ShowInTaskbar = true;
            Show();
            // Restore after the first Show too: the launcher's show command may
            // otherwise leave a first-created window minimized.
            WindowState = FormWindowState.Normal;
            Rectangle area = Screen.FromRectangle(Bounds).WorkingArea;
            bool intersects = false;
            foreach (Screen screen in Screen.AllScreens)
                if (screen.WorkingArea.IntersectsWith(Bounds)) { intersects = true; break; }
            if (!intersects)
            {
                area = Screen.FromPoint(Cursor.Position).WorkingArea;
                Location = new Point(area.Left + Math.Max(0, (area.Width - Width) / 2),
                    area.Top + Math.Max(0, (area.Height - Height) / 2));
            }
            else Location = new Point(Math.Max(area.Left, Math.Min(Left, area.Right - Width)),
                Math.Max(area.Top, Math.Min(Top, area.Bottom - Height)));
            if (!PreviewOnly) { BringToFront(); Activate(); }
        }
        internal void CloseForExit() { _closing = true; Close(); }
        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            if (!_closing && e.CloseReason == CloseReason.UserClosing)
            {
                e.Cancel = true;
                if (HideRequested != null) HideRequested();
            }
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
