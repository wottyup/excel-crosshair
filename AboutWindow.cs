using System;
using System.ComponentModel;
using System.Diagnostics;
using System.Drawing;
using System.Windows.Forms;

namespace ExcelCrosshair
{
    internal sealed class AboutForm : Form
    {
        internal const string RepositoryUrl = "https://github.com/wottyup/excel-crosshair";
        private readonly Font _bodyFont, _titleFont;
        private bool _fontsDisposed;

        internal AboutForm()
        {
            Name = "CrosshairAbout";
            Text = "关于 Excel 十字光标";
            AutoScaleDimensions = new SizeF(96, 96);
            AutoScaleMode = AutoScaleMode.Dpi;
            _bodyFont = new Font("Microsoft YaHei UI", 9f);
            _titleFont = new Font(_bodyFont.FontFamily, 15f, FontStyle.Bold);
            Font = _bodyFont;
            BackColor = Color.FromArgb(248, 250, 248);
            ForeColor = Color.FromArgb(36, 53, 44);
            ClientSize = new Size(472, 224);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = MinimizeBox = false;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterParent;

            TableLayoutPanel layout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 5,
                Padding = new Padding(24, 18, 24, 18), Margin = Padding.Empty };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            foreach (int height in new[] { 36, 26, 32, 34 }) layout.RowStyles.Add(new RowStyle(SizeType.Absolute, height));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            Controls.Add(layout);

            layout.Controls.Add(new Label { Name = "AboutProduct", Text = "Excel 十字光标", Font = _titleFont,
                Dock = DockStyle.Fill, Margin = Padding.Empty, TextAlign = ContentAlignment.MiddleLeft }, 0, 0);
            layout.Controls.Add(new Label { Name = "AboutVersion", Text = "版本 " + BuildInfo.Version,
                ForeColor = Color.FromArgb(100, 116, 105), Dock = DockStyle.Fill, Margin = Padding.Empty,
                TextAlign = ContentAlignment.MiddleLeft }, 0, 1);
            layout.Controls.Add(new Label { Text = "开源地址", Dock = DockStyle.Fill, Margin = new Padding(0, 8, 0, 0),
                TextAlign = ContentAlignment.MiddleLeft }, 0, 2);

            LinkLabel repository = new LinkLabel { Name = "OpenSourceLink", Text = RepositoryUrl,
                AccessibleName = "GitHub 开源仓库", AccessibleDescription = RepositoryUrl,
                Dock = DockStyle.Fill, Margin = Padding.Empty, TextAlign = ContentAlignment.MiddleLeft,
                LinkColor = Color.FromArgb(39, 111, 78), ActiveLinkColor = Color.FromArgb(25, 81, 54),
                VisitedLinkColor = Color.FromArgb(39, 111, 78), LinkBehavior = LinkBehavior.HoverUnderline };
            repository.LinkClicked += delegate
            {
                try
                {
                    using (Process browser = Process.Start(new ProcessStartInfo(RepositoryUrl) { UseShellExecute = true })) { }
                    repository.LinkVisited = true;
                }
                catch (Win32Exception) { ShowLinkError(); }
                catch (InvalidOperationException) { ShowLinkError(); }
            };
            layout.Controls.Add(repository, 0, 3);

            Button close = new Button { Name = "CloseAbout", Text = "关闭", Size = new Size(88, 32),
                Anchor = AnchorStyles.Right | AnchorStyles.Bottom, DialogResult = DialogResult.OK,
                FlatStyle = FlatStyle.Flat, BackColor = Color.FromArgb(249, 251, 249), Cursor = Cursors.Hand, Margin = Padding.Empty };
            close.FlatAppearance.BorderColor = Color.FromArgb(205, 216, 208);
            close.FlatAppearance.MouseOverBackColor = Color.FromArgb(232, 240, 234);
            layout.Controls.Add(close, 0, 4);
            AcceptButton = CancelButton = close;
        }

        private void ShowLinkError()
        {
            MessageBox.Show(this, "未能打开默认浏览器，请在浏览器中访问：\n\n" + RepositoryUrl,
                "打开开源地址", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        protected override void Dispose(bool disposing)
        {
            base.Dispose(disposing);
            if (disposing && !_fontsDisposed)
            {
                _fontsDisposed = true; _titleFont.Dispose(); _bodyFont.Dispose();
            }
        }
    }
}
