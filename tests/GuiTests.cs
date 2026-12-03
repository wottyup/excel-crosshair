using System;
using System.Drawing;
using System.IO;
using System.Windows.Forms;

namespace ExcelCrosshair
{
    internal static class GuiTests
    {
        private static void Check(bool condition, string description)
        {
            if (!condition) throw new Exception("FAIL: " + description);
            Console.WriteLine("PASS: " + description);
        }
        private static void CheckSettings(string folder)
        {
            string path = Path.Combine(folder, "settings.json"), warning;
            UserSettings initial = SettingsStore.Load(path, out warning);
            Check(warning == null && initial.Appearance.SameAs(HighlightAppearance.Default) && initial.Enabled,
                "missing settings preserve the original blue/55 default");
            UserSettings custom = UserSettings.From(new HighlightAppearance(Color.FromArgb(232, 144, 51), 119), false);
            Check(SettingsStore.Save(path, custom, out warning), "custom appearance can be saved");
            UserSettings reloaded = SettingsStore.Load(path, out warning);
            Check(warning == null && !reloaded.Enabled && reloaded.Appearance.SameAs(custom.Appearance),
                "color, exact alpha and enabled state survive restart");
            using (FileStream locked = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.None))
                Check(!SettingsStore.Save(path, UserSettings.Default, out warning) && warning != null,
                    "a locked settings file produces a visible save warning");
            Check(SettingsStore.Load(path, out warning).Appearance.SameAs(custom.Appearance)
                && Directory.GetFiles(folder, "*.tmp").Length == 0, "failed atomic save preserves the previous settings and cleans up temporary files");
            string[] invalid = { "broken JSON", "null", "{}", "{\"ColorHex\":\"#ZZZZZZ\",\"Opacity\":55,\"Enabled\":true}",
                "{\"ColorHex\":\"#3B7AE0\",\"Opacity\":256,\"Enabled\":false}", new string('x', 16385) };
            foreach (string value in invalid)
            {
                File.WriteAllText(path, value);
                UserSettings fallback = SettingsStore.Load(path, out warning);
                Check(warning != null && fallback.Enabled && fallback.Appearance.SameAs(HighlightAppearance.Default),
                    "invalid or incomplete settings safely restore defaults (" + Math.Min(16385, value.Length) + " bytes)");
            }
            Check(SettingsStore.Save(path, UserSettings.Default, out warning)
                && SettingsStore.Load(path, out warning).Appearance.SameAs(HighlightAppearance.Default), "valid settings replace damaged configuration");
            for (int col = 2; col < 10; col++)
                Check(HighlightPalette.Tone(col, 1).GetBrightness() > HighlightPalette.Tone(col, 2).GetBrightness()
                    && HighlightPalette.Tone(col, 2).GetBrightness() > HighlightPalette.Tone(col, 3).GetBrightness()
                    && HighlightPalette.Tone(col, 3).GetBrightness() > HighlightPalette.Tone(col, 4).GetBrightness()
                    && HighlightPalette.Tone(col, 4).GetBrightness() > HighlightPalette.Tone(col, 5).GetBrightness(),
                    "theme column " + col + " offers ordered light-to-dark shades");
        }
        private static SettingsForm CreatePreview()
        {
            SettingsForm form = new SettingsForm(UserSettings.Default) { PreviewOnly = true, ShowInTaskbar = false, StartPosition = FormStartPosition.Manual, Location = new Point(-30000, -30000) };
            form.Show(); form.PerformLayout();
            return form;
        }
        private static void CheckVisibleLayout(Control parent)
        {
            foreach (Control child in parent.Controls)
            {
                if (!child.Visible) continue;
                if (!(child.Width > 0 && child.Height > 0 && child.Left >= 0 && child.Top >= 0
                    && child.Right <= parent.ClientSize.Width + 1 && child.Bottom <= parent.ClientSize.Height + 1))
                    throw new Exception("FAIL: layout overflows: " + (String.IsNullOrEmpty(child.Name) ? child.GetType().Name : child.Name));
                CheckVisibleLayout(child);
            }
        }
        private static void SavePreview(SettingsForm form, string folder, string name)
        {
            if (String.IsNullOrEmpty(folder)) return;
            Directory.CreateDirectory(folder);
            using (Bitmap bitmap = new Bitmap(form.Width, form.Height))
            {
                form.DrawToBitmap(bitmap, new Rectangle(Point.Empty, form.Size));
                bitmap.Save(Path.Combine(folder, name), System.Drawing.Imaging.ImageFormat.Png);
            }
        }
        private static void CheckForm(string previewFolder)
        {
            using (SettingsForm form = CreatePreview())
            {
                int changes = 0;
                form.AppearanceChanged += delegate { changes++; };
                SavePreview(form, previewFolder, "gui-default.png");
                Button orange = (Button)form.Controls.Find("Theme0_5", true)[0];
                orange.PerformClick();
                Check(form.Appearance.Color.ToArgb() == HighlightPalette.Theme[5].ToArgb() && changes == 1,
                    "a palette click immediately changes the appearance once");
                TrackBar slider = (TrackBar)form.Controls.Find("StrengthSlider", true)[0];
                slider.Value = 47;
                Check(form.Appearance.Strength == 47 && changes == 2, "strength slider immediately updates the same appearance model");
                form.ApplyAppearance(HighlightAppearance.Default, true);
                Check(slider.Value == 22 && form.Appearance.Alpha == 55 && changes == 3, "restore defaults keeps the original exact alpha");
                form.SetState(false, "Paused", true);
                Check(!((CheckBox)form.Controls.Find("EnableCrosshair", true)[0]).Checked && changes == 3,
                    "state synchronization does not change appearance or trigger saving");
                form.SetState(true, "已连接到微软 Excel；F9 可暂停高亮。", true);
                CheckVisibleLayout(form);
                Check(true, "all palette, preview and footer controls fit at the default size");
                form.ApplyAppearance(new HighlightAppearance(Color.FromArgb(232, 144, 51), 119), false);
                SavePreview(form, previewFolder, "gui-custom.png");
                form.AutoScaleMode = AutoScaleMode.None;
                form.Scale(new SizeF(1.5f, 1.5f));
                ScaleFonts(form, 1.5f);
                form.PerformLayout();
                CheckVisibleLayout(form);
                Check(true, "all controls fit with layout and fonts enlarged to 150 percent");
                SavePreview(form, previewFolder, "gui-150pct.png");
            }
        }
        private static void ScaleFonts(Control control, float scale)
        {
            Font current = control.Font;
            // Snapshot inherited fonts before changing the parent's font.
            foreach (Control child in control.Controls) ScaleFonts(child, scale);
            control.Font = new Font(current.FontFamily, current.Size * scale, current.Style);
        }
        private static void CheckLifecycle(string folder)
        {
            string path = Path.Combine(folder, "gui-settings.json");
            string warning;
            SettingsStore.Save(path, UserSettings.From(HighlightAppearance.Default, false), out warning);
            string activationName = "Local\\ExcelCrosshair.Test." + Guid.NewGuid().ToString("N");
            using (CrosshairGuiContext context = new CrosshairGuiContext(path, false, activationName))
            {
                SettingsForm form = (SettingsForm)context.MainForm;
                form.PreviewOnly = true; form.ShowInTaskbar = false;
                form.StartPosition = FormStartPosition.Manual; form.Location = new Point(-30000, -30000);
                form.Show(); form.WindowState = FormWindowState.Minimized; Application.DoEvents();
                Check(form.Visible && form.WindowState == FormWindowState.Minimized && !form.IsDisposed,
                    "minimizing keeps the settings window available instead of hiding it to the tray");
                Check(CrosshairGuiContext.ActivateExisting(activationName), "a repeated launch can request restoration of minimized settings");
                System.Diagnostics.Stopwatch restore = System.Diagnostics.Stopwatch.StartNew();
                while (form.WindowState == FormWindowState.Minimized && restore.ElapsedMilliseconds < 1000)
                { Application.DoEvents(); System.Threading.Thread.Sleep(10); }
                Check(form.Visible && form.ShowInTaskbar && form.WindowState == FormWindowState.Normal
                    && Screen.FromRectangle(form.Bounds).WorkingArea.Contains(form.Bounds),
                    "activation restores the minimized panel and its taskbar entry inside the current screen");
                form.Location = new Point(-30000, -30000); form.Close();
                Check(!form.Visible && !form.IsDisposed, "closing settings hides the panel and keeps the GUI context alive");
                Check(CrosshairGuiContext.ActivateExisting(activationName), "duplicate launch signals the existing GUI instance");
                System.Diagnostics.Stopwatch wait = System.Diagnostics.Stopwatch.StartNew();
                while (!form.Visible && wait.ElapsedMilliseconds < 1000) { Application.DoEvents(); System.Threading.Thread.Sleep(10); }
                Check(form.Visible && Screen.FromRectangle(form.Bounds).WorkingArea.Contains(form.Bounds),
                    "duplicate launch reopens a hidden offscreen panel inside the current screen");
                form.ApplyAppearance(new HighlightAppearance(Color.FromArgb(54, 145, 90), 82), true);
                context.ExitThread();
                Check(form.IsDisposed, "explicit exit closes the panel instead of hiding it");
            }
            UserSettings saved = SettingsStore.Load(path, out warning);
            Check(warning == null && saved.ColorHex == "#36915A" && saved.Opacity == 82 && !saved.Enabled,
                "exit flushes pending settings and preserves the paused state");
        }
        internal static void Run()
        {
            string folder = Path.Combine(Path.GetTempPath(), "crosshair-gui-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(folder);
            try
            {
                CheckSettings(folder);
                CheckForm(Environment.GetEnvironmentVariable("CROSSHAIR_GUI_PREVIEW_DIR"));
                CheckLifecycle(folder);
            }
            finally { Directory.Delete(folder, true); }
        }
    }
}
