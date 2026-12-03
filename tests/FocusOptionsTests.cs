using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Text;
using System.Windows.Forms;

namespace ExcelCrosshair
{
    internal static class FocusOptionsTests
    {
        private static readonly Point Offscreen = new Point(-30000, -30000);

        private static void Check(bool condition, string description)
        {
            if (!condition) throw new Exception("FAIL: " + description);
            Console.WriteLine("PASS: " + description);
        }
        private static T Find<T>(Control root, string name) where T : Control
        {
            Control[] matches = root.Controls.Find(name, true);
            if (matches.Length != 1 || !(matches[0] is T))
                throw new Exception("FAIL: expected one " + typeof(T).Name + " named " + name);
            return (T)matches[0];
        }
        private static T First<T>(Control parent) where T : Control
        {
            foreach (Control child in parent.Controls)
            {
                if (child is T) return (T)child;
                T found = First<T>(child); if (found != null) return found;
            }
            return null;
        }
        private static void Prepare(Form form)
        {
            form.ShowInTaskbar = false;
            form.StartPosition = FormStartPosition.Manual;
            form.Location = Offscreen;
        }
        private static void Layout(Form form)
        {
            form.PerformLayout();
            Application.DoEvents();
            form.PerformLayout();
        }
        private static void CheckSettings(string folder)
        {
            string legacy = Path.Combine(folder, "legacy.json"), warning;
            File.WriteAllText(legacy, "{\"ColorHex\":\"#378190\",\"Opacity\":92,\"Enabled\":false}", Encoding.UTF8);
            UserSettings migrated = SettingsStore.Load(legacy, out warning);
            HighlightAppearance old = migrated.Appearance;
            Check(warning == null && old.Hex == "#378190" && old.Alpha == 92 && !migrated.Enabled,
                "old three-field settings retain the user's exact color, alpha and enabled state");
            Check(old.Shape == FocusShape.Cross && old.Style == FocusStyle.WideStripe && old.Thickness == 2
                && !old.HighlightActiveArea && !old.HighlightEditingArea,
                "old settings acquire cross, wide stripe, medium thickness and unfilled active/editing areas");

            string roundtrip = Path.Combine(folder, "roundtrip.json");
            HighlightAppearance original = new HighlightAppearance(old.Color, old.Alpha,
                FocusShape.Vertical, FocusStyle.Hollow, 3, true, true);
            Check(SettingsStore.Save(roundtrip, UserSettings.From(original, false), out warning) && warning == null,
                "extended focus settings can be saved");
            UserSettings loaded = SettingsStore.Load(roundtrip, out warning);
            Check(warning == null && !loaded.Enabled && loaded.Appearance.SameAs(original),
                "shape, style, thickness and both raw area flags survive save and reload");
            Check(loaded.Appearance.EffectiveAlpha == 255 && !loaded.Appearance.FillActiveArea && !loaded.Appearance.FillEditingArea
                && loaded.Appearance.HighlightActiveArea && loaded.Appearance.HighlightEditingArea,
                "an opaque disabled-area style retains both raw flags instead of deleting user choices");
            HighlightAppearance resumed = loaded.Appearance.WithOptions(FocusShape.Vertical, FocusStyle.WideStripe, 3, false, true);
            Check(resumed.FillEditingArea && resumed.Thickness == 3 && resumed.Alpha == 92,
                "switching back to wide stripe can restore the retained editing option and exact alpha");

            string bounds = Path.Combine(folder, "bounds.json");
            foreach (int alpha in new[] { 0, 255 })
            {
                File.WriteAllText(bounds, "{\"ColorHex\":\"#378190\",\"Opacity\":" + alpha + ",\"Enabled\":true}", Encoding.UTF8);
                UserSettings edge = SettingsStore.Load(bounds, out warning);
                Check(warning == null && edge.Enabled && edge.Appearance.Alpha == alpha,
                    "full transparency and full opacity are valid persisted alpha values: " + alpha);
            }
            string invalid = Path.Combine(folder, "invalid.json");
            foreach (string extra in new[] { "\"Shape\":3", "\"Thickness\":4" })
            {
                File.WriteAllText(invalid, "{\"ColorHex\":\"#378190\",\"Opacity\":92,\"Enabled\":false," + extra + "}", Encoding.UTF8);
                UserSettings rejected = SettingsStore.Load(invalid, out warning);
                Check(warning != null && rejected.Enabled && rejected.Appearance.SameAs(HighlightAppearance.Default),
                    "invalid focus metadata restores safe defaults: " + extra);
            }
        }
        private static void CheckAvailability(FocusOptionsForm form)
        {
            bool wide = form.Appearance.Style == FocusStyle.WideStripe;
            bool line = form.Appearance.Style == FocusStyle.Line;
            Check(Find<RadioButton>(form, "FocusStyleWideStripe").Enabled
                && Find<RadioButton>(form, "FocusStyleHollow").Enabled && Find<RadioButton>(form, "FocusStyleLine").Enabled,
                "all three style choices remain available");
            Check(Find<ComboBox>(form, "FocusThickness").Enabled == line
                && Find<Label>(form, "FocusThicknessLabel").Enabled == line,
                "only line style enables thickness; current style=" + form.Appearance.Style);
            Check(Find<CheckBox>(form, "FocusActiveArea").Enabled == wide
                && Find<CheckBox>(form, "FocusEditingArea").Enabled == (wide && !form.Appearance.HighlightActiveArea),
                "area controls follow the reference style and active-area exclusion rules");
        }
        private static void CheckDialog(string previewFolder)
        {
            HighlightAppearance custom = new HighlightAppearance(Color.FromArgb(55, 129, 144), 92,
                FocusShape.Cross, FocusStyle.WideStripe, 3, false, true);
            using (FocusOptionsForm form = new FocusOptionsForm(custom, true))
            {
                Prepare(form); form.Show(); Layout(form);
                int appearanceEvents = 0, enableEvents = 0;
                form.AppearanceChanged += delegate { appearanceEvents++; };
                form.EnableChanged += delegate { enableEvents++; };
                Check(form.Appearance.SameAs(custom) && form.HighlightEnabled,
                    "opening focus options preserves the current user color and settings");

                string[] shapeNames = { "FocusShapeHorizontal", "FocusShapeVertical", "FocusShapeCross" };
                FocusShape[] shapes = { FocusShape.Horizontal, FocusShape.Vertical, FocusShape.Cross };
                for (int i = 0; i < shapeNames.Length; i++)
                {
                    RadioButton shape = Find<RadioButton>(form, shapeNames[i]);
                    Check(shape.Enabled, "shape choice remains available: " + shapeNames[i]);
                    shape.Checked = true;
                    Check(form.Appearance.Shape == shapes[i] && form.Appearance.Color.ToArgb() == custom.Color.ToArgb()
                        && form.Appearance.Alpha == 92, "shape changes take effect without resetting color or depth");
                }
                Check(appearanceEvents == 3, "each logical shape change raises one immediate appearance event");
                CheckAvailability(form);

                CheckBox active = Find<CheckBox>(form, "FocusActiveArea");
                CheckBox editing = Find<CheckBox>(form, "FocusEditingArea");
                active.Checked = true;
                Check(form.Appearance.FillActiveArea && !form.Appearance.FillEditingArea && editing.Checked && !editing.Enabled,
                    "active-area highlighting disables editing-area highlighting while retaining its raw choice");
                active.Checked = false;
                Check(form.Appearance.FillEditingArea && editing.Enabled,
                    "clearing active-area highlighting restores the editing-area choice");
                active.Checked = true;

                Find<RadioButton>(form, "FocusStyleHollow").Checked = true;
                CheckAvailability(form);
                Check(form.Appearance.Style == FocusStyle.Hollow && form.Appearance.Thickness == 3
                    && form.Appearance.HighlightActiveArea && active.Checked
                    && form.Appearance.HighlightEditingArea && editing.Checked && form.Appearance.EffectiveAlpha == 255,
                    "hollow style is opaque and preserves disabled thickness and both area values");
                Find<RadioButton>(form, "FocusStyleLine").Checked = true;
                CheckAvailability(form);
                ComboBox thickness = Find<ComboBox>(form, "FocusThickness");
                for (int index = 0; index < 3; index++)
                {
                    thickness.SelectedIndex = index;
                    Check(form.Appearance.Thickness == index + 1 && form.Appearance.Style == FocusStyle.Line,
                        "each thickness choice maps to its logical line width: " + (index + 1));
                }
                Find<RadioButton>(form, "FocusStyleWideStripe").Checked = true;
                CheckAvailability(form);
                Check(active.Checked && form.Appearance.FillActiveArea && editing.Checked && !editing.Enabled && !thickness.Enabled,
                    "returning to wide stripe restores active fill and retains the dependent editing choice");
                active.Checked = false;
                Check(editing.Enabled && form.Appearance.FillEditingArea,
                    "the retained editing fill becomes effective again when active fill is cleared");
                editing.Checked = false;
                Check(!form.Appearance.HighlightEditingArea, "the editing-area checkbox changes the appearance immediately");
                editing.Checked = true;

                CheckBox enable = Find<CheckBox>(form, "FocusEnabled");
                enable.Checked = false;
                Check(!form.HighlightEnabled && enableEvents == 1, "focus enable switch raises one immediate enable event");
                form.SynchronizeEnabled(true);
                Check(form.HighlightEnabled && enable.Checked && enableEvents == 1,
                    "external enabled-state synchronization does not echo a new enable request");
                enable.Checked = false;
                int beforeDefault = appearanceEvents;
                Find<Button>(form, "FocusReferenceDefaults").PerformClick();
                Check(form.Appearance.Hex == "#FFC000" && form.Appearance.Alpha == 86
                    && form.Appearance.Shape == FocusShape.Cross && form.Appearance.Style == FocusStyle.WideStripe
                    && form.Appearance.Thickness == 2 && !form.Appearance.HighlightActiveArea,
                    "reference default selects yellow, alpha 86, cross, wide stripe and medium thickness");
                Check(form.Appearance.HighlightEditingArea && !form.HighlightEnabled && appearanceEvents == beforeDefault + 1,
                    "reference default preserves editing and enabled choices and publishes one appearance update");

                CheckLayout(form);
                Check(true, "focus controls, wrapped hints and scrollable content fit the normal layout");
                SavePreview(form, previewFolder, "focus-options.png");
                List<Font> enlarged = new List<Font>();
                try
                {
                    form.AutoScaleMode = AutoScaleMode.None;
                    form.Scale(new SizeF(1.5f, 1.5f));
                    ScaleFonts(form, 1.5f, enlarged); Layout(form);
                    CheckLayout(form);
                    Check(true, "focus options remain readable and reachable at 150 percent layout and font size");
                    SavePreview(form, previewFolder, "focus-options-150.png");
                    Find<Button>(form, "FocusCancel").PerformClick();
                    Check(form.DialogResult == DialogResult.Cancel, "focus options Cancel reports DialogResult.Cancel");
                }
                finally { form.Dispose(); foreach (Font font in enlarged) font.Dispose(); }
            }
        }
        private static void CheckMain(string previewFolder)
        {
            HighlightAppearance custom = new HighlightAppearance(Color.FromArgb(55, 129, 144), 92,
                FocusShape.Vertical, FocusStyle.Line, 3, true, true);
            using (SettingsForm form = new SettingsForm(UserSettings.From(custom, true)))
            {
                Prepare(form); form.PreviewOnly = true; form.Show(); Layout(form);
                TrackBar strength = Find<TrackBar>(form, "StrengthSlider");
                Check(strength.Minimum == 0 && strength.Maximum == 100 && !strength.Enabled,
                    "the existing main depth slider supports zero to one hundred and is disabled for line style");
                Find<Button>(form, "Theme0_5").PerformClick();
                Check(form.Appearance.Color.ToArgb() == HighlightPalette.Theme[5].ToArgb()
                    && form.Appearance.Shape == FocusShape.Vertical && form.Appearance.Style == FocusStyle.Line
                    && form.Appearance.Thickness == 3 && form.Appearance.HighlightActiveArea && form.Appearance.HighlightEditingArea
                    && form.Appearance.Alpha == 92, "main palette color changes retain every selected focus option");
                form.ApplyAppearance(form.Appearance.WithOptions(FocusShape.Horizontal, FocusStyle.Hollow, 1, true, true), false);
                Find<Button>(form, "Standard0_3").PerformClick();
                Check(form.Appearance.Shape == FocusShape.Horizontal && form.Appearance.Style == FocusStyle.Hollow
                    && form.Appearance.Thickness == 1 && form.Appearance.HighlightActiveArea && form.Appearance.HighlightEditingArea
                    && !strength.Enabled, "the standard palette also preserves opaque style and disabled raw options");
                form.ApplyAppearance(custom.WithOptions(FocusShape.Cross, FocusStyle.WideStripe, 2, false, true), false);
                Check(strength.Enabled, "returning to wide stripe enables the original main depth control");
                strength.Value = 0;
                Check(form.Appearance.Alpha == 0, "the main depth control can select fully transparent fill");
                strength.Value = 100;
                Check(form.Appearance.Alpha == 255, "the main depth control can select fully opaque fill");
                form.ApplyAppearance(custom.WithOptions(FocusShape.Cross, FocusStyle.WideStripe, 2, false, true), false);

                Control palette = Find<Button>(form, "Theme0_0").Parent;
                HighlightPreview preview = First<HighlightPreview>(form);
                Check(preview != null && Relative(form, palette).Right < Relative(form, preview).Left
                    && Relative(form, strength).Top > Relative(form, preview).Bottom,
                    "main GUI retains palette on the left and preview with depth control on the right");
                Check(Find<LinkLabel>(form, "OpenFocusOptions").Enabled, "focus settings use the additional main-panel link");
                CheckLayout(form); SavePreview(form, previewFolder, "gui-main-0.3.png");

                HighlightAppearance before = form.Appearance; bool enabledBefore = true;
                form.SetState(enabledBefore, "Focus option cancellation test", true);
                int enableRequests = 0; bool sawTemporaryAppearance = false, sawTemporaryEnable = false;
                form.EnableChanged += delegate(bool value) {
                    enableRequests++; form.SetState(value, "Focus option cancellation test", true);
                };
                FocusOptionsForm dialog = null;
                Exception callbackFailure = null;
                using (Timer choose = new Timer { Interval = 40 })
                {
                    choose.Tick += delegate {
                        if (dialog == null || !dialog.Visible) return;
                        choose.Stop();
                        try
                        {
                            Find<RadioButton>(dialog, "FocusShapeVertical").Checked = true;
                            Find<RadioButton>(dialog, "FocusStyleLine").Checked = true;
                            Find<ComboBox>(dialog, "FocusThickness").SelectedIndex = 2;
                            Find<CheckBox>(dialog, "FocusEnabled").Checked = false;
                            sawTemporaryAppearance = form.Appearance.Shape == FocusShape.Vertical
                                && form.Appearance.Style == FocusStyle.Line && form.Appearance.Thickness == 3;
                            sawTemporaryEnable = !Find<CheckBox>(form, "EnableCrosshair").Checked;
                            Find<Button>(dialog, "FocusCancel").PerformClick();
                        }
                        catch (Exception error)
                        {
                            callbackFailure = error; dialog.DialogResult = DialogResult.Cancel; dialog.Close();
                        }
                    };
                    choose.Start();
                    form.ShowFocusOptions(delegate {
                        dialog = new FocusOptionsForm(form.Appearance, enabledBefore); Prepare(dialog); return dialog;
                    });
                    choose.Stop();
                }
                if (callbackFailure != null) throw callbackFailure;
                Check(sawTemporaryAppearance && sawTemporaryEnable,
                    "modal focus edits reach the existing main appearance and enable state before confirmation");
                Check(form.Appearance.SameAs(before) && Find<CheckBox>(form, "EnableCrosshair").Checked == enabledBefore
                    && enableRequests == 2, "canceling the integrated dialog restores both parent appearance and enabled state");
            }
        }
        private static Rectangle Relative(Control root, Control child)
        { return root.RectangleToClient(child.RectangleToScreen(child.ClientRectangle)); }
        private static void CheckLayout(Control parent)
        {
            Rectangle available = parent.ClientRectangle;
            ScrollableControl scroll = parent as ScrollableControl;
            if (scroll != null && scroll.AutoScroll) available = scroll.DisplayRectangle;
            foreach (Control child in parent.Controls)
            {
                if (!child.Visible) continue;
                if (child.Width <= 0 || child.Height <= 0 || child.Left < available.Left - 1 || child.Top < available.Top - 1
                    || child.Right > available.Right + 1 || child.Bottom > available.Bottom + 1)
                    throw new Exception("FAIL: focus layout clips " + child.Name + " in " + parent.Name
                        + "; bounds=" + child.Bounds + "; available=" + available);
                Label label = child as Label;
                if (label != null && !label.AutoEllipsis && label.Text.Length > 0)
                {
                    Size preferred = label.GetPreferredSize(new Size(label.Width, 0));
                    if (label.Height + 1 < preferred.Height)
                        throw new Exception("FAIL: focus hint is truncated: " + label.Name + "; height=" + label.Height + "; needed=" + preferred.Height);
                }
                CheckLayout(child);
            }
        }
        private static void ScaleFonts(Control control, float scale, List<Font> owned)
        {
            Font current = control.Font;
            foreach (Control child in control.Controls) ScaleFonts(child, scale, owned);
            Font enlarged = new Font(current.FontFamily, current.Size * scale, current.Style);
            owned.Add(enlarged); control.Font = enlarged;
        }
        private static void SavePreview(Form form, string folder, string name)
        {
            if (String.IsNullOrEmpty(folder)) return;
            Directory.CreateDirectory(folder);
            string path = Path.Combine(folder, name);
            if (File.Exists(path))
            {
                Console.WriteLine("[Focus preview preserved] " + path); return;
            }
            using (Bitmap bitmap = new Bitmap(form.Width, form.Height))
            using (FileStream stream = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None))
            {
                form.DrawToBitmap(bitmap, new Rectangle(Point.Empty, form.Size));
                bitmap.Save(stream, ImageFormat.Png);
            }
        }
        internal static void Run()
        {
            string temporary = Path.GetFullPath(Path.GetTempPath()).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
            string folder = Path.GetFullPath(Path.Combine(temporary, "crosshair-focus-options-" + Guid.NewGuid().ToString("N")));
            Directory.CreateDirectory(folder);
            try
            {
                CheckSettings(folder);
                string previews = Environment.GetEnvironmentVariable("CROSSHAIR_FOCUS_PREVIEW_DIR");
                CheckDialog(previews); CheckMain(previews);
            }
            finally
            {
                if (!String.Equals(Path.GetDirectoryName(folder), temporary, StringComparison.OrdinalIgnoreCase))
                    throw new Exception("Unexpected focus test folder; cleanup stopped: " + folder);
                foreach (string name in new[] { "legacy.json", "roundtrip.json", "bounds.json", "invalid.json" })
                {
                    string path = Path.Combine(folder, name); if (File.Exists(path)) File.Delete(path);
                }
                Directory.Delete(folder);
            }
        }
    }
}
