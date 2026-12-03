using System;
using System.Threading;
using System.Windows.Forms;

namespace ExcelCrosshair
{
    internal sealed class CrosshairGuiContext : ApplicationContext
    {
        private const string ActivationName = "Local\\ExcelCrosshair.ShowSettings";
        private readonly EventWaitHandle _activation;
        private readonly WorkbookManager _engine;
        private readonly SettingsForm _form;
        private readonly NotifyIcon _tray;
        private readonly ContextMenuStrip _menu;
        private readonly ToolStripMenuItem _toggle;
        private readonly System.Windows.Forms.Timer _activationTimer, _saveTimer;
        private readonly string _settingsPath;
        private UserSettings _settings;
        private bool _dirty, _exiting, _balloonShown;

        internal static bool ActivateExisting(string activationName = ActivationName)
        {
            try { using (EventWaitHandle signal = EventWaitHandle.OpenExisting(activationName)) signal.Set(); return true; }
            catch (WaitHandleCannotBeOpenedException) { return false; }
            catch (UnauthorizedAccessException) { return false; }
        }
        internal CrosshairGuiContext(string settingsPath = null, bool showOnStart = true, string activationName = ActivationName)
        {
            _settingsPath = settingsPath ?? SettingsStore.DefaultPath;
            _activation = new EventWaitHandle(false, EventResetMode.AutoReset, activationName);
            string warning;
            _settings = SettingsStore.Load(_settingsPath, out warning);
            _engine = new WorkbookManager();
            _engine.SetAppearance(_settings.Appearance); _engine.SetEnabled(_settings.Enabled);
            _form = new SettingsForm(_settings);
            MainForm = _form;
            _form.SetNotice(warning);
            _menu = new ContextMenuStrip();
            _menu.Items.Add("打开设置", null, delegate { ShowSettings(); });
            _menu.Items.Add("高亮设置…", null, delegate { ShowSettings(); _form.ShowFocusOptions(); });
            _toggle = new ToolStripMenuItem("启用十字高亮") { CheckOnClick = true, Checked = _engine.Enabled };
            _toggle.Click += delegate { _engine.SetEnabled(_toggle.Checked); };
            _menu.Items.Add(_toggle); _menu.Items.Add(new ToolStripSeparator());
            _menu.Items.Add("退出", null, delegate { ExitThread(); });
            _tray = new NotifyIcon { Icon = _form.Icon, Text = "Excel 十字光标", ContextMenuStrip = _menu, Visible = true };
            _tray.MouseClick += delegate(object sender, MouseEventArgs args) { if (args.Button == MouseButtons.Left) ShowSettings(); };
            _tray.BalloonTipClicked += delegate { ShowSettings(); };
            _saveTimer = new System.Windows.Forms.Timer { Interval = 300 };
            _saveTimer.Tick += delegate { _saveTimer.Stop(); SaveSettings(); };
            _activationTimer = new System.Windows.Forms.Timer { Interval = 160 };
            _activationTimer.Tick += delegate { if (_activation.WaitOne(0)) ShowSettings(); };
            _form.AppearanceChanged += delegate(HighlightAppearance appearance)
            {
                try
                {
                    _engine.SetAppearance(appearance);
                    _settings = UserSettings.From(appearance, _engine.Enabled);
                    ScheduleSave();
                }
                catch (System.ComponentModel.Win32Exception error)
                {
                    _form.ApplyAppearance(_settings.Appearance, false);
                    _form.SetNotice("暂时无法应用颜色；请稍后再试。");
                    Log.Record("[Appearance] " + error.Message);
                }
            };
            _form.EnableChanged += delegate(bool enabled) { _engine.SetEnabled(enabled); };
            _form.HideRequested += HideSettings;
            _form.ExitRequested += delegate { ExitThread(); };
            _form.Resize += delegate
            {
                if (_form.WindowState == FormWindowState.Minimized) Log.Record("[GUI] Minimized; taskbar entry retained.");
            };
            _engine.StateChanged += UpdateState;
            UpdateState(this, EventArgs.Empty);
            _activationTimer.Start();
            if (showOnStart) ShowSettings();
            Log.Record("[GUI] Ready; color=" + _settings.Appearance.Hex + "; alpha=" + _settings.Opacity + "; enabled=" + _settings.Enabled);
        }
        private void UpdateState(object sender, EventArgs args)
        {
            _form.SetState(_engine.Enabled, _engine.StatusText, _engine.HotkeyAvailable);
            _toggle.Checked = _engine.Enabled;
            _tray.Text = _engine.Enabled ? "Excel 十字光标 · 已开启" : "Excel 十字光标 · 已暂停";
            if (_settings.Enabled != _engine.Enabled)
            {
                _settings = UserSettings.From(_settings.Appearance, _engine.Enabled);
                ScheduleSave();
            }
        }
        private void ScheduleSave()
        {
            _dirty = true;
            _saveTimer.Stop(); _saveTimer.Start();
        }
        private void SaveSettings()
        {
            if (!_dirty) return;
            string warning;
            if (SettingsStore.Save(_settingsPath, _settings, out warning)) _dirty = false;
            if (!_form.IsDisposed) _form.SetNotice(warning);
        }
        private void ShowSettings()
        {
            if (_exiting) return;
            _form.RestoreForUser();
            Log.Record("[GUI] Shown; visible=" + _form.Visible + "; state=" + _form.WindowState + "; bounds=" + _form.Bounds);
        }
        private void HideSettings()
        {
            _form.Hide();
            Log.Record("[GUI] Hidden to tray by request.");
            if (!_balloonShown)
            {
                _balloonShown = true;
                _tray.ShowBalloonTip(2500, "十字光标仍在运行", "单击托盘图标打开设置，右键可暂停或退出。", ToolTipIcon.Info);
            }
        }
        protected override void ExitThreadCore()
        {
            if (_exiting) return;
            _exiting = true;
            _activationTimer.Stop(); _saveTimer.Stop(); SaveSettings();
            _tray.Visible = false;
            if (!_form.IsDisposed) _form.CloseForExit();
            base.ExitThreadCore();
        }
        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                _activationTimer.Stop(); _saveTimer.Stop(); SaveSettings();
                _tray.Visible = false; _tray.Dispose(); _menu.Dispose();
                _engine.StateChanged -= UpdateState; _engine.Dispose();
                _form.Dispose(); _activationTimer.Dispose(); _saveTimer.Dispose(); _activation.Dispose();
            }
            base.Dispose(disposing);
        }
    }
}
