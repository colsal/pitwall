using System;
using System.Drawing;
using System.Windows.Forms;
using Pitwall.App.Setup;

namespace Pitwall.App
{
    /// <summary>
    /// The one window a first install shows, like any Windows installer: what Pitwall will do,
    /// where its files go, and whether to put it on the Desktop and in the Start menu.
    /// Returns the choices, or null if the user cancels (nothing is changed).
    /// </summary>
    internal sealed class InstallForm : Form
    {
        private readonly CheckBox _desktop = new() { Text = "Add Pitwall to the Desktop", AutoSize = true };
        private readonly CheckBox _start = new() { Text = "Add Pitwall to the Start menu", AutoSize = true };

        private InstallForm(AppLayout layout, AppSettings current, bool reinstall)
        {
            Text = reinstall ? "Pitwall setup" : "Install Pitwall";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = MinimizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            AutoScaleMode = AutoScaleMode.Dpi;
            Font = new Font("Segoe UI", 9.5f);
            Padding = new Padding(16);
            AutoSize = true;
            AutoSizeMode = AutoSizeMode.GrowAndShrink;
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

            _desktop.Checked = current.DesktopShortcut;
            _start.Checked = current.StartMenuShortcut;

            var heading = new Label
            {
                Text = reinstall ? "Repair Pitwall or change its shortcuts" : "Pitwall race-strategy workbook",
                Font = new Font(Font.FontFamily, 13f, FontStyle.Bold), AutoSize = true,
            };
            var body = new Label
            {
                AutoSize = true, MaximumSize = new Size(460, 0),
                Text = "Pitwall sets up its Excel add-in, the HH Timing plugin and the race workbook, "
                       + "then opens the workbook. No admin rights are needed.\n\n"
                       + "Program:  " + layout.InstallDir + "\n"
                       + "Your workbook and race data:  " + layout.Home,
            };
            var install = new Button { Text = reinstall ? "Apply" : "Install and open", AutoSize = true, DialogResult = DialogResult.OK };
            var cancel = new Button { Text = "Cancel", AutoSize = true, DialogResult = DialogResult.Cancel };
            AcceptButton = install;
            CancelButton = cancel;

            var buttons = new FlowLayoutPanel { FlowDirection = FlowDirection.RightToLeft, Dock = DockStyle.Fill, AutoSize = true };
            buttons.Controls.Add(cancel);
            buttons.Controls.Add(install);

            var layoutPanel = new TableLayoutPanel { ColumnCount = 1, AutoSize = true, Dock = DockStyle.Fill };
            layoutPanel.Controls.Add(heading);
            layoutPanel.Controls.Add(body);
            layoutPanel.Controls.Add(new Label { Height = 6 });
            layoutPanel.Controls.Add(_desktop);
            layoutPanel.Controls.Add(_start);
            layoutPanel.Controls.Add(new Label { Height = 6 });
            layoutPanel.Controls.Add(buttons);
            foreach (Control c in layoutPanel.Controls) c.Margin = new Padding(0, 4, 0, 4);
            Controls.Add(layoutPanel);
        }

        /// <summary>Show the window; the user's choices, or null if cancelled.</summary>
        public static AppSettings Ask(AppLayout layout, bool reinstall)
        {
            AppSettings current = AppSettings.Load(layout.SettingsFile) ?? AppSettings.Default;
            using var form = new InstallForm(layout, current, reinstall);
            return form.ShowDialog() == DialogResult.OK
                ? new AppSettings(form._desktop.Checked, form._start.Checked)
                : null;
        }
    }
}
