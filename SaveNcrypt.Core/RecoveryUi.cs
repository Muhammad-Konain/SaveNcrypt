using System;
using System.Drawing;
using System.IO;
using System.Windows.Forms;

namespace SaveNcrypt.Core
{
    /// <summary>
    /// User-friendly recovery setup / import dialogs for Office add-ins and PDF.
    /// </summary>
    public static class RecoveryUi
    {
        public static bool EnsureReadyForEncrypt(IWin32Window owner = null)
        {
            if (RecoveryVault.IsLocalVaultConfigured())
                return true;

            DialogResult answer = MessageBox.Show(
                owner,
                "SaveNcrypt recovery is not set up on this PC yet.\n\n" +
                "You need one recovery kit (a USB file + passphrase) so you can " +
                "unlock your files if this computer dies.\n\n" +
                "Set up recovery now?",
                "SaveNcrypt Recovery",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Information);

            if (answer != DialogResult.Yes)
                return false;

            return ShowSetupWizard(owner);
        }

        public static bool ShowSetupWizard(IWin32Window owner = null)
        {
            using (var form = new RecoverySetupForm())
            {
                return form.ShowDialog(owner) == DialogResult.OK;
            }
        }

        public static bool ShowImportWizard(IWin32Window owner = null)
        {
            using (var form = new RecoveryImportForm())
            {
                return form.ShowDialog(owner) == DialogResult.OK;
            }
        }

        public static void OfferImportIfNeeded(Exception ex, IWin32Window owner = null)
        {
            if (ex == null)
                return;

            string message = ex.Message ?? string.Empty;
            if (message.IndexOf("import-recovery", StringComparison.OrdinalIgnoreCase) < 0 &&
                message.IndexOf("Cannot unlock on this PC", StringComparison.OrdinalIgnoreCase) < 0)
            {
                return;
            }

            DialogResult answer = MessageBox.Show(
                owner,
                "This file cannot be unlocked with this PC's device key.\n\n" +
                "If your old PC died, import your recovery kit now.\n\n" +
                "Import recovery kit?",
                "SaveNcrypt Recovery",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question);

            if (answer == DialogResult.Yes)
                ShowImportWizard(owner);
        }

        private sealed class RecoverySetupForm : Form
        {
            private readonly TextBox _pathBox;
            private readonly TextBox _passBox;
            private readonly TextBox _confirmBox;

            public RecoverySetupForm()
            {
                Text = "SaveNcrypt – Setup Recovery Kit";
                Width = 560;
                Height = 360;
                FormBorderStyle = FormBorderStyle.FixedDialog;
                MaximizeBox = false;
                MinimizeBox = false;
                StartPosition = FormStartPosition.CenterParent;
                Font = SystemFonts.MessageBoxFont;

                var info = new Label
                {
                    Left = 16,
                    Top = 16,
                    Width = 512,
                    Height = 70,
                    Text =
                        "Create one recovery kit for all encrypted files.\n" +
                        "Save the kit on a USB drive and remember your passphrase.\n" +
                        "You will need both if this PC ever dies."
                };

                var pathLabel = new Label
                {
                    Left = 16,
                    Top = 100,
                    Width = 120,
                    Text = "Kit file location:"
                };

                _pathBox = new TextBox
                {
                    Left = 140,
                    Top = 96,
                    Width = 300
                };

                var browse = new Button
                {
                    Left = 450,
                    Top = 94,
                    Width = 80,
                    Text = "Browse..."
                };
                browse.Click += Browse_Click;

                var passLabel = new Label
                {
                    Left = 16,
                    Top = 140,
                    Width = 120,
                    Text = "Passphrase:"
                };

                _passBox = new TextBox
                {
                    Left = 140,
                    Top = 136,
                    Width = 390,
                    UseSystemPasswordChar = true
                };

                var confirmLabel = new Label
                {
                    Left = 16,
                    Top = 176,
                    Width = 120,
                    Text = "Confirm:"
                };

                _confirmBox = new TextBox
                {
                    Left = 140,
                    Top = 172,
                    Width = 390,
                    UseSystemPasswordChar = true
                };

                var tip = new Label
                {
                    Left = 16,
                    Top = 216,
                    Width = 512,
                    Height = 50,
                    Text =
                        "Tips: use at least 8 characters. Keep a second copy of the kit file. " +
                        "Do not store the passphrase on the same USB."
                };

                var create = new Button
                {
                    Left = 350,
                    Top = 280,
                    Width = 90,
                    Text = "Create",
                    DialogResult = DialogResult.None
                };
                create.Click += Create_Click;

                var cancel = new Button
                {
                    Left = 450,
                    Top = 280,
                    Width = 80,
                    Text = "Cancel",
                    DialogResult = DialogResult.Cancel
                };

                AcceptButton = create;
                CancelButton = cancel;

                Controls.Add(info);
                Controls.Add(pathLabel);
                Controls.Add(_pathBox);
                Controls.Add(browse);
                Controls.Add(passLabel);
                Controls.Add(_passBox);
                Controls.Add(confirmLabel);
                Controls.Add(_confirmBox);
                Controls.Add(tip);
                Controls.Add(create);
                Controls.Add(cancel);

                string defaultPath = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.Desktop),
                    "SaveNcrypt-Recovery.snrk");
                _pathBox.Text = defaultPath;
            }

            private void Browse_Click(object sender, EventArgs e)
            {
                using (var dialog = new SaveFileDialog())
                {
                    dialog.Title = "Save Recovery Kit";
                    dialog.Filter = "SaveNcrypt Recovery Kit (*.snrk)|*.snrk";
                    dialog.DefaultExt = "snrk";
                    dialog.AddExtension = true;
                    dialog.OverwritePrompt = true;
                    dialog.FileName = string.IsNullOrWhiteSpace(_pathBox.Text)
                        ? "SaveNcrypt-Recovery.snrk"
                        : Path.GetFileName(_pathBox.Text);

                    if (dialog.ShowDialog(this) == DialogResult.OK)
                        _pathBox.Text = dialog.FileName;
                }
            }

            private void Create_Click(object sender, EventArgs e)
            {
                try
                {
                    if (string.IsNullOrWhiteSpace(_pathBox.Text))
                    {
                        MessageBox.Show(this, "Choose where to save the recovery kit.", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }

                    if (_passBox.Text != _confirmBox.Text)
                    {
                        MessageBox.Show(this, "Passphrases do not match.", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }

                    RecoveryVault.SetupRecovery(_pathBox.Text.Trim(), _passBox.Text);

                    MessageBox.Show(
                        this,
                        "Recovery setup complete.\n\n" +
                        "Kit file:\n" + Path.GetFullPath(_pathBox.Text.Trim()) + "\n\n" +
                        "Next steps:\n" +
                        "1) Copy this file to a USB drive\n" +
                        "2) Keep a second backup copy\n" +
                        "3) Remember your passphrase\n\n" +
                        "You can now use Save and Encrypt normally.",
                        Text,
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);

                    DialogResult = DialogResult.OK;
                    Close();
                }
                catch (Exception ex)
                {
                    MessageBox.Show(
                        this,
                        "Could not create recovery kit:\n" + ex.Message,
                        Text,
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error);
                }
            }
        }

        private sealed class RecoveryImportForm : Form
        {
            private readonly TextBox _pathBox;
            private readonly TextBox _passBox;

            public RecoveryImportForm()
            {
                Text = "SaveNcrypt – Import Recovery Kit";
                Width = 560;
                Height = 280;
                FormBorderStyle = FormBorderStyle.FixedDialog;
                MaximizeBox = false;
                MinimizeBox = false;
                StartPosition = FormStartPosition.CenterParent;
                Font = SystemFonts.MessageBoxFont;

                var info = new Label
                {
                    Left = 16,
                    Top = 16,
                    Width = 512,
                    Height = 55,
                    Text =
                        "Use this on a new PC after your old PC died.\n" +
                        "Import your USB recovery kit once, then unlock files as usual."
                };

                var pathLabel = new Label
                {
                    Left = 16,
                    Top = 90,
                    Width = 120,
                    Text = "Kit file:"
                };

                _pathBox = new TextBox
                {
                    Left = 140,
                    Top = 86,
                    Width = 300
                };

                var browse = new Button
                {
                    Left = 450,
                    Top = 84,
                    Width = 80,
                    Text = "Browse..."
                };
                browse.Click += Browse_Click;

                var passLabel = new Label
                {
                    Left = 16,
                    Top = 130,
                    Width = 120,
                    Text = "Passphrase:"
                };

                _passBox = new TextBox
                {
                    Left = 140,
                    Top = 126,
                    Width = 390,
                    UseSystemPasswordChar = true
                };

                var import = new Button
                {
                    Left = 350,
                    Top = 190,
                    Width = 90,
                    Text = "Import"
                };
                import.Click += Import_Click;

                var cancel = new Button
                {
                    Left = 450,
                    Top = 190,
                    Width = 80,
                    Text = "Cancel",
                    DialogResult = DialogResult.Cancel
                };

                AcceptButton = import;
                CancelButton = cancel;

                Controls.Add(info);
                Controls.Add(pathLabel);
                Controls.Add(_pathBox);
                Controls.Add(browse);
                Controls.Add(passLabel);
                Controls.Add(_passBox);
                Controls.Add(import);
                Controls.Add(cancel);
            }

            private void Browse_Click(object sender, EventArgs e)
            {
                using (var dialog = new OpenFileDialog())
                {
                    dialog.Title = "Open Recovery Kit";
                    dialog.Filter = "SaveNcrypt Recovery Kit (*.snrk)|*.snrk|All Files (*.*)|*.*";
                    dialog.CheckFileExists = true;

                    if (dialog.ShowDialog(this) == DialogResult.OK)
                        _pathBox.Text = dialog.FileName;
                }
            }

            private void Import_Click(object sender, EventArgs e)
            {
                try
                {
                    if (string.IsNullOrWhiteSpace(_pathBox.Text) || !File.Exists(_pathBox.Text.Trim()))
                    {
                        MessageBox.Show(this, "Choose a valid recovery kit file.", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }

                    RecoveryVault.ImportRecoveryKit(_pathBox.Text.Trim(), _passBox.Text);

                    MessageBox.Show(
                        this,
                        "Recovery kit imported on this PC.\n\n" +
                        "You can now open encrypted files with Open Encrypted / unlock.",
                        Text,
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);

                    DialogResult = DialogResult.OK;
                    Close();
                }
                catch (Exception ex)
                {
                    MessageBox.Show(
                        this,
                        "Could not import recovery kit:\n" + ex.Message,
                        Text,
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error);
                }
            }
        }
    }
}
