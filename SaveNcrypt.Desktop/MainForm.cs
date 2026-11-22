using System;
using System.Drawing;
using System.Windows.Forms;
using SaveNcrypt.Core;

namespace SaveNcrypt.Desktop
{
    public class MainForm : Form
    {
        private readonly EncryptionUtility _encryption = new EncryptionUtility();
        private readonly Label _statusLabel;
        private readonly ListBox _logBox;

        public MainForm()
        {
            Text = "SaveNcrypt – Encrypt / Decrypt Any File";
            Width = 640;
            Height = 480;
            MinimumSize = new Size(560, 420);
            StartPosition = FormStartPosition.CenterScreen;
            Font = SystemFonts.MessageBoxFont;

            var title = new Label
            {
                Left = 16,
                Top = 16,
                Width = 590,
                Height = 40,
                Text =
                    "Encrypt or decrypt any file (.docx, .xlsx, .pdf, .jpg, and more).\n" +
                    "Uses the same recovery-protected encryption as Word, Excel, PowerPoint, and CLI."
            };

            _statusLabel = new Label
            {
                Left = 16,
                Top = 64,
                Width = 590,
                Height = 24,
                Text = GetRecoveryStatusText()
            };

            var encryptButton = new Button
            {
                Left = 16,
                Top = 100,
                Width = 140,
                Height = 40,
                Text = "Encrypt Files..."
            };
            encryptButton.Click += EncryptButton_Click;

            var decryptButton = new Button
            {
                Left = 168,
                Top = 100,
                Width = 140,
                Height = 40,
                Text = "Decrypt Files..."
            };
            decryptButton.Click += DecryptButton_Click;

            var setupButton = new Button
            {
                Left = 320,
                Top = 100,
                Width = 140,
                Height = 40,
                Text = "Setup Recovery"
            };
            setupButton.Click += (s, e) =>
            {
                if (RecoveryUi.ShowSetupWizard(this))
                    RefreshStatus();
            };

            var importButton = new Button
            {
                Left = 472,
                Top = 100,
                Width = 140,
                Height = 40,
                Text = "Import Recovery"
            };
            importButton.Click += (s, e) =>
            {
                if (RecoveryUi.ShowImportWizard(this))
                    RefreshStatus();
            };

            var emergencyButton = new Button
            {
                Left = 16,
                Top = 152,
                Width = 296,
                Height = 32,
                Text = "Emergency Unlock (Recovery Kit)..."
            };
            emergencyButton.Click += EmergencyUnlock_Click;

            var refreshButton = new Button
            {
                Left = 320,
                Top = 152,
                Width = 292,
                Height = 32,
                Text = "Refresh Recovery Status"
            };
            refreshButton.Click += (s, e) => RefreshStatus();

            var logLabel = new Label
            {
                Left = 16,
                Top = 200,
                Width = 200,
                Text = "Activity log:"
            };

            _logBox = new ListBox
            {
                Left = 16,
                Top = 224,
                Width = 592,
                Height = 180,
                Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
            };

            Controls.Add(title);
            Controls.Add(_statusLabel);
            Controls.Add(encryptButton);
            Controls.Add(decryptButton);
            Controls.Add(setupButton);
            Controls.Add(importButton);
            Controls.Add(emergencyButton);
            Controls.Add(refreshButton);
            Controls.Add(logLabel);
            Controls.Add(_logBox);

            Log("Ready. Set up recovery once, then encrypt any files you want.");
        }

        private void EncryptButton_Click(object sender, EventArgs e)
        {
            if (!RecoveryUi.EnsureReadyForEncrypt(this))
            {
                RefreshStatus();
                return;
            }

            using (var dialog = new OpenFileDialog())
            {
                dialog.Title = "Select files to encrypt";
                dialog.Filter = "All Files (*.*)|*.*";
                dialog.Multiselect = true;
                dialog.CheckFileExists = true;

                if (dialog.ShowDialog(this) != DialogResult.OK)
                    return;

                int ok = 0;
                int fail = 0;

                foreach (string path in dialog.FileNames)
                {
                    try
                    {
                        _encryption.EncryptHeader(path);
                        ok++;
                        Log("Encrypted: " + path);
                    }
                    catch (Exception ex)
                    {
                        fail++;
                        Log("FAILED encrypt: " + path + " — " + ex.Message);
                    }
                }

                RefreshStatus();
                MessageBox.Show(
                    this,
                    "Encryption finished.\n\nSucceeded: " + ok + "\nFailed: " + fail,
                    "SaveNcrypt",
                    MessageBoxButtons.OK,
                    fail == 0 ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
            }
        }

        private void DecryptButton_Click(object sender, EventArgs e)
        {
            using (var dialog = new OpenFileDialog())
            {
                dialog.Title = "Select files to decrypt";
                dialog.Filter = "All Files (*.*)|*.*";
                dialog.Multiselect = true;
                dialog.CheckFileExists = true;

                if (dialog.ShowDialog(this) != DialogResult.OK)
                    return;

                int ok = 0;
                int fail = 0;

                foreach (string path in dialog.FileNames)
                {
                    try
                    {
                        _encryption.DecryptToFile(path);
                        ok++;
                        Log("Decrypted: " + path);
                    }
                    catch (Exception ex)
                    {
                        fail++;
                        Log("FAILED decrypt: " + path + " — " + ex.Message);
                        RecoveryUi.OfferImportIfNeeded(ex, this);
                    }
                }

                RefreshStatus();
                MessageBox.Show(
                    this,
                    "Decryption finished.\n\nSucceeded: " + ok + "\nFailed: " + fail,
                    "SaveNcrypt",
                    MessageBoxButtons.OK,
                    fail == 0 ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
            }
        }

        private void EmergencyUnlock_Click(object sender, EventArgs e)
        {
            string kitPath;
            using (var kitDialog = new OpenFileDialog())
            {
                kitDialog.Title = "Select recovery kit (.snrk)";
                kitDialog.Filter = "SaveNcrypt Recovery Kit (*.snrk)|*.snrk|All Files (*.*)|*.*";
                kitDialog.CheckFileExists = true;

                if (kitDialog.ShowDialog(this) != DialogResult.OK)
                    return;

                kitPath = kitDialog.FileName;
            }

            string passphrase;
            using (var passForm = new PassphraseForm())
            {
                if (passForm.ShowDialog(this) != DialogResult.OK)
                    return;
                passphrase = passForm.Passphrase;
            }

            using (var fileDialog = new OpenFileDialog())
            {
                fileDialog.Title = "Select encrypted files to unlock with recovery kit";
                fileDialog.Filter = "All Files (*.*)|*.*";
                fileDialog.Multiselect = true;
                fileDialog.CheckFileExists = true;

                if (fileDialog.ShowDialog(this) != DialogResult.OK)
                    return;

                int ok = 0;
                int fail = 0;

                foreach (string path in fileDialog.FileNames)
                {
                    try
                    {
                        _encryption.DecryptToFileWithRecoveryKit(path, kitPath, passphrase);
                        ok++;
                        Log("Recovery unlock: " + path);
                    }
                    catch (Exception ex)
                    {
                        fail++;
                        Log("FAILED recovery unlock: " + path + " — " + ex.Message);
                    }
                }

                MessageBox.Show(
                    this,
                    "Emergency unlock finished.\n\nSucceeded: " + ok + "\nFailed: " + fail,
                    "SaveNcrypt",
                    MessageBoxButtons.OK,
                    fail == 0 ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
            }
        }

        private void RefreshStatus()
        {
            _statusLabel.Text = GetRecoveryStatusText();
        }

        private static string GetRecoveryStatusText()
        {
            if (RecoveryVault.IsLocalVaultConfigured())
                return "Recovery status: Ready on this PC (files can be encrypted with recovery protection).";

            return "Recovery status: Not set up — click Setup Recovery before encrypting.";
        }

        private void Log(string message)
        {
            string line = DateTime.Now.ToString("HH:mm:ss") + "  " + message;
            _logBox.Items.Insert(0, line);
        }

        private sealed class PassphraseForm : Form
        {
            private readonly TextBox _passBox;

            public string Passphrase
            {
                get { return _passBox.Text; }
            }

            public PassphraseForm()
            {
                Text = "Recovery Passphrase";
                Width = 420;
                Height = 160;
                FormBorderStyle = FormBorderStyle.FixedDialog;
                MaximizeBox = false;
                MinimizeBox = false;
                StartPosition = FormStartPosition.CenterParent;

                var label = new Label
                {
                    Left = 16,
                    Top = 16,
                    Width = 370,
                    Text = "Enter the passphrase for your recovery kit:"
                };

                _passBox = new TextBox
                {
                    Left = 16,
                    Top = 48,
                    Width = 370,
                    UseSystemPasswordChar = true
                };

                var ok = new Button
                {
                    Left = 210,
                    Top = 88,
                    Width = 80,
                    Text = "OK",
                    DialogResult = DialogResult.OK
                };

                var cancel = new Button
                {
                    Left = 300,
                    Top = 88,
                    Width = 80,
                    Text = "Cancel",
                    DialogResult = DialogResult.Cancel
                };

                AcceptButton = ok;
                CancelButton = cancel;

                Controls.Add(label);
                Controls.Add(_passBox);
                Controls.Add(ok);
                Controls.Add(cancel);
            }
        }
    }
}
