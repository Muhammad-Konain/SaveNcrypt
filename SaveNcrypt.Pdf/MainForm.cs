using System;
using System.Diagnostics;
using System.IO;
using System.Windows.Forms;
using SaveNcrypt.Core;

namespace SaveNcrypt.Pdf
{
    public class MainForm : Form
    {
        private readonly EncryptionUtility _encryptionUtility = new EncryptionUtility();
        private readonly Button _encryptButton;
        private readonly Button _openButton;
        private readonly Button _finishButton;
        private readonly Label _statusLabel;
        private readonly Timer _pollTimer;

        private string _canonicalPath;
        private string _workingPath;
        private DateTime _openedUtc;
        private bool _sessionActive;

        public MainForm(string openPath = null)
        {
            Text = "SaveNcrypt PDF";
            Width = 560;
            Height = 280;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;

            _encryptButton = new Button
            {
                Text = "Encrypt PDF",
                Left = 16,
                Top = 16,
                Width = 140,
                Height = 32
            };
            _encryptButton.Click += EncryptButton_Click;

            _openButton = new Button
            {
                Text = "Open Encrypted PDF",
                Left = 168,
                Top = 16,
                Width = 170,
                Height = 32
            };
            _openButton.Click += OpenButton_Click;

            _finishButton = new Button
            {
                Text = "Finish",
                Left = 350,
                Top = 16,
                Width = 90,
                Height = 32,
                Enabled = false
            };
            _finishButton.Click += FinishButton_Click;

            var setupRecoveryButton = new Button
            {
                Text = "Setup Recovery",
                Left = 16,
                Top = 60,
                Width = 140,
                Height = 28
            };
            setupRecoveryButton.Click += (s, e) => RecoveryUi.ShowSetupWizard(this);

            var importRecoveryButton = new Button
            {
                Text = "Import Recovery",
                Left = 168,
                Top = 60,
                Width = 170,
                Height = 28
            };
            importRecoveryButton.Click += (s, e) => RecoveryUi.ShowImportWizard(this);

            _statusLabel = new Label
            {
                Left = 16,
                Top = 104,
                Width = 512,
                Height = 110,
                Text =
                    "1) Setup Recovery once (USB kit + passphrase).\n" +
                    "2) Encrypt a PDF so it only opens on this PC.\n" +
                    "3) Use Open Encrypted PDF, then Finish when done.\n" +
                    "If this PC dies: Import Recovery on the new PC."
            };

            Controls.Add(_encryptButton);
            Controls.Add(_openButton);
            Controls.Add(_finishButton);
            Controls.Add(setupRecoveryButton);
            Controls.Add(importRecoveryButton);
            Controls.Add(_statusLabel);

            _pollTimer = new Timer { Interval = 750 };
            _pollTimer.Tick += PollTimer_Tick;

            FormClosing += MainForm_FormClosing;

            if (!string.IsNullOrWhiteSpace(openPath))
            {
                Shown += (sender, args) =>
                {
                    try
                    {
                        OpenEncryptedPdf(openPath);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show(
                            this,
                            "Failed to open encrypted PDF:\n" + ex.Message,
                            "SaveNcrypt PDF",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error);
                    }
                };
            }
        }

        private void EncryptButton_Click(object sender, EventArgs e)
        {
            using (var dialog = new OpenFileDialog())
            {
                dialog.Title = "Encrypt PDF";
                dialog.Filter = "PDF (*.pdf)|*.pdf|All Files (*.*)|*.*";
                dialog.CheckFileExists = true;

                if (dialog.ShowDialog(this) != DialogResult.OK)
                    return;

                if (!RecoveryUi.EnsureReadyForEncrypt(this))
                    return;

                try
                {
                    _encryptionUtility.EncryptHeader(dialog.FileName);
                    _statusLabel.Text =
                        "Encrypted:\n" + dialog.FileName +
                        "\n\nThis PDF will only open on this PC.";
                }
                catch (Exception ex)
                {
                    MessageBox.Show(
                        this,
                        "Encryption failed:\n" + ex.Message,
                        "SaveNcrypt PDF",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error);
                }
            }
        }

        private void OpenButton_Click(object sender, EventArgs e)
        {
            using (var dialog = new OpenFileDialog())
            {
                dialog.Title = "Open Encrypted PDF";
                dialog.Filter = "PDF (*.pdf)|*.pdf|Encrypted (*.enc)|*.enc|All Files (*.*)|*.*";
                dialog.CheckFileExists = true;

                if (dialog.ShowDialog(this) != DialogResult.OK)
                    return;

                try
                {
                    OpenEncryptedPdf(dialog.FileName);
                }
                catch (Exception ex)
                {
                    MessageBox.Show(
                        this,
                        "Failed to open encrypted PDF:\n" + ex.Message,
                        "SaveNcrypt PDF",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error);
                    RecoveryUi.OfferImportIfNeeded(ex, this);
                }
            }
        }

        private void FinishButton_Click(object sender, EventArgs e)
        {
            try
            {
                FinishSession(reencryptIfChanged: true);
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    this,
                    "Could not finish PDF session:\n" + ex.Message,
                    "SaveNcrypt PDF",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
        }

        private void OpenEncryptedPdf(string filePath)
        {
            if (_sessionActive)
            {
                throw new InvalidOperationException(
                    "Finish the current PDF session before opening another file.");
            }

            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
                throw new FileNotFoundException("PDF file was not found.", filePath);

            string canonicalPath = Path.GetFullPath(filePath);
            string workingPath = null;
            bool leftPlaintextOnDisk = false;

            try
            {
                _encryptionUtility.DecryptToFile(canonicalPath);
                leftPlaintextOnDisk = true;

                string workDir = Path.Combine(
                    Path.GetTempPath(),
                    "SaveNcrypt",
                    "Pdf");
                Directory.CreateDirectory(workDir);

                workingPath = Path.Combine(
                    workDir,
                    Path.GetFileNameWithoutExtension(canonicalPath) +
                    "_" +
                    Guid.NewGuid().ToString("N") +
                    Path.GetExtension(canonicalPath));

                File.Copy(canonicalPath, workingPath, true);

                _encryptionUtility.EncryptHeader(canonicalPath);
                leftPlaintextOnDisk = false;

                Process.Start(new ProcessStartInfo
                {
                    FileName = workingPath,
                    UseShellExecute = true
                });

                _canonicalPath = canonicalPath;
                _workingPath = workingPath;
                _openedUtc = DateTime.UtcNow;
                _sessionActive = true;

                _finishButton.Enabled = true;
                _openButton.Enabled = false;
                _encryptButton.Enabled = false;
                _statusLabel.Text =
                    "Opened in your default PDF app (Edge/Adobe).\n" +
                    "Canonical (stays encrypted):\n" + canonicalPath +
                    "\n\nClick Finish when you close the viewer.";

                _pollTimer.Start();
            }
            catch
            {
                if (leftPlaintextOnDisk)
                {
                    try { _encryptionUtility.EncryptHeader(canonicalPath); }
                    catch { }
                }

                if (!string.IsNullOrEmpty(workingPath) && File.Exists(workingPath))
                {
                    try { File.Delete(workingPath); }
                    catch { }
                }

                throw;
            }
        }

        private void PollTimer_Tick(object sender, EventArgs e)
        {
            if (!_sessionActive || string.IsNullOrEmpty(_workingPath))
                return;

            // Give Edge/Adobe time to open the file before treating unlock as "done".
            if ((DateTime.UtcNow - _openedUtc).TotalSeconds < 3)
                return;

            if (!IsFileFree(_workingPath))
                return;

            try
            {
                FinishSession(reencryptIfChanged: true);
            }
            catch (Exception ex)
            {
                _pollTimer.Stop();
                MessageBox.Show(
                    this,
                    "PDF viewer appears closed, but finish failed:\n" + ex.Message +
                    "\n\nClick Finish to retry.",
                    "SaveNcrypt PDF",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
            }
        }

        private void FinishSession(bool reencryptIfChanged)
        {
            if (!_sessionActive)
                return;

            _pollTimer.Stop();

            string workingPath = _workingPath;
            string canonicalPath = _canonicalPath;

            try
            {
                if (reencryptIfChanged &&
                    !string.IsNullOrEmpty(workingPath) &&
                    File.Exists(workingPath) &&
                    !string.IsNullOrEmpty(canonicalPath))
                {
                    // Always write encrypted bytes back so the canonical
                    // file matches the last working copy (view or edit).
                    _encryptionUtility.EncryptHeader(workingPath, canonicalPath);
                }
            }
            finally
            {
                TryDeleteWorkingCopy(workingPath);
                ClearSession();
                _statusLabel.Text =
                    "Session finished. Canonical PDF is encrypted on this PC:\n" +
                    (canonicalPath ?? string.Empty);
            }
        }

        private void ClearSession()
        {
            _sessionActive = false;
            _canonicalPath = null;
            _workingPath = null;
            _finishButton.Enabled = false;
            _openButton.Enabled = true;
            _encryptButton.Enabled = true;
        }

        private void MainForm_FormClosing(object sender, FormClosingEventArgs e)
        {
            if (!_sessionActive)
                return;

            try
            {
                FinishSession(reencryptIfChanged: true);
            }
            catch (Exception ex)
            {
                DialogResult result = MessageBox.Show(
                    this,
                    "Could not re-encrypt before closing:\n" + ex.Message +
                    "\n\nClose anyway?",
                    "SaveNcrypt PDF",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Warning);

                if (result != DialogResult.Yes)
                    e.Cancel = true;
            }
        }

        private static bool IsFileFree(string path)
        {
            if (string.IsNullOrEmpty(path) || !File.Exists(path))
                return true;

            try
            {
                using (var stream = new FileStream(
                    path,
                    FileMode.Open,
                    FileAccess.ReadWrite,
                    FileShare.None))
                {
                    return true;
                }
            }
            catch (IOException)
            {
                return false;
            }
            catch (UnauthorizedAccessException)
            {
                return false;
            }
        }

        private static void TryDeleteWorkingCopy(string workingPath)
        {
            if (string.IsNullOrEmpty(workingPath))
                return;

            try
            {
                string marker = Path.Combine(Path.GetTempPath(), "SaveNcrypt");
                string fullWorking = Path.GetFullPath(workingPath);
                string fullMarker = Path.GetFullPath(marker);

                if (fullWorking.StartsWith(fullMarker, StringComparison.OrdinalIgnoreCase) &&
                    File.Exists(fullWorking))
                {
                    File.Delete(fullWorking);
                }
            }
            catch
            {
                // Best-effort temp cleanup only.
            }
        }
    }
}
