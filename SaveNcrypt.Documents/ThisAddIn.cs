using System;
using System.IO;
using System.Windows.Forms;
using SaveNcrypt.Core;
using Word = Microsoft.Office.Interop.Word;

namespace SaveNcrypt.Documents
{
    public partial class ThisAddIn
    {
        private readonly EncryptionUtility _encryptionUtility = new EncryptionUtility();
        private bool _handlingEncryptedSave;

        private void ThisAddIn_Startup(object sender, System.EventArgs e)
        {
            Application.DocumentBeforeSave += Application_DocumentBeforeSave;
            Application.DocumentBeforeClose += Application_DocumentBeforeClose;
        }

        private void ThisAddIn_Shutdown(object sender, System.EventArgs e)
        {
            Application.DocumentBeforeSave -= Application_DocumentBeforeSave;
            Application.DocumentBeforeClose -= Application_DocumentBeforeClose;
        }

        private void Application_DocumentBeforeSave(
            Word.Document Doc,
            ref bool SaveAsUI,
            ref bool Cancel)
        {
            if (_handlingEncryptedSave)
                return;

            string currentPath;
            try
            {
                currentPath = Doc.FullName;
            }
            catch
            {
                return;
            }

            if (!EncryptedSession.IsTracked(currentPath))
                return;

            Cancel = true;
            _handlingEncryptedSave = true;

            try
            {
                string workingPath = currentPath;
                string canonicalPath = EncryptedSession.GetCanonicalPath(workingPath);

                if (SaveAsUI || string.IsNullOrEmpty(Doc.Path))
                {
                    using (var dialog = new SaveFileDialog())
                    {
                        dialog.Title = "Save Encrypted Document";
                        dialog.Filter = "Word Document (*.docx)|*.docx";
                        dialog.DefaultExt = "docx";
                        dialog.AddExtension = true;
                        dialog.OverwritePrompt = true;
                        dialog.FileName = Path.GetFileName(canonicalPath) ?? "Document.docx";

                        if (dialog.ShowDialog() != DialogResult.OK)
                            return;

                        canonicalPath = dialog.FileName;
                    }

                    EncryptedSession.SetCanonicalPath(workingPath, canonicalPath);
                }

                // Persist the open (plaintext working) document, then write
                // the encrypted form to the canonical path. Word may lock the
                // working file, so encryption targets a different path.
                Doc.Save();
                workingPath = Doc.FullName;

                if (!EncryptedSession.IsTracked(workingPath))
                    EncryptedSession.MarkOpened(workingPath, canonicalPath);
                else
                    EncryptedSession.SetCanonicalPath(workingPath, canonicalPath);

                ReEncryptAfterSave(workingPath, canonicalPath);
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "Encrypted save failed:\n" + ex.Message,
                    "SaveNcrypt",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
            finally
            {
                _handlingEncryptedSave = false;
            }
        }

        private void Application_DocumentBeforeClose(Word.Document Doc, ref bool Cancel)
        {
            if (_handlingEncryptedSave)
                return;

            string path;
            try
            {
                path = Doc.FullName;
            }
            catch
            {
                return;
            }

            if (!EncryptedSession.IsTracked(path))
                return;

            string canonicalPath = EncryptedSession.GetCanonicalPath(path);
            SchedulePostCloseEncrypt(path, canonicalPath);
        }

        private void ReEncryptAfterSave(string workingPath, string canonicalPath)
        {
            EncryptedSession.SetDiskEncrypted(workingPath, false);

            try
            {
                if (PathsEqual(workingPath, canonicalPath))
                {
                    _encryptionUtility.EncryptHeader(workingPath);
                }
                else
                {
                    _encryptionUtility.EncryptHeader(workingPath, canonicalPath);
                }

                EncryptedSession.SetDiskEncrypted(workingPath, true);
            }
            catch (Exception ex)
            {
                EncryptedSession.SetDiskEncrypted(workingPath, false);
                throw new IOException(
                    "Could not write encrypted document to:\n" + canonicalPath,
                    ex);
            }
        }

        private void SchedulePostCloseEncrypt(string workingPath, string canonicalPath)
        {
            int attempts = 0;
            var timer = new Timer { Interval = 250 };

            timer.Tick += (sender, args) =>
            {
                attempts++;

                if (IsDocumentOpen(workingPath))
                {
                    if (attempts >= 120)
                    {
                        timer.Stop();
                        timer.Dispose();
                    }

                    return;
                }

                timer.Stop();
                timer.Dispose();

                try
                {
                    if (EncryptedSession.IsTracked(workingPath) &&
                        !EncryptedSession.IsDiskEncrypted(workingPath) &&
                        File.Exists(workingPath))
                    {
                        if (PathsEqual(workingPath, canonicalPath))
                            _encryptionUtility.EncryptHeader(workingPath);
                        else
                            _encryptionUtility.EncryptHeader(workingPath, canonicalPath);
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show(
                        "Could not re-encrypt document on close:\n" + ex.Message,
                        "SaveNcrypt",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);
                }
                finally
                {
                    TryDeleteWorkingCopy(workingPath, canonicalPath);
                    EncryptedSession.Unmark(workingPath);
                }
            };

            timer.Start();
        }

        private static void TryDeleteWorkingCopy(string workingPath, string canonicalPath)
        {
            if (string.IsNullOrEmpty(workingPath) || PathsEqual(workingPath, canonicalPath))
                return;

            try
            {
                string marker = Path.Combine(
                    Path.GetTempPath(),
                    "SaveNcrypt");

                string fullWorking = Path.GetFullPath(workingPath);
                string fullMarker = Path.GetFullPath(marker);

                if (fullWorking.StartsWith(
                        fullMarker,
                        StringComparison.OrdinalIgnoreCase) &&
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

        private bool IsDocumentOpen(string path)
        {
            foreach (Word.Document document in Application.Documents)
            {
                try
                {
                    if (PathsEqual(document.FullName, path))
                        return true;
                }
                catch
                {
                    // Document may already be tearing down.
                }
            }

            return false;
        }

        private static bool PathsEqual(string left, string right)
        {
            string normalizedLeft = EncryptedSession.Normalize(left);
            string normalizedRight = EncryptedSession.Normalize(right);

            return normalizedLeft != null &&
                   normalizedRight != null &&
                   string.Equals(
                       normalizedLeft,
                       normalizedRight,
                       StringComparison.OrdinalIgnoreCase);
        }

        protected override Microsoft.Office.Core.IRibbonExtensibility CreateRibbonExtensibilityObject()
        {
            return new SaveAndEncrypt();
        }

        #region VSTO generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InternalStartup()
        {
            this.Startup += new System.EventHandler(ThisAddIn_Startup);
            this.Shutdown += new System.EventHandler(ThisAddIn_Shutdown);
        }

        #endregion
    }
}
