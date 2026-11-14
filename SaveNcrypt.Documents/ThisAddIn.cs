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
                string targetPath = currentPath;

                if (SaveAsUI || string.IsNullOrEmpty(Doc.Path))
                {
                    using (var dialog = new SaveFileDialog())
                    {
                        dialog.Title = "Save Encrypted Document";
                        dialog.Filter = "Word Document (*.docx)|*.docx";
                        dialog.DefaultExt = "docx";
                        dialog.AddExtension = true;
                        dialog.OverwritePrompt = true;
                        dialog.FileName = string.IsNullOrEmpty(Doc.Path)
                            ? "Document.docx"
                            : Path.GetFileName(currentPath);

                        if (dialog.ShowDialog() != DialogResult.OK)
                            return;

                        targetPath = dialog.FileName;
                    }

                    Doc.SaveAs2(targetPath);

                    if (!PathsEqual(currentPath, targetPath))
                        EncryptedSession.Transfer(currentPath, targetPath);
                }
                else
                {
                    Doc.Save();
                }

                ReEncryptAfterSave(targetPath);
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

            SchedulePostCloseEncrypt(path);
        }

        private void ReEncryptAfterSave(string path)
        {
            EncryptedSession.SetDiskEncrypted(path, false);

            try
            {
                _encryptionUtility.EncryptHeader(path);
                EncryptedSession.SetDiskEncrypted(path, true);
            }
            catch
            {
                // Office may still lock the file; close handler will retry.
                EncryptedSession.SetDiskEncrypted(path, false);
            }
        }

        private void SchedulePostCloseEncrypt(string path)
        {
            int attempts = 0;
            var timer = new Timer { Interval = 250 };

            timer.Tick += (sender, args) =>
            {
                attempts++;

                if (IsDocumentOpen(path))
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
                    if (EncryptedSession.IsTracked(path) &&
                        !EncryptedSession.IsDiskEncrypted(path) &&
                        File.Exists(path))
                    {
                        _encryptionUtility.EncryptHeader(path);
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
                    EncryptedSession.Unmark(path);
                }
            };

            timer.Start();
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
