using Microsoft.Office.Core;
using SaveNcrypt.Core;
using SaveNcrypt.Documents;
using System;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Office = Microsoft.Office.Core;
using Word = Microsoft.Office.Interop.Word;

namespace SaveNcrypt
{
    [ComVisible(true)]
    public class SaveAndEncrypt : Office.IRibbonExtensibility
    {
        private Office.IRibbonUI ribbon;

        public SaveAndEncrypt()
        {
        }

        public void SetupRecoveryHandler(Office.IRibbonControl control)
        {
            RecoveryUi.ShowSetupWizard();
        }

        public void ImportRecoveryHandler(Office.IRibbonControl control)
        {
            RecoveryUi.ShowImportWizard();
        }

        public void SaveAndEncryptHandler(Office.IRibbonControl control)
        {
            Word.Document document =
                Globals.ThisAddIn.Application.ActiveDocument;

            if (document == null)
                return;

            if (!RecoveryUi.EnsureReadyForEncrypt())
                return;

            using (var dialog = new SaveFileDialog())
            {
                dialog.Title = "Save and Encrypt";
                dialog.Filter = "Word Document (*.docx)|*.docx|PDF (*.pdf)|*.pdf";
                dialog.DefaultExt = "docx";
                dialog.AddExtension = true;
                dialog.OverwritePrompt = true;
                dialog.FileName = "Document.docx";

                if (dialog.ShowDialog() != DialogResult.OK)
                    return;

                try
                {
                    string filePath = dialog.FileName;
                    bool saveAsPdf = string.Equals(
                        Path.GetExtension(filePath),
                        ".pdf",
                        StringComparison.OrdinalIgnoreCase);

                    EncryptionUtility encryptionUtility = new EncryptionUtility();

                    if (saveAsPdf)
                    {
                        // Export a PDF copy; keep the Word document open for editing.
                        document.ExportAsFixedFormat(
                            filePath,
                            Word.WdExportFormat.wdExportFormatPDF);

                        encryptionUtility.EncryptHeader(filePath);

                        MessageBox.Show(
                            "PDF saved and encrypted successfully!\n" +
                            "Open it later with SaveNcrypt.Pdf on this PC.",
                            "Save and Encrypt",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Information);
                    }
                    else
                    {
                        // 1. Save the document to the selected destination.
                        document.SaveAs2(filePath);

                        // Avoid close-handler re-encrypt (would double-encrypt).
                        EncryptedSession.Unmark(document.FullName);
                        EncryptedSession.Unmark(filePath);

                        // 2. Close the document to release the file lock before encryption.
                        document.Close(Word.WdSaveOptions.wdDoNotSaveChanges);

                        // 3. Encrypt the file.
                        encryptionUtility.EncryptHeader(filePath);

                        MessageBox.Show(
                            "Document saved and encrypted successfully!",
                            "Save and Encrypt",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Information);
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show(
                        "Save or encryption failed:\n" + ex.Message,
                        "Save and Encrypt",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error);
                }
            }
        }

        public bool GetEnabled(IRibbonControl control)
        {
            // Returns true if one or more documents are open, otherwise false
            try
            {
                return Globals.ThisAddIn.Application.Documents.Count > 0;
            }
            catch
            {
                return false;
            }
        }

        public void OpenEncryptedFileHandler(IRibbonControl control)
        {
            using (OpenFileDialog openFileDialog = new OpenFileDialog())
            {
                openFileDialog.Filter = "Encrypted Files (*.enc;*.docx)|*.enc;*.docx|All Files (*.*)|*.*";
                openFileDialog.Title = "Open Encrypted Document";

                if (openFileDialog.ShowDialog() == DialogResult.OK)
                {
                    string filePath = openFileDialog.FileName;
                    string workingPath = null;
                    bool leftPlaintextOnDisk = false;
                    EncryptionUtility encryptionUtility = new EncryptionUtility();

                    try
                    {
                        // 1. Decrypt the real file in place (temporary plaintext).
                        encryptionUtility.DecryptToFile(filePath);
                        leftPlaintextOnDisk = true;

                        // 2. Word may lock open documents, so edit a temp working copy
                        //    and keep the user's path as the encrypted canonical file.
                        string workDir = Path.Combine(
                            Path.GetTempPath(),
                            "SaveNcrypt",
                            "Documents");
                        Directory.CreateDirectory(workDir);

                        workingPath = Path.Combine(
                            workDir,
                            Path.GetFileNameWithoutExtension(filePath) +
                            "_" +
                            Guid.NewGuid().ToString("N") +
                            Path.GetExtension(filePath));

                        File.Copy(filePath, workingPath, true);

                        // 3. Restore encryption on the real path immediately.
                        encryptionUtility.EncryptHeader(filePath);
                        leftPlaintextOnDisk = false;

                        // 4. Open the working copy and track it for Ctrl+S.
                        Word.Document document =
                            Globals.ThisAddIn.Application.Documents.Open(workingPath);

                        EncryptedSession.MarkOpened(document.FullName, filePath);
                        EncryptedSession.SetDiskEncrypted(document.FullName, true);
                    }
                    catch (Exception ex)
                    {
                        if (leftPlaintextOnDisk)
                        {
                            try { encryptionUtility.EncryptHeader(filePath); }
                            catch { }
                        }

                        if (!string.IsNullOrEmpty(workingPath) && File.Exists(workingPath))
                        {
                            try { File.Delete(workingPath); }
                            catch { }
                        }

                        MessageBox.Show(
                            $"Failed to open encrypted document: {ex.Message}",
                            "Open Encrypted Document",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error);

                        RecoveryUi.OfferImportIfNeeded(ex);
                    }
                }
            }
        }

        #region IRibbonExtensibility Members

        public string GetCustomUI(string ribbonID)
        {
            return GetResourceText("SaveNcrypt.Documents.SaveAndEncrypt.xml");
        }

        #endregion

        #region Ribbon Callbacks
        //Create callback methods here. For more information about adding callback methods, visit https://go.microsoft.com/fwlink/?LinkID=271226

        public void Ribbon_Load(Office.IRibbonUI ribbonUI)
        {
            this.ribbon = ribbonUI;
        }

        #endregion

        #region Helpers

        private static string GetResourceText(string resourceName)
        {
            Assembly asm = Assembly.GetExecutingAssembly();
            string[] resourceNames = asm.GetManifestResourceNames();
            for (int i = 0; i < resourceNames.Length; ++i)
            {
                if (string.Compare(resourceName, resourceNames[i], StringComparison.OrdinalIgnoreCase) == 0)
                {
                    using (StreamReader resourceReader = new StreamReader(asm.GetManifestResourceStream(resourceNames[i])))
                    {
                        if (resourceReader != null)
                        {
                            return resourceReader.ReadToEnd();
                        }
                    }
                }
            }
            return null;
        }

        #endregion
    }
}
