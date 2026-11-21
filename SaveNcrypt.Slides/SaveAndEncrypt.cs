using Microsoft.Office.Core;
using SaveNcrypt.Core;
using System;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace SaveNcrypt.Slides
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
            PowerPoint.Presentation presentation =
                Globals.ThisAddIn.Application.ActivePresentation;

            if (presentation == null)
                return;

            if (!RecoveryUi.EnsureReadyForEncrypt())
                return;

            using (var dialog = new SaveFileDialog())
            {
                dialog.Title = "Save and Encrypt";
                dialog.Filter =
                    "PowerPoint Presentation (*.pptx)|*.pptx|PDF (*.pdf)|*.pdf";
                dialog.DefaultExt = "pptx";
                dialog.AddExtension = true;
                dialog.OverwritePrompt = true;
                dialog.FileName = "Presentation.pptx";

                if (dialog.ShowDialog() != DialogResult.OK)
                    return;

                try
                {
                    string filePath = dialog.FileName;
                    bool saveAsPdf = string.Equals(
                        Path.GetExtension(filePath),
                        ".pdf",
                        StringComparison.OrdinalIgnoreCase);

                    EncryptionUtility encryptionUtility =
                        new EncryptionUtility();

                    if (saveAsPdf)
                    {
                        // Export a PDF copy; keep the presentation open for editing.
                        presentation.ExportAsFixedFormat(
                            filePath,
                            PowerPoint.PpFixedFormatType.ppFixedFormatTypePDF);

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
                        // 1. Save presentation to the selected destination.
                        presentation.SaveAs(
                            filePath,
                            PowerPoint.PpSaveAsFileType.ppSaveAsOpenXMLPresentation);

                        // Avoid close-handler re-encrypt (would double-encrypt).
                        EncryptedSession.Unmark(presentation.FullName);
                        EncryptedSession.Unmark(filePath);

                        // 2. Close presentation to release the file lock.
                        presentation.Close();

                        // 3. Encrypt the file at the same path.
                        encryptionUtility.EncryptHeader(filePath);

                        MessageBox.Show(
                            "Presentation saved and encrypted successfully!",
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

        public void OpenEncryptedFileHandler(IRibbonControl control)
        {
            using (OpenFileDialog openFileDialog = new OpenFileDialog())
            {
                openFileDialog.Filter = "Encrypted Files (*.enc;*.pptx)|*.enc;*.pptx|All Files (*.*)|*.*";
                openFileDialog.Title = "Open Encrypted Presentation";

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

                        // 2. PowerPoint may lock open presentations, so edit a temp
                        //    working copy and keep the user's path as the encrypted file.
                        string workDir = Path.Combine(
                            Path.GetTempPath(),
                            "SaveNcrypt",
                            "Slides");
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
                        PowerPoint.Presentation presentation =
                            Globals.ThisAddIn.Application.Presentations.Open(workingPath);

                        EncryptedSession.MarkOpened(presentation.FullName, filePath);
                        EncryptedSession.SetDiskEncrypted(presentation.FullName, true);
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

                        MessageBox.Show($"Failed to open encrypted presentation: {ex.Message}");
                        RecoveryUi.OfferImportIfNeeded(ex);
                    }
                }
            }
        }

        public string GetCustomUI(string ribbonID)
        {
            return GetResourceText("SaveNcrypt.Slides.SaveAndEncrypt.xml");
        }

        public void Ribbon_Load(Office.IRibbonUI ribbonUI)
        {
            this.ribbon = ribbonUI;
        }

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
    }
}
