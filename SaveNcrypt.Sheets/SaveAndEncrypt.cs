using Microsoft.Office.Core;
using SaveNcrypt.Core;
using System;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Office = Microsoft.Office.Core;
using Excel = Microsoft.Office.Interop.Excel;

namespace SaveNcrypt.Sheets
{
    [ComVisible(true)]
    public class SaveAndEncrypt : Office.IRibbonExtensibility
    {
        private Office.IRibbonUI ribbon;

        public SaveAndEncrypt()
        {
        }

        //public void SaveAndEncryptHandler(Office.IRibbonControl control)
        //{
        //    Excel.Workbook workbook = Globals.ThisAddIn.Application.ActiveWorkbook;

        //    if (workbook == null)
        //        return;

        //    using (var dialog = new SaveFileDialog())
        //    {
        //        dialog.Title = "Save and Encrypt";
        //        dialog.Filter = "Excel Workbook (*.xlsx)|*.xlsx";
        //        dialog.DefaultExt = "xlsx";
        //        dialog.AddExtension = true;
        //        dialog.OverwritePrompt = true;
        //        dialog.FileName = "Workbook.xlsx";

        //        if (dialog.ShowDialog() != DialogResult.OK)
        //            return;

        //        string filePath = dialog.FileName;
        //        string tempPath = Path.Combine(
        //            Path.GetTempPath(),
        //            Guid.NewGuid().ToString("N") + ".xlsx");

        //        try
        //        {
        //            workbook.SaveAs(tempPath, Excel.XlFileFormat.xlOpenXMLWorkbook);

        //            if (!File.Exists(tempPath))
        //            {
        //                throw new IOException(
        //                    "Excel did not create the expected output file.");
        //            }

        //            EncryptionUtility encryptionUtility = new EncryptionUtility();
        //            encryptionUtility.EncryptHeader(tempPath, filePath);
        //        }
        //        catch (Exception ex)
        //        {
        //            MessageBox.Show(
        //                "Save or encryption failed:\n" + ex.Message,
        //                "Save and Encrypt",
        //                MessageBoxButtons.OK,
        //                MessageBoxIcon.Error);
        //        }
        //    }
        //}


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
            Excel.Workbook workbook =
                Globals.ThisAddIn.Application.ActiveWorkbook;

            if (workbook == null)
                return;

            if (!RecoveryUi.EnsureReadyForEncrypt())
                return;

            using (var dialog = new SaveFileDialog())
            {
                dialog.Title = "Save and Encrypt";
                dialog.Filter = "Excel Workbook (*.xlsx)|*.xlsx|PDF (*.pdf)|*.pdf";
                dialog.DefaultExt = "xlsx";
                dialog.AddExtension = true;
                dialog.OverwritePrompt = true;
                dialog.FileName = "Workbook.xlsx";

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
                        // Export a PDF copy; keep the workbook open for editing.
                        workbook.ExportAsFixedFormat(
                            Excel.XlFixedFormatType.xlTypePDF,
                            filePath);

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
                        // 1. Save the workbook to the selected destination.
                        workbook.SaveAs(
                            filePath,
                            Excel.XlFileFormat.xlOpenXMLWorkbook);

                        // Avoid close-handler re-encrypt (would double-encrypt).
                        EncryptedSession.Unmark(workbook.FullName);
                        EncryptedSession.Unmark(filePath);

                        // 2. Close the workbook to release the file lock.
                        workbook.Close(false);

                        // 3. Encrypt the file at the same path.
                        encryptionUtility.EncryptHeader(filePath);

                        MessageBox.Show(
                            "Workbook saved and encrypted successfully!",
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
                return Globals.ThisAddIn.Application.Workbooks.Count > 0;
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
                openFileDialog.Filter = "Encrypted Files (*.enc;*.xlsx)|*.enc;*.xlsx|All Files (*.*)|*.*";
                openFileDialog.Title = "Open Encrypted Workbook";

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

                        // 2. Excel locks open workbooks, so edit a temp working copy
                        //    and keep the user's path as the encrypted canonical file.
                        string workDir = Path.Combine(
                            Path.GetTempPath(),
                            "SaveNcrypt",
                            "Sheets");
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
                        Excel.Workbook workbook =
                            Globals.ThisAddIn.Application.Workbooks.Open(workingPath);

                        EncryptedSession.MarkOpened(workbook.FullName, filePath);
                        EncryptedSession.SetDiskEncrypted(workbook.FullName, true);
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

                        MessageBox.Show($"Failed to open encrypted workbook: {ex.Message}");
                        RecoveryUi.OfferImportIfNeeded(ex);
                    }
                }
            }
        }

        public string GetCustomUI(string ribbonID)
        {
            return GetResourceText("SaveNcrypt.Sheets.SaveAndEncrypt.xml");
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
