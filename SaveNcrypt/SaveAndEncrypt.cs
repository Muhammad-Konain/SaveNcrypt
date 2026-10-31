using Microsoft.Office.Core;
using SaveNcrypt.Core;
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

        public void SaveAndEncryptHandler(Office.IRibbonControl control)
        {
            Word.Document document =
                Globals.ThisAddIn.Application.ActiveDocument;

            if (document == null)
                return;

            using (var dialog = new SaveFileDialog())
            {
                dialog.Title = "Save and Encrypt";
                dialog.Filter = "Word Document (*.docx)|*.docx";
                dialog.DefaultExt = "docx";
                dialog.AddExtension = true;
                dialog.OverwritePrompt = true;
                dialog.FileName = "Document.docx";

                if (dialog.ShowDialog() != DialogResult.OK)
                    return;

                string filePath = dialog.FileName;

                string tempPath = Path.Combine(
                    Path.GetTempPath(),
                    Guid.NewGuid().ToString("N") + ".docx");

                try
                {
                    // 1. Save the document to the selected destination.
                    document.SaveAs2(tempPath);

                    // 2. Ensure the saved file exists.
                    if (!File.Exists(tempPath))
                    {
                        throw new IOException(
                            "Word did not create the expected output file.");
                    }

                    EncryptionUtility encryptionUtility = new EncryptionUtility();
                    encryptionUtility.EncryptHeader(tempPath, filePath);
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
                openFileDialog.Filter = "Encrypted Files (*.enc;*.docx)|*.enc;*.docx|All Files (*.*)|*.*";
                openFileDialog.Title = "Open Encrypted Document";

                if (openFileDialog.ShowDialog() == DialogResult.OK)
                {
                    string filePath = openFileDialog.FileName;

                    try
                    {
                        // TODO: Insert your decryption logic here to decrypt 
                        // the file to a temp path if it's custom encrypted, 
                        // or pass the password if using standard Office encryption.

                        EncryptionUtility encryptionUtility = new EncryptionUtility();
                        encryptionUtility.DecryptToFile(filePath, filePath);

                        // Open the document in Word
                        Globals.ThisAddIn.Application.Documents.Open(filePath);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show($"Failed to open encrypted document: {ex.Message}");
                    }
                }
            }
        }

        #region IRibbonExtensibility Members

        public string GetCustomUI(string ribbonID)
        {
            return GetResourceText("SaveNcrypt.SaveAndEncrypt.xml");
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
