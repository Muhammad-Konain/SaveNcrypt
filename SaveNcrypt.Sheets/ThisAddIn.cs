using System;
using System.IO;
using System.Windows.Forms;
using SaveNcrypt.Core;
using Excel = Microsoft.Office.Interop.Excel;

namespace SaveNcrypt.Sheets
{
    public partial class ThisAddIn
    {
        private readonly EncryptionUtility _encryptionUtility = new EncryptionUtility();
        private bool _handlingEncryptedSave;

        private void ThisAddIn_Startup(object sender, System.EventArgs e)
        {
            Application.WorkbookBeforeSave += Application_WorkbookBeforeSave;
            Application.WorkbookBeforeClose += Application_WorkbookBeforeClose;
        }

        private void ThisAddIn_Shutdown(object sender, System.EventArgs e)
        {
            Application.WorkbookBeforeSave -= Application_WorkbookBeforeSave;
            Application.WorkbookBeforeClose -= Application_WorkbookBeforeClose;
        }

        private void Application_WorkbookBeforeSave(
            Excel.Workbook Wb,
            bool SaveAsUI,
            ref bool Cancel)
        {
            if (_handlingEncryptedSave)
                return;

            string currentPath;
            try
            {
                currentPath = Wb.FullName;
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

                if (SaveAsUI || string.IsNullOrEmpty(Wb.Path))
                {
                    using (var dialog = new SaveFileDialog())
                    {
                        dialog.Title = "Save Encrypted Workbook";
                        dialog.Filter = "Excel Workbook (*.xlsx)|*.xlsx";
                        dialog.DefaultExt = "xlsx";
                        dialog.AddExtension = true;
                        dialog.OverwritePrompt = true;
                        dialog.FileName = string.IsNullOrEmpty(Wb.Path)
                            ? "Workbook.xlsx"
                            : Path.GetFileName(currentPath);

                        if (dialog.ShowDialog() != DialogResult.OK)
                            return;

                        targetPath = dialog.FileName;
                    }

                    Wb.SaveAs(targetPath, Excel.XlFileFormat.xlOpenXMLWorkbook);

                    if (!PathsEqual(currentPath, targetPath))
                        EncryptedSession.Transfer(currentPath, targetPath);
                }
                else
                {
                    Wb.Save();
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

        private void Application_WorkbookBeforeClose(Excel.Workbook Wb, ref bool Cancel)
        {
            if (_handlingEncryptedSave)
                return;

            string path;
            try
            {
                path = Wb.FullName;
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

                if (IsWorkbookOpen(path))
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
                        "Could not re-encrypt workbook on close:\n" + ex.Message,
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

        private bool IsWorkbookOpen(string path)
        {
            foreach (Excel.Workbook workbook in Application.Workbooks)
            {
                try
                {
                    if (PathsEqual(workbook.FullName, path))
                        return true;
                }
                catch
                {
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
