using System;
using System.IO;
using System.Windows.Forms;
using SaveNcrypt.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace SaveNcrypt.Slides
{
    public partial class ThisAddIn
    {
        private readonly EncryptionUtility _encryptionUtility = new EncryptionUtility();
        private bool _handlingEncryptedSave;

        private void ThisAddIn_Startup(object sender, System.EventArgs e)
        {
            Application.PresentationBeforeSave += Application_PresentationBeforeSave;
            Application.PresentationBeforeClose += Application_PresentationBeforeClose;
        }

        private void ThisAddIn_Shutdown(object sender, System.EventArgs e)
        {
            Application.PresentationBeforeSave -= Application_PresentationBeforeSave;
            Application.PresentationBeforeClose -= Application_PresentationBeforeClose;
        }

        private void Application_PresentationBeforeSave(
            PowerPoint.Presentation Pres,
            ref bool Cancel)
        {
            if (_handlingEncryptedSave)
                return;

            string pathBefore;
            try
            {
                pathBefore = Pres.FullName;
            }
            catch
            {
                return;
            }

            if (!EncryptedSession.IsTracked(pathBefore))
                return;

            // PowerPoint has no SaveAsUI flag. Let the save finish, then re-encrypt.
            ScheduleEncryptAfterSave(Pres, pathBefore);
        }

        private void Application_PresentationBeforeClose(
            PowerPoint.Presentation Pres,
            ref bool Cancel)
        {
            if (_handlingEncryptedSave)
                return;

            string path;
            try
            {
                path = Pres.FullName;
            }
            catch
            {
                return;
            }

            if (!EncryptedSession.IsTracked(path))
                return;

            SchedulePostCloseEncrypt(path);
        }

        private void ScheduleEncryptAfterSave(
            PowerPoint.Presentation presentation,
            string pathBefore)
        {
            int attempts = 0;
            var timer = new Timer { Interval = 200 };

            timer.Tick += (sender, args) =>
            {
                attempts++;

                try
                {
                    if (presentation == null)
                    {
                        timer.Stop();
                        timer.Dispose();
                        return;
                    }

                    // Wait until PowerPoint reports the presentation as saved.
                    if (!presentation.Saved && attempts < 25)
                        return;

                    timer.Stop();
                    timer.Dispose();

                    string pathAfter = presentation.FullName;

                    if (!PathsEqual(pathBefore, pathAfter))
                        EncryptedSession.Transfer(pathBefore, pathAfter);

                    if (!EncryptedSession.IsTracked(pathAfter))
                        EncryptedSession.MarkOpened(pathAfter);

                    ReEncryptAfterSave(pathAfter);
                }
                catch
                {
                    if (attempts >= 25)
                    {
                        timer.Stop();
                        timer.Dispose();
                    }
                }
            };

            timer.Start();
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

                if (IsPresentationOpen(path))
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
                        "Could not re-encrypt presentation on close:\n" + ex.Message,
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

        private bool IsPresentationOpen(string path)
        {
            foreach (PowerPoint.Presentation presentation in Application.Presentations)
            {
                try
                {
                    if (PathsEqual(presentation.FullName, path))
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
