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

            // PowerPoint has no SaveAsUI flag. Cancel native save, then defer
            // our own Save + encrypt. Calling Pres.Save() inside this event
            // fails with "Presentation (unknown member): Failed".
            Cancel = true;

            string workingPath = pathBefore;
            string canonicalPath = EncryptedSession.GetCanonicalPath(workingPath);

            try
            {
                if (string.IsNullOrEmpty(Pres.Path))
                {
                    using (var dialog = new SaveFileDialog())
                    {
                        dialog.Title = "Save Encrypted Presentation";
                        dialog.Filter = "PowerPoint Presentation (*.pptx)|*.pptx";
                        dialog.DefaultExt = "pptx";
                        dialog.AddExtension = true;
                        dialog.OverwritePrompt = true;
                        dialog.FileName = Path.GetFileName(canonicalPath) ?? "Presentation.pptx";

                        if (dialog.ShowDialog() != DialogResult.OK)
                            return;

                        canonicalPath = dialog.FileName;
                    }

                    EncryptedSession.SetCanonicalPath(workingPath, canonicalPath);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "Encrypted save failed:\n" + ex.Message,
                    "SaveNcrypt",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
                return;
            }

            ScheduleEncryptedSave(Pres, workingPath, canonicalPath);
        }

        private void ScheduleEncryptedSave(
            PowerPoint.Presentation presentation,
            string workingPath,
            string canonicalPath)
        {
            var timer = new Timer { Interval = 50 };

            timer.Tick += (sender, args) =>
            {
                timer.Stop();
                timer.Dispose();

                if (_handlingEncryptedSave)
                    return;

                _handlingEncryptedSave = true;

                try
                {
                    PowerPoint.Presentation pres = presentation;
                    try
                    {
                        // Touch FullName to verify the COM object is still alive.
                        workingPath = pres.FullName;
                    }
                    catch
                    {
                        pres = FindPresentation(workingPath);
                    }

                    if (pres == null)
                    {
                        throw new InvalidOperationException(
                            "Could not find the presentation to save.");
                    }

                    pres.Save();
                    workingPath = pres.FullName;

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
            };

            timer.Start();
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
                    "Could not write encrypted presentation to:\n" + canonicalPath,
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

                if (IsPresentationOpen(workingPath))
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
                        "Could not re-encrypt presentation on close:\n" + ex.Message,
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

        private PowerPoint.Presentation FindPresentation(string path)
        {
            foreach (PowerPoint.Presentation presentation in Application.Presentations)
            {
                try
                {
                    if (PathsEqual(presentation.FullName, path))
                        return presentation;
                }
                catch
                {
                }
            }

            return null;
        }

        private bool IsPresentationOpen(string path)
        {
            return FindPresentation(path) != null;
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
