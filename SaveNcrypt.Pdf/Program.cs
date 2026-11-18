using System;
using System.Windows.Forms;

namespace SaveNcrypt.Pdf
{
    internal static class Program
    {
        [STAThread]
        private static void Main(string[] args)
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            string openPath = null;
            if (args != null && args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
                openPath = args[0].Trim('"');

            Application.Run(new MainForm(openPath));
        }
    }
}
