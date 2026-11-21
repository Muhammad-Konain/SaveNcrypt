using System;
using System.Diagnostics;
using System.IO;
using System.CommandLine;
using SaveNcrypt.Core;

namespace SaveNcryptCli
{
    class Program
    {
        static void Main(string[] args)
        {
            var filePathArgument = new Argument<string>("filepath")
            {
                Description = "Path of file to lock, unlock, or open",
                Arity = ArgumentArity.ExactlyOne
            };

            var encryptCommand = new Command("lock", "Encrypt file header")
            {
                Arguments = { filePathArgument }
            };

            var decryptCommand = new Command("unlock", "Decrypt file header")
            {
                Arguments = { filePathArgument }
            };

            var openCommand = new Command(
                "open",
                "Open an encrypted PDF with SaveNcrypt.Pdf")
            {
                Arguments = { filePathArgument }
            };

            var rootCommand = new RootCommand("SaveNcrypt CLI")
            {
                Subcommands = { encryptCommand, decryptCommand, openCommand }
            };

            encryptCommand.SetAction(parseResult =>
            {
                var filePath = parseResult.GetValue(filePathArgument);
                EncryptionUtility encryptionUtility = new EncryptionUtility();
                encryptionUtility.EncryptHeader(filePath);
            });

            decryptCommand.SetAction(parseResult =>
            {
                var filePath = parseResult.GetValue(filePathArgument);
                EncryptionUtility encryptionUtility = new EncryptionUtility();
                encryptionUtility.DecryptToFile(filePath);
            });

            openCommand.SetAction(parseResult =>
            {
                var filePath = parseResult.GetValue(filePathArgument);
                string pdfHelper = FindPdfHelper();
                if (pdfHelper == null)
                {
                    Console.Error.WriteLine(
                        "Could not find SaveNcrypt.Pdf.exe. Build SaveNcrypt.Pdf first.");
                    Environment.ExitCode = 1;
                    return;
                }

                Process.Start(new ProcessStartInfo
                {
                    FileName = pdfHelper,
                    Arguments = "\"" + filePath + "\"",
                    UseShellExecute = true
                });
            });

            rootCommand.Parse(args).Invoke();
        }

        private static string FindPdfHelper()
        {
            string baseDir = AppDomain.CurrentDomain.BaseDirectory;

            string[] candidates =
            {
                Path.Combine(baseDir, "SaveNcrypt.Pdf.exe"),
                Path.GetFullPath(Path.Combine(
                    baseDir,
                    "..", "..", "..", "..",
                    "SaveNcrypt.Pdf", "bin", "Debug", "SaveNcrypt.Pdf.exe")),
                Path.GetFullPath(Path.Combine(
                    baseDir,
                    "..", "..", "..", "..",
                    "SaveNcrypt.Pdf", "bin", "Release", "SaveNcrypt.Pdf.exe"))
            };

            foreach (string candidate in candidates)
            {
                if (File.Exists(candidate))
                    return candidate;
            }

            return null;
        }
    }
}
