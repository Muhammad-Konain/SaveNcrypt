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

            var kitPathArgument = new Argument<string>("kitpath")
            {
                Description = "Path for the recovery kit file (.snrk)",
                Arity = ArgumentArity.ExactlyOne
            };

            var encryptCommand = new Command("lock", "Encrypt file header (requires recovery setup)")
            {
                Arguments = { filePathArgument }
            };

            var decryptCommand = new Command("unlock", "Decrypt file header on this PC")
            {
                Arguments = { filePathArgument }
            };

            var setupRecoveryCommand = new Command(
                "setup-recovery",
                "One-time: create recovery kit (USB) + enable this PC")
            {
                Arguments = { kitPathArgument }
            };

            var importRecoveryCommand = new Command(
                "import-recovery",
                "On a new PC: install recovery kit so old files can unlock")
            {
                Arguments = { kitPathArgument }
            };

            var unlockRecoveryCommand = new Command(
                "unlock-recovery",
                "Emergency: unlock one file using recovery kit + passphrase")
            {
                Arguments = { filePathArgument, kitPathArgument }
            };

            var openCommand = new Command(
                "open",
                "Open an encrypted PDF with SaveNcrypt.Pdf")
            {
                Arguments = { filePathArgument }
            };

            var rootCommand = new RootCommand("SaveNcrypt CLI")
            {
                Subcommands =
                {
                    setupRecoveryCommand,
                    importRecoveryCommand,
                    encryptCommand,
                    decryptCommand,
                    unlockRecoveryCommand,
                    openCommand
                }
            };

            setupRecoveryCommand.SetAction(parseResult =>
            {
                try
                {
                    string kitPath = parseResult.GetValue(kitPathArgument);
                    Console.WriteLine("Create your SaveNcrypt recovery kit.");
                    Console.WriteLine("Store this file on a USB drive and keep the passphrase secret.");
                    Console.WriteLine();

                    string passphrase = ReadPassphrase("Create passphrase (min 8 chars): ");
                    string confirm = ReadPassphrase("Confirm passphrase: ");
                    if (passphrase != confirm)
                    {
                        Console.Error.WriteLine("Passphrases do not match.");
                        Environment.ExitCode = 1;
                        return;
                    }

                    RecoveryVault.SetupRecovery(kitPath, passphrase);
                    Console.WriteLine();
                    Console.WriteLine("Recovery setup complete.");
                    Console.WriteLine("Kit file: " + Path.GetFullPath(kitPath));
                    Console.WriteLine("Local vault: " + RecoveryVault.LocalVaultPath);
                    Console.WriteLine();
                    Console.WriteLine("IMPORTANT:");
                    Console.WriteLine("1) Copy the kit file to a USB and keep a second backup copy.");
                    Console.WriteLine("2) Remember the passphrase. Without both, disaster recovery is impossible.");
                    Console.WriteLine("3) Do NOT store the passphrase on the same USB.");
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("setup-recovery failed: " + ex.Message);
                    Environment.ExitCode = 1;
                }
            });

            importRecoveryCommand.SetAction(parseResult =>
            {
                try
                {
                    string kitPath = parseResult.GetValue(kitPathArgument);
                    string passphrase = ReadPassphrase("Recovery passphrase: ");
                    RecoveryVault.ImportRecoveryKit(kitPath, passphrase);
                    Console.WriteLine("Recovery kit imported on this PC.");
                    Console.WriteLine("You can now unlock files with: unlock \"file.docx\"");
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("import-recovery failed: " + ex.Message);
                    Environment.ExitCode = 1;
                }
            });

            encryptCommand.SetAction(parseResult =>
            {
                try
                {
                    var filePath = parseResult.GetValue(filePathArgument);
                    new EncryptionUtility().EncryptHeader(filePath);
                    Console.WriteLine("Locked: " + filePath);
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("lock failed: " + ex.Message);
                    Environment.ExitCode = 1;
                }
            });

            decryptCommand.SetAction(parseResult =>
            {
                try
                {
                    var filePath = parseResult.GetValue(filePathArgument);
                    new EncryptionUtility().DecryptToFile(filePath);
                    Console.WriteLine("Unlocked: " + filePath);
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("unlock failed: " + ex.Message);
                    Environment.ExitCode = 1;
                }
            });

            unlockRecoveryCommand.SetAction(parseResult =>
            {
                try
                {
                    var filePath = parseResult.GetValue(filePathArgument);
                    var kitPath = parseResult.GetValue(kitPathArgument);
                    string passphrase = ReadPassphrase("Recovery passphrase: ");
                    new EncryptionUtility().DecryptToFileWithRecoveryKit(
                        filePath, kitPath, passphrase);
                    Console.WriteLine("Unlocked with recovery kit: " + filePath);
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("unlock-recovery failed: " + ex.Message);
                    Environment.ExitCode = 1;
                }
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

        private static string ReadPassphrase(string prompt)
        {
            Console.Write(prompt);
            var buffer = new System.Text.StringBuilder();
            while (true)
            {
                ConsoleKeyInfo key = Console.ReadKey(intercept: true);
                if (key.Key == ConsoleKey.Enter)
                {
                    Console.WriteLine();
                    break;
                }

                if (key.Key == ConsoleKey.Backspace)
                {
                    if (buffer.Length > 0)
                    {
                        buffer.Length--;
                        Console.Write("\b \b");
                    }

                    continue;
                }

                if (!char.IsControl(key.KeyChar))
                {
                    buffer.Append(key.KeyChar);
                    Console.Write('*');
                }
            }

            return buffer.ToString();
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
