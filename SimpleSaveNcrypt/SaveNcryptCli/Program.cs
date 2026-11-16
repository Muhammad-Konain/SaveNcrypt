using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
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
                Description = "Path of file to lock",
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

            var rootCommand = new RootCommand("A simple task tracker CLI")
            {
                Subcommands = { encryptCommand, decryptCommand }
            };

            encryptCommand.SetAction(parseResult =>
            {
                var description = parseResult.GetValue(filePathArgument);
                EncryptionUtility encryptionUtility = new EncryptionUtility();

                encryptionUtility.EncryptHeader(description);
            });

            decryptCommand.SetAction(parseResult =>
            {
                var description = parseResult.GetValue(filePathArgument);
                EncryptionUtility encryptionUtility = new EncryptionUtility();

                encryptionUtility.DecryptToFile(description);
            });

            rootCommand.Parse(args).Invoke();
        }
    }
}
