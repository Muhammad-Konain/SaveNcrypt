# SaveNcrypt

SaveNcrypt is a Windows application for locking and unlocking files by encrypting or decrypting their file headers. The repository contains a command-line tool, a PDF helper application, and Microsoft Office add-ins.

> **Important:** Test the application with copies of your files first and keep a backup before using `lock` or `unlock` on important data.

## What the application does

SaveNcrypt provides several ways to work with protected files:

- **CLI** - lock and unlock files from PowerShell or Command Prompt.
- **PDF helper** - open an encrypted PDF through the CLI.
- **Office add-ins** - integrate SaveNcrypt with Microsoft Word, Excel, and PowerPoint.
- **Core library** - shared encryption and decryption functionality used by the applications.

## Repository layout

| Project | Description |
| --- | --- |
| `SaveNcrypt.Core` | Shared encryption and decryption logic |
| `SaveNcryptCli` | Command-line application |
| `SaveNcrypt.Pdf` | Windows Forms PDF helper application |
| `SaveNcrypt.Documents` | Microsoft Word add-in |
| `SaveNcrypt.Sheets` | Microsoft Excel add-in |
| `SaveNcrypt.Slides` | Microsoft PowerPoint add-in |

## Requirements

- Windows
- Visual Studio 2017 or later
- **.NET Framework 4.6.1 Developer Pack**
- Visual Studio **.NET desktop development** workload
- NuGet package restore support

To build the Office add-ins, also install:

- Visual Studio **Office/SharePoint development** workload
- Microsoft Office desktop applications that support the add-in projects

The CLI targets .NET Framework 4.6.1 and uses [System.CommandLine](https://www.nuget.org/packages/System.CommandLine) 3.0.0.

### Optional editor support

If you use Visual Studio Code, install the **C# Dev Kit** and **C#** extensions. Visual Studio remains the recommended environment because this solution includes classic .NET Framework and Office add-in projects.

## Build from source

Open **Developer PowerShell for Visual Studio**, then run these commands from the repository root:

```powershell
nuget restore .\SaveNcrypt.sln
msbuild .\SaveNcrypt.sln /t:Build /p:Configuration=Debug
```

The complete solution builds all available projects. To build only the CLI:

```powershell
msbuild .\SaveNcryptCli\SaveNcrypt.Cli.csproj /t:Build /p:Configuration=Debug
```

The CLI executable is created at:

```text
SaveNcryptCli\bin\Debug\SaveNcryptCli.exe
```

For an optimized build, replace `Debug` with `Release`.

## Using the CLI

Run the CLI from the repository root with the generated executable:

```powershell
.\SaveNcryptCli\bin\Debug\SaveNcryptCli.exe --help
```

The CLI accepts one file path for each command. Put paths in quotes when they contain spaces.

### Lock a file

`lock` encrypts the file header:

```powershell
.\SaveNcryptCli\bin\Debug\SaveNcryptCli.exe lock "C:\path\to\file.ext"
```

### Unlock a file

`unlock` decrypts the file header and writes the decrypted result according to the core library behavior:

```powershell
.\SaveNcryptCli\bin\Debug\SaveNcryptCli.exe unlock "C:\path\to\file.ext"
```

### Open an encrypted PDF

`open` starts `SaveNcrypt.Pdf.exe` with the selected PDF. Build the PDF project first:

```powershell
msbuild .\SaveNcrypt.Pdf\SaveNcrypt.Pdf.csproj /t:Build /p:Configuration=Debug
.\SaveNcryptCli\bin\Debug\SaveNcryptCli.exe open "C:\path\to\encrypted.pdf"
```

The CLI looks for `SaveNcrypt.Pdf.exe` in its output directory and in the PDF project's Debug and Release output directories. If it cannot find the helper, build `SaveNcrypt.Pdf` and try again.

## Development notes

- The solution is a classic, non-SDK-style .NET Framework solution.
- CLI NuGet dependencies are listed in `SaveNcryptCli\packages.config`.
- Use `--help` to display the commands supported by the version you built.
- When changing shared behavior, build the CLI and any affected application projects before testing.

## License

No license file is currently included in this repository. Add a license before distributing SaveNcrypt outside your organization.
