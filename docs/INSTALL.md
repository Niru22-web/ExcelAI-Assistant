# Excel AI Assistant – Installation

## Requirements

| | |
|---|---|
| Windows | 10 or 11 (64-bit recommended; 32-bit supported) |
| Excel | Excel 2013 or later desktop for Windows, 32- or 64-bit (Microsoft 365 recommended for dynamic-array formulas) |
| .NET Framework | 4.8 or later (included in current Windows 10/11) |
| VSTO runtime | Included with Office 2016 and later / Microsoft 365; for older Office install "Visual Studio 2010 Tools for Office Runtime" |
| Rights | A normal user account; administrator rights are not needed |
| Internet | Not needed (optional: once, to download a local AI model) |

## Install

Double-click `ExcelAI-Assistant-<version>.msi` and follow the steps. The optional feature
"Local AI model setup shortcut" can be turned off on the feature page.

Silent installation (for example from a deployment tool, run as the user):

```powershell
msiexec /i ExcelAI-Assistant-0.9.24.0.msi /qn
```

Leave out the optional AI shortcut:

```powershell
msiexec /i ExcelAI-Assistant-0.9.24.0.msi /qn ADDLOCAL=Main
```

What the installer does:

* copies the add-in to `%LOCALAPPDATA%\Programs\ExcelAIAssistant` (32- and 64-bit SQLite engines included, so it
  works with either Office bitness);
* registers it for the current user under `HKCU\Software\Microsoft\Office\Excel\Addins\ExcelAI.AddIn`;
* adds a VSTO trust entry for the publisher's signing key, so Excel does not ask whether to install the add-in;
* creates the local database `%LOCALAPPDATA%\ExcelAI\excelai.db` and loads the formula library;
* adds Start-menu shortcuts: *Check installation*, *User guide* and (optional) *Set up local AI model*.

Start Excel and open the **Excel AI** ribbon tab.

## Check the installation

Run **Excel AI Assistant - Check installation** from the Start menu (or `ExcelAI.Setup.exe check`). It reports
.NET, Excel and VSTO, the Excel registration and LoadBehavior, the database, and the local AI server.

## Optional: local AI model

The assistant works without a model. To let the AI chat understand freer wording:

1. Install Ollama (https://ollama.com) or start llama.cpp's `llama-server`.
2. Run **Excel AI Assistant - Set up local AI model**: it downloads `llama3.2:3b` with Ollama (about 2 GB, once) and
   switches the chat to it. Another model: `ExcelAI.Setup.exe setup-ai qwen2.5:7b`.
3. Or configure it in Excel: Excel AI > Settings > Local AI. Only servers on this computer are accepted.

## Update

Install the newer MSI over the existing one; the old version is removed automatically. Settings and history are kept.

## Uninstall

Settings > Apps > Installed apps > Excel AI Assistant > Uninstall (or `msiexec /x ExcelAI-Assistant-0.9.24.0.msi /qn`).
This removes the program, the Excel registration, the trust entry and the shortcuts. Your settings, history and
logs in `%LOCALAPPDATA%\ExcelAI` are kept; delete them first with `ExcelAI.Setup.exe purge` if you want.
Workbooks, reports and dashboards you created are ordinary Excel files and are not affected.

## Troubleshooting

* **The Excel AI tab does not appear.** File > Options > Add-ins > Manage: COM Add-ins > Go: tick *Excel AI
  Assistant*. If it is under *Disabled Items*, enable it there. Run *Check installation*.
* **"The customization could not be installed because the publisher cannot be verified."** The package was signed
  with a development certificate. Use a release built with a trusted code-signing certificate (see below), or
  confirm the prompt once.
* **Logs:** `%LOCALAPPDATA%\ExcelAI\logs` (no cell values are logged). To see VSTO load errors, set the user
  environment variable `VSTO_SUPPRESSDISPLAYALERTS=0` and restart Excel.

## Building a signed release (for maintainers)

```powershell
.\build\Build-Installer.ps1 -CertificateThumbprint <thumbprint> -TimestampUrl http://timestamp.digicert.com
```

The certificate must be a code-signing certificate from a trusted CA, installed in *CurrentUser\My*. The script
builds Release, runs the unit tests, signs the ExcelAI assemblies and `ExcelAI.Setup.exe`, re-signs the VSTO
manifests (signing changes the file hashes), writes the signing key into the installer's trust entry, builds the
MSI with WiX 5 and signs it. Output: `artifacts\ExcelAI-Assistant-<version>.msi` and its SHA-256 file.
Without `-CertificateThumbprint` it uses a self-signed development certificate, which is only suitable for testing.
The installer shows `installer\License.rtf` (MIT licence and third-party notices); keep it in step with `LICENSE`.
