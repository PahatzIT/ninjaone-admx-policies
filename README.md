# ADMX Policies for NinjaOne

975 PowerShell scripts for the NinjaOne automation library. They set the policies of Windows, Microsoft Office, browsers and other apps through form fields, without a domain, Intune or LGPO.exe.

> [!WARNING]
> **Status: early version, not tested on real devices yet.** All scripts pass a syntax check, and their logic was tested against a simulated registry. Test every script on a test device before you use it in production. The scripts run as System and change policy settings.

## What you get

| | |
|---|---|
| Scripts | 975 in 35 categories, 10,956 fields |
| Windows | 283 scripts for the computer, 55 for users |
| Microsoft Office | Access, Excel, OneNote, Outlook, PowerPoint, Project, Publisher, Skype for Business, Teams, Visio, Word and the shared Office settings |
| Browsers | Common scripts for all Chromium browsers, extra scripts for Edge, Chrome and Brave, own scripts for Firefox |
| Other apps | Adobe Acrobat, Citrix Workspace, LibreOffice, Zoom, OneDrive, VS Code and more |

The full list is in [docs/catalog.md](docs/catalog.md).

## How a script works

- Every policy is a field in NinjaOne, mostly a dropdown.
- **Empty** means no change. **Enable** and **Disable** set the policy. **Not Configured** removes it.
- All input is checked first. If one entry is invalid, nothing is changed.
- Old values are saved as a CSV file in `C:\Windows\Logs\NinjaOne-ADMX-Policies`.
- Scripts with `User` in the name write to all existing user profiles and to the default profile for new users. They run as System too.

More details: [docs/usage.md](docs/usage.md).

## Import into NinjaOne

We found no way to import a set of scripts with categories and fields, neither in the console nor in the public API. This repository therefore has an importer that fills the normal script editor for you.

**You need:** a NinjaOne account that may create automations, Windows PowerShell 5.1 or PowerShell 7, and a Chromium browser.

### With an AI assistant

Works with Claude, Codex and other assistants that can read this repository and control your browser. Copy the text from [prompts/import.md](prompts/import.md). The assistant follows [AGENTS.md](AGENTS.md).

### Without an AI assistant

1. Show the categories:
   ```powershell
   .\tools\New-ImportBundle.ps1 -List
   ```
2. Create an import file. Name prefix and log folder are optional:
   ```powershell
   .\tools\New-ImportBundle.ps1 -Category 'Edge', 'Chromium Browsers' -NamePrefix 'Contoso - ' -LogFolderName 'Contoso'
   ```
3. Sign in to NinjaOne and open **Administration > Library > Automation**.
4. Open the developer tools (F12), go to **Console**, paste the content of `tools/ninjaone-ui-importer.js` and press Enter. Read the file first, as with any code you paste into a console.
5. Choose `import-bundle.json` in the small window.
6. Press **Test first script**. It fills the editor but saves nothing. Then press **Start**.
7. Confirm MFA in NinjaOne when it asks. The importer waits up to two hours.

One script takes about 15 to 25 seconds, all 975 take several hours. Start with the categories you need. Keep the tab in the foreground, because browsers slow down background tabs a lot. If a run stops, start it again: names that already exist are skipped.

**Test status of the importer (2026-12-30):** filling the editor and comparing a saved script were tested in a real NinjaOne console. Creating categories, saving and the file window have not been tested with this version yet, so start with one small category.

## Limits

- Microsoft 365 Apps for business ignores most Office policies. They need Microsoft 365 Apps for enterprise or a volume licence.
- Some Windows policies only work on Enterprise and Education editions.
- Group Policy, Intune or LGPO.exe can overwrite these values.
- Passwords, account lockout, security options and audit policies are not part of ADMX and not included.
- Deprecated policies are left out. Of the Internet Explorer policies, only the 9 for security zones and for turning off IE 11 are included.
- The importer depends on the current NinjaOne console. A change there can break it.

## Repository

| Path | Content |
|---|---|
| `scripts/` | The scripts, one folder per category |
| `manifests/` | Name, description, category, fields and checksum of every script |
| `index.json` | All categories and their manifests |
| `tools/` | Import file, importer and repository check |
| `extras/` | `Reset-LocalGroupPolicy.ps1` sets a local group policy (LGPO.exe import) back to Not Configured |
| `prompts/` | Text for AI assistants |

Check the repository after changes with `.\tools\Test-Repository.ps1`.

## Licence and credits

Licensed under the [GNU General Public License v2.0](LICENSE). There is no warranty.

The licence covers the code and documentation written for this project. Policy names, option texts and registry data come from the vendors and remain their property. If you are a rights holder and want something removed, please open an issue.

The scripts were generated from the administrative templates (ADMX) of the vendors. The ADMX files themselves are not part of this repository. Most of them were read from the collection [pl4nty/web-admx-tool](https://github.com/pl4nty/web-admx-tool) (GPL-2.0), thank you.

This is not an official NinjaOne product and is not connected to NinjaOne, Microsoft or the other vendors. All names are trademarks of their owners.

Author: Nico Pahatz, [PahatzIT](https://github.com/PahatzIT)
