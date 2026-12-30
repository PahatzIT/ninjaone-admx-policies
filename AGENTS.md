# Instructions for AI assistants

This repository contains 975 PowerShell scripts for the NinjaOne automation library. The usual task is to import a selection of them into the NinjaOne tenant of the user.

## Rules

- Never ask for, enter, read or store passwords, MFA codes, tokens or API keys. The user signs in and confirms MFA in the browser.
- Do not bypass or shorten MFA and do not change security settings of NinjaOne.
- Only create categories and scripts. Do not run scripts, do not assign them to devices, policies or scheduled tasks, and do not change or delete existing scripts, unless the user asks for exactly that.
- Never try a script on a production device. The scripts are not tested on real devices yet. Say so before the import.
- Do not change the code of the scripts during the import. Use the parameters of `tools/New-ImportBundle.ps1` for prefix and log folder.
- Use the script editor through the importer. Do not write to internal addresses of the NinjaOne console directly.

## Files

- `index.json`: all categories with number of scripts and fields. Read this first, it is small.
- `manifests/<category>.json`: scripts and fields of one category. Some are large, read them only when needed.
- `scripts/<category>/<name>.ps1`: the code.
- `tools/New-ImportBundle.ps1`: creates `import-bundle.json`.
- `tools/ninjaone-ui-importer.js`: runs in the NinjaOne tab and offers `window.AdmxImporter`.

## Import

1. **Ask the user** in one message:
   - Which categories? Show the list of `index.json` and recommend to start small. Office only makes sense with Microsoft 365 Apps for enterprise or a volume licence.
   - A prefix for the names, for example `Contoso - `? Default: none.
   - A name for the log folder below `C:\Windows\Logs`? Default: `NinjaOne-ADMX-Policies`.
2. **Create the import file:**
   ```powershell
   .\tools\New-ImportBundle.ps1 -Category 'Edge' -NamePrefix 'Contoso - ' -LogFolderName 'Contoso'
   ```
   Tell the user the number of scripts and the expected time (about 15 to 25 seconds per script).
3. **Open NinjaOne** in the browser at **Administration > Library > Automation**. If it is not signed in, ask the user to sign in and wait.
4. **Load the importer.** Run the content of `tools/ninjaone-ui-importer.js` in the page. If you cannot run code in the page, ask the user to paste it into the console (F12).
5. **Load the import file.** Use the file field in the importer window, or ask the user to choose `import-bundle.json` there.
6. **Test:** press "Test first script" or call `AdmxImporter.start({ dryRun: true, limit: 1 })`. Nothing is saved. Compare name, category, fields and code in the editor with the manifest.
7. **Get a clear yes** from the user, then start with `AdmxImporter.start()`. The call only ends when everything is done, so do not wait for it.
8. **Watch** with `AdmxImporter.status()` every few minutes:
   - `waitingForMfa: true`: ask the user to confirm MFA in the browser.
   - `failed`: read the error. After three errors in a row the run stops. Find the reason first, then start again. Existing names are skipped.
   - Keep the tab in the foreground, background tabs are slowed down a lot.
9. **Check the result:** `status` is `finished`, `failed` is empty, and `done` + `skipped` = `total`. The importer compares every saved script with the import file. Report the numbers and all skipped names. A skipped script may be an older or different version with the same name.

## Without the importer

If the importer no longer fits the console, create the scripts by hand in the editor, one at a time:

- Language PowerShell, operating system Windows, architecture All, run as System.
- One field per entry in `variables`: `type` is the menu entry (`Dropdown` or `String/Text`), then `name`, `description` and `options` in the same order.
- The calculated name must equal `parameter`, upper and lower case does not matter. The script reads its values through this name.
- The description may have up to 1,000 characters, a script up to 20 fields.

## Working on this repository

- Texts, comments and output are in English.
- `manifests/`, `index.json` and `docs/catalog.md` must fit the scripts. Run `.\tools\Test-Repository.ps1` after every change, it must report 0 problems.
- Every script starts with the existing comment header. Update version, date and changelog when you change a script.
