# Releasing a new version

1. **Raise the version** in `src/Directory.Build.props` and commit. Installed copies only offer a version higher than their own.
2. **Make the files:**

   ```
   powershell -ExecutionPolicy Bypass -File .\tools\publish.ps1 -Notes "What is new, in a sentence."
   ```

   They land in `dist\<version>`: the installer, and `latest.json`, which tells installed copies about it. The notes are shown to people before they download. If the installer will be hosted somewhere other than `https://jordantadic.com/powerpanes`, add `-DownloadFrom "https://..."`.
3. **Try the installer** on your own PC.
4. **Upload the installer first, then `latest.json`.** The moment `latest.json` is up, every installed copy starts offering that version.

To take a bad release back, upload the previous `latest.json`. That stops new offers. Anyone who already updated needs a fixed release with a higher number.

## Where updates come from

Every installed copy reads one address, `UpdateFeed.Address` in `src/PowerPanes.AddIn/UpdateFeed.cs`. **Keep that address working for good.** A copy that is already installed can't be told about a new one. The installer can move whenever you like, because `latest.json` says where it is.

Whoever can change `latest.json` can offer a program to everyone who has PowerPanes, so protect the website's sign-in.

## Trying an update before it is public

1. Put the two files in a folder and serve it, for example with `python -m http.server 8000`. Publish them with `-DownloadFrom "http://localhost:8000"`.
2. In `HKEY_CURRENT_USER\Software\PowerPanes`, add a text value named `Update.Feed` holding `http://localhost:8000/latest.json`.
3. Press **Check for updates** on the PowerPanes tab. Delete the value afterwards.

## Signing

The installer isn't signed yet, so Windows warns about every new version. If that changes, sign the exe in `dist\<version>` and then run `publish.ps1 -SkipBuild` with the same notes, because signing changes the file and `latest.json` has to match it.

## Checks

- `tools/check-package.ps1` looks at the installer without installing it.
- `tools/check-updates.ps1` tests what the update check accepts and refuses.
