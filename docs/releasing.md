# Releasing a new version

1. **Raise the version** in `src/Directory.Build.props` and commit. Installed copies only offer a version higher than their own.
2. **Make the files:**

   ```
   powershell -ExecutionPolicy Bypass -File .\tools\publish.ps1 -Notes "What is new, in a sentence."
   ```

   It shows the version and the notes, then asks for the update key's password. Run it in your own terminal, not through Claude.

   The files land in `dist\<version>`: the installer, and `latest.json`, which tells installed copies about it. The notes are shown to people before they download.
3. **Try the installer** on your own PC.
4. **Publish them on GitHub.** `publish.ps1` ends with a link to a filled-in release page. Open it, drag **both** files onto it, wait for them to finish uploading, and choose **Publish release**. Keep the file names as they are, and leave **Set as the latest release** ticked.
5. **Check it:** `powershell -ExecutionPolicy Bypass -File .\tools\check-release.ps1`

The website needs no changes. Its Download button and every installed copy follow the latest release from the moment you publish.

To take a bad release back, edit the previous release on GitHub and tick **Set as the latest release**. That stops new offers. Anyone who already updated needs a fixed release with a higher number.

## Where updates come from

Every installed copy reads one address, `UpdateFeed.Address` in `src/PowerPanes.AddIn/UpdateFeed.cs`. **Keep that address working for good.** A copy that is already installed can't be told about a new one. The installer can move whenever you like, because `latest.json` says where it is.

| Address | What it gives |
|---|---|
| `https://jordantadic.com/powerpanes/latest.json` | What installed copies read. The website forwards it to the next one |
| `https://github.com/jordantadic/PowerPanes/releases/latest/download/latest.json` | `latest.json` from the latest release |
| `https://github.com/jordantadic/PowerPanes/releases/latest/download/PowerPanes-Setup.exe` | The latest installer, for the Download button |

## The update key

Someone who breaks into the website or the GitHub account could replace both files. So every release is also signed with a secret key, and installed copies refuse an update without that signature. It covers the version, the installer's fingerprint, and the notes. It doesn't cover the download address, so the installer can move without the key.

| Part | Where it is | Who may see it |
|---|---|---|
| Secret key, `powerpanes-update-key.pfx` | `PowerPanes update key` in your user folder, and your backup | Only you |
| Its password | Your password manager | Only you |
| Public key, `src/PowerPanes.AddIn/update-key.xml` | In the add-in | Everyone |

Never put the secret key or its password on GitHub or the website, or give them to Claude.

- **To make the key,** once: `powershell -ExecutionPolicy Bypass -File .\tools\update-key.ps1`. Save the public line it prints as `src/PowerPanes.AddIn/update-key.xml`.
- **To test a backup:** `powershell -ExecutionPolicy Bypass -File .\tools\update-key.ps1 -Check "E:\powerpanes-update-key.pfx"`. The key name has to match the original's.
- **If you lose the key or the password,** installed copies can't be updated anymore. Make a new key, and everyone has to install the next version by hand.
- **If someone else gets both,** make a new key and release a version that carries it, signed with the old key, as soon as you can.

A build made without `update-key.xml` works, but refuses every update.

## Trying an update before it is public

1. Put the two files in a folder and serve it, for example with `python -m http.server 8000`. Make them with `-DownloadFrom "http://localhost:8000"`.
2. In `HKEY_CURRENT_USER\Software\PowerPanes`, add a text value named `Update.Feed` holding `http://localhost:8000/latest.json`.
3. Press **Check for updates** on the PowerPanes tab. Delete the value afterwards.

## Signing

The installer isn't signed yet, so Windows warns about every new version. If that changes, sign the exe in `dist\<version>` and then run `publish.ps1 -SkipBuild` with the same notes, because signing changes the file and `latest.json` has to match it. That certificate is for Windows and is separate from the update key.

## Checks

- `tools/check-package.ps1` looks at the installer without installing it.
- `tools/check-release.ps1` downloads the published release the way an installed copy does.
- `tools/check-updates.ps1` tests what the update check accepts and refuses.
