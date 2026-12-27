# Installing PowerPanes

PowerPanes needs Windows and the desktop version of PowerPoint, 32-bit or 64-bit.

## Install or update

1. Download `PowerPanes-Setup-<version>.exe` from [jordantadic.com/powerpanes](https://jordantadic.com/powerpanes/) and open it.
2. If Windows shows a blue "Windows protected your PC" box, choose **More info**, then **Run anyway**. It appears because the file isn't signed with a paid certificate.
3. Choose **Install**, or **Update** if you already have PowerPanes. If PowerPoint is open, the installer waits until you close it.
4. Open a presentation and look for the **PowerPanes** tab.

If **Run anyway** is missing, your company blocks unsigned programs, and only your IT department can allow it.

Updating keeps your settings. It also works over the 0.1.0 beta, so there's no need to remove that first.

## Updates

PowerPanes looks for a new version once a day. When there is one, the panes button at the top of each pane turns orange, and the button in the **Updates** group on the PowerPanes tab changes from **Check for updates** to **Update to** the new version. Nothing is downloaded until you agree, and it installs after you close PowerPoint.

To stop the daily look, clear **Check once a day** in the same group.

## Remove

Open Windows **Settings > Apps > Installed apps**, find PowerPanes, and choose **Uninstall**. This also removes its settings.

## If the tab doesn't appear

- Open a presentation. PowerPoint doesn't load add-ins on its Start screen.
- Go to **File > Options > Add-ins**, set **Manage** to **COM Add-ins**, choose **Go**, and make sure PowerPanes is ticked. If it isn't in the list, set **Manage** to **Disabled Items** and enable it there.
- Still nothing? [Report it](https://github.com/jordantadic/PowerPanes/issues/new/choose) and attach the two logs in `%LOCALAPPDATA%\PowerPanes`: `addin.log` and `setup.log`. The line that says "connected" names your version.

## For IT departments

- It installs for one user and needs no administrator rights. Files go in `%LOCALAPPDATA%\PowerPanes`. Registry keys go under `HKEY_CURRENT_USER`.
- `PowerPanes-Setup-<version>.exe /quiet` installs without a window, and `/uninstall /quiet` removes it. Exit code 0 means done, 1 means failed, and 2 means PowerPoint was open.
- The only network traffic is the update check, a plain download of `https://jordantadic.com/powerpanes/latest.json`, and the installer that file points to. No information about the user or their presentations is sent.
