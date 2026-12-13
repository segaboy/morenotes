# MoreNotes for Windows

MoreNotes Setup installs two per-user packages, MoreTabs and MoreNotes Tray. Both appear in Windows **Settings → Apps → Installed apps**. Removing the tray leaves MoreTabs working. Removing MoreTabs leaves the tray working. A tray update only updates modules already installed. Running the suite installer again adds a missing module.

## Install on a home test PC

1. Sign in to the Windows account that uses 64-bit desktop OneNote. The test packages target x64 Windows and .NET Framework 4.8.
2. Open `\\YOUR-BUILD-PC\MoreNotesBuilds\Stable\MoreNotesSetup.exe`. For an account-restricted share, sign in with the host account granted read access if prompted. A host configured for guest access also supports clients that allow guest SMB sessions.
3. Leave the update share set to its UNC path and click **Install**. MoreNotes Tray and MoreTabs start immediately and at subsequent sign-ins. MoreTabs waits for a compatible OneNote editor. Running the suite installer over a standalone copy of the same MoreTabs version keeps that copy.
4. Click the MoreNotes notification-area icon. Windows may initially place it under the hidden-icons arrow. Choose **Release channel → Dev**, then **Check for updates…**. Review the module versions and approve the update. Switching to an older Stable release requires a separate downgrade confirmation.

The setup dialog accepts a local folder as well as a share. A local path is useful on the publishing machine. Other machines need the UNC path. Rerun setup to edit the feed. The tray remembers the selection under `HKCU\Software\MoreNotes\Updates`. An unavailable feed leaves the installed applications usable.

In the tray menu, **Exit MoreTabs** closes the tab strip and leaves OneNote and the tray running. **Start MoreTabs** brings it back. **Reload MoreTabs** asks the current instance to exit, waits for it to release the strip, then starts the installed version. These commands work offline. The normal sign-in startup setting still applies after an exit.

The development tray also offers **Start MoreMarkdown**, **Reload MoreMarkdown**, and **Exit MoreMarkdown** when the standalone MoreMarkdown worker is installed. It uses the same module controller. An update to the Markdown engine replaces the worker while the ribbon bridge stays in OneNote. Use the [MoreMarkdown development installer](../addins/moremarkdown/README.md) for this module. The current signed suite feed lists MoreTabs and MoreNotes Tray.

Changing the **Release channel** saves your choice immediately. The running versions continue until you choose **Check for updates…** and approve installation. You can keep OneNote open during a routine update. Setup asks a running MoreTabs to detach, then starts the updated strip. If you already used **Exit MoreTabs**, it stays stopped until you choose **Start MoreTabs** or sign in again. Installing an older version requires an additional confirmation.

Starting with MoreTabs 0.2.12, OneNote loads its page menu from a separate, build-specific copy. Routine updates replace the strip while OneNote stays open. A changed menu becomes available the next time OneNote opens normally. When upgrading an earlier installation that still has its original DLL open, Setup waits before starting Windows Installer. Close OneNote when convenient and Setup resumes automatically, or close Setup to postpone. Obsolete menu copies still in use are retained until a later setup can remove them. Installer logs are in %LOCALAPPDATA%\MoreNotes\Installer\Logs. Installation and removal preserve your tabs, bookmarks, Floaties and themes.

## Build just MoreTabs

Run these commands from the repository root in PowerShell. Building uses Python 3 on Windows, the Windows .NET Framework x64 compiler, Windows Installer, MakeCab, and the desktop OneNote, Office and Extensibility interop assemblies used by the prototype. Test PCs do not need Python or the source tree. Use `-Python 'C:\path\to\python.exe'` if Python is outside PATH.

```powershell
.\packaging\Build-Module.ps1 -Module MoreTabs -Version 0.2.2
```

Open `artifacts\packages\MoreTabs\0.2.2\MoreTabs.msi` to install just MoreTabs. The package adds a MoreTabs entry to the Start menu. This entry point has no dependency on the tray, a release feed or publisher credentials. The distributed binary omits the prototype bomb on every channel, including Dev. Developers can still build the console prototype independently.

### Initial private beta

Private Beta 1 version 0.2.69 is a standalone per-user x64 installer based on MoreTabs Dev 0.2.68. Since 0.2.62, the MoreTabs menu groups bookmarks in one rounded list with a color band for each notebook. Bookmark stars and removal marks now follow the theme. Floaties preserve OneNote page colors more reliably, even when another page is open. You can scroll continuously and copy text from a Floatie.

**Settings → Appearance** shows an icon and a short description for each theme. Choose **Create your own theme...**, describe the look you want, and copy the prompt into an AI tool that can generate images and attach files. Use **Install theme...** to open the resulting `.moretabstheme` file.

When you star or unstar a notebook in the picker, its open section list now follows the notebook to its new position. Notebook groups open in first-opened order. Drag a group label to a divider to move it. The neighboring edges pull back and an accent line marks the drop position. Hold over the middle of a group to combine it. To sort groups by name, select **Settings → Tab layout → Sort notebook groups alphabetically**. Build the installer from the repository root.

```powershell
.\packaging\Build-Module.ps1 -Module MoreTabs -Version 0.2.69 -PrivateBeta1
.\packaging\Build-PrivateBetaSetup.ps1
```

Give testers **MoreTabs-Private-Beta-1-0.2.69-Setup.exe** from `artifacts\packages\MoreTabs\0.2.69\Installer`. They double-click the file and choose **Install** for either a first installation or an upgrade from an earlier beta. It includes MoreTabs, MoreNotes Tray and the Start menu uninstaller, works offline and preserves existing update preferences. Setup writes diagnostics under `MoreTabs-Diagnostics` beside the executable. If that folder is read-only, it uses `%LOCALAPPDATA%\MoreNotes\Installer\Logs`. To build the EXE, the component cache must contain the private beta MSI and the MoreNotes Tray 0.2.4 MSI.

A fresh profile opens with Notebook Colors selected. The other included themes are Fall, Winter, Spring, Summer and Christmas. Existing user-installed themes and preferences are preserved.

To remove the beta, open **Start**, search for **Uninstall MoreTabs Beta**, and open it. **MoreTabs Private Beta** is selected. Select **MoreNotes Tray** too if you want to remove the shared tray, then click **Uninstall**. OneNote notebooks and saved MoreTabs preferences are kept. For testers already running an earlier Private Beta 1, the same **Uninstall MoreTabs Beta.exe** runs directly from the extracted 0.2.49 USB kit.

Version 0.2.48 uses Windows Installer to place the OneNote page menu during a fresh install. To diagnose a failed installation, open PowerShell in the folder containing the MSI and run the following command. The log records the action and error code on the affected PC.

```powershell
msiexec /i ".\MoreNotes-MoreTabs-Private-Beta-1-0.2.69-x64.msi" /L*V "$env:TEMP\MoreTabs-install.log"
```

The beta uses the regular MoreTabs MSI upgrade family and module registration. The build reserves its exact MSI in the suite component cache. The USB kit installs the offline tray alongside MoreTabs. A future suite installer can configure the R2 update feed and upgrade either module in place. Use a version higher than 0.2.69 for changed MoreTabs binaries on any channel.

For an offline diagnostic install, build the private beta MSI first, then run `packaging\Build-MoreNotes.ps1 -TrayVersion 0.2.4 -MoreTabsVersion 0.2.49` and `packaging\Build-UsbDiagnostics.ps1`. Extract the resulting USB Diagnostics ZIP onto a writable USB drive. On the test PC, open **Install MoreTabs.cmd** from the extracted folder while signed in as the intended user. It skips a matching installed module, adds MoreNotes Tray, and starts its icon. Look under the hidden-icons arrow by the clock. Right-click **MoreNotes → Uninstall** and select **MoreTabs…** or **MoreNotes Tray…** to open the Windows uninstall confirmation for that component. Keep the drive connected until setup displays the results folder under `MoreTabs-Diagnostics`.

If Windows blocks the launcher, open **Collect MoreTabs diagnostics.cmd** within 30 minutes of the warning to collect recent events without starting another install. The report includes Windows, .NET and Office version information, the MSI exit code and verbose log when available, and recent installer, application-control and MoreTabs crash events. Windows logs can include user names, file paths and other recent installation or block events. The kit writes locally to the USB drive.

For a signed USB beta, use a new module version and pass `-SignFile` to `Build-Module.ps1`. This PowerShell script block receives one absolute file path and must return after the approved signing provider has placed its Authenticode signature and timestamp on that file. The builder checks each signature using Windows. It signs the installer helper, MoreTabs executable, beta uninstaller and page-menu DLL before computing the page-menu cache path and packing the cabinet. It then signs the finished MSI before saving it in the version cache. Third-party WebView2 files retain their vendor signatures. Run `Build-UsbDiagnostics.ps1 -Version <signed-version>` to include those exact MSI bytes and their SHA-256 in the USB kit.

## Build and publish a suite

```powershell
.\packaging\Build-MoreNotes.ps1 -TrayVersion 0.2.2 -MoreTabsVersion 0.2.2
.\packaging\Publish-MoreNotes.ps1 -BuildDirectory .\artifacts\distribution\tray-0.2.2_tabs-0.2.2 -Channel Dev
```

Use a new three-part MSI version for each changed module. The suite build reuses previously packaged versions in `artifacts\distribution\components`. The final build directory contains each MSI, the self-contained setup executable and the publisher utility. The installer takes its initial feed from `-DefaultFeed`, which defaults to `\\<build-computer>\MoreNotesBuilds`. The first launch from a channel folder selects that channel. The user’s saved preference takes precedence.

The publisher writes locally to `C:\Repos\MoreNotesBuilds` by default. Pass `-FeedDirectory` to publish elsewhere. The versioned installer goes under `builds`, and each channel has a signed `release.xml` and a friendly `MoreNotesSetup.exe` entry point. To promote a tested Dev build, run the publish command again with the **same build directory** and `-Channel Stable`. The verified installer bytes are the same on both channels.

Create the share once from an **elevated PowerShell** on the publishing machine, after the first publication.

```powershell
& C:\Repos\morenotes\packaging\Initialize-MoreNotesShare.ps1
```

The share grants remote read access to the host account running the script. To grant access to a different Windows account or group, pass `-Reader 'HOST\AccountOrGroup'` when creating the share and ensure that account also has NTFS read access to the feed. Publishing uses local filesystem access. The script preserves existing network and firewall settings.

### Share the builds without a password on a home LAN

Run this in elevated PowerShell on the publishing PC. It works on the existing account-restricted share or when creating the share for the first time.

```powershell
& C:\Repos\morenotes\packaging\Initialize-MoreNotesShare.ps1 -GuestRead
```

The script grants Everyone **Read** on the SMB share and inherited **Read & execute** on the published folder. On the host, open **Settings → Network & internet → Advanced network settings → Advanced sharing settings → All networks** and turn **Password protected sharing** off if it is on. This Windows setting applies to the host's shares. After dismissing any open credential prompt on the other PC, open the installer path again.

Some Windows clients block guest logons or require SMB signing or encryption. An error about unauthenticated guest access or an invalid signature on the client indicates a policy issue. Changing those client requirements affects its connections to other SMB servers. [Microsoft guest logon documentation](https://learn.microsoft.com/en-us/windows-server/storage/file-server/enable-insecure-guest-logons-smb2-and-smb3)

## Publisher identity and release channels

The first suite build generates a 3072-bit RSA signing key protected by Windows DPAPI for the publishing account. The default key path is `artifacts\distribution\publisher\signing.dpapi`. Preserve this key and the corresponding Windows account protection when backing up the publisher. An alternative key file can be selected with `-PublisherKey` on both build and publish. Losing the identity requires a trusted reinstall of the tray with the replacement public key.

The installer embeds its two MSIs. The tray embeds the publisher public key. Each channel signature covers its name, both module versions, installer length and SHA-256 hash. The tray verifies the signature and the downloaded bytes before starting the local installer. Obtain the first installer from the trusted share. This home-test signing identity authenticates the update feed. The test EXE and MSI packages do not carry a Windows Authenticode publisher signature.

Keep keys, compiled packages and paid downloads outside Git. For a storefront build, tag the exact source for each shipped module, identify the exact installer source revision and place the corresponding source links beside the download. The home feed is private test distribution.

## Verify a release

Run this against a feed with a Stable baseline and a newer Dev release. The verifier uses the tray's real feed reader and downloader, opens the embedded MSI databases with Windows Installer and extracts their actual cabinets.

```powershell
.\packaging\Test-MoreNotes.ps1 -PublicKey .\artifacts\distribution\tray-0.2.2_tabs-0.2.1\publisher.xml -ModuleSelfTest -TrayControlTest
```

For the live install/upgrade/downgrade/uninstall regression, add `-LiveMsi` on a disposable x64 Windows test account with no MoreNotes installation or profile. This exercises the Windows Installer service and preserves a test settings file across the lifecycle. The interactive acceptance check is to open OneNote, confirm the strip and native page menu, change channel from the tray, approve the update, and repeat on the second machine after disconnecting the feed. A fresh sign-in should start both installed helpers.

