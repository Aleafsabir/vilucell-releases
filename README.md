# ViluCell — Official Windows Releases

**ViluCell** is a fast, native Windows spreadsheet application by **Vilu**, designed for financial modeling, operational reporting, and seamless `.xlsx` / `.csv` compatibility.

> **Releases-Only Repository:** This public repository hosts official Windows release packages and cryptographically signed update metadata for ViluCell. It contains **no source code**.

---

## Download Latest Release

**[Download the latest ViluCell release ->](https://github.com/Aleafsabir/vilucell-releases/releases/latest)**

Each release includes:

| File | Purpose |
| --- | --- |
| `ViluCell-Setup-<version>-windows-x64.zip` | **Recommended for new installs** — 1-click per-user Windows installer (no administrator privileges required) |
| `ViluCell-<version>-windows-x64.zip` | Slim archive (`ViluCell.exe` + `vilucell-cli.exe`) used by the built-in signed auto-updater |
| `latest.json` & `latest.json.sig` | Release metadata manifest and detached Ed25519 signature |
| `SHA256SUMS.txt` | SHA-256 checksums for all downloadable ZIP archives |

---

## Quick Installation (Windows 10 / 11 x64 — No Admin Required)

1. Download **`ViluCell-Setup-<version>-windows-x64.zip`** from the [Latest Release](https://github.com/Aleafsabir/vilucell-releases/releases/latest) page.
2. Right-click the ZIP file and select **Extract All...** *(do not run directly from inside Windows Explorer's ZIP preview)*.
3. Open the extracted folder and double-click **`Install-ViluCell.cmd`**.

What the installer sets up for your Windows user account:
- Installs `ViluCell.exe` and `vilucell-cli.exe` into `%LOCALAPPDATA%\ViluCell`
- Creates **Start Menu** and **Desktop** shortcuts
- Registers **ViluCell** in Windows **Settings -> Apps -> Installed apps**
- Adds **ViluCell** to the `.xlsx` / `.csv` **Open With** menu without changing your default Excel association
- Adds `%LOCALAPPDATA%\ViluCell` to your user `PATH` so `vilucell-cli` is ready in newly opened terminals
- Launches ViluCell automatically when installation finishes

---

## Windows SmartScreen Notice (First Run)

Because ViluCell releases are independently published and not yet Authenticode-signed with a commercial EV certificate, Windows Defender SmartScreen may display a **"Windows protected your PC"** prompt the first time you run the installer or app.

To proceed safely:
1. Confirm you downloaded the archive from `https://github.com/Aleafsabir/vilucell-releases/releases`.
2. Click **More info**.
3. Click **Run anyway**.

---

## Automatic Signed Updates & Integrity Verification

You do not need to re-download the installer for future updates. Inside ViluCell, select:

- **Help -> Check for Updates** (or press `Ctrl+Shift+P` and run **Check for Updates**)

Every update manifest (`latest.json`) is verified against ViluCell's embedded **Ed25519** public key (`latest.json.sig`) before any download begins, and every update archive is checked against its signed **SHA-256** digest before extraction.

To manually verify a downloaded archive in PowerShell:

```powershell
Get-FileHash .\ViluCell-Setup-<version>-windows-x64.zip -Algorithm SHA256
```

Compare the output against `SHA256SUMS.txt` attached to the same release.

---

## Uninstalling

Uninstall ViluCell at any time via Windows **Settings -> Apps -> Installed apps -> ViluCell -> Uninstall**, or run:

```text
%LOCALAPPDATA%\ViluCell\Uninstall-ViluCell.cmd
```

Your personal settings and templates in `%APPDATA%\ViluCell` are preserved by default. To remove them as well, run:

```powershell
powershell -ExecutionPolicy Bypass -File "$env:LOCALAPPDATA\ViluCell\Uninstall-ViluCell.ps1" -PurgeUserData
```
