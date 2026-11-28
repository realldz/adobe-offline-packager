# Adobe Offline Packager (Windows)

A zero-dependency Python toolkit for downloading official Adobe Creative Cloud desktop applications directly from Adobe's CDN and assembling ready-to-run Windows offline installers (single-app packages and multi-app Suites).

## Features

- **Zero external Python dependencies**: Runs on standard Python 3.10+ (`urllib`, `xml.etree`, `zipfile`, `hashlib`) with no `pip install` required.
- **Fixes `"Installer is corrupt"` errors**:
  - Uses genuine Adobe-signed `Set-up.exe` `v4.7.0.400` (`Authenticode: Valid`) by default, avoiding the Admin Console RSA-3072 `AppInfo.json` verification gate present in modern `HDBox\Set-up.exe` `6.x` builds.
  - Preserves `packages\ApplicationInfo.xml` (required by `Set-up.exe` integrity checks).
  - Bundles complete UI resources (`Config.xml`, `carousel/`, `content/`, `icons/`) and official `ACCC` support files (`AdobePIM.dll`, `packages/`).
  - Pre-flight binary guard automatically rejects incompatible `Set-up.exe` binaries (e.g., Admin Console-gated `6.11` or internal `ADOBENET` CLI binaries) before packaging.
- **Multi-version & multi-app safe**:
  - Resolves dependencies strictly by `(SAPCode, BaseVersion)` instead of picking the first catalog entry, preventing mismatched `VC14win64` / `ACR` branches across older and newer releases.
  - Supports inline per-app version pinning (`AEFT=26.5.3.9,AME=26.5.3.4`), prefix matching (`AEFT=26.5.3`), and even multiple versions of the same product in a single Suite via automatic `<EsdDirectory>` namespacing.
  - Filters Premiere Pro / Media Encoder Speech-to-Text language packs (`-esl_lp_`) to only the requested locale(s).
  - Auto-fetches missing Suite app icons from Adobe's catalog CDN.
- **Customizable installer & WebView-free silent mode**:
  - Select built-in `Set-up.exe` presets (`v4.7.0.400`, `v5.2.0.436`, `v6.1.0.587`, `v6.3.0.207`, `v6.5.0.348`) or pass any custom `Set-up.exe` path via `--setup`.
  - Optionally pin the `ACCC` support version via `--accc-version` or reuse a local archive via `--accc-zip`.
  - Every generated package includes `Install-Silent.ps1` (`Set-up.exe --silent=1` / `ViewMediatorSilent`) for 100% headless installation on machines with outdated, broken, or stripped WebView/MSHTML components.
- **Built-in verification & offline repacking**:
  - `verify` validates Authenticode signatures, XML manifests (`Driver.xml` / `SuiteInfo.xml`), icon paths, and payload file sizes.
  - `repack` assembles installers completely offline from an existing `products/` directory.

## Requirements

- Windows 10 / Windows 11 (x64)
- Python 3.10 or newer
- *(Optional)* 7-Zip, WinRAR, or Windows 11 `tar.exe` if extracting `.rar` community `Set-up.exe` presets (`v6.3.0.207`, `v6.5.0.348`)

## Quick Start

### Interactive Wizard

Run with no arguments to launch the interactive prompt:

```powershell
.\Run-Packager.ps1
# or
python .\adobe_packager.py
```

### List Available Applications and Versions

```powershell
# List all available Windows x64 Creative Cloud apps
.\Run-Packager.ps1 list

# List all available versions and locales for specific SAP codes
.\Run-Packager.ps1 list -s PHSP,ILST,PPRO,AEFT,AME
```

### Download and Build Offline Installers (`build`)

```powershell
# Download latest Photoshop (en_US) and build both extracted folder + .zip in .\dist
.\Run-Packager.ps1 build -s PHSP -l en_US

# Download specific versions of After Effects + Media Encoder, building single + Suite packages
.\Run-Packager.ps1 build -s AEFT=26.5.3.9,AME=26.5.3.4 -l en_US -m both

# Build a combined Suite without creating a .zip archive (instant via hardlinks)
.\Run-Packager.ps1 build -s PPRO,AME -m suite --no-zip

# Reuse an already-downloaded ACCC archive to skip downloading ~310 MB on first run
.\Run-Packager.ps1 build -s ILST --accc-zip "C:\path\to\ACCCx6_11_0_478_6.zip"
```

### Repack Offline from an Existing `products/` Directory (`repack`)

```powershell
.\Run-Packager.ps1 repack `
  --products-dir "C:\path\to\products" `
  --accc-zip "C:\path\to\ACCCx6_11_0_478_6.zip" `
  -m both --no-zip
```

### Verify an Assembled Package (`verify`)

```powershell
.\Run-Packager.ps1 verify ".\dist\Adobe_PHSP_28.0.0.20_win64"
```

## Choosing the Installer (`--setup`) & WebView Compatibility

Inspect available installer presets and their UI engines:

```powershell
.\Run-Packager.ps1 setups
```

| Preset | Aliases | Signature | UI Engine | Notes |
| --- | --- | --- | --- | --- |
| `v4.7.0.400` *(default)* | `4.7`, `default` | Adobe Signed (`Valid`) | Win32 MSHTML (`AtlAxWin140`) | Recommended. Does **not** require Edge WebView2. |
| `v5.2.0.436` | `5.2` | Modified | Win32 MSHTML | Community preset (`.zip`). |
| `v6.1.0.587` | `6.1` | Modified | Win32 MSHTML | Community preset (`.zip`). |
| `v6.3.0.207` | `6.3` | Modified | Win32 MSHTML | Community preset (`.rar`). |
| `v6.5.0.348` | `6.5` | Unsigned | Win32 MSHTML | Community preset (`.rar`). |

Examples:

```powershell
# Use a specific preset
.\Run-Packager.ps1 build -s PHSP --setup 4.7
.\Run-Packager.ps1 build -s PHSP --setup 6.5

# Use a custom Set-up.exe binary
.\Run-Packager.ps1 build -s PHSP --setup "D:\Installers\Set-up.exe" --allow-unsigned-setup

# Pin a specific ACCC support version (AdobePIM.dll + packages/)
.\Run-Packager.ps1 build -s PHSP --accc-version 6.8.1.856
```

### Installing on Machines with Outdated or Stripped WebView

- Modern Adobe `Set-up.exe` `6.x` installers depend on **Edge WebView2 (`EBWebView`)** and can fail to launch on machines with outdated or missing WebView2 Runtime.
- The default `v4.7.0.400` preset avoids Edge WebView2 completely.
- On heavily stripped Windows builds (e.g. LTSC or custom playbooks where IE/MSHTML is also removed), run the bundled **`Install-Silent.ps1`** script inside any generated package:

```powershell
.\Install-Silent.ps1
# Optional custom directory and locale:
.\Install-Silent.ps1 -InstallDir "D:\Adobe" -InstallLanguage "en_US"
```

This invokes `Set-up.exe --silent=1` (`ViewMediatorSilent`), completing the installation headlessly without loading WebView2 or MSHTML.

## Repository Layout

```text
adobe-offline-packager/
├── adobe_packager.py     # Main CLI & interactive packager (stdlib only)
├── Run-Packager.ps1      # PowerShell launcher wrapper
├── README.md             # Documentation
├── LICENSE               # MIT License
├── .gitignore            # Excludes downloaded binaries, cache/, dist/, installer_template/
└── .gitattributes        # Line ending rules
```

Runtime directories created automatically (gitignored):
- `installer_template/`: Auto-bootstrapped `Set-up.exe` binaries and UI resources.
- `cache/`: Cached catalog XML, `ACCC` support archives, and versioned CDN payloads.
- `dist/`: Output offline installer folders and `.zip` archives with `SHA256SUMS.txt`.

## Disclaimer

This tool downloads unmodified official application payloads and support packages directly from Adobe's public CDN endpoints. It does not include any license bypasses, patches, or cracks. A valid Adobe account and subscription are required to activate and use installed Adobe applications.

## License

MIT License. See [LICENSE](LICENSE) for details.
