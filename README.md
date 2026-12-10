# ppt2pptx

Batch-convert legacy PowerPoint **.ppt** files to modern **.pptx** — on **Linux**,
**Windows** and **macOS**, with **nothing to install manually**.

* Pick the input files (or a folder) and an output folder, press **Convert**.
* Runs as a single portable executable (built with PyInstaller) or straight from Python.
* The conversion engine (a portable, private LibreOffice) is **downloaded automatically
  on first run** into the app's data folder. After that one-time download (~200–330 MB)
  everything works **fully offline**.
* Multiple files convert **in parallel**; same-named files from different folders are
  auto-renamed instead of overwriting each other.

## Downloading a ready-made executable

Every push to `main` builds executables via GitHub Actions (Windows, Linux,
macOS Apple Silicon). Grab them from:

* **Releases** (recommended): the [Releases page](https://github.com/shazam37/ppt_to_pptx_converter/releases)
  — built automatically when a `v*` tag is pushed.
* **Actions artifacts**: the [Actions tab](https://github.com/shazam37/ppt_to_pptx_converter/actions)
  → latest *Build executables* run → artifacts (requires a GitHub login).

| File | For |
|---|---|
| `ppt2pptx-windows.exe` | Windows 10/11 x64 |
| `ppt2pptx-linux` | Linux x64 (build host: Ubuntu 22.04 for wide glibc compat) |
| `ppt2pptx-macos-applesilicon` | macOS 11+ on M1/M2/M3/M4 |

Linux/macOS: after downloading, `chmod +x ppt2pptx-*` before running.
macOS Gatekeeper may block an unsigned binary the first time — allow it in
System Settings → Privacy & Security, or `xattr -d com.apple.quarantine ppt2pptx-*`.

## Why a bundled LibreOffice?

There is no small, pure-code library that reads the legacy binary .ppt format
reliably. LibreOffice Impress does it well, and it can run **portably**:

* **Linux:** the official LibreOffice **AppImage** is downloaded once and
  pre-extracted by ppt2pptx (so `libfuse2` is *not* required).
* **Windows:** the official **LibreOffice Portable** build from
  `download.documentfoundation.org` is downloaded once and silently unpacked.
  Several mirrors are tried in turn and a mirror that is too slow or stalls is
  skipped automatically; interrupted downloads resume where they left off.
* **macOS:** the official LibreOffice **.dmg** is downloaded once, mounted
  read-only, and `LibreOffice.app` is copied into the app data folder —
  no installation.
* **Validation:** before any engine is trusted (system or downloaded), it must
  pass a real conversion of a tiny embedded test document — a broken system
  LibreOffice is detected before you ever see a conversion error.

ppt2pptx keeps its private copy under its data folder and invokes it headless with an
isolated user profile, so it never touches or conflicts with an installed LibreOffice /
PowerPoint.

## Engine resolution order

1. `PPT2PPTX_SOFFICE` env var pointing at a `soffice` executable (explicit override)
2. A previously downloaded engine in the app data folder
3. Any system-installed LibreOffice (found on `PATH` or standard Windows locations)
4. Auto-download of the portable engine (first-run only)

App data folder:

* **Windows:** `%LOCALAPPDATA%\ppt2pptx`
* **Linux / macOS:** `~/.local/share/ppt2pptx` (honours `XDG_DATA_HOME`)
* Override both with `PPT2PPTX_DATA_DIR`.

## Usage

### GUI (default)

Run the executable (or `python -m ppt2pptx`). Add files/folders, choose the output
folder, press **Convert**. Tools menu lets you re-download/update or remove the engine.

### Command line

```bash
# specific files
ppt2pptx deck1.ppt deck2.ppt -o ~/converted

# a folder, recursive, 6 parallel jobs, skip already-converted outputs
ppt2pptx --folder ~/old_decks -r -o ~/converted --workers 6 --no-overwrite

# force GUI
ppt2pptx --gui
```

## Building the executables

```bash
pip install pyinstaller
# Linux
pyinstaller ppt2pptx.spec            # -> dist/ppt2pptx  (single file)
# Windows (on a Windows machine)
pyinstaller ppt2pptx.spec            # -> dist\ppt2pptx.exe
```

The executables are self-contained: no Python, no LibreOffice and no other runtime
needs to be installed on the target machine.

> Note: Linux builds embed the build machine's glibc; building on an older LTS
> (e.g. Ubuntu 22.04) maximises compatibility.

## Safety & privacy

The app is deliberately scoped to its own functionality and nothing else:

* **Writes** go to only two places:
  * its own data folder (`%LOCALAPPDATA%\ppt2pptx` on Windows,
    `~/.local/share/ppt2pptx` on Linux/macOS) — the engine download, unpacked
    engine, and temporary conversion profiles;
  * the **output folder you choose** — only the new `.pptx` files (and, with
    "Overwrite" enabled, replacing an existing `.pptx` of the same name).
* **Deletes** only things inside its own data folder. Every cleanup
  (downloads, temp profiles, the engine itself) is routed through a guard that
  refuses to delete any path outside the data folder — a bug cannot make it
  touch your documents, system files, or other applications' data.
* **Your input `.ppt` files are only read**, never modified, moved or deleted.
* **No telemetry, no analytics.** The only network activity is downloading the
  LibreOffice engine over HTTPS from official LibreOffice mirrors
  (documentfoundation.org and well-known TDF mirrors) — one time, unless you
  ask it to update.
* **Subprocesses** are limited to: the LibreOffice converter (reads your inputs,
  writes to the chosen output folder), the PortableApps installer for the engine
  unpack, `hdiutil` for mounting the engine image on macOS, and terminating its
  own soffice child processes when you cancel. No shell interpreters are used.

## Notes on fidelity

Conversion quality for .ppt → .pptx is very good overall; complex legacy effects
(old WordArt, exotic animations) can occasionally render slightly differently —
inherent to any converter, including PowerPoint's own.

## Troubleshooting

**Windows: "The configuration file … bootstrap.ini is corrupt"**
This comes from a broken or partially-uninstalled *system* LibreOffice, not from
ppt2pptx. The app smoke-tests any system LibreOffice at startup and skips it if
it fails; if a conversion still fails on the system engine, ppt2pptx offers to
download its own portable engine and retries automatically. You can also force
it via Tools → *Download / update engine*.
