# SCORM Studio — PowerPoint to HTML & SCORM 2004/1.2

A cross-platform PowerPoint (`.pptx`) to standalone HTML & LMS-ready **SCORM 2004 / SCORM 1.2** converter and timeline studio.

Renders slides directly from `.pptx` OpenXML into crisp **native HTML/CSS/SVG DOM** (no Microsoft PowerPoint installation required), pairs them with an NLE-style audio & animation timeline editor (**SCORM Studio**), and packages everything into self-contained HTML or SCORM zips.

---

## Key Features

- **Native HTML/CSS/SVG DOM Rendering (`native_renderer.py`)**
  - Converts shapes, tables, grouped shapes, theme/gradient backgrounds, inline SVGs, images, embedded videos, speaker notes, and hyperlinks directly from `.pptx` without PowerPoint COM or static slide PNGs.
- **OpenXML SMIL Animation Engine (`engine.py`)**
  - Parses and executes raw OpenXML timing primitives (`<p:anim>`, `<p:animScale>`, `<p:animRot>`, `<p:animMotion>` with Bezier paths, `<p:animEffect>`, `<p:animClr>`, `<p:pRg>` paragraph builds, `<p:iterate>` word/letter builds, and `accel`/`decel`/`bounceEnd`/`discrete` easing) via the Web Animations API.
  - Supports mixed *On Click*, *With Previous*, and *After Previous* steps, plus cumulative click-to-reveal triggers with non-overlapping trigger audio.
- **Slide Transitions**
  - Geometric & mask transitions (`Cut`, `Fade`, `Fade Through Black`, `Push`, `Cover`, `Uncover`, `Wipe`, `Split`, `Circle`, `Diamond`, `Plus`, `Wheel`, `Blinds`, `Checkerboard`, `Zoom`, `Reveal`, `Morph`) plus offline WebGL (`gl-transitions`) shaders (`Cube`, `Doorway`, `Page Curl`, `Ripple`, `Swirl`, `Hexagonalize`, `Dissolve`, `Mosaic`, `Wind`, `Swap`, `Flash`).
- **NLE Timeline Studio (`/studio`)**
  - Visual multi-track timeline (`V1 · Slides`, `A1 · Audio`) with live playhead scrubbing, slide duration resizing, and draggable animation step markers.
  - Drag-and-drop MP3/WAV/M4A upload anywhere on the timeline, real-time Web Audio waveforms, left & right edge audio cropping (`trimStartSec` + `durationSec`), drag-to-move across slides, right-click delete, and instant in-memory edits (HTML/SCORM ZIP rebuilt lazily on preview/export).
- **SCORM 2004 & SCORM 1.2 Export**
  - Packages `imsmanifest.xml`, XSD schemas (`schemas/`), `APIWrapper.js`, and all media into LMS-compliant `.zip` archives with suspend/resume bookmarking (`cmi.location` / `cmi.core.lesson_location`).
- **Desktop App (Windows `.exe` & macOS `.dmg`) + GitHub Auto-Updater**
  - Runs natively via `pywebview` (`desktop.py`) on Windows and macOS, or as standalone `SCORM_Studio.exe` (`build.spec`) / `SCORM_Studio_macOS.dmg` (`build_mac.spec`) with built-in updates from GitHub Releases.

---

## Repository Structure

```text
ppt-to-html/
├── app.py                              # Flask web server, Studio APIs & GitHub auto-updater
├── engine.py                           # OpenXML parser, HTML player generator & SCORM packager
├── native_renderer.py                  # Pure-Python PPTX -> HTML/CSS/SVG DOM renderer
├── desktop.py                          # Desktop launcher (pywebview / Chrome/Edge app mode)
├── build.spec                          # PyInstaller spec for Windows SCORM_Studio.exe
├── build_mac.spec                      # PyInstaller spec for macOS SCORM Studio.app
├── assets/
│   ├── icon.png                        # Desktop app logo
│   └── icon.ico                        # Windows .exe icon
├── public/
│   ├── dashboard.html                  # SCORM Studio Dashboard & .pptx upload UI
│   └── studio.html                     # NLE Timeline Studio UI
├── api/
│   └── index.py                        # Vercel serverless entrypoint
├── schemas/                            # SCORM XML Schema Definitions (XSD)
├── .github/workflows/release.yml       # Auto-builds Windows .exe & macOS .dmg on v* tags
├── requirements.txt                    # Web / Vercel dependencies
├── requirements-windows-desktop.txt    # Windows desktop dependencies (pywebview)
├── requirements-macos-desktop.txt      # macOS desktop dependencies (pywebview / PyObjC)
├── vercel.json                         # Vercel routing & serverless function config
└── .vercelignore                       # Excludes .venv, local outputs, and desktop files
```

---

## Quick Start

### One-Time Environment Setup

```powershell
cd ppt-to-html
python -m venv .venv
.venv\Scripts\python.exe -m pip install -r requirements.txt
# Or with uv:
# uv venv --python 3.13
# uv pip install -r requirements.txt
```

### 1. Web App (Windows / Linux / macOS)

```powershell
# Start the server (port 8095)
.venv\Scripts\python.exe app.py

# Or with hot reload (debug mode) on port 8095:
.venv\Scripts\python.exe -m flask --app app run --host 0.0.0.0 --port 8095 --debug
```

(`--debug` enables the Werkzeug reloader for Python changes; edits to static files under `public/` only require a browser refresh.)

Open `http://localhost:8095` in your browser:
- `/` — Upload `.pptx` and convert.
- `/studio` — Edit slide timing, step keyframes, waveforms, and audio crops, then export **HTML** or **SCORM 2004 / 1.2**.

---

### 2. Desktop App (`desktop.py` / `SCORM_Studio.exe`)

```powershell
# Install desktop dependencies (Windows)
pip install -r requirements-windows-desktop.txt

# Run from source
python desktop.py
```

#### Build `SCORM_Studio.exe` locally
```powershell
pip install -r requirements-windows-desktop.txt pyinstaller
pyinstaller --clean -y build.spec
```
Output: `dist/SCORM_Studio.exe`.

#### Build `SCORM_Studio_macOS.dmg` locally (on macOS)
```bash
pip install -r requirements-macos-desktop.txt pyinstaller
pyinstaller --clean -y build_mac.spec
mkdir -p dist/dmg_stage
cp -R "dist/SCORM Studio.app" dist/dmg_stage/
ln -s /Applications dist/dmg_stage/Applications
hdiutil create -volname "SCORM Studio" -srcfolder dist/dmg_stage -ov -format UDZO "dist/SCORM_Studio_macOS.dmg"
```
Output: `dist/SCORM_Studio_macOS.dmg`.

> **macOS Gatekeeper note (unsigned builds):** After opening `SCORM_Studio_macOS.dmg` and dragging `SCORM Studio.app` into **Applications**, run this once in Terminal if macOS blocks the app from opening:
> ```bash
> xattr -cr /Applications/SCORM\ Studio.app
> ```

#### Automated Releases & Manual CI Builds
Push a version tag to GitHub to publish a release:
```powershell
git tag v1.0.16
git push origin v1.0.16
```
GitHub Actions (`.github/workflows/release.yml`) stamps `APP_VERSION` in `app.py`, builds `SCORM_Studio.exe` (Windows) and `SCORM_Studio_macOS.dmg` (macOS), and publishes the GitHub Release. Running desktop apps check for updates on startup and auto-update when a newer release is available. You can also trigger **Actions -> Build & Release Desktop App -> Run workflow** manually to build both artifacts without publishing a release.

---

### 3. Deploy to Vercel

1. Import the repository on Vercel with **Root Directory** set to `ppt-to-html`.
2. Vercel uses `vercel.json`, `api/index.py`, and `requirements.txt` automatically.
3. Note: Vercel serverless functions have a **4.5 MB** request body limit and ephemeral `/tmp` storage.

---

## Player Controls

- **On-Screen Buttons**: Play/Pause, Previous Slide, Next Slide, Replay Step, Notes, Fullscreen.
- **Keyboard**: `Space` (Play/Pause in Studio), `ArrowLeft` / `ArrowRight` (±2s scrub in Studio; `Shift` + Arrow for ±0.5s).
