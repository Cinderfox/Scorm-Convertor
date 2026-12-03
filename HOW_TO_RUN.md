# PowerPoint to HTML & SCORM (2004 / 1.2) Studio — How to Run & Build

## Prerequisites

- **OS:** Windows 10 or Windows 11 (64-bit)
- **Microsoft PowerPoint:** Installed and activated (`POWERPNT.EXE`)
- **Python:** Python 3.10, 3.11, or 3.12 (64-bit) — *Python 3.13 fails to build `pillow==10.1.0`*
- **PowerShell:** Enabled

---

## One-Time Environment Setup

From `ppt-to-html\`:

```powershell
cd ppt-to-html
uv venv --clear --python 3.12
uv pip install -r requirements.txt
```

---

## 1. Web Studio (Browser UI)

```powershell
cd ppt-to-html
.venv\Scripts\python -m flask --app app run --debug --host 0.0.0.0 --port 8095
```

Open `http://localhost:8095`, upload a `.pptx`, attach MP3s in the Mini Studio, and export HTML or **SCORM 2004 / SCORM 1.2**.

---

## 2. Desktop Studio (Exact Replica Window) & CLI

### Desktop Window Mode

```powershell
cd ppt-to-html
.venv\Scripts\python.exe b2b_converter\main.py
```

### Headless CLI Mode

```powershell
cd ppt-to-html
.venv\Scripts\python.exe b2b_converter\repack_scorm.py "B2B\Day3_Opening_Module_1_CASA 1.pptx" --scorm 2004
# Or for SCORM 1.2:
.venv\Scripts\python.exe b2b_converter\repack_scorm.py "B2B\Day3_Opening_Module_1_CASA 1.pptx" --scorm 1.2
```

---

## 3. Building the Standalone `.exe`

```powershell
cd ppt-to-html
.venv\Scripts\python.exe -m pip install pyinstaller
cd b2b_converter
..\.venv\Scripts\python.exe -m PyInstaller --noconfirm main.spec
```

- **Output:** `ppt-to-html\b2b_converter\dist\B2B_PPTX_Converter.exe`
- **Notes:** Runs on Windows without Python installed (PowerPoint is still required). Close any running `.exe` and PowerPoint before rebuilding.
