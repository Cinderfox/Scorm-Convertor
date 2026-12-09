# -*- mode: python ; coding: utf-8 -*-
import os
from PyInstaller.utils.hooks import collect_all

block_cipher = None

extra_datas = []
extra_binaries = []
extra_hidden = []
for pkg in ('webview', 'objc', 'WebKit', 'Foundation', 'AppKit', 'certifi'):
    try:
        d, b, h = collect_all(pkg)
        extra_datas += d
        extra_binaries += b
        extra_hidden += h
    except Exception:
        pass

icon_path = 'assets/icon.icns' if os.path.exists('assets/icon.icns') else 'assets/icon.png'

a = Analysis(
    ['desktop.py'],
    pathex=['.'],
    binaries=extra_binaries,
    datas=[('schemas', 'schemas'), ('public', 'public'), ('app.py', '.'), ('engine.py', '.'), ('native_renderer.py', '.')] + extra_datas,
    hiddenimports=[
        'PIL',
        'Pillow',
        'pptx',
        'xml.etree.ElementTree',
        'flask',
        'werkzeug',
        'jinja2',
        'webview',
        'webview.platforms.cocoa',
    ] + extra_hidden,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['matplotlib', 'numpy', 'scipy', 'pandas', 'tkinter', 'unittest', 'pydoc', 'test', 'traitlets', 'IPython'],
    cipher=block_cipher,
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='SCORM Studio',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
)

coll = COLLECT(
    exe,
    a.binaries,
    a.zipfiles,
    a.datas,
    strip=False,
    upx=False,
    name='SCORM Studio',
)

app = BUNDLE(
    coll,
    name='SCORM Studio.app',
    icon=icon_path,
    bundle_identifier='com.cinderfox.scormstudio',
    info_plist={
        'NSHighResolutionCapable': True,
        'LSMinimumSystemVersion': '12.0',
    },
)
