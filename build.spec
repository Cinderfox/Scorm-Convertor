# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_all

block_cipher = None

extra_datas = []
extra_binaries = []
extra_hidden = []
for pkg in ('webview', 'pythonnet', 'clr_loader', 'cffi'):
    try:
        d, b, h = collect_all(pkg)
        extra_datas += d
        extra_binaries += b
        extra_hidden += h
    except Exception:
        pass

a = Analysis(
    ['desktop.py'],
    pathex=['.'],
    binaries=extra_binaries,
    datas=[('schemas', 'schemas'), ('public', 'public'), ('app.py', '.'), ('engine.py', '.'), ('native_renderer.py', '.')] + extra_datas,
    hiddenimports=[
        'win32com',
        'win32com.client',
        'PIL',
        'Pillow',
        'pptx',
        'xml.etree.ElementTree',
        'flask',
        'werkzeug',
        'jinja2',
        'webview',
        'webview.platforms.winforms',
        'webview.platforms.edgechromium',
        'pythonnet',
        'clr_loader',
        'cffi',
        '_cffi_backend',
    ] + extra_hidden,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['matplotlib', 'numpy', 'scipy', 'pandas', 'tkinter', 'unittest', 'pydoc', 'test', 'traitlets', 'IPython'],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.zipfiles,
    a.datas,
    [],
    name='SCORM_Studio',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    hide_console='hide-early',
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon='assets/icon.ico',
)
