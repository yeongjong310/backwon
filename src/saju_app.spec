# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller spec file for saju_app (macOS & Windows compatible)."""

import sys
from pathlib import Path
import os

block_cipher = None

# Get the directory containing this spec file
spec_dir = os.path.dirname(os.path.abspath(SPEC))

a = Analysis(
    ['selectSaju/main.py'],
    pathex=[os.path.join(spec_dir, 'src')],
    binaries=[],
    datas=[
        (os.path.join(spec_dir, 'selectSaju/templates'), 'selectSaju/templates'),
    ],
    hiddenimports=['selectSaju', 'openpyxl'],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludedimports=[],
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
    name='selectSaju',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)

if sys.platform == 'darwin':
    app = BUNDLE(
        exe,
        name='택일.app',
        icon=None,
        bundle_identifier='com.example.saju-app',
        info_plist={
            'NSPrincipalClass': 'NSApplication',
        },
    )
elif sys.platform == 'win32':
    # Windows용 빌드 (exe만 생성)
    pass
