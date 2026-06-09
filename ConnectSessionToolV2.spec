# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ['app_ui.py'],
    pathex=[],
    binaries=[],
    datas=[
        ('config.py',           '.'),
        ('event_definitions.py','.'),
        ('excel_writer.py',     '.'),
        ('helpers.py',          '.'),
        ('html_writer.py',      '.'),
        ('log_exporter.py',     '.'),
        ('log_parser.py',       '.'),
        ('session_builder.py',  '.'),
        ('summarizer.py',       '.'),
        ('WRT_Dump.py',         '.'),
    ],
    hiddenimports=[],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='ConnectSessionToolV2',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    uac_admin=True,          # embed requireAdministrator manifest → always prompts UAC on launch
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
