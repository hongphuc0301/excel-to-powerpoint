from pathlib import Path

from PyInstaller.utils.hooks import collect_data_files, collect_submodules

ROOT = Path(SPECPATH).resolve()

hiddenimports = (
    collect_submodules("streamlit")
    + collect_submodules("streamlit_sortables")
    + collect_submodules("streamlit_image_coordinates")
)
datas = (
    collect_data_files("streamlit")
    + collect_data_files("streamlit_sortables")
    + collect_data_files("streamlit_image_coordinates")
)

for folder in ("assets", "templates", "samples"):
    source = ROOT / folder
    if source.exists():
        datas.append((str(source), folder))

block_cipher = None

a = Analysis(
    [str(ROOT / "launcher.py")],
    pathex=[str(ROOT)],
    binaries=[],
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
)
pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)
exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name="ExcelToPowerPoint",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=True,
)
