import os
from pathlib import Path

from PyInstaller.utils.hooks import collect_data_files, collect_submodules, copy_metadata

ROOT = Path(SPECPATH).resolve()
BUILD_KIND = os.environ.get("EXCELTOPP_BUILD", "onedir").strip().lower()
if BUILD_KIND not in {"onedir", "onefile"}:
    raise ValueError("EXCELTOPP_BUILD must be 'onedir' or 'onefile'")

hiddenimports = (
    collect_submodules("src")
    + collect_submodules("streamlit")
    + collect_submodules("streamlit_sortables")
    + collect_submodules("streamlit_image_coordinates")
)
datas = (
    collect_data_files("streamlit")
    + collect_data_files("streamlit_sortables")
    + collect_data_files("streamlit_image_coordinates")
    + copy_metadata("streamlit")
    + copy_metadata("streamlit_sortables")
    + copy_metadata("streamlit_image_coordinates")
    + [(str(ROOT / "src" / "app.py"), "src")]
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
name = "ExcelToPowerPoint" if BUILD_KIND == "onedir" else "ExcelToPowerPointOneFile"

if BUILD_KIND == "onedir":
    exe = EXE(
        pyz,
        a.scripts,
        [],
        exclude_binaries=True,
        name=name,
        debug=False,
        bootloader_ignore_signals=False,
        strip=False,
        upx=False,
        console=True,
    )
    coll = COLLECT(
        exe,
        a.binaries,
        a.zipfiles,
        a.datas,
        strip=False,
        upx=False,
        name=name,
    )
else:
    exe = EXE(
        pyz,
        a.scripts,
        a.binaries,
        a.datas,
        [],
        name=name,
        debug=False,
        bootloader_ignore_signals=False,
        strip=False,
        upx=False,
        console=True,
    )
