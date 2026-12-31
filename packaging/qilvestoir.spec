import importlib.util
from pathlib import Path
import sys

from PyInstaller.utils.hooks import collect_data_files


root = Path(SPECPATH).resolve().parent
rapidocr_spec = importlib.util.find_spec("rapidocr_onnxruntime")
rapidocr_root = Path(rapidocr_spec.origin).parent
datas = collect_data_files("rapidocr_onnxruntime")
# the FFmpeg binary used for video and audio
datas += collect_data_files("imageio_ffmpeg", subdir="binaries")

if sys.platform == "win32":
    icon = root / "assets" / "qilvestoir.ico"
elif sys.platform == "darwin":
    icon = root / "assets" / "qilvestoir.icns"
else:
    icon = None

a = Analysis(
    [str(root / "pdf_converter_app.py")],
    pathex=[str(root), str(rapidocr_root)],
    binaries=[],
    datas=datas,
    hiddenimports=["ch_ppocr_v2_cls", "ch_ppocr_v3_det", "ch_ppocr_v3_rec", "pillow_heif", "qrcode.image.svg", "pyzipper", "py7zr", "py7zr.io"],
    hookspath=[],
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
)
pyz = PYZ(a.pure)

if sys.platform == "darwin":
    # A onedir bundle inside the .app, so the app starts without unpacking itself into a temp folder each launch.
    exe = EXE(
        pyz,
        a.scripts,
        [],
        exclude_binaries=True,
        name="Qilvestoir",
        debug=False,
        bootloader_ignore_signals=False,
        strip=False,
        upx=False,
        console=False,
        icon=str(icon),
    )
    collection = COLLECT(
        exe,
        a.binaries,
        a.datas,
        strip=False,
        upx=False,
        name="Qilvestoir",
    )
    BUNDLE(
        collection,
        name="Qilvestoir.app",
        icon=str(icon),
        bundle_identifier="app.qilvestoir.converter",
        info_plist={
            "CFBundleName": "Qilvestoir",
            "CFBundleDisplayName": "Qilvestoir",
            "CFBundleIdentifier": "app.qilvestoir.converter",
            "LSApplicationCategoryType": "public.app-category.productivity",
            "NSHighResolutionCapable": True,
            "NSPrincipalClass": "NSApplication",
        },
    )
else:
    # A onefile exe unpacks itself on every launch; a splash screen gives immediate feedback while it does.
    splash = Splash(
        str(root / "assets" / "splash.png"),
        binaries=a.binaries,
        datas=a.datas,
        text_pos=None,
        always_on_top=True,
    )
    exe = EXE(
        pyz,
        a.scripts,
        splash,
        splash.binaries,
        a.binaries,
        a.datas,
        [],
        name="Qilvestoir",
        debug=False,
        bootloader_ignore_signals=False,
        strip=False,
        upx=False,
        console=False,
        icon=str(icon) if icon else None,
    )
