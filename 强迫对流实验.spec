# -*- mode: python ; coding: utf-8 -*-
# WebView2、pythonnet 和 CLR 的运行依赖由各包的 PyInstaller hook 收集。
from pathlib import Path
import json
from PyInstaller.utils.win32 import versioninfo as vi

root = Path(SPECPATH)
product = "强迫对流换热实验系统"
version = json.loads((root / "frontend/package.json").read_text(encoding="utf-8"))["version"]
numbers = (*map(int, version.split(".")), 0)
info = vi.VSVersionInfo(
    ffi=vi.FixedFileInfo(filevers=numbers, prodvers=numbers, fileType=1),
    kids=[
        vi.StringFileInfo([vi.StringTable("080404b0", [
            vi.StringStruct("FileDescription", product),
            vi.StringStruct("ProductName", product),
            vi.StringStruct("ProductVersion", version),
            vi.StringStruct("FileVersion", version),
            vi.StringStruct("OriginalFilename", product + ".exe"),
        ])]),
        vi.VarFileInfo([vi.VarStruct("Translation", [0x0804, 1200])]),
    ],
)
page = root / "frontend" / "dist" / "index.html"
if not page.is_file():
    raise SystemExit("请先在 frontend 下运行 npm run build")

analysis = Analysis(
    [str(root / "main.py")],
    pathex=[str(root)],
    datas=[(str(page), "frontend/dist")],
    hiddenimports=["webview.platforms.winforms", "webview.platforms.edgechromium"],
    excludes=["PyQt5", "PySide6", "PyQt6", "webview.platforms.qt", "cefpython3", "tkinter"],
)
pyz = PYZ(analysis.pure)
exe = EXE(
    pyz, analysis.scripts, analysis.binaries, analysis.datas, [],
    name=product, version=info, debug=False, strip=False, upx=False, console=False,
    icon=[str(root / "logo.ico")],
)
