"""在当前 Python 环境构建、校验并打包，不改已有实验配置和数据。"""

import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
APP = ROOT / "dist" / "强迫对流换热实验系统.exe"


def main() -> None:
    """依赖准备好后，从任意工作目录构建，校验失败即返回非零状态。"""
    if sys.platform != "win32":
        raise SystemExit("请在 Windows 64 位 Python 环境中构建")
    npm = shutil.which("npm.cmd")
    if not npm:
        raise SystemExit("请先安装 Node.js 和 npm")
    subprocess.run([npm, "run", "build"], cwd=ROOT / "frontend", check=True)
    subprocess.run([sys.executable, "-B", "-m", "unittest", "discover", "-s", "tests"],
                   cwd=ROOT, check=True)
    subprocess.run([sys.executable, "-B", "-m", "tests.desktop_smoke"], cwd=ROOT,
                   check=True, timeout=90)
    subprocess.run([sys.executable, "-m", "PyInstaller", "--noconfirm", "--log-level", "WARN",
                    "强迫对流实验.spec"], cwd=ROOT, check=True)
    subprocess.run([str(APP), "--self-check"], cwd=APP.parent, check=True, timeout=60,
                   creationflags=subprocess.CREATE_NO_WINDOW)
    ini = APP.parent / "config.ini"
    if not ini.exists():
        shutil.copyfile(ROOT / "config.ini", ini)
    print(f"构建完成，桌面自检通过：{APP}")


if __name__ == "__main__":
    main()
