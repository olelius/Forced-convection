"""强迫对流换热实验系统：离线 WebView2 桌面入口。"""

from __future__ import annotations

import ctypes
import logging
import sys
from contextlib import contextmanager
from pathlib import Path
from tempfile import TemporaryDirectory
from time import monotonic, sleep

TITLE = "强迫对流换热实验系统"
ROOT = Path(__file__).resolve().parent
FROZEN = getattr(sys, "frozen", False)


@contextmanager
def single_instance():
    """同一 Windows 登录会话只允许一个实例，避免重复启动清空正在使用的临时库。"""
    if sys.platform != "win32":
        yield
        return
    from ctypes import wintypes

    kernel = ctypes.WinDLL("kernel32", use_last_error=True)
    kernel.CreateMutexW.argtypes = (ctypes.c_void_p, wintypes.BOOL, wintypes.LPCWSTR)
    kernel.CreateMutexW.restype = wintypes.HANDLE
    kernel.CloseHandle.argtypes = (wintypes.HANDLE,)
    handle = kernel.CreateMutexW(None, False, r"Local\ForcedConvection.Desktop")
    error = ctypes.get_last_error()
    if not handle:
        raise ctypes.WinError(error)
    try:
        if error == 183:
            raise RuntimeError("程序已经在运行，请切换到已打开的实验窗口。")
        yield
    finally:
        kernel.CloseHandle(handle)


def run(directory: Path, check: bool = False) -> int:
    """加载内联 HTML。自检只使用临时目录与空串口列表，绝不接触正式实验库。"""
    import webview

    from backend.bridge import DesktopApi

    page = ROOT / "frontend" / "dist" / "index.html"
    if not page.is_file():
        raise RuntimeError("未找到前端，请先在 frontend 目录执行 npm ci 和 npm run build。")
    html = page.read_text(encoding="utf-8")
    if len(html.encode("utf-16-le")) >= 2 * 1024 * 1024:
        raise RuntimeError("前端体积超过 WebView2 内联页面限制，请检查前端打包配置。")
    webview.settings["ALLOW_FILE_URLS"] = False
    webview.settings["OPEN_EXTERNAL_LINKS_IN_BROWSER"] = False
    api = DesktopApi(directory, get_ports=lambda: []) if check else DesktopApi(directory)
    passed = False
    renderer_ok = False
    try:
        window = webview.create_window(
            TITLE, html=html, js_api=api, width=1440, height=900, min_size=(980, 650),
            maximized=not check, hidden=check, background_color="#F0F4FA", zoomable=False,
        )
        api._attach(window)

        def require_webview2(renderer):
            """禁止静默回退到不能执行 Vue 模块的旧版浏览器引擎。"""
            nonlocal renderer_ok
            renderer_ok = renderer == "edgechromium"
            return renderer_ok

        window.events.initialized += require_webview2

        def verify():
            """验证真实 WebView2 页、桥接回包、测点和图表渲染，而不打开硬件。"""
            nonlocal passed
            try:
                if not window.events.loaded.wait(20):
                    return
                deadline = monotonic() + 12
                while monotonic() < deadline:
                    passed = bool(window.evaluate_js(
                        "document.documentElement.dataset.bridge === 'ready' && "
                        "document.querySelectorAll('.channel').length === 16 && "
                        "document.querySelectorAll('[data-probe]').length === 16 && "
                        "document.querySelector('.chart canvas') !== null"
                    ))
                    if passed:
                        break
                    sleep(0.2)
            finally:
                api._allowed = True
                window.destroy()

        webview.start(verify if check else None, gui="edgechromium", http_server=False)
        if not renderer_ok:
            raise RuntimeError("需要 Microsoft Edge WebView2 Runtime，请先安装该运行环境。")
        return 0 if not check or passed else 2
    finally:
        api._shutdown()


def main() -> int:
    """资源从程序包读取，配置和 SQLite 只写到 EXE 所在的可写目录。"""
    check = "--self-check" in sys.argv[1:]
    try:
        if check:
            with TemporaryDirectory(prefix="forced-convection-check-") as tmp:
                return run(Path(tmp), check=True)
        directory = Path(sys.executable).parent if FROZEN else ROOT
        with single_instance():
            return run(directory)
    except Exception as exc:
        logging.exception("启动失败")
        if not check and sys.platform == "win32":
            ctypes.windll.user32.MessageBoxW(
                None, f"启动失败：{exc}\n请检查程序目录写入权限及 WebView2 运行环境。", TITLE, 0x10)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
