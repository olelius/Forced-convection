"""Windows 专用：真实 WebView2 与 Python 桥接验收，只替代串口硬件和保存对话框。"""

from pathlib import Path
from tempfile import TemporaryDirectory
from time import monotonic, sleep
from types import SimpleNamespace
from unittest.mock import patch

import webview
from openpyxl import load_workbook

from backend.acquisition import Acquisition
from backend.bridge import DesktopApi
from backend.communication import ModbusReader
from backend.settings import Thresholds, write_settings


def scripted_reader(port):
    """按 V1 的四组寄存器返回已知序列。第一次采样后改变电压，再保持稳定。"""
    bus = SimpleNamespace(close=lambda: None)
    count = 0

    def factory(name, station, mode):
        assert name == "TEST" and mode == "rtu"

        def read(start, quantity, fn):
            nonlocal count
            if station == 1:
                count += 1
            data = ([4000 if count == 1 else 5200, 120], [42],
                    list(range(300, 316)), [246, 241, 418])[station - 1]
            assert len(data) == quantity
            return data

        return SimpleNamespace(serial=bus, read_registers=read)

    return ModbusReader(port, factory)


def run(root: Path):
    """驱动真实构建文件，验证稳态、暂停采集、查询、导出和取消关闭。"""
    write_settings(root / "config.ini", Thresholds(num=4))
    api = DesktopApi(root, get_ports=lambda: [{"id": "TEST", "name": "TEST"}],
                     create_worker=lambda cfg: Acquisition(cfg, scripted_reader))
    page = Path(__file__).resolve().parents[1] / "frontend" / "dist" / "index.html"
    window = webview.create_window("离线联调", html=page.read_text(encoding="utf-8"),
                                   js_api=api, width=1366, height=768, hidden=True)
    api._attach(window)
    failures = []

    def wait_for(expr):
        deadline = monotonic() + 8
        while monotonic() < deadline:
            if window.evaluate_js(expr):
                return
            sleep(.08)
        raise AssertionError(f"超时：{expr}\n{window.evaluate_js('document.body.innerText')}")

    def click(selector):
        wait_for(f"!!document.querySelector('{selector}:not(:disabled)')")
        window.evaluate_js(f"document.querySelector('{selector}').click();true")

    def steps():
        try:
            assert window.events.loaded.wait(20)
            wait_for("document.documentElement.dataset.bridge === 'ready'")
            click("#toggle")
            wait_for("document.querySelector('#dialog-title').textContent.includes('已达到稳态')")
            assert api.snapshot(0)["seq"] == 4
            click("dialog .primary")
            click("#record")
            wait_for("document.querySelectorAll('dialog td').length === 20")
            output = root / "离线测试.xlsx"
            with patch.object(window, "create_file_dialog", return_value=(str(output),)):
                click("dialog .primary")
                wait_for("!!document.querySelector('dialog .notice-text')")
            book = load_workbook(output)
            assert book.active["A2"].value == "37.44W"
            assert book.active["T2"].value == "41.8℃"
            book.close()
            click("dialog .icon-button")
            wait_for("!document.querySelector('dialog').open")
            click("#toggle")
            wait_for("document.querySelector('#toggle').innerText.includes('暂停')")
            click("#toggle")
            wait_for("document.querySelector('#toggle').innerText.includes('开始')")
            # 触发原生关闭回调，先取消一次，再走不保存退出。
            window.destroy()
            wait_for("document.querySelector('#dialog-title').textContent.includes('退出实验系统')")
            click("dialog .dialog-actions button")
            wait_for("!document.querySelector('dialog').open")
            assert len(api.records()) == 1
            window.destroy()
            wait_for("document.querySelector('#dialog-title').textContent.includes('退出实验系统')")
            click("dialog .danger")
            assert window.events.closed.wait(8)
        except Exception as exc:
            failures.append(exc)
            api._allowed = True
            if not window.events.closed.is_set():
                window.destroy()

    try:
        webview.settings["ALLOW_FILE_URLS"] = False
        webview.start(steps, gui="edgechromium")
    finally:
        api._shutdown()
    if failures:
        raise failures[0]
    assert api.records() == []
    print("WebView2 实际窗口与桥接通过，输入为测试寄存器，未访问物理串口。")


if __name__ == "__main__":
    with TemporaryDirectory(prefix="forced-desktop-test-") as directory:
        run(Path(directory))
