"""桌面端受限接口：只接受实验操作，不从前端接收测量数值、SQL 或磁盘路径。"""

from base64 import b64decode
from dataclasses import asdict
from pathlib import Path
from tempfile import NamedTemporaryFile
from threading import Event, RLock

from .acquisition import Acquisition
from .communication import ports
from .records import HEADERS, Records
from .settings import Thresholds, read_settings, write_settings


class DesktopApi:
    """pywebview 将公开方法派发至不同线程；串行处理 UI 命令，采集另有工作线程。"""

    def __init__(self, directory: Path, *, get_ports=ports, create_worker=Acquisition):
        self._window = None
        self._directory = directory
        self._ini = directory / "config.ini"
        self._config = read_settings(self._ini)
        if not self._ini.exists():
            write_settings(self._ini, self._config)
        self._store = Records(directory / "experiment.db")
        self._count = 0
        self._worker = create_worker(self._config)
        self._get_ports = get_ports
        self._lock = RLock()
        self._close_request = Event()
        self._allowed = False
        self._ready = False

    def _attach(self, window):
        self._window = window
        window.events.closing += self._closing

    def _closing(self):
        # 原生关闭事件在 GUI 线程同步执行。不能在此等待 JS、串口或保存对话框。
        if self._allowed or not self._ready:
            return True
        self._close_request.set()
        return False

    def _shutdown(self):
        self._worker.close()

    def initialize(self) -> dict:
        """返回可选串口、当前参数与原始导出列序。只枚举，不自动访问设备。"""
        with self._lock:
            initial = dict(ports=self._get_ports(), settings=asdict(self._config), headers=HEADERS)
            self._ready = True
            return initial

    def snapshot(self, after: int) -> dict:
        """读取状态及绘图增量；不由网页驱动实际的串口时序。"""
        with self._lock:
            return dict(self._worker.snapshot(after), count=self._count,
                        closeRequested=self._close_request.is_set())

    def configure(self, data: dict) -> dict:
        """校验五项旧版参数并写回，保存失败时恢复先前的内存配置。"""
        with self._lock:
            cfg = Thresholds(**data)
            self._worker.configure(cfg)
            try:
                write_settings(self._ini, cfg)
            except Exception:
                self._worker.configure(self._config)
                raise
            self._config = cfg
            return asdict(cfg)

    def start(self, port: str):
        """仅允许使用系统确实枚举到的串口，不能通过页面打开任意设备路径。"""
        with self._lock:
            if port not in {p["id"] for p in self._get_ports()}:
                raise ValueError("未发现所选串口，请连接设备后刷新串口列表")
            self._worker.start(port)

    def pause(self):
        """手动暂停，保留现有采样历史。"""
        with self._lock:
            self._worker.pause()

    def collect(self):
        """记录当前冻结帧；防止重复点击和并发写入。"""
        with self._lock:
            self._worker.record(self._store.insert)
            self._count += 1

    def records(self) -> list[dict]:
        """读取当前查询表。"""
        with self._lock:
            return self._store.list()

    def table_visible(self, visible: bool):
        """同步查询窗口的开关状态。"""
        with self._lock:
            self._worker.table_visible(visible)

    def delete_record(self, row_id: int):
        """删除指定行，不改变测量帧。"""
        with self._lock:
            self._store.delete(row_id)
            self._count -= 1

    def clear_records(self):
        """执行界面确认过的清空操作。"""
        with self._lock:
            self._store.clear()
            self._count = 0

    def save_records(self) -> bool:
        """用户在系统对话框中选择目标文件；取消或失败不清空记录。"""
        from webview import FileDialog

        with self._lock:
            result = self._window.create_file_dialog(
                FileDialog.SAVE, directory=str(Path.home() / "Desktop"),
                save_filename="强迫对流实验数据",
                file_types=("Excel 工作簿 (*.xlsx)", "文本文件 (*.txt)"),
            )
            if not result:
                return False
            path = Path(result[0])
            try:
                self._store.export(path)
            except PermissionError as exc:
                raise ValueError("保存失败：文件正在使用或目录不可写，请更换位置后重试") from exc
            return True

    def save_chart(self, image: str) -> bool:
        """只写入用户通过原生对话框选定的 PNG；不传递任意磁盘路径。"""
        from webview import FileDialog

        prefix = "data:image/png;base64,"
        if not image.startswith(prefix) or len(image) > 24 * 1024 * 1024:
            raise ValueError("图像格式或大小异常")
        data = b64decode(image[len(prefix):], validate=True)
        if not data.startswith(b"\x89PNG\r\n\x1a\n"):
            raise ValueError("没有生成有效的 PNG 图像")
        with self._lock:
            selection = self._window.create_file_dialog(
                FileDialog.SAVE, directory=str(Path.home() / "Desktop"),
                save_filename="实验曲线.png", file_types=("PNG 图像 (*.png)",))
            if not selection:
                return False
            dest = Path(selection[0])
            if dest.suffix.lower() != ".png":
                raise ValueError("图片文件名应以 .png 结尾")
            temp = NamedTemporaryFile(dir=dest.parent, delete=False)
            try:
                with temp:
                    temp.write(data)
                Path(temp.name).replace(dest)
            finally:
                Path(temp.name).unlink(missing_ok=True)
            return True

    def cancel_exit(self):
        """用户取消退出，维持原运行状态。"""
        self._close_request.clear()

    def finish(self, save: bool) -> bool:
        """确认退出后延续旧版临时库行为；取消另存为时不退出、不删记录。"""
        with self._lock:
            if not self._close_request.is_set():
                raise ValueError("尚未请求退出")
            if save and not self.save_records():
                self._close_request.clear()
                return False
            self._worker.pause()
            self._store.clear()
            self._count = 0
            self._close_request.clear()
            self._allowed = True
        self._window.destroy()
        return True

    def fullscreen(self):
        """切换原生窗口全屏显示。"""
        self._window.toggle_fullscreen()
