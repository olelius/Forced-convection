"""单串口采集循环。桥接调用来自不同线程，所有实验状态转换在同一条件锁下完成。"""

import logging
from collections import deque
from dataclasses import asdict
from threading import Condition, Event, Thread
from time import monotonic

from .communication import ModbusReader, PollError
from .measurements import Frame, Stability, StabilityDetector
from .settings import Thresholds

# 仅供曲线展示；稳态判断独立使用 config.ini 中的 num，绝不从绘图数据反推。
TREND_LIMIT = 2400


class Acquisition:
    """管理连续运行、手动暂停、自动稳态与单次记录资格。串口 I/O 不持有状态锁。"""

    def __init__(self, config: Thresholds, reader_factory=ModbusReader):
        self._factory = reader_factory
        self._lock = Condition()
        self._config = config
        self._detector = StabilityDetector(config)
        self._frame: Frame | None = None
        self._stability: Stability | None = None
        self._recent = deque(maxlen=TREND_LIMIT)
        self._seq = 0
        self._run_start_seq = 0
        self._phase = "idle"
        self._port = ""
        self._error = ""
        self._slow = False
        self._started = self._duration = 0.0
        self._cancel = Event()
        self._cancel.set()
        self._closed = False
        self._worker = Thread(target=self._run, name="modbus-rtu", daemon=True)
        self._worker.start()

    def configure(self, cfg: Thresholds) -> None:
        """仅允许在本次实验首次读数前调整窗口，避免中途丢弃历史样本。"""
        with self._lock:
            if self._seq or self._phase == "running":
                raise ValueError("实验开始后不能更改判稳参数")
            self._config = cfg
            self._detector = StabilityDetector(cfg)

    def start(self, port: str) -> None:
        """开始或继续。新令牌隔离旧轮询返回的迟到响应。"""
        with self._lock:
            if self._closed or self._phase == "running":
                raise ValueError("不能重复开始实验")
            if not port:
                raise ValueError("请先选择串口")
            self._port, self._error = port, ""
            self._run_start_seq = self._seq
            self._phase = "running"
            self._started = monotonic()
            self._cancel = Event()
            self._lock.notify_all()

    def _freeze(self, phase: str) -> None:
        self._duration += monotonic() - self._started
        self._phase = phase
        self._cancel.set()
        self._lock.notify_all()

    def pause(self) -> None:
        """冻结最后一帧，不修改工况基准或温度窗口。已自动暂停时不覆盖判稳结果。"""
        with self._lock:
            if self._phase == "running":
                self._freeze("paused")

    def table_visible(self, visible: bool) -> None:
        """兼容旧表格窗口：查询时主计时器改为 1000 ms，关闭后恢复 Timing。"""
        with self._lock:
            self._slow = visible
            self._lock.notify_all()

    def record(self, insert) -> None:
        """仅暂停时允许记录一次；事务失败时保留重试资格。"""
        with self._lock:
            if self._phase not in ("paused", "stable") or not self._frame:
                raise ValueError("请在取得有效读数后暂停，再采集数据")
            insert(self._frame)
            self._phase = "recorded"

    def _accept(self, frame: Frame):
        self._frame = frame
        self._seq += 1
        self._error = ""
        self._stability = self._detector.observe(frame)
        elapsed = self._elapsed()
        self._recent.append((self._seq, round(elapsed, 3), frame.temperatures,
                             round(frame.power, 2), frame.pressure))
        if self._stability.stable:
            self._freeze("stable")

    def _elapsed(self) -> float:
        return self._duration + (monotonic() - self._started if self._phase == "running" else 0)

    def snapshot(self, after: int) -> dict:
        """原子取得最新仪表状态与序号 after 之后的绘图样本，界面慢时不阻塞采集。"""
        with self._lock:
            new = []
            for point in reversed(self._recent):
                if point[0] <= after:
                    break
                new.append(point)
            return {
                "phase": self._phase, "port": self._port, "error": self._error,
                "receiving": (self._seq > self._run_start_seq and self._phase == "running"
                              and not self._error),
                "elapsed": int(self._elapsed()), "seq": self._seq,
                "frame": self._frame.display() if self._frame else None,
                "stability": asdict(self._stability) if self._stability else None,
                "samples": new[::-1], "capacity": TREND_LIMIT,
            }

    def _run(self):
        reader = None
        try:
            while True:
                with self._lock:
                    self._lock.wait_for(lambda: self._closed or self._phase == "running")
                    if self._closed:
                        return
                    cancel, port = self._cancel, self._port
                start = monotonic()
                try:
                    if reader is None or reader.port != port:
                        if reader:
                            reader.close()
                        reader = self._factory(port)
                    frame = reader.read(cancel)
                except Exception as exc:
                    retry = isinstance(exc, PollError) and exc.retry
                    if not retry:
                        logging.exception("串口采集停止：%s", port)
                        if reader:
                            self._release(reader)
                            reader = None
                    with self._lock:
                        if cancel.is_set():
                            continue
                        self._error = str(exc) if isinstance(exc, PollError) else (
                            f"{port} 无法读取，请检查端口、驱动和占用情况")
                        if not retry:
                            self._freeze("error")
                            continue
                else:
                    with self._lock:
                        if frame is None or cancel.is_set():
                            continue
                        self._accept(frame)

                # 相对于本轮开始计算下次到期时刻。慢仪表不积压多个超时任务。
                with self._lock:
                    while not cancel.is_set():
                        period = 1000 if self._slow else self._config.timing
                        remaining = start + period / 1000 - monotonic()
                        if remaining <= 0:
                            break
                        self._lock.wait(remaining)
        finally:
            if reader:
                self._release(reader)

    @staticmethod
    def _release(reader):
        try:
            reader.close()
        except OSError:
            logging.exception("释放串口失败")

    def close(self) -> None:
        """取消后最多等待一次串口超时；不从界面线程强行关闭读操作。"""
        with self._lock:
            self._closed = True
            self._cancel.set()
            self._lock.notify_all()
        self._worker.join(4.5)
