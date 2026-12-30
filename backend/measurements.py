"""V1.0 寄存器换算与逐帧稳态判定。不得以界面舍入值或绘图缓存替代原始输入。"""

from collections import deque
from dataclasses import dataclass
from typing import Sequence

from .settings import Thresholds

CHANNEL_COUNT = 16
TEMP_ERROR = 63488


@dataclass(frozen=True, slots=True)
class Frame:
    """一次完整轮询所得的物理量。温度按 3 号站寄存器递增排列。"""

    voltage: float
    current: float
    power: float
    pressure: int
    temperatures: tuple[float, ...]
    inlet: float
    room: float
    cylinder: float
    warnings: tuple[str, ...] = ()

    def display(self) -> dict:
        """从同一帧生成旧版显示精度；避免 JS 与 Python 临界值舍入差异。"""
        return {
            "voltage": f"{self.voltage:.2f}", "current": f"{self.current:.2f}",
            "power": f"{self.power:.2f}", "pressure": str(self.pressure),
            "inlet": f"{self.inlet:.1f}", "room": f"{self.room:.1f}",
            "cylinder": f"{self.cylinder:.1f}",
            "temperatures": [f"{t:.1f}" for t in self.temperatures],
            "warnings": self.warnings,
        }


def convert(groups: Sequence[Sequence[int]]) -> Frame:
    """按旧版四组寄存器换算，保留特殊值置零行为，并附只读诊断信息。"""
    if tuple(map(len, groups)) != (2, 1, CHANNEL_COUNT, 3):
        raise ValueError("四个从站必须分别返回 2、1、16、3 个寄存器")
    electric, wind, panel, extra = groups
    voltage = electric[0] * 0.003
    current = electric[1] * 0.02
    pressure = wind[0] * 3
    warnings = []
    if pressure > 10000:
        pressure = 0
        warnings.append("动压超限")

    def temperature(raw: int, channel: str) -> float:
        if raw == TEMP_ERROR:
            warnings.append(f"{channel} 返回 63488")
            return 0.0
        return raw / 10

    values = tuple(temperature(raw, f"CH{i:02}") for i, raw in enumerate(panel, 1))
    inlet, room, cylinder = (temperature(raw, name) for raw, name in
                             zip(extra, ("来流", "室温", "圆柱")))
    return Frame(voltage, current, voltage * current, pressure, values,
                 inlet, room, cylinder, tuple(warnings))


@dataclass(frozen=True, slots=True)
class Stability:
    """本次判断的证据。spans 是各通道极差，不等于相邻帧圆柱温差。"""

    count: int
    spans: tuple[float, ...]
    cylinder_delta: float
    cylinder_ok: bool
    changed: bool
    supply_ok: bool
    plate_ok: bool
    stable: bool


class StabilityDetector:
    """复现旧版的基准更新与窗口生命周期。手动暂停、清除记录均不重置窗口。"""

    def __init__(self, cfg: Thresholds):
        self.cfg = cfg
        self._windows = [deque(maxlen=cfg.num) for _ in range(CHANNEL_COUNT)]
        self._voltage = self._pressure = self._cylinder = 0.0

    def observe(self, frame: Frame) -> Stability:
        """仅对完整帧调用一次，返回用于自动暂停和只读展示的判定。"""
        if len(frame.temperatures) != CHANNEL_COUNT:
            raise ValueError("平板通道数量错误")
        if self._voltage == 0:
            self._voltage = frame.voltage
        if self._pressure == 0:
            self._pressure = frame.pressure

        for window, value in zip(self._windows, frame.temperatures):
            window.append(value)
        spans = tuple(max(window) - min(window) for window in self._windows)
        count = len(self._windows[0])
        plate_ok = count == self.cfg.num and all(t < self.cfg.temperature for t in spans)
        delta = abs(frame.cylinder - self._cylinder)
        cylinder_ok = delta <= self.cfg.temperature
        changed = (abs(frame.voltage - self._voltage) > self.cfg.voltage
                   or abs(frame.pressure - self._pressure) > self.cfg.pressure)
        supply_ok = frame.pressure != 0 and frame.voltage >= 0.5
        stable = plate_ok and cylinder_ok and changed and supply_ok
        if stable:
            # 旧版自动暂停清零的是圆柱比较值，不是 16 路滑窗。
            self._voltage, self._pressure = frame.voltage, frame.pressure
            self._cylinder = 0.0
        else:
            self._cylinder = frame.cylinder
        return Stability(count, spans, delta, cylinder_ok, changed, supply_ok, plate_ok, stable)
