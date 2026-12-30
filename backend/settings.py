"""管理 V1.0 的五个参数；串口地址、指令和换算常数不从界面覆盖。"""

from configparser import ConfigParser, Error as ConfigError
from dataclasses import dataclass
from math import isfinite
from pathlib import Path
from tempfile import NamedTemporaryFile


@dataclass(frozen=True, slots=True)
class Thresholds:
    """电压 V、动压 Pa、温度 ℃、调度周期 ms、每通道窗口点数。"""

    voltage: float = 0.15
    pressure: int = 1000
    temperature: float = 0.4
    timing: int = 100
    num: int = 800

    def __post_init__(self):
        if not all(type(v) in (int, float) and isfinite(v)
                   for v in (self.voltage, self.temperature)):
            raise ValueError("电压和温度阈值必须是有限数值")
        if not all(type(v) is int for v in (self.pressure, self.timing, self.num)):
            raise ValueError("动压阈值、调度周期和采样点数必须是整数")
        if self.voltage < 0 or self.pressure < 0 or self.temperature <= 0:
            raise ValueError("电压、动压阈值不能为负；温度阈值必须大于零")
        if not 1 <= self.timing <= 2_147_483_647 or not 1 <= self.num <= 1_000_000:
            raise ValueError("调度周期必须为正整数，采样点数应为 1 至 1000000")


def read_settings(path: Path) -> Thresholds:
    """按旧版节名和字段类型读取配置；缺少文件时使用随程序提供的默认值。"""
    if not path.exists():
        return Thresholds()
    parser = ConfigParser(interpolation=None)
    try:
        parser.read_string(path.read_text(encoding="utf-8-sig"))
        section = parser["Thresholds"]
        return Thresholds(float(section["Voltage"]), int(section["Pressure"]),
                          float(section["Temperature"]), int(section["Timing"]),
                          int(section["num"]))
    except (KeyError, ConfigError, ValueError) as exc:
        raise ValueError(f"请检查 {path.name} 的 [Thresholds] 配置：{exc}") from exc


def write_settings(path: Path, params: Thresholds) -> None:
    """先完整写入相邻临时文件，再原子替换；保留其他节与未知参数。"""
    ini = ConfigParser(interpolation=None)
    ini.optionxform = str
    if path.exists():
        ini.read_string(path.read_text(encoding="utf-8-sig"))
    if not ini.has_section("Thresholds"):
        ini.add_section("Thresholds")
    section = ini["Thresholds"]
    for key in ("Voltage", "Pressure", "Temperature", "Timing", "num"):
        spelling = next((k for k in section if k.lower() == key.lower()), key)
        section[spelling] = str(getattr(params, key.lower()))
    temp = NamedTemporaryFile("w", encoding="utf-8", dir=path.parent, delete=False)
    try:
        with temp:
            ini.write(temp)
        Path(temp.name).replace(path)
    finally:
        Path(temp.name).unlink(missing_ok=True)
