"""只读 Modbus RTU 通信。串口仅由轮询线程创建、使用和关闭。"""

from threading import Event

import minimalmodbus
import serial
from serial.tools import list_ports

from .measurements import Frame, convert

# 从站地址、起始寄存器、读取数量、功能码，顺序即线上的轮询顺序。
POLL_MAP = ((1, 0, 2, 4), (2, 4, 1, 3), (3, 40, 16, 3), (4, 40, 3, 3))
BAUDRATE = 38400
INTERVAL = 0.030


def ports() -> list[dict]:
    """只枚举系统串口，不在启动或刷新列表时访问仪表。"""
    return [{"id": p.device, "name": p.description or p.device} for p in list_ports.comports()]


class PollError(OSError):
    """本轮未取得完整数据。协议级错误跳过本轮；串口丢失需要用户重新开始。"""

    def __init__(self, station: int, reason: str, retry: bool):
        self.retry = retry
        super().__init__(f"从站 {station}：{reason}")


class ModbusReader:
    """持有同一 COM 口的四个 Instrument，不在多个线程同时读写串口。"""

    def __init__(self, port: str, factory=minimalmodbus.Instrument):
        self.port = port
        self._devices = []
        try:
            for station, *_ in POLL_MAP:
                device = factory(port, station, mode=minimalmodbus.MODE_RTU)
                self._devices.append(device)
                bus = device.serial
                bus.baudrate = BAUDRATE
                # minimalmodbus 2.0.1 按端口共享 Serial。旧程序先后设为
                # 2、1、2、2 秒；第一次读取时四个从站的实际超时都是 2 秒。
                bus.timeout = 2
        except Exception:
            self.close()
            raise

    def read(self, cancelled: Event) -> Frame | None:
        """仅在四次读取全部成功后换算。等待期间可取消，不把上轮数据拼入新帧。"""
        groups = []
        for i, (device, spec) in enumerate(zip(self._devices, POLL_MAP)):
            station, start, count, function = spec
            if cancelled.is_set() or (i and cancelled.wait(INTERVAL)):
                return None
            try:
                data = device.read_registers(start, count, function)
            except minimalmodbus.NoResponseError as exc:
                raise PollError(station, "无响应，本轮未更新", True) from exc
            except minimalmodbus.ModbusException as exc:
                raise PollError(station, "响应无效，本轮未更新", True) from exc
            except (serial.SerialException, OSError) as exc:
                raise PollError(station, "串口已断开，请检查连接", False) from exc
            if len(data) != count:
                raise PollError(station, "寄存器数量不符，本轮未更新", True)
            groups.append(data)
        return convert(groups)

    def close(self) -> None:
        """释放共享的底层串口。"""
        if self._devices:
            self._devices[0].serial.close()
            self._devices.clear()
