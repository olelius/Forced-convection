"""串口时序、换算、V1 判稳和采集线程边界；不打开任何本机串口。"""

import time
import unittest
from dataclasses import replace
from threading import Event
from types import SimpleNamespace
from unittest.mock import patch

import minimalmodbus

from backend.acquisition import Acquisition
from backend.communication import ModbusReader, PollError
from backend.measurements import StabilityDetector, convert
from backend.settings import Thresholds


def groups():
    return [[4000, 100], [100], list(range(300, 316)), [234, 221, 452]]


class ReaderTests(unittest.TestCase):
    def test_real_minimalmodbus_rtu_bytes(self):
        """只替代 Serial 收发，实际运行 minimalmodbus 2.0.1 的组帧与解析。"""
        replies = iter([
            "01 04 04 0f a0 00 64 f9 59",
            "02 03 02 00 64 fd af",
            "03 03 20 01 2c 01 2d 01 2e 01 2f 01 30 01 31 01 32 01 33 "
            "01 34 01 35 01 36 01 37 01 38 01 39 01 3a 01 3b db 70",
            "04 03 06 00 ea 00 dd 01 c4 97 cb",
        ])
        requests = []

        def read(count):
            result = bytes.fromhex(next(replies))
            self.assertEqual(count, len(result))
            return result

        port = SimpleNamespace(port="TEST", is_open=True, reset_input_buffer=lambda: None,
                               reset_output_buffer=lambda: None, close=lambda: None,
                               read=read, write=lambda data: requests.append(data.hex(" ")))
        with patch.dict(minimalmodbus._serialports, {}, clear=True), \
                patch("minimalmodbus.serial.Serial", return_value=port) as opened:
            reader = ModbusReader("TEST")
            self.assertEqual(reader.read(Event()), convert(groups()))
            self.assertEqual(opened.call_count, 1)
            self.assertEqual((port.baudrate, port.timeout), (38400, 2))
            reader.close()
        self.assertEqual(requests, [
            "01 04 00 00 00 02 71 cb", "02 03 00 04 00 01 c5 f8",
            "03 03 00 28 00 10 c5 ec", "04 03 00 28 00 03 85 96",
        ])

    def reader(self, fail=0):
        log = []
        bus = SimpleNamespace(close=lambda: log.append("close"))

        def factory(port, station, mode):
            self.assertEqual((port, mode), ("TEST", "rtu"))

            def read(start, count, code):
                self.assertEqual((bus.baudrate, bus.timeout), (38400, 2))
                log.append((station, start, count, code))
                if station == fail:
                    raise minimalmodbus.NoResponseError("test")
                return groups()[station - 1]

            return SimpleNamespace(serial=bus, read_registers=read)

        cancel = SimpleNamespace(is_set=lambda: False, wait=lambda s: log.append(s))
        return ModbusReader("TEST", factory), cancel, log

    def test_order_and_interval(self):
        reader, event, log = self.reader()
        self.assertEqual(reader.read(event), convert(groups()))
        reader.close()
        self.assertEqual(log, [(1, 0, 2, 4), .03, (2, 4, 1, 3), .03,
                               (3, 40, 16, 3), .03, (4, 40, 3, 3), "close"])

    def test_timeout_stops_incomplete_poll(self):
        for station in range(1, 5):
            reader, event, log = self.reader(station)
            with self.assertRaisesRegex(PollError, f"从站 {station}") as raised:
                reader.read(event)
            self.assertTrue(raised.exception.retry)
            self.assertEqual(log[-1][0], station)

    def test_cancel_and_short_frame(self):
        reader, event, log = self.reader()
        event.wait = lambda _: True
        self.assertIsNone(reader.read(event))
        self.assertEqual(len(log), 1)
        with self.assertRaises(ValueError):
            convert(groups()[:3])


class ExperimentTests(unittest.TestCase):
    def test_units_channels_and_sentinels(self):
        f = convert(groups())
        self.assertEqual((f.voltage, f.current, f.power, f.pressure), (12, 2, 24, 300))
        self.assertEqual(f.temperatures, tuple(30 + i / 10 for i in range(16)))
        self.assertEqual((f.inlet, f.room, f.cylinder), (23.4, 22.1, 45.2))
        raw = groups()
        raw[1][0] = 3333
        self.assertEqual(convert(raw).pressure, 9999)
        raw[1][0] = 3334
        raw[2][12] = 63488
        raw[3] = [63488] * 3
        f = convert(raw)
        self.assertEqual((f.pressure, f.temperatures[12], f.inlet, f.room, f.cylinder),
                         (0, 0, 0, 0, 0))
        self.assertEqual(len(f.warnings), 5)

    def test_full_800_points_then_next_condition(self):
        detector = StabilityDetector(Thresholds())
        f = convert(groups())
        detector.observe(f)
        changed = replace(f, voltage=13)
        for i in range(2, 800):
            result = detector.observe(changed)
            self.assertEqual(result.count, i)
            self.assertFalse(result.stable)
        self.assertTrue(detector.observe(changed).stable)
        # 自动暂停保留平板历史，重置圆柱比较值。新工况先比较零，再比较相邻值。
        first = detector.observe(f)
        self.assertEqual(first.count, 800)
        self.assertFalse(first.cylinder_ok)
        self.assertTrue(detector.observe(f).stable)
        self.assertFalse(detector.observe(f).changed)

    def test_strict_thresholds_and_sliding_window(self):
        detector = StabilityDetector(Thresholds(num=3, voltage=.25, temperature=.5))
        f = convert(groups())
        detector.observe(f)
        self.assertFalse(detector.observe(replace(f, voltage=12.25)).changed)
        self.assertFalse(detector.observe(replace(f, pressure=1300)).stable)
        rising = replace(f, pressure=1301, temperatures=(*f.temperatures[:15], 32.0))
        self.assertFalse(detector.observe(rising).plate_ok)  # 最后一通道极差正好 0.5
        self.assertFalse(detector.observe(rising).stable)
        self.assertTrue(detector.observe(replace(rising, cylinder=f.cylinder+.5)).stable)

    def test_not_display_voltage_and_nonzero_pressure(self):
        cfg = Thresholds(num=2)
        for raw_voltage, pressure, want in [(166, 100, False), (167, 100, True), (167, 0, False)]:
            detector = StabilityDetector(cfg)
            detector.observe(convert(groups()))
            f = convert([[raw_voltage, 100], [pressure], *groups()[2:]])
            self.assertEqual(f.display()["voltage"], "0.50")
            self.assertEqual(detector.observe(f).stable, want)


class WorkerTests(unittest.TestCase):
    def test_pause_ignores_late_return_and_record_once(self):
        entered, release, again = Event(), Event(), Event()
        f = convert(groups())

        class Reader:
            def __init__(self, port):
                self.port = port
                self.calls = 0

            def read(self, cancel):
                self.calls += 1
                if self.calls == 1:
                    entered.set()
                    release.wait(2)
                    return replace(f, voltage=99)
                if self.calls == 2:
                    raise PollError(2, "无响应", True)
                if self.calls == 3:
                    return f
                again.set()
                cancel.wait(2)
                return None

            def close(self):
                pass

        worker = Acquisition(Thresholds(timing=1), Reader)
        try:
            worker.start("TEST")
            self.assertTrue(entered.wait(1))
            worker.pause()
            worker.start("TEST")
            release.set()
            self.assertTrue(again.wait(2))
            worker.pause()
            state = worker.snapshot(0)
            self.assertEqual(state["seq"], 1)
            self.assertEqual(state["stability"]["count"], 1)
            self.assertEqual(state["frame"]["voltage"], "12.00")
            self.assertEqual(worker.snapshot(1)["samples"], [])
            with self.assertRaises(OSError):
                worker.record(lambda _: (_ for _ in ()).throw(OSError("磁盘写入失败")))
            frames = []
            worker.record(frames.append)
            with self.assertRaises(ValueError):
                worker.record(frames.append)
            self.assertEqual(frames, [f])
        finally:
            release.set()
            worker.close()

    def test_stable_freezes_and_records_triggering_frame(self):
        frame = convert(groups())
        feed = iter((frame, replace(frame, voltage=13)))
        worker = Acquisition(Thresholds(timing=2, num=2), lambda port:
            SimpleNamespace(port=port, read=lambda _: next(feed), close=lambda: None))
        try:
            worker.start("TEST")
            deadline = time.monotonic() + 2
            while worker.snapshot(0)["phase"] == "running" and time.monotonic() < deadline:
                time.sleep(.005)
            self.assertEqual(worker.snapshot(0)["phase"], "stable")
            worker.pause()
            self.assertEqual(worker.snapshot(0)["phase"], "stable")
            values = []
            worker.record(values.append)
            self.assertEqual(values[0].voltage, 13)
        finally:
            worker.close()


if __name__ == "__main__":
    unittest.main()
