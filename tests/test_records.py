"""使用临时目录验证配置、原表结构、导出与退出分支，禁止操作试验台真实数据。"""

from contextlib import closing
from pathlib import Path
import sqlite3
from tempfile import TemporaryDirectory
from types import SimpleNamespace
import unittest

from openpyxl import load_workbook

from backend.bridge import DesktopApi
from backend.measurements import convert
from backend.records import HEADERS, Records
from backend.settings import Thresholds, read_settings, write_settings


class RecordsTests(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.path = self.root / "experiment.db"
        self.frame = convert([[4011, 106], [17], list(range(350, 366)), [229, 181, 300]])

    def test_original_table_and_export(self):
        records = Records(self.path)
        records.insert(self.frame)
        with closing(sqlite3.connect(self.path)) as db:
            row = db.execute("SELECT * FROM data").fetchone()
        self.assertEqual(len(row), 23)
        self.assertEqual(row[1:6], (12.03, 2.12, 25.51, 51, 22.9))
        self.assertEqual(row[-1], 30.0)
        text = self.root / "实验 1.txt"
        records.export(text)
        lines = text.read_text(encoding="utf-8").splitlines()
        self.assertEqual(len(lines), 11)
        self.assertEqual(lines[0].split("\t"), HEADERS)
        self.assertEqual(lines[1].split("\t")[:4], ["25.51W", "51Pa", "22.9℃", "35.0℃"])
        self.assertEqual(lines[1].split("\t")[-2:], ["36.5℃", "30.0℃"])
        for _ in range(11):
            records.insert(self.frame)
        records.delete(2)
        self.assertEqual([v["id"] for v in records.list()][:3], [1, 3, 4])
        output = self.root / "实验 2.xlsx"
        records.export(output)
        book = load_workbook(output)
        self.assertEqual((book.active.max_column, book.active.max_row), (20, 12))
        self.assertEqual(book.active["T12"].value, "30.0℃")
        book.close()
        self.assertEqual(Records(self.path).list(), [])

    def test_reject_unknown_table(self):
        with closing(sqlite3.connect(self.path)) as db, db:
            db.execute("CREATE TABLE data (note TEXT)")
            db.execute("INSERT INTO data VALUES ('保留')")
        with self.assertRaises(ValueError):
            Records(self.path)
        with closing(sqlite3.connect(self.path)) as db:
            self.assertEqual(db.execute("SELECT * FROM data").fetchone(), ("保留",))

    def test_config_compatible(self):
        ini = self.root / "config.ini"
        cfg = Thresholds()
        ini.write_text("[Thresholds]\nVoltage=0.15\nPressure=1000\nTemperature=0.4\n"
                       "Timing=100\nnum=800\n", encoding="utf-8")
        self.assertEqual(read_settings(ini), cfg)
        write_settings(ini, cfg)
        self.assertEqual(read_settings(ini), cfg)
        with self.assertRaises(ValueError):
            Thresholds(num=0)
        with self.assertRaises(ValueError):
            Thresholds(temperature=float("nan"))

    def test_cancel_failed_and_successful_save_on_exit(self):
        api = DesktopApi(self.root, get_ports=lambda: [])
        self.addCleanup(api._shutdown)
        self.assertEqual(api.initialize()["ports"], [])
        with self.assertRaises(ValueError):
            api.start("COM3")
        api._store.insert(self.frame)
        destroyed = []
        api._window = SimpleNamespace(create_file_dialog=lambda *a, **kw: None,
                                      destroy=lambda: destroyed.append(True))
        self.assertFalse(api._closing())
        self.assertTrue(api.snapshot(0)["closeRequested"])
        api.cancel_exit()
        self.assertFalse(api.snapshot(0)["closeRequested"])
        api._closing()
        self.assertFalse(api.finish(True))
        self.assertEqual(len(api.records()), 1)
        self.assertEqual(destroyed, [])
        api._window.create_file_dialog = lambda *a, **kw: (str(self.root / "wrong.ini"),)
        api._closing()
        with self.assertRaises(ValueError):
            api.finish(True)
        self.assertEqual(len(api.records()), 1)
        path = self.root / "result.xlsx"
        api._window.create_file_dialog = lambda *a, **kw: (str(path),)
        self.assertTrue(api.snapshot(0)["closeRequested"])
        self.assertTrue(api.finish(True))
        self.assertEqual(api.records(), [])
        self.assertTrue(path.is_file())
        self.assertEqual(destroyed, [True])


if __name__ == "__main__":
    unittest.main()
