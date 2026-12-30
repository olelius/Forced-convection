"""本次实验临时记录和旧版 20 列导出格式。不保存连续波形或额外的实验档案。"""

import sqlite3
from contextlib import closing, contextmanager
from pathlib import Path
from tempfile import NamedTemporaryFile

from .measurements import CHANNEL_COUNT, Frame

CHANNELS = [f"temperature{i}" for i in range(1, CHANNEL_COUNT + 1)]
COLUMNS = ["voltage", "current", "power", "pressure", "inlet_temp", *CHANNELS, "cylinder_temp"]
HEADERS = ["功率", "风压", "来流", *[f"通道{i}" for i in range(1, CHANNEL_COUNT + 1)], "圆柱"]


class Records:
    """保持原数据表。每次调用独享短连接，避免跨 pywebview 线程传递 sqlite 游标。"""

    def __init__(self, path: Path):
        self.path = path
        with self._transaction() as db:
            fields = ", ".join(name + (" INTEGER" if name == "pressure" else " FLOAT")
                               for name in COLUMNS)
            db.execute(f"CREATE TABLE IF NOT EXISTS data (id INTEGER PRIMARY KEY, {fields})")
            seen = [r[1] for r in db.execute("PRAGMA table_info(data)")]
            if seen == ["id", *COLUMNS[:-1]]:
                db.execute("ALTER TABLE data ADD COLUMN cylinder_temp FLOAT")
            elif seen != ["id", *COLUMNS]:
                raise ValueError("experiment.db 中的 data 表不是试验台格式，未清空")
            db.execute("DELETE FROM data")

    @contextmanager
    def _transaction(self):
        with closing(sqlite3.connect(self.path, timeout=3)) as db, db:
            yield db

    def insert(self, frame: Frame):
        """用主界面显示精度写入与 V1 相同的 22 项；室温只显示，不入表。"""
        f = frame.display()
        values = [float(f["voltage"]), float(f["current"]), float(f["power"]),
                  frame.pressure, frame.inlet, *frame.temperatures, frame.cylinder]
        placeholders = ", ".join("?" for _ in values)
        with self._transaction() as db:
            db.execute(f"INSERT INTO data ({', '.join(COLUMNS)}) VALUES ({placeholders})", values)

    def clear(self):
        """清空本次记录，不影响采样进度和历史窗口。"""
        with self._transaction() as db:
            db.execute("DELETE FROM data")

    def delete(self, row_id: int):
        """按真实主键删除。显示行号按排序重排，不改写其他行的主键。"""
        with self._transaction() as db:
            result = db.execute("DELETE FROM data WHERE id = ?", (row_id,))
            if not result.rowcount:
                raise ValueError("记录不存在，请刷新列表")

    def list(self) -> list[dict]:
        """按采集顺序返回表格单元格；功率、风压、来流、16 路温度、圆柱。"""
        with self._transaction() as db:
            rows = db.execute(f"SELECT id, {', '.join(COLUMNS[2:])} FROM data ORDER BY id")
            return [{"id": row[0], "cells": [f"{row[1]:.2f}W", f"{row[2]:.0f}Pa",
                     *[f"{v:.1f}℃" for v in row[3:]]]} for row in rows]

    def export(self, target: Path) -> None:
        """按 V1 单位和列序保存。至少保留十行模板，超出十组不截断。"""
        suffix = target.suffix.lower()
        if suffix not in (".xlsx", ".txt"):
            raise ValueError("文件名应以 .xlsx 或 .txt 结尾")
        data = [row["cells"] for row in self.list()]
        with NamedTemporaryFile(suffix=suffix, dir=target.parent, delete=False) as tmp:
            output = Path(tmp.name)
        try:
            if suffix == ".xlsx":
                from openpyxl import Workbook

                book = Workbook()
                try:
                    sheet = book.active
                    sheet.append(HEADERS)
                    for row in data:
                        sheet.append(row)
                    book.save(output)
                finally:
                    book.close()
            else:
                with output.open("w", encoding="utf-8") as stream:
                    for row in [HEADERS, *data]:
                        stream.write("\t".join(row) + "\n")
                    for _ in range(max(0, 10 - len(data))):
                        stream.write("\t" * (len(HEADERS) - 1) + "\n")
            output.replace(target)
        finally:
            output.unlink(missing_ok=True)
