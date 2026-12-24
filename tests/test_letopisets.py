import sqlite3
import unittest
from contextlib import closing
from pathlib import Path
from tempfile import TemporaryDirectory

from letopisets import Letopisets
from vseved import Vseved


class LetopisetsTest(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.database = self.root / "sp.sqlite3"
        self.writer = Letopisets(self.database)

    def rows(self):
        with closing(sqlite3.connect(self.database)) as db:
            db.row_factory = sqlite3.Row
            return db.execute("SELECT * FROM letopis").fetchall()

    def test_rebuild(self):
        path = self.root / "O'Brien.TXT"
        path.write_text("первый запуск", encoding="utf-8")
        other = self.root / "nested"
        other.mkdir()
        copy = other / path.name
        copy.touch()
        self.assertEqual(self.writer.rebuild([path, path, copy]), 2)

        copy.unlink()
        path.write_text("теперь три слова", encoding="utf-8")
        self.writer.rebuild(Vseved().provedi(self.root))
        row, = self.rows()
        self.assertEqual(row["path"], str(path))
        self.assertEqual(row["ext"], "txt")
        self.assertEqual(row["size"], path.stat().st_size)
        self.assertEqual(row["words"], 3)
        self.assertIsNone(row["width"])
        self.assertIsNone(row["pages"])

        self.writer.rebuild([])
        self.assertEqual(self.rows(), [])

    def test_bad_image_and_unknown_file(self):
        bad = self.root / "bad.jpg"
        bad.write_bytes(b"bad")
        unknown = self.root / "README"
        unknown.touch()
        with self.assertLogs(level="WARNING"):
            self.writer.rebuild([bad, unknown])
        rows = {r["ext"]: r for r in self.rows()}
        self.assertEqual(rows["jpg"]["size"], 3)
        self.assertIsNone(rows["jpg"]["width"])
        self.assertEqual(rows[None]["size"], 0)

    def test_failed_walk_keeps_previous_table(self):
        path = self.root / "file.txt"
        path.touch()
        self.writer.rebuild([path])
        with self.assertRaises(FileNotFoundError):
            self.writer.rebuild(Vseved().provedi(self.root / "missing"))
        row, = self.rows()
        self.assertEqual(row["words"], 0)
