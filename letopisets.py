import logging
import sqlite3
from contextlib import closing
from os.path import abspath

import info


CREATE_TABLE = """
CREATE TABLE letopis (
    path TEXT PRIMARY KEY NOT NULL,
    ext TEXT,
    size INTEGER NOT NULL,
    mtime TEXT NOT NULL,
    ctime TEXT NOT NULL,

    title TEXT,
    author TEXT,
    subject TEXT,
    keywords TEXT,
    description TEXT,
    created TEXT,
    modified TEXT,
    last_modified_by TEXT,

    width INTEGER,
    height INTEGER,
    format TEXT,
    color_mode TEXT,
    frames INTEGER,
    duration_seconds REAL,
    dpi_x REAL,
    dpi_y REAL,
    camera_make TEXT,
    camera_model TEXT,
    orientation INTEGER,
    taken_at TEXT,

    video_codec TEXT,
    fps REAL,
    bit_rate INTEGER,
    audio_codec TEXT,
    audio_channels INTEGER,
    sample_rate INTEGER,

    encoding TEXT,
    characters INTEGER,
    words INTEGER,
    lines INTEGER,
    paragraphs INTEGER,
    tables INTEGER,
    sheets INTEGER,
    sheet_names TEXT,
    slides INTEGER,
    pages INTEGER,
    pdf_version TEXT,
    encrypted INTEGER,
    producer TEXT,
    language TEXT,
    links INTEGER,
    images INTEGER
)
"""


class Letopisets:
    def __init__(self, database):
        self.database = abspath(database)

    def collect(self, path):
        data = info.get_default(path)
        reader = info.READERS.get(data["ext"])
        if reader is None:
            return data
        try:
            extra = reader(path)
        except Exception as exc:
            # У библиотек разные исключения для повреждённых файлов.
            logging.warning("Не удалось прочитать метаданные %s: %s", path, exc)
            return data

        for key, value in extra.items():
            if isinstance(value, str):
                value = value.strip() or None
            data[key] = value
        return data

    def rebuild(self, files):
        excluded = {self.database + suffix for suffix in ("", "-journal", "-wal", "-shm")}
        with closing(sqlite3.connect(self.database)) as db, db:
            # Включаем в транзакцию и замену схемы из предыдущей версии.
            db.execute("BEGIN")
            db.execute("DROP TABLE IF EXISTS letopis")
            db.execute(CREATE_TABLE)
            for path in files:
                path = abspath(path)
                if path in excluded:
                    continue
                try:
                    data = self.collect(path)
                except OSError as exc:
                    logging.warning("Файл недоступен %s: %s", path, exc)
                    continue

                columns = ", ".join(data)
                params = ", ".join("?" for _ in data)
                db.execute(
                    f"INSERT INTO letopis ({columns}) VALUES ({params}) "
                    "ON CONFLICT(path) DO NOTHING",
                    tuple(data.values()),
                )
            return db.execute("SELECT COUNT(*) FROM letopis").fetchone()[0]
