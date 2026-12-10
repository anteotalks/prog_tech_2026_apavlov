import sqlite3

import info
from vseved import Vseved


INTEGER_COLUMNS = {"size", "width", "height", "frames", "pages", "slides",
                   "sheets", "words", "paragraphs", "lines", "chars", "links",
                   "images", "headings", "audio_channels", "sample_rate",
                   "encrypted", "has_alpha", "has_audio"}
REAL_COLUMNS = {"duration", "fps", "bitrate", "dpi_x", "dpi_y",
                "page_width", "page_height"}


class Letopisec:
    def __init__(self, db_path="sp.sqlite3"):
        self.con = sqlite3.connect(db_path)
        self.cur = self.con.cursor()
        self.columns = self._collect_columns()

    def _collect_columns(self):
        # Общие поля плюс объединение всех .attr из функций info.py
        columns = ["id", "path", "name", "ext", "category", "size",
                   "mtime", "ctime", "mime", "error"]

        for name in dir(info):
            if not name.startswith("get_"):
                continue
            for col in getattr(getattr(info, name), "attr", []):
                if col not in columns:
                    columns.append(col)

        return columns

    def _sql_type(self, column):
        if column == "id":
            return "INTEGER PRIMARY KEY AUTOINCREMENT"
        if column == "path":
            return "TEXT NOT NULL UNIQUE"
        if column in INTEGER_COLUMNS:
            return "INTEGER"
        if column in REAL_COLUMNS:
            return "REAL"
        return "TEXT"

    def init_db(self):
        # Таблица создаётся один раз; если набор колонок изменился, пересоздаём её
        existing = [row[1] for row in self.cur.execute("PRAGMA table_info(letopisec)")]
        if existing and existing != self.columns:
            self.cur.execute("DROP TABLE letopisec")

        defs = ", ".join(f'"{c}" {self._sql_type(c)}' for c in self.columns if c != "id")
        self.cur.execute(
            f"CREATE TABLE IF NOT EXISTS letopisec "
            f"(id INTEGER PRIMARY KEY AUTOINCREMENT, {defs})"
        )
        self.con.commit()

    def collect(self, directory):
        # Обходим папку и собираем полный словарь метаданных по каждому файлу
        for path in Vseved().provedi(directory):
            info_dict = info.get_default(path)
            func_name = f"get_{info_dict['ext']}".lower()
            func = getattr(info, func_name, info.get_unknown)

            try:
                info_dict.update(func(path) or {})
            except Exception as exc:
                # Битый файл не должен ронять весь прогон
                info_dict["error"] = f"{type(exc).__name__}: {exc}"

            yield info_dict

    def save(self, records):
        # Полностью перезаписываем летопись в одной транзакции
        columns = [c for c in self.columns if c != "id"]
        quoted = ", ".join(f'"{c}"' for c in columns)
        placeholders = ", ".join("?" for _ in columns)
        rows = [tuple(r.get(c) for c in columns) for r in records]

        with self.con:
            self.cur.execute("DELETE FROM letopisec")
            # Сбрасываем счётчик id, чтобы нумерация начиналась с 1 при каждом запуске
            self.cur.execute("DELETE FROM sqlite_sequence WHERE name = 'letopisec'")
            self.cur.executemany(
                f"INSERT OR REPLACE INTO letopisec ({quoted}) VALUES ({placeholders})",
                rows,
            )

    def fetch_all(self):
        self.cur.execute("SELECT * FROM letopisec")
        names = [d[0] for d in self.cur.description]
        return [dict(zip(names, row)) for row in self.cur.fetchall()]

    def close(self):
        self.con.close()
