from __future__ import annotations
import sqlite3, json, os, shutil, datetime, hashlib
from pathlib import Path
from typing import Any

SCHEMA = """
CREATE TABLE IF NOT EXISTS projects(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  name TEXT UNIQUE NOT NULL,
  created_at TEXT NOT NULL,
  updated_at TEXT NOT NULL,
  root_path TEXT NOT NULL,
  config_json TEXT NOT NULL DEFAULT '{}'
);
CREATE TABLE IF NOT EXISTS records(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  project_id INTEGER NOT NULL,
  row_index INTEGER NOT NULL,
  data_json TEXT NOT NULL,
  UNIQUE(project_id,row_index),
  FOREIGN KEY(project_id) REFERENCES projects(id) ON DELETE CASCADE
);
CREATE TABLE IF NOT EXISTS images(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  project_id INTEGER NOT NULL,
  original_path TEXT NOT NULL,
  stored_path TEXT NOT NULL,
  filename TEXT NOT NULL,
  phash TEXT,
  width INTEGER, height INTEGER, size_bytes INTEGER,
  created_at TEXT NOT NULL,
  FOREIGN KEY(project_id) REFERENCES projects(id) ON DELETE CASCADE
);
CREATE TABLE IF NOT EXISTS matches(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  project_id INTEGER NOT NULL,
  record_row INTEGER NOT NULL,
  image_id INTEGER NOT NULL,
  score REAL DEFAULT 0,
  method TEXT DEFAULT '',
  status TEXT DEFAULT 'matched',
  UNIQUE(project_id,record_row,image_id),
  FOREIGN KEY(project_id) REFERENCES projects(id) ON DELETE CASCADE,
  FOREIGN KEY(image_id) REFERENCES images(id) ON DELETE CASCADE
);
CREATE TABLE IF NOT EXISTS history(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  project_id INTEGER NOT NULL,
  ts TEXT NOT NULL,
  action TEXT NOT NULL,
  detail_json TEXT NOT NULL,
  undo_json TEXT,
  FOREIGN KEY(project_id) REFERENCES projects(id) ON DELETE CASCADE
);
"""

def now() -> str:
    return datetime.datetime.now().isoformat(timespec="seconds")

class DB:
    def __init__(self, db_path: str | Path):
        self.db_path = str(db_path)
        Path(self.db_path).parent.mkdir(parents=True, exist_ok=True)
        self.conn = sqlite3.connect(self.db_path, check_same_thread=False)
        self.conn.row_factory = sqlite3.Row
        self.conn.execute("PRAGMA foreign_keys=ON")
        self.conn.executescript(SCHEMA)
        self.conn.commit()

    def close(self):
        self.conn.close()

    def ex(self, sql: str, args: tuple = ()):
        cur = self.conn.execute(sql, args)
        self.conn.commit()
        return cur

    def q(self, sql: str, args: tuple = ()):
        return self.conn.execute(sql, args).fetchall()

    def q1(self, sql: str, args: tuple = ()):
        return self.conn.execute(sql, args).fetchone()

    # Projects
    def list_projects(self):
        return [dict(r) for r in self.q("SELECT * FROM projects ORDER BY updated_at DESC")]

    def create_project(self, name: str, root_path: str, config: dict | None = None) -> int:
        ts = now()
        cur = self.ex("INSERT INTO projects(name,created_at,updated_at,root_path,config_json) VALUES(?,?,?,?,?)",
                      (name, ts, ts, root_path, json.dumps(config or {})))
        return int(cur.lastrowid)

    def get_project(self, project_id: int):
        r = self.q1("SELECT * FROM projects WHERE id=?", (project_id,))
        return dict(r) if r else None

    def get_project_by_name(self, name: str):
        r = self.q1("SELECT * FROM projects WHERE name=?", (name,))
        return dict(r) if r else None

    def update_project_config(self, project_id: int, config: dict):
        self.ex("UPDATE projects SET config_json=?, updated_at=? WHERE id=?", (json.dumps(config), now(), project_id))

    def touch(self, project_id: int):
        self.ex("UPDATE projects SET updated_at=? WHERE id=?", (now(), project_id))

    # Records
    def upsert_records(self, project_id: int, rows: list[dict]):
        for i, row in enumerate(rows):
            self.ex("""INSERT INTO records(project_id,row_index,data_json) VALUES(?,?,?)
                       ON CONFLICT(project_id,row_index) DO UPDATE SET data_json=excluded.data_json""",
                    (project_id, i, json.dumps(row, ensure_ascii=False)))
        self.touch(project_id)

    def get_records(self, project_id: int) -> list[dict]:
        rs = self.q("SELECT row_index,data_json FROM records WHERE project_id=? ORDER BY row_index", (project_id,))
        return [{"row_index": r["row_index"], **json.loads(r["data_json"])} for r in rs]

    def update_record(self, project_id: int, row_index: int, data: dict):
        self.ex("UPDATE records SET data_json=? WHERE project_id=? AND row_index=?",
                (json.dumps(data, ensure_ascii=False), project_id, row_index))
        self.touch(project_id)

    def clear_records(self, project_id: int):
        self.ex("DELETE FROM records WHERE project_id=?", (project_id,))

    # Images
    def add_image(self, project_id: int, original_path: str, stored_path: str, filename: str,
                  phash: str | None, width: int, height: int, size_bytes: int) -> int:
        cur = self.ex("""INSERT INTO images(project_id,original_path,stored_path,filename,phash,width,height,size_bytes,created_at)
                         VALUES(?,?,?,?,?,?,?,?,?)""",
                      (project_id, original_path, stored_path, filename, phash, width, height, size_bytes, now()))
        self.touch(project_id)
        return int(cur.lastrowid)

    def get_images(self, project_id: int) -> list[dict]:
        return [dict(r) for r in self.q("SELECT * FROM images WHERE project_id=? ORDER BY id", (project_id,))]

    def get_image(self, image_id: int):
        r = self.q1("SELECT * FROM images WHERE id=?", (image_id,))
        return dict(r) if r else None

    # Matches
    def set_match(self, project_id: int, record_row: int, image_id: int, score: float, method: str, status: str = "matched"):
        self.ex("""INSERT INTO matches(project_id,record_row,image_id,score,method,status) VALUES(?,?,?,?,?,?)
                   ON CONFLICT(project_id,record_row,image_id) DO UPDATE SET score=excluded.score,method=excluded.method,status=excluded.status""",
                (project_id, record_row, image_id, score, method, status))
        self.touch(project_id)

    def clear_matches(self, project_id: int):
        self.ex("DELETE FROM matches WHERE project_id=?", (project_id,))

    def get_matches(self, project_id: int) -> list[dict]:
        return [dict(r) for r in self.q("SELECT * FROM matches WHERE project_id=? ORDER BY record_row, score DESC", (project_id,))]

    def get_matches_for_row(self, project_id: int, row_index: int) -> list[dict]:
        return [dict(r) for r in self.q("""SELECT m.*, i.stored_path, i.filename, i.original_path FROM matches m
                                          JOIN images i ON i.id=m.image_id
                                          WHERE m.project_id=? AND m.record_row=? ORDER BY m.score DESC""", (project_id, row_index))]

    def delete_match(self, project_id: int, record_row: int, image_id: int):
        self.ex("DELETE FROM matches WHERE project_id=? AND record_row=? AND image_id=?", (project_id, record_row, image_id))

    # History
    def add_history(self, project_id: int, action: str, detail: dict, undo: dict | None = None):
        self.ex("INSERT INTO history(project_id,ts,action,detail_json,undo_json) VALUES(?,?,?,?,?)",
                (project_id, now(), action, json.dumps(detail, ensure_ascii=False), json.dumps(undo, ensure_ascii=False) if undo else None))

    def get_history(self, project_id: int, limit: int = 50) -> list[dict]:
        return [dict(r) for r in self.q("SELECT * FROM history WHERE project_id=? ORDER BY id DESC LIMIT ?", (project_id, limit))]

    def pop_last_undo(self, project_id: int):
        r = self.q1("SELECT * FROM history WHERE project_id=? AND undo_json IS NOT NULL ORDER BY id DESC LIMIT 1", (project_id,))
        if not r: return None
        self.ex("UPDATE history SET undo_json=NULL WHERE id=?", (r["id"],))
        d = dict(r)
        d["undo_json"] = json.loads(d["undo_json"]) if d["undo_json"] else None
        return d
