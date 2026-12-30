"""Per-user MD-to-Feishu bindings and desktop batch publication."""
from contextlib import closing
from dataclasses import dataclass
from hashlib import sha256
from pathlib import Path
from typing import Callable
import os
import sqlite3

from feishu import Publication, inspect_target


@dataclass(frozen=True)
class Binding:
    path: str
    url: str
    token: str
    title: str

    @classmethod
    def check(cls, path, url):
        path = Path(path).resolve()
        if path.suffix.lower() not in (".md", ".markdown") or not path.is_file():
            raise ValueError("原文档不存在，请重新添加 Markdown 文件")
        target = inspect_target(url.strip())
        return cls(str(path), url.strip(), target["token"], target["title"])


def key(path):
    return os.path.normcase(str(Path(path).resolve()))


class BindingStore:
    def __init__(self, path):
        self.path = path

    def connect(self):
        self.path.parent.mkdir(parents=True, exist_ok=True)
        db = sqlite3.connect(self.path)
        db.execute("""CREATE TABLE IF NOT EXISTS bindings(
            id TEXT PRIMARY KEY, path TEXT, url TEXT, token TEXT UNIQUE, title TEXT)""")
        return db

    def all(self):
        if not self.path.exists():
            return {}
        with closing(self.connect()) as db:
            return {row[0]: Binding(*row[1:]) for row in db.execute(
                "SELECT id,path,url,token,title FROM bindings ORDER BY path")}

    def save(self, binding):
        with closing(self.connect()) as db, db:
            try:
                db.execute("""INSERT INTO bindings VALUES(?,?,?,?,?)
                    ON CONFLICT(id) DO UPDATE SET path=excluded.path, url=excluded.url,
                    token=excluded.token, title=excluded.title""",
                    (key(binding.path), binding.path, binding.url, binding.token, binding.title))
            except sqlite3.IntegrityError:
                other = db.execute("SELECT path FROM bindings WHERE token=?", (binding.token,)).fetchone()
                raise ValueError(f"该飞书表格已绑定到 {other[0]}，请先解绑。") from None

    def remove(self, path):
        with closing(self.connect()) as db, db:
            db.execute("DELETE FROM bindings WHERE id=?", (key(path),))


def digest(path):
    return sha256(Path(path).read_bytes()).hexdigest()


@dataclass
class SyncJob:
    binding: Binding
    output: Path
    checksum: str
    manuscript: str
    check_source: Callable[[str], str] = digest
    warnings: str = ""

    def validate(self, store):
        if store.all().get(key(self.binding.path)) != self.binding:
            raise ValueError("绑定已变化，请重新选择")
        if self.check_source(self.binding.path) != self.manuscript or digest(self.output) != self.checksum:
            raise ValueError("原稿、图片或输出文件已变化，请重新转换后同步")

    def run(self, store, progress):
        self.validate(store)
        task = Publication(self.output, self.binding.url)
        if task.token != self.binding.token or task.digest != self.checksum:
            raise ValueError("链接指向或工作簿已变化，已停止同步")
        self.validate(store)
        return task.publish(progress=progress)


def sync_batch(store, jobs, notify):
    """Sequential writes. Each failure is reported without replaying earlier jobs."""
    destinations = [job.binding.token for job in jobs]
    outputs = [key(job.output) for job in jobs]
    for job, destination, output in zip(jobs, destinations, outputs):
        try:
            if destinations.count(destination) > 1 or outputs.count(output) > 1:
                raise ValueError("所选文档的输出路径或飞书目标重复，请分开转换并核对绑定")
            result = job.run(store, lambda msg: notify(job, "同步中", msg))
            detail = f"已同步至《{result['title']}》 · 版本 {result['final_revision']}\n备份：{result['backup']}"
        except Exception as exc:
            notify(job, "同步失败", str(exc))
        else:
            notify(job, "已同步", detail)
