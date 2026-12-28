"""Publish a converted XLSX to an existing Feishu spreadsheet using the user's lark-cli."""
from datetime import datetime
from hashlib import sha256
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import tempfile
import time
from urllib.parse import urlsplit
from uuid import uuid4

from openpyxl import load_workbook

from feishu_workbook import contents, read_pages


def locate_cli():
    # Do not pass workbook data or user-supplied arguments through cmd.exe.
    if os.name == "nt":
        npm = Path(os.environ.get("APPDATA", Path.home() / "AppData/Roaming")) / "npm"
        shim = shutil.which("lark-cli.cmd")
        for root in ([Path(shim).parent] if shim else []) + [npm]:
            native = root / "node_modules/@larksuite/cli/bin/lark-cli.exe"
            if native.is_file():
                return str(native)
    path = shutil.which("lark-cli.exe" if os.name == "nt" else "lark-cli")
    if not path:
        raise RuntimeError("未找到 lark-cli，请安装 @larksuite/cli 并完成 lark-cli auth login")
    return path


def call(*args, payload=None, cwd=None):
    raw = json.dumps(payload, ensure_ascii=False).encode() if payload is not None else b""
    try:
        proc = subprocess.run([locate_cli(), *args, "--as", "user", "--format", "json"],
                              input=raw, capture_output=True, cwd=cwd, timeout=180,
                              creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    except subprocess.TimeoutExpired:
        raise RuntimeError(f"{args[1]} 超时，云端状态未知，请检查后再操作") from None
    try:
        result = json.loads(proc.stdout or proc.stderr)
    except ValueError:
        raise RuntimeError(f"{args[1]} 未返回 JSON，请检查 lark-cli 版本和登录状态") from None
    if proc.returncode or result.get("ok") is False or result.get("code", 0) != 0:
        error = result.get("error") or result
        msg = (error.get("message") or error.get("msg")) if isinstance(error, dict) else error
        raise RuntimeError(f"{args[1]} 失败：{str(msg or '请检查登录及飞书权限')[:400]}")
    return result["data"]


def resolve(url):
    parts = urlsplit(url.strip())
    match = re.fullmatch(r"/(wiki|sheets)/([A-Za-z0-9]+)/?", parts.path)
    if (parts.scheme != "https" or not re.fullmatch(r"(?:[\w-]+\.)*(?:feishu\.cn|larksuite\.com)",
                                                   parts.netloc, re.ASCII | re.I) or not match):
        raise ValueError("请粘贴完整的飞书知识库 /wiki/ 或电子表格 /sheets/ HTTPS 链接")
    kind, token = match.groups()
    if kind == "wiki":
        node = call("wiki", "spaces", "get_node", "--token", token)["node"]
        if node["obj_type"] != "sheet":
            raise ValueError(f"目标是 {node['obj_type']}，只能替换飞书电子表格（sheet）")
        token = node["obj_token"]
    if not re.fullmatch("[a-zA-Z0-9]+", token):
        raise ValueError("无效的飞书表格标识")
    return token


def operation(name, **params):
    return {"shortcut": "+" + name, "input": params}


def sheet_ids(info):
    return [(s["sheet_id"], s["sheet_name"]) for s in info["sheets"]]


def style_batches(pages, names, limit=800):
    """Bound each styles-put invocation, including a single merge-heavy sheet."""
    batch, used = [], 0
    for page, name in zip(pages, names, strict=True):
        item = None
        for field, value in page.styles.items():
            for entry in (value if isinstance(value, list) else [value]):
                if used == limit:
                    yield batch
                    batch, used, item = [], 0, None
                if item is None:
                    item = {"name": name}
                    batch.append(item)
                if isinstance(value, list):
                    item.setdefault(field, []).append(entry)
                else:
                    item[field] = entry
                used += 1
    if batch:
        yield batch


def fingerprint(ws):
    # Compare old tabs from two independent exports, ignoring XLSX package metadata.
    styles = {}
    cells = {}
    for c in ws._cells.values():
        if c.has_style:
            if c.style_id not in styles:
                styles[c.style_id] = (str(c.font), str(c.fill), str(c.border), str(c.alignment), c.number_format)
            cells[c.coordinate] = styles[c.style_id]
    return (contents(ws), sorted(map(str, ws.merged_cells.ranges)), ws.freeze_panes,
            sorted((im.anchor._from.col, im.anchor._from.row, sha256(im._data()).digest())
                   for im in ws._images), cells)


def inspect_target(url):
    token = resolve(url)
    info = call("sheets", "+workbook-info", "--spreadsheet-token", token)
    if info["token"] != token or type(info["revision"]) is not int:
        raise ValueError("无法核对目标工作簿或版本")
    for action in ("edit", "export"):
        auth = call("drive", "permission.members", "auth", "--type", "sheet",
                    "--token", token, "--action", action)
        if auth.get("auth_result") is not True:
            raise PermissionError("需要飞书表格的编辑和导出权限")
    return info


class Publication:
    def __init__(self, source, url):
        self.source = Path(source).resolve()
        if self.source.suffix.lower() != ".xlsx":
            raise ValueError("请选择转换完成的 .xlsx 工作簿")
        data = self.source.read_bytes()
        self.digest = sha256(data).hexdigest()
        self.pages = read_pages(data)
        self.url = url.strip()
        self.original = inspect_target(self.url)
        self.token = self.original["token"]
        if not self.original["sheets"] or any(s["resource_type"] != "sheet" for s in self.original["sheets"]):
            raise ValueError("目标含特殊类型页签，无法安全替换")
        if any(name.startswith("_mdxlsx_") for _, name in sheet_ids(self.original)):
            raise ValueError("发现未完成的 _mdxlsx_ 临时页，请在飞书中核对并处理后再发布")
        if len(self.pages) + len(self.original["sheets"]) > 100:
            raise ValueError("新旧页签合计超过 100，无法在同一工作簿中暂存")
        self.prefix = "_mdxlsx_" + uuid4().hex[:10]
        self.names = [f"{self.prefix}_{i}" for i in range(len(self.pages))]

    def sheets(self, cmd, *args, **kwargs):
        return call("sheets", "+" + cmd, "--spreadsheet-token", self.token, *args, **kwargs)

    def info(self):
        info = self.sheets("workbook-info")
        if info["token"] != self.token or type(info["revision"]) is not int:
            raise ValueError("无法核对目标工作簿或版本")
        return info

    def preview(self):
        info = self.original
        return dict(ok=True, applied=False, source=str(self.source), sha256=self.digest,
                    url=self.url, title=info["title"], revision=info["revision"],
                    old_sheets=[name for _, name in sheet_ids(info)],
                    new_sheets=[p.title for p in self.pages],
                    cells=sum(len(p.values) for p in self.pages),
                    merges=sum(len(p.styles.get("cell_merges", [])) for p in self.pages),
                    images=sum(len(p.pictures) for p in self.pages),
                    warning="替换整本表格（包括隐藏页），保留文档链接。旧页签 ID、评论和引用可能失效。")

    def batch(self, ops, preview=False):
        flags = ("--dry-run",) if preview else ("--yes",)
        result = self.sheets("batch-update", "--operations", "-", *flags, payload=ops)
        if result.get("failed_count") or result.get("success") is False:
            raise RuntimeError("飞书批量操作未全部成功，请核对表格当前状态")

    def export(self, path, expected, progress=lambda _: None):
        # Retry only the read, never the surrounding publication or any writes.
        for delay in (5, 15, 30, 60, None):
            try:
                self.sheets("workbook-export", "--output-path", "./" + path.name, cwd=path.parent)
                break
            except RuntimeError as exc:
                if path.exists() or not re.search(r"too many requests?|rate[ _-]?limit|\b429\b|限流", str(exc), re.I):
                    raise
                if delay is None:
                    raise RuntimeError("飞书导出持续限流，已重试 4 次。请稍后核对云端状态。") from exc
                progress(f"飞书导出限流，{delay} 秒后重试…")
                time.sleep(delay)
        if not path.is_file():
            raise RuntimeError("未取得飞书导出的 XLSX 文件")
        wb = load_workbook(path)
        if wb.sheetnames != [name for _, name in expected]:
            raise ValueError("云端导出页签与预期不一致")
        return wb

    def stage(self):
        create = [operation("sheet-create", title=name, row_count=max(200, page.rows),
                            col_count=max(20, page.cols))
                  for name, page in zip(self.names, self.pages)]
        self.batch(create, preview=True)
        self.batch(create)
        current = sheet_ids(self.info())
        old = sheet_ids(self.original)
        new = current[len(old):]
        if current[:len(old)] != old or [name for _, name in new] != self.names:
            raise ValueError("创建临时页后，飞书页签顺序或名称异常")
        return new

    def plan_styles(self):
        plans = []
        for layouts in style_batches(self.pages, self.names):
            payload = {"styles": layouts}
            plan = self.sheets("styles-put", "--styles", "-", "--dry-run", payload=payload)
            plans.append((payload, len(plan["api"])))
        return plans

    def populate(self, new, folder, progress, plans):
        writes, grid = [], []
        for page, (sid, _) in zip(self.pages, new):
            writes.extend(page.writes(sid))
            if page.hide_grid:
                grid.append(operation("sheet-hide-gridline", sheet_id=sid))
        progress("写入单元格和样式…")
        # Each write request advances the revision once. styles-put can split a layout
        # into several API requests, so ask the installed CLI for its actual plan.
        changes = 0
        for offset in range(0, len(writes), 5):
            self.sheets("cells-set", "--writes", "-", payload=writes[offset:offset + 5])
            changes += 1
        for index, (payload, count) in enumerate(plans, 1):
            progress(f"写入样式和合并区域 · {index}/{len(plans)}")
            self.sheets("styles-put", "--styles", "-", payload=payload)
            changes += count
        if grid:
            self.batch(grid)
            changes += 1
        for page, (sid, _) in zip(self.pages, new):
            for pic in page.pictures:
                progress(f"上传图片 · {page.title}")
                path = folder / f"image-{uuid4().hex}.{pic.extension}"
                path.write_bytes(pic.data)
                self.sheets("float-image-create", "--sheet-id", sid, "--image", "./" + path.name,
                            "--image-name", path.name, "--position-col", pic.col, "--position-row", str(pic.row),
                            "--size-width", str(pic.width), "--size-height", str(pic.height), cwd=folder)
                changes += 1
        return changes

    def switch(self, old, new, revision):
        # No old sheet is deleted until all staged contents were read back successfully.
        ops = [operation("sheet-rename", sheet_id=sid, title=f"{self.prefix}_old{i}")
               for i, (sid, _) in enumerate(old)]
        ops.extend(operation("sheet-rename", sheet_id=sid, title=p.title)
                   for (sid, _), p in zip(new, self.pages))
        ops.extend(operation("sheet-delete", sheet_id=sid) for sid, _ in old)
        self.batch(ops, preview=True)
        if resolve(self.url) != self.token or self.sheets("revision-get")["revision"] != revision:
            raise ValueError("校验期间目标或版本发生变化，已停止切换")
        self.batch(ops)
        final = self.info()
        if sheet_ids(final) != [(sid, p.title) for (sid, _), p in zip(new, self.pages)]:
            raise ValueError("切换后页签校验失败，请核对飞书版本历史")
        return final

    def publish(self, backup_dir=None, progress=lambda _: None):
        if self.digest != sha256(self.source.read_bytes()).hexdigest() or resolve(self.url) != self.token:
            raise ValueError("预检后源文件或目标发生变化，请重新预检")
        progress("预检样式和合并区域…")
        plans = self.plan_styles()
        root = Path(backup_dir).resolve() if backup_dir else self.source.parent / "飞书备份"
        root.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
        backup = root / f"{self.source.stem}-{stamp}-{self.prefix[-6:]}.xlsx"
        old = sheet_ids(self.original)
        progress("备份飞书原表…")
        before = self.export(backup, old, progress)
        if self.info()["revision"] != self.original["revision"]:
            raise ValueError("预检后飞书表格已修改，请重新预检")
        step = "暂存"
        try:
            with tempfile.TemporaryDirectory(prefix="mdxlsx-") as tmp:
                progress("创建临时页…")
                new = self.stage()
                changes = self.populate(new, Path(tmp), progress, plans)
                progress("回读校验内容、合并区域和图片…")
                staged = self.info()
                if (sheet_ids(staged) != old + new or
                        staged["revision"] != self.original["revision"] + 1 + changes):
                    raise ValueError("暂存期间页签或版本变化与预期不符，可能有其他人同时编辑")
                check = self.export(Path(tmp) / "check.xlsx", old + new, progress)
                for _, name in old:
                    if fingerprint(before[name]) != fingerprint(check[name]):
                        raise ValueError(f"暂存期间原表发生变化：{name}")
                for page, (_, name) in zip(self.pages, new):
                    page.verify(check[name])
                if self.digest != sha256(self.source.read_bytes()).hexdigest():
                    raise ValueError("暂存期间本地工作簿已修改")
                step = "切换"
                progress("切换并核对正式页签…")
                final = self.switch(old, new, staged["revision"])
                step = "切换后复核"
                result = self.export(Path(tmp) / "final.xlsx", sheet_ids(final), progress)
                for page in self.pages:
                    page.verify(result[page.title])
        except Exception as exc:
            status = "尚未切换原页签" if step == "暂存" else "请核对云端页签和版本历史"
            raise RuntimeError(f"{step}失败，{status}。{exc}\n临时页前缀：{self.prefix}\n备份：{backup}") from exc
        return dict(self.preview(), applied=True, backup=str(backup), final_revision=final["revision"])
