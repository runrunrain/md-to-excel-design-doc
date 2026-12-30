"""Desktop queue and verified conversion results."""
from collections import Counter
from dataclasses import asdict, dataclass, replace
import json
from pathlib import Path
from tempfile import NamedTemporaryFile

from bindings import digest, key
from converter import convert, inspect_source, output_path
from image_assets import inspect_image
from release_manager import VERSION


def fingerprint(source):
    before = digest(source)
    spec, _ = inspect_source(source)
    images = [inspect_image(block, spec["_source_dir"])["sha256"]
              for sheet in spec["sheets"] for block in sheet["blocks"]
              if block["type"] == "image"]
    if digest(source) != before:
        raise ValueError("检查期间原稿已变化，请重试")
    return ":".join([VERSION, before, *images])


@dataclass
class Item:
    state: str = "待转换"
    detail: str = ""
    output: Path | None = None
    checksum: str = ""
    manuscript: str = ""
    published: str = ""
    warnings: str = ""
    review_target: str = ""


def save_queue(file, entries, folder):
    records = {}
    for path, item in entries.items():
        data = asdict(item)
        del data["state"], data["detail"]
        records[path] = data
    payload = json.dumps(dict(folder=folder, records=records), default=str, ensure_ascii=False)
    file.parent.mkdir(parents=True, exist_ok=True)
    with NamedTemporaryFile(dir=file.parent, delete=False) as stream:
        tmp = Path(stream.name)
    try:
        tmp.write_text(payload, encoding="utf-8")
        tmp.replace(file)
    finally:
        tmp.unlink(missing_ok=True)


def load_queue(file):
    if not file.exists():
        return "", {}
    data = json.loads(file.read_text(encoding="utf-8"))
    entries = {}
    for path, fields in data["records"].items():
        if not Path(path).is_absolute() or Path(path).suffix.lower() not in (".md", ".markdown"):
            raise ValueError("队列中的文档路径无效")
        if fields["output"]:
            output = Path(fields["output"])
            if output.suffix.lower() != ".xlsx" or not output.is_absolute():
                raise ValueError("工作簿路径无效")
            fields["output"] = output
        item = Item(**fields)
        if item.output:
            item.state = "待检查"
            item.detail = f"{path}\n{item.output}\n{item.warnings}"
        entries[path] = item
    return data["folder"], entries


def conflicts(paths, folder):
    targets = {p: key(output_path(p, folder)) for p in paths}
    counts = Counter(targets.values())
    return {p for p, target in targets.items() if counts[target] > 1}


def update(path, folder, old, incremental):
    target = output_path(path, folder)
    signature = fingerprint(path)
    if incremental and target.exists():
        if old.output != target or digest(target) != old.checksum:
            raise ValueError("已有工作簿来源未知或已被修改。请先备份，再用“开始转换”覆盖，或另选目录。")
        if signature == old.manuscript:
            return replace(old, state="未变化", detail=f"{target}\n{old.warnings}")
    output, warnings = convert(path, folder)
    if fingerprint(path) != signature:
        raise ValueError("转换期间原稿或图片已变化，请重新转换")
    return Item("已完成", "\n".join([str(output), *warnings]), output, digest(output),
                signature, warnings="\n".join(warnings), review_target=old.review_target)
