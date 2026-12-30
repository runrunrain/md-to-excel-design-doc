"""Desktop queue and verified conversion results."""
from collections import Counter
from dataclasses import asdict, dataclass, replace
import json
from pathlib import Path
from tempfile import NamedTemporaryFile

from bindings import digest, key
from converter import convert, inspect_source, output_path
from image_assets import image_path, inspect_image
from local_batch import dispatch
from release_manager import VERSION


def snapshot(source):
    before = digest(source)
    spec, _ = inspect_source(source)
    blocks = [block
              for sheet in spec["sheets"] for block in sheet["blocks"]
              if block["type"] == "image"]
    images = [inspect_image(block, spec["_source_dir"])["sha256"] for block in blocks]
    if digest(source) != before:
        raise ValueError("检查期间原稿已变化，请重试")
    return ":".join([VERSION, before, *images]), [block["path"] for block in blocks]


def fingerprint(source):
    return snapshot(source)[0]


def matches(source, signature, references):
    # The exact MD bytes and converter version determine the image list.
    fields = signature.split(":")
    if len(fields) != 2 + len(references) or fields[:2] != [VERSION, digest(source)]:
        return False
    folder = Path(source).resolve().parent
    for ref, expected in zip(references, fields[2:]):
        if digest(image_path({"path": ref}, folder)) != expected:
            return False
    return digest(source) == fields[1]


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
    references: list[str] | None = None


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


def cached(path, folder, old, incremental):
    target = output_path(path, folder)
    if target.exists():
        if old.output != target or digest(target) != old.checksum:
            if incremental:
                raise ValueError("已有工作簿来源未知或已被修改。请先备份，再用“转换选中”覆盖，或另选目录。")
        elif old.references is not None and matches(path, old.manuscript, old.references):
            return replace(old, state="未变化", detail=f"{target}\n{old.warnings}")
    return None


def generate(path, folder, old, incremental):
    signature, references = snapshot(path)
    target = output_path(path, folder)

    def verify():
        if not matches(path, signature, references):
            raise ValueError("转换期间原稿或图片已变化，请重新转换")
        if incremental and target.exists() and (target != old.output or digest(target) != old.checksum):
            raise ValueError("转换期间工作簿发生变化，已保留原文件")

    output, warnings = convert(path, folder, before_replace=verify)
    return Item("已完成", "\n".join([str(output), *warnings]), output, digest(output),
                signature, warnings="\n".join(warnings), review_target=old.review_target,
                references=references)


def update(path, folder, old, incremental):
    return cached(path, folder, old, incremental) or generate(path, folder, old, incremental)


def batch(paths, folder, originals, quick):
    jobs = {}
    try:
        duplicates = conflicts(originals, folder)
    except Exception as exc:
        for path in paths:
            yield path, replace(originals[path], state="失败", detail=str(exc))
        return
    for path in paths:
        old = originals[path]
        try:
            if path in duplicates:
                raise ValueError("队列中存在同名输出，请移除冲突文档后重试")
            hit = cached(path, folder, old, quick)
            if hit:
                yield path, hit
            else:
                jobs[path] = (path, folder, old, quick)
        except Exception as exc:
            yield path, replace(old, state="失败", detail=str(exc))
    for path, result, error in dispatch(generate, jobs):
        if error is not None:
            result = replace(originals[path], state="失败", detail=str(error))
        yield path, result
