"""Convert one standard design manuscript using the bundled layout engine."""
import os
from pathlib import Path
import re
import sys
import tempfile

sys.path.insert(0, str(Path(__file__).resolve().parent / "engine"))
from build_xlsx import lint
from canvas_layout import render
from excel_md import parse
from semantic_layout import apply_plan, inventory

# Code spans and image references pass through intact.
INLINE = re.compile(r"(`+).*?\1|!\[[^\]]*\]\([^)]*\)|\[([^\]]+)\]\((<[^>]+>|(?:[^()\n]|\([^()\n]*\))+)\)")
VECTOR_ONLY = re.compile(r"^\s*(?:>\s*)?\[(?:矢量原图|调度总览矢量图)\]\([^)]*\.svg\)\s*$", re.I)


def manuscript(text):
    lines = []
    fence = ""
    for line in text.splitlines():
        mark = re.match(r"^\s*(`{3,}|~{3,})", line)
        if fence or mark:
            lines.append(line)
            if not fence:
                fence = mark[1]
            elif mark and mark[1].startswith(fence) and not line.strip()[len(mark[1]):]:
                fence = ""
        elif VECTOR_ONLY.fullmatch(line):
            continue
        else:
            lines.append(INLINE.sub(lambda match: match[2] if match[2] is not None else match[0], line))
    return parse("\n".join(lines))


def inspect_source(source):
    source = Path(source).resolve()
    if source.suffix.lower() not in (".md", ".markdown"):
        raise ValueError("请选择 Markdown 文件")
    spec, warnings = manuscript(source.read_text(encoding="utf-8-sig"))
    spec["_source_dir"] = str(source.parent)
    errors = [f"{place}：{msg}" for level, place, msg in lint(spec) if level == "ERROR"]
    if errors:
        raise ValueError("\n".join(errors))
    return spec, warnings


def convert(source, directory):
    source, directory = Path(source).resolve(), Path(directory).resolve()
    spec, warnings = inspect_source(source)
    blocks = inventory(spec)
    for entry in blocks:
        sheet = next(s for s in spec["sheets"] if s["name"] == entry["sheet"])
        block = sheet["blocks"][entry["block_index"]]
        entry.update(presentation="matrix" if block.get("_matrix_hint") else "table",
                     reason="保留行列维度，按原表字段查阅。")
    apply_plan(spec, {"blocks": blocks})
    directory.mkdir(parents=True, exist_ok=True)
    name = source.stem.removesuffix("-待转化") or source.stem
    with tempfile.TemporaryDirectory(prefix=".mdxlsx-", dir=directory) as tmp:
        draft = Path(tmp) / "draft.xlsx"
        render(spec, str(draft))
        for n in range(1, 10000):
            filename = f"{name}.xlsx" if n == 1 else f"{name} ({n}).xlsx"
            final = directory / filename
            try:
                if os.name == "nt":
                    draft.rename(final)  # Windows rejects existing destinations atomically.
                else:
                    os.link(draft, final)
                return final, warnings
            except FileExistsError:
                continue
        raise FileExistsError("同名版本过多，请更换输出目录")
