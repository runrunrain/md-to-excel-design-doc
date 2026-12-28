#!/usr/bin/env python3
"""Excel 表达稿（审核用 md）→ 工作簿规格（spec dict）的确定性解析器。

格式见 references/review-md-format.md。要点：
  # 标题                  → 工作簿标题；其后的普通段落 → summary
  # 工作表①：名称          → 工作表；## 章节 → h1，### 小节 → h2
  ## 工作表名              → 兼容旧格式（全文无一级工作表声明时）
  ## 【审核说明】…          → 不导出（审核讨论区）
  ### 标题                → 下一张表的标题；后面不是表格时渲染为二级标题
  > 文本                  → callout（主张/关键约束）
  普通段落（purpose 之后）  → note
  <!-- source: A, B; autofilter -->  → 下一张表的 source / autofilter
  <!-- roles: group, key, short, text --> → 无标记干净表头的列角色说明（兼容旧版 [分组][键][短]）
  <!-- matrix -->            → 标记下一张表建议按二维正交矩阵（matrix）解析
  单元格内 <br>            → 换行
  空白行保留分组沿用       → 分组列空单元格沿用上一行的值

可单独运行：python3 excel_md.py 稿.md [-o spec.json]
"""
import json
import re
import sys
import unicodedata

ROLE_TAGS = {"分组": "group", "键": "key", "短": "short", "正文": "text"}
ROLE_NAMES = {"group": "group", "key": "key", "short": "short", "text": "text", **ROLE_TAGS}
DUAL_AXIS_RE = re.compile(r"^(.+?)(\s*[\\＼]\s*)(.+)$")
WIDTH_RE = re.compile(r"\s*\{(\d+)\}\s*$")
TAG_RE = re.compile(r"\s*[\[［]\s*(分组|键|短|正文)\s*[\]］]\s*")
REVIEW_PREFIX = "【审核说明】"
SHEET_RE = re.compile(r"^工作表\s*(?:[①-⑳㉑-㉟㊱-㊿\d一二三四五六七八九十百零〇]+)?\s*[:：]\s*(.+)$")


def has_explicit_sheets(lines):
    """Only real headings select the hierarchy; examples inside fences do not."""
    fence = None
    for line in lines:
        st = line.strip()
        fm = re.match(r"^(`{3,}|~{3,})", st)
        if fm:
            marker = fm.group(1)
            if fence is None:
                fence = marker
            elif marker[0] == fence[0] and len(marker) >= len(fence):
                fence = None
            continue
        if fence is None:
            hm = re.match(r"^#\s+(.+?)\s*#*\s*$", st)
            if hm and SHEET_RE.match(hm.group(1)):
                return True
    return False


INLINE_CODE_RE = re.compile(r"(?<!`)`([^`]+)`(?!`)")
BOLD_SPAN_RE = re.compile(r"\*\*(.+?)\*\*")
ALL_BOLD_LINE_RE = re.compile(r"^\*\*(?:(?!\*\*).)+\*\*[:：]?$")


def inline_padding(left, right):
    if not left or not right:
        return False
    if left in "（【《〈「『〔“‘" or right in "，。；：！？、）】》〉」』〕”’":
        return True
    return all(unicodedata.category(ch) == "Lo" and unicodedata.east_asian_width(ch) == "W"
               for ch in (left, right))


def inline_parts(text, pattern):
    """Split plain and marked text, removing Chinese padding outside the marks."""
    parts = pattern.split(text)
    for index in range(0, len(parts), 2):
        plain = parts[index]
        left = parts[index - 1][-1:] if index else ""
        right = parts[index + 1][:1] if index + 1 < len(parts) else ""
        unpadded = plain.strip(" ")
        if not unpadded:
            if inline_padding(left, right):
                parts[index] = ""
            continue
        if inline_padding(left, unpadded[0]):
            plain = plain.lstrip(" ")
        if inline_padding(unpadded[-1], right):
            plain = plain.rstrip(" ")
        parts[index] = plain
    return parts


def clean_cell_with_spans(c):
    c = c.strip()
    c = re.sub(r"<br\s*/?>", "\n", c, flags=re.I)
    c = "".join(inline_parts(c, INLINE_CODE_RE))
    clean_lines, line_spans = [], []
    has_any = False
    for line in c.split("\n"):
        pos = 0
        parts = inline_parts(line, BOLD_SPAN_RE)
        spans = []
        for index, part in enumerate(parts):
            end = pos + len(part)
            if index % 2:
                spans.append([pos, end])
            pos = end
        has_any |= bool(spans)
        clean_lines.append("".join(parts))
        line_spans.append(spans)
    return "\n".join(clean_lines), (line_spans if has_any else None)


def split_row_with_spans(line):
    s = line.strip()
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|") and not s.endswith("\\|"):
        s = s[:-1]
    cells, buf, i = [], "", 0
    while i < len(s):
        if s[i] == "\\" and i + 1 < len(s) and s[i + 1] == "|":
            buf += "|"; i += 2; continue
        if s[i] == "|":
            cells.append(buf); buf = ""
        else:
            buf += s[i]
        i += 1
    cells.append(buf)
    cleaned, spans = [], []
    for raw in cells:
        txt, sp = clean_cell_with_spans(raw)
        cleaned.append(txt)
        spans.append(sp)
    return cleaned, spans


def split_row(line):
    return split_row_with_spans(line)[0]


def clean_cell(c):
    return clean_cell_with_spans(c)[0]


def paragraph_text(lines):
    """Preserve Markdown hard breaks; ordinary source wrapping stays soft."""
    parts, hard_break = [], False
    for raw in lines:
        text = raw.strip()
        next_break = raw.endswith('  ') or (raw.endswith('\\') and not raw.endswith('\\\\'))
        if raw.endswith('\\') and not raw.endswith('\\\\'):
            text = text[:-1]
        parts.append(('\n' if hard_break else ' ') + text if parts else text)
        hard_break = next_break
    return ''.join(parts)


def parse_header(cells):
    cols = []
    for c in cells:
        role, width = "text", None
        m = TAG_RE.search(c)
        if m:
            role = ROLE_TAGS[m.group(1)]
            c = TAG_RE.sub("", c)
        m = WIDTH_RE.search(c)
        if m:
            width = int(m.group(1))
            c = WIDTH_RE.sub("", c)
        col = {"name": c.strip(), "role": role}
        if width:
            col["width"] = width
        cols.append(col)
    return cols


def fit_plain_columns(headers, cols, rows):
    """Give unannotated source tables usable widths without rewriting the source."""
    for ci, (header, col) in enumerate(zip(headers, cols)):
        if TAG_RE.search(header) or "width" in col:
            continue
        values = [col["name"]] + [row[ci] for row in rows if ci < len(row)]
        width = max((sum(2 if unicodedata.east_asian_width(ch) in ("W", "F") else 1
                         for ch in part)
                     for value in values for part in str(value).split("\n")), default=0)
        cap = 32 if ci == 0 else (80 if len(cols) == 2 else 56)
        col["width"] = max(14, min(cap, int(width * 1.1) + 3))


def is_sep(line):
    return bool(re.match(r"^\s*\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)*\|?\s*$", line))


def parse(text):
    lines = text.splitlines()
    # 去掉 front matter
    if lines and lines[0].strip() == "---":
        for j in range(1, len(lines)):
            if lines[j].strip() == "---":
                lines = lines[j + 1:]
                break
    spec = {"title": "", "sheets": []}
    explicit_sheets = has_explicit_sheets(lines)
    sheet_level = 1 if explicit_sheets else 2
    sheet = None
    attached_heading = False
    skipping = False
    review_level = None
    pending_title = None
    pending_meta = {}
    expect_purpose = False
    fence = None
    code_lines = []
    para = []
    warnings = []
    next_indent = 0

    def append_block(block):
        nonlocal next_indent
        if next_indent:
            block["indent"] = next_indent
        next_indent = 0
        sheet["blocks"].append(block)

    def flush_para():
        nonlocal para, expect_purpose
        if not para:
            return
        txt = paragraph_text(para)
        para = []
        if not txt or skipping:
            return
        if sheet is None:
            spec["summary"] = "\n".join(x for x in (spec.get("summary", ""), clean_cell(txt)) if x)
        elif expect_purpose:
            sheet["purpose"] = clean_cell(txt)
            expect_purpose = False
        else:
            flush_title()
            norm = re.sub(r"<br\s*/?>", "\n", txt.strip(), flags=re.I)
            raw_lines = [ln.strip() for ln in norm.split("\n")]
            clean_txt, spans = clean_cell_with_spans(txt)
            if len(raw_lines) == 1:
                is_emp = bool(ALL_BOLD_LINE_RE.fullmatch(raw_lines[0]))
                block = {"type": "note", "text": clean_txt, "emphasis": is_emp}
                if spans and not is_emp:
                    block["bold_spans"] = spans
            else:
                all_bold = all(bool(ALL_BOLD_LINE_RE.fullmatch(ln)) for ln in raw_lines if ln)
                lead_in = (not all_bold) and bool(ALL_BOLD_LINE_RE.fullmatch(raw_lines[0]))
                block = {"type": "note", "text": clean_txt, "emphasis": all_bold}
                if lead_in:
                    block["lead_in"] = True
                if spans and not all_bold:
                    block["bold_spans"] = spans
            append_block(block)

    def flush_title():
        nonlocal pending_title
        if pending_title and sheet is not None:
            append_block({"type": "h2", "text": pending_title})
        pending_title = None

    def flush_code():
        nonlocal expect_purpose
        txt = "\n".join(code_lines)
        if sheet is None:
            spec["summary"] = "\n".join(x for x in (spec.get("summary", ""), txt) if x)
        else:
            flush_title()
            expect_purpose = False
            append_block({"type": "note", "text": txt})

    i = 0
    while i < len(lines):
        line = lines[i]
        st = line.strip()
        fm = re.match(r"^(`{3,}|~{3,})", st)
        if fence is not None:
            if fm and fm.group(1)[0] == fence[0] and len(fm.group(1)) >= len(fence):
                if not skipping:
                    flush_code()
                fence = None
            else:
                code_lines.append(line)
            i += 1
            continue
        if fm:
            flush_para()
            fence = fm.group(1)
            code_lines = []
            i += 1
            continue
        m = re.match(r"^(#{1,6})\s+(.+?)\s*#*$", st)
        if m:
            flush_para()
            level, title = len(m.group(1)), m.group(2).strip()
            if review_level is not None and level > review_level:
                i += 1
                continue
            if level in (1, sheet_level) and title.startswith(REVIEW_PREFIX):
                flush_title()
                skipping = True
                review_level = level
                expect_purpose = False
                pending_meta = {}
                next_indent = 0
            elif level == 1 and sheet is None and not spec["title"] and not SHEET_RE.match(title):
                spec["title"] = title
            elif level == sheet_level and (not explicit_sheets or SHEET_RE.match(title)):
                flush_title()
                skipping = False
                review_level = None
                match = SHEET_RE.match(title)
                name = match.group(1).strip() if match else title
                attached_heading = False
                sheet = {"name": name, "blocks": []}
                if explicit_sheets:
                    sheet["title"] = title
                spec["sheets"].append(sheet)
                expect_purpose = True
                pending_meta = {}
                next_indent = 0
            elif level == 1:
                if not explicit_sheets:
                    warnings.append(f"第{i + 1}行：额外一级标题「{title}」作为表内标题保留，不覆盖工作簿标题")
                flush_title()
                if sheet is not None and not skipping:
                    append_block({"type": "h1", "text": title})
                    attached_heading = explicit_sheets
                    expect_purpose = False
                elif sheet is None and not skipping:
                    spec["summary"] = "\n".join(x for x in (spec.get("summary", ""), title) if x)
            elif not skipping:
                flush_title()
                if explicit_sheets and level == 2 and sheet is not None and not attached_heading:
                    append_block({"type": "h1", "text": title})
                else:
                    pending_title = title
                expect_purpose = False
            i += 1
            continue
        if skipping:
            i += 1
            continue
        if re.match(r"^(?:-{3,}|\*{3,}|_{3,})$", st):
            flush_para()
            i += 1
            continue
        mc = re.match(r"^<!--\s*(.*?)\s*-->$", st)
        if mc:
            flush_para()
            for part in re.split(r"[;；]", mc.group(1)):
                part = part.strip()
                if not part:
                    continue
                ms = re.match(r"^(source|来源)\s*[:：]\s*(.+)$", part)
                mr = re.match(r"^(roles|列角色)\s*[:：]\s*(.+)$", part, re.I)
                if ms:
                    pending_meta["source"] = [x.strip() for x in re.split(r"[,，、]", ms.group(2)) if x.strip()]
                elif mr:
                    raw_roles = [x.strip() for x in re.split(r"[,，、]", mr.group(2)) if x.strip()]
                    mapped = []
                    for token in raw_roles:
                        role = ROLE_NAMES.get(token.lower())
                        if role is None:
                            raise ValueError(f"未知列角色：{token}")
                        mapped.append(role)
                    pending_meta["_roles"] = mapped
                elif part.lower() in ("matrix", "正交矩阵", "正交表"):
                    pending_meta["_matrix_hint"] = True
                elif sheet is None and part.startswith("toc:"):
                    value = part.split(":", 1)[1].strip().lower()
                    if value not in ("true", "false"):
                        raise ValueError("toc 仅支持 true 或 false")
                    spec["toc"] = value == "true"
                elif sheet is None and part.startswith("structure-profile:"):
                    spec["structure_profile"] = part.split(":", 1)[1].strip()
                    spec["toc"] = False
                elif part.startswith("sheet-layout:"):
                    value = part.split(":", 1)[1].strip()
                    if sheet is None or value not in ("concept-panels", "config-table"):
                        raise ValueError("sheet-layout 仅支持在工作表内声明 concept-panels 或 config-table")
                    sheet["layout"] = value
                elif part.startswith("indent:"):
                    flush_title()
                    value = part.split(":", 1)[1].strip()
                    if sheet is None or value not in ("0", "1", "2"):
                        raise ValueError("indent 需在工作表内使用 0、1 或 2")
                    next_indent = int(value)
                    expect_purpose = False
                elif part in ("autofilter", "筛选"):
                    pending_meta["autofilter"] = True
            i += 1
            continue
        if st.startswith(">"):
            flush_para()
            if sheet is None:
                spec["summary"] = "\n".join(x for x in (spec.get("summary", ""), clean_cell(st.lstrip("> ").strip())) if x)
            else:
                flush_title()
                expect_purpose = False
                buf = [st.lstrip(">").strip()]
                while i + 1 < len(lines) and lines[i + 1].strip().startswith(">"):
                    i += 1
                    buf.append(lines[i].strip().lstrip(">").strip())
                append_block({"type": "callout", "text": clean_cell(" ".join(b for b in buf if b))})
            i += 1
            continue
        if st.startswith("|") and i + 1 < len(lines) and is_sep(lines[i + 1]):
            flush_para()
            expect_purpose = False
            if sheet is None:
                warnings.append(f"第{i + 1}行：表格出现在工作表声明之前，已忽略；请明确其所属工作表")
            headers = split_row(st)
            cols = parse_header(headers)
            roles_override = pending_meta.pop("_roles", None)
            if roles_override is not None:
                if len(roles_override) != len(cols):
                    raise ValueError(f"roles 数量（{len(roles_override)}）与表头列数（{len(cols)}）不一致")
                for col, role in zip(cols, roles_override):
                    col["role"] = role
            elif cols and not TAG_RE.search(headers[0]) and DUAL_AXIS_RE.match(cols[0]["name"]):
                cols[0]["role"] = "key"
                pending_meta.setdefault("_matrix_hint", True)
            rows = []
            raw_row_spans = []
            i += 2
            while i < len(lines) and lines[i].strip().startswith("|"):
                r_cells, r_spans = split_row_with_spans(lines[i])
                rows.append(r_cells)
                raw_row_spans.append(r_spans)
                i += 1
            fit_plain_columns(headers, cols, rows)
            roles = [c["role"] for c in cols]
            gcols = [ci for ci, r in enumerate(roles) if r == "group"]
            prev = {ci: None for ci in gcols}
            inherited = []  # 留空沿用的单元格 [行, 列]，供体检识别续行
            for ri, row in enumerate(rows):
                if len(row) < len(cols):
                    row += [""] * (len(cols) - len(row))
                for k, ci in enumerate(gcols):
                    if not row[ci].strip():
                        if prev[ci] is not None:
                            row[ci] = prev[ci]  # 空格 = 沿用上一行
                            inherited.append([ri, ci])
                    elif row[ci] != prev[ci]:
                        prev[ci] = row[ci]
                        for cj in gcols[k + 1:]:  # 父级换了，子级不再沿用
                            prev[cj] = None
            cell_bold_spans = {}
            for ri, r_spans in enumerate(raw_row_spans):
                for ci, sp in enumerate(r_spans):
                    if sp:
                        cell_bold_spans[f"{ri},{ci}"] = sp
            block = {"type": "table", "columns": cols, "rows": rows}
            if cell_bold_spans:
                block["cell_bold_spans"] = cell_bold_spans
            if inherited:
                block["_inherited"] = inherited
            if pending_title:
                block["title"] = pending_title
                pending_title = None
            block.update(pending_meta)
            pending_meta = {}
            if sheet is not None:
                append_block(block)
            continue
        if not st:
            flush_para()
        elif re.match(r"^!\[", st):
            flush_para()
            flush_title()
            im = re.fullmatch(r'!\[([^\]]*)\]\((?:<([^>]+)>|(.+?))\)', st)
            if not im or sheet is None:
                raise ValueError(f"第{i + 1}行：图片需在工作表内使用独立的 ![说明](本地路径) 行")
            expect_purpose = False
            append_block({"type": "image", "alt": im.group(1), "path": im.group(2) or im.group(3)})
        elif re.match(r"^([-*+]|\d+[.)])\s+", st):
            flush_para()
            warnings.append(f"第{i + 1}行：列表项已按原标记和次序作为说明行保留")
            if sheet is not None and not skipping:
                flush_title(); expect_purpose = False
                clean_txt, spans = clean_cell_with_spans(st)
                block = {"type": "note", "text": clean_txt, "list_item": True}
                if spans:
                    block["bold_spans"] = spans
                append_block(block)
            elif sheet is None:
                spec["summary"] = "\n".join(x for x in (spec.get("summary", ""), clean_cell(st)) if x)
        else:
            para.append(line)
        i += 1
    if fence is not None and not skipping:
        flush_code()
        warnings.append("未闭合的代码块已按原文保留")
    flush_para()
    flush_title()
    if not spec["title"]:
        warnings.append("缺少一级标题（# 工作簿标题）")
    return spec, warnings


def load_spec(path):
    """按扩展名加载：.md 走解析器，其余按 JSON。返回 (spec, warnings)。"""
    with open(path, encoding="utf-8") as f:
        text = f.read()
    from pathlib import Path
    if str(path).lower().endswith((".md", ".markdown")):
        spec, warnings = parse(text)
    else:
        spec, warnings = json.loads(text), []
    spec['_source_dir'] = str(Path(path).resolve().parent)
    return spec, warnings


if __name__ == "__main__":
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument("md")
    ap.add_argument("-o", "--out")
    a = ap.parse_args()
    spec, warns = load_spec(a.md)
    for w in warns:
        print("WARN  解析:", w, file=sys.stderr)
    out = json.dumps(spec, ensure_ascii=False, indent=2)
    if a.out:
        open(a.out, "w", encoding="utf-8").write(out)
    else:
        print(out)
