"""Explicit semantic decisions separate Markdown containers from visual tables."""
import hashlib
import json
import math
import re

DUAL_AXIS_RE = re.compile(r"^(.+?)(\s*[\\＼]\s*)(.+)$")
SUB_AXIS_RE = re.compile(r"^(.+?)(\s*·\s*)(.+)$")
VALID_ROLES = {"group", "key", "short", "text"}


def _group_contiguous(items):
    groups = []
    if not items:
        return groups
    begin = 0
    for end in range(1, len(items) + 1):
        if end == len(items) or items[end] != items[begin]:
            groups.append((items[begin], begin, end - 1))
            begin = end
    return groups


def matrix_structure(block):
    """Derive the four orthogonal quadrants of a matrix block deterministically."""
    columns = [c if isinstance(c, dict) else {"name": str(c)} for c in block.get("columns", [])]
    rows = block.get("rows", [])
    depth = block.get("hierarchy_columns", 1)
    if not rows:
        raise ValueError("matrix 至少需要一行数据")
    if type(depth) is not int or depth not in (1, 2) or depth >= len(columns):
        raise ValueError("matrix 的 hierarchy_columns 仅支持 1 或 2，且必须小于列数")
    if any(len(row) != len(columns) for row in rows):
        raise ValueError("matrix 数据行与表头列数不一致")

    row_axis = axis_sep = col_axis = None
    if depth == 1:
        m = DUAL_AXIS_RE.match(columns[0]["name"])
        if m:
            row_axis, axis_sep, col_axis = m.groups()

    val_cols = columns[depth:]
    n_val = len(val_cols)
    val_matches = [SUB_AXIS_RE.match(c["name"]) for c in val_cols]
    if all(val_matches):
        parents = [m.group(1) for m in val_matches]
        seps = [m.group(2) for m in val_matches]
        leaves = [m.group(3) for m in val_matches]
        top_col_groups = _group_contiguous(parents)
        col_to_group = {}
        for gi, (_, s_vi, e_vi) in enumerate(top_col_groups):
            for vi in range(s_vi, e_vi + 1):
                col_to_group[vi] = gi
        leaf_col_headers = [(leaves[vi], seps[vi], col_to_group[vi]) for vi in range(n_val)]
        header_rows = 2
        used_col_axis = False
    elif col_axis is not None:
        top_col_groups = [(col_axis, 0, n_val - 1)]
        leaf_col_headers = [(c["name"], None, 0) for c in val_cols]
        header_rows = 2
        used_col_axis = True
    else:
        top_col_groups = []
        leaf_col_headers = [(c["name"], None, None) for c in val_cols]
        header_rows = 1
        used_col_axis = False

    n_rows = len(rows)
    if depth == 2:
        stub_cols = 2
        parent_vals = ["" if row[0] is None else str(row[0]) for row in rows]
        stub_row_groups = _group_contiguous(parent_vals)
        row_to_group = {}
        for gi, (_, s_ri, e_ri) in enumerate(stub_row_groups):
            for ri in range(s_ri, e_ri + 1):
                row_to_group[ri] = gi
        leaf_row_stubs = [("" if rows[ri][1] is None else str(rows[ri][1]), None, row_to_group[ri]) for ri in range(n_rows)]
        used_row_axis = False
    else:
        first_vals = ["" if row[0] is None else str(row[0]) for row in rows]
        row_matches = [SUB_AXIS_RE.match(v) for v in first_vals]
        if all(row_matches):
            stub_cols = 2
            parents = [m.group(1) for m in row_matches]
            seps = [m.group(2) for m in row_matches]
            leaves = [m.group(3) for m in row_matches]
            stub_row_groups = _group_contiguous(parents)
            row_to_group = {}
            for gi, (_, s_ri, e_ri) in enumerate(stub_row_groups):
                for ri in range(s_ri, e_ri + 1):
                    row_to_group[ri] = gi
            leaf_row_stubs = [(leaves[ri], seps[ri], row_to_group[ri]) for ri in range(n_rows)]
            used_row_axis = False
        elif row_axis is not None:
            stub_cols = 2
            stub_row_groups = [(row_axis, 0, n_rows - 1)]
            leaf_row_stubs = [(first_vals[ri], None, 0) for ri in range(n_rows)]
            used_row_axis = True
        else:
            stub_cols = 1
            stub_row_groups = []
            leaf_row_stubs = [(first_vals[ri], None, None) for ri in range(n_rows)]
            used_row_axis = False

    title = block.get("title") or ""
    if stub_cols == 2:
        heading_above = None
        if title:
            corner_text = title
            stub_header_mode = "axis_composite" if (depth == 1 and used_row_axis and used_col_axis) else "comment"
        elif depth == 1:
            if used_row_axis and used_col_axis:
                corner_text = ""
                stub_header_mode = "axis_composite"
            else:
                corner_text = columns[0]["name"]
                stub_header_mode = "corner"
        else:
            corner_text = None
            stub_header_mode = "split_corner"
    else:
        heading_above = title or None
        corner_text = columns[0]["name"]
        stub_header_mode = "corner"

    return {
        "depth": depth,
        "columns": columns,
        "stub_cols_spec": columns[:depth],
        "val_cols": val_cols,
        "stub_cols": stub_cols,
        "n_val": n_val,
        "total_cols": stub_cols + n_val,
        "n_rows": n_rows,
        "header_rows": header_rows,
        "top_col_groups": top_col_groups,
        "leaf_col_headers": leaf_col_headers,
        "stub_row_groups": stub_row_groups,
        "leaf_row_stubs": leaf_row_stubs,
        "body_rows": [row[depth:] for row in rows],
        "corner_text": corner_text,
        "heading_above": heading_above,
        "stub_header_mode": stub_header_mode,
        "axis_sep": axis_sep,
        "used_row_axis": used_row_axis,
        "used_col_axis": used_col_axis,
        "title": title,
    }


def inventory(spec):
    items = []
    for sheet in spec["sheets"]:
        if sheet.get("layout") == "config-table":
            continue
        section = ""
        for bi, block in enumerate(sheet.get("blocks", [])):
            if block.get("type") in ("h1", "h2"):
                section = block["text"]
            if block.get("type", "table") != "table":
                continue
            payload = {"sheet": sheet["name"], "section": section, "title": block.get("title", ""),
                       "columns": block["columns"], "rows": block.get("rows", [])}
            digest = hashlib.sha256(json.dumps(payload, ensure_ascii=False, sort_keys=True).encode()).hexdigest()
            items.append({"id": f"T{len(items)+1:03}", "sheet": sheet["name"], "block_index": bi,
                          "section": section, "title": block.get("title", ""), "sha256": digest,
                          "columns": [c["name"] if isinstance(c, dict) else c for c in block["columns"]],
                          "row_count": len(block.get("rows", [])), "presentation": None, "reason": ""})
    return items


def apply_sheet_settings(sheets, settings):
    """Restore physical widths independently of each table's merge spans."""
    from openpyxl.utils import column_index_from_string

    if not isinstance(settings, dict):
        raise ValueError('sheet_settings 必须按工作表名保存设置')

    def width(value):
        if type(value) not in (int, float) or not math.isfinite(value) or not 0 < value <= 255:
            raise ValueError('基础列宽须为大于0且不超过255的有限数值')
        return value

    checked = {}
    for name, options in settings.items():
        if name not in sheets:
            raise ValueError(f'sheet_settings 中不存在的工作表：{name}')
        if not isinstance(options, dict) or set(options) - {'default_column_width', 'column_widths'}:
            raise ValueError('sheet_settings 仅支持 default_column_width 与 column_widths')
        clean = {}
        if 'default_column_width' in options:
            clean['default_column_width'] = width(options['default_column_width'])
        if 'column_widths' in options:
            columns = options['column_widths']
            if not isinstance(columns, dict):
                raise ValueError('column_widths 必须按 Excel 列名保存宽度')
            for col, value in columns.items():
                if (not isinstance(col, str) or not re.fullmatch(r'[A-Z]{1,3}', col)
                        or column_index_from_string(col) > 16384):
                    raise ValueError(f'无效 Excel 列名：{col}')
                width(value)
            clean['column_widths'] = dict(columns)
        checked[name] = clean
    for name, options in checked.items():
        if 'default_column_width' in options:
            sheets[name]['default_column_width'] = options['default_column_width']
        if 'column_widths' in options:
            sheets[name].setdefault('column_widths', {}).update(options['column_widths'])


def apply_plan(spec, plan):
    if 'column_width_calibration' in plan:
        from column_metrics import validate_metrics
        spec['column_width_calibration'] = validate_metrics(plan['column_width_calibration'])
    current = inventory(spec)
    entries = plan.get("blocks", [])
    if [e.get("id") for e in entries] != [e["id"] for e in current]:
        raise ValueError("排版方案必须逐项覆盖全部 MD 表格，且顺序一致；重新生成 --plan-template")
    sheets = {s["name"]: s for s in spec["sheets"]}
    apply_sheet_settings(sheets, plan.get('sheet_settings', {}))
    for expected, entry in zip(current, entries):
        if entry.get("sha256") != expected["sha256"]:
            raise ValueError(f"{expected['id']} 原文已变化，重新判断排版，不能套用旧方案")
        block = sheets[expected["sheet"]]["blocks"][expected["block_index"]]
        block["presentation"] = entry.get("presentation")
        block["layout_reason"] = entry.get("reason", "")
        block["hierarchy_columns"] = entry.get("hierarchy_columns", 1)
        block["inline_labels"] = entry.get("inline_labels", False)
        if "column_roles" in entry:
            roles = entry["column_roles"]
            if (not isinstance(roles, list) or len(roles) != len(block["columns"])
                    or any(type(r) is not str or r not in VALID_ROLES for r in roles)):
                raise ValueError("column_roles 须为与列数相同的列表，元素仅限 group、key、short、text")
            block["columns"] = [
                {**(col if isinstance(col, dict) else {"name": col}), "role": role}
                for col, role in zip(block["columns"], roles)
            ]
        for key in ('column_spans', 'indent'):
            if key in entry:
                block[key] = entry[key]
    validate_presentations(spec)


def validate_presentations(spec):
    for sheet in spec["sheets"]:
        if sheet.get("layout") == "config-table":
            continue
        for block in sheet.get("blocks", []):
            if block.get("type", "table") != "table":
                continue
            if block.get("presentation") not in ("prose", "compact-rules", "table", "matrix") or not block.get("layout_reason", "").strip():
                raise ValueError(f"[{sheet['name']}] {block.get('title', '')} 尚未判断正文/表格及理由；使用 --plan-template 和 --layout-plan")
            if 'indent' in block and (type(block['indent']) is not int or not 0 <= block['indent'] <= 2):
                raise ValueError('内容缩进仅支持 0、1、2 级')
            ms = matrix_structure(block) if block["presentation"] == "matrix" else None
            if block["presentation"] == "matrix" and block.get("inline_labels"):
                raise ValueError("matrix 不支持 inline_labels")
            if 'column_spans' in block:
                spans = block['column_spans']
                expected_cols = ms['total_cols'] if ms is not None else len(block['columns'])
                if (block['presentation'] not in ('table', 'matrix') or not isinstance(spans, list)
                        or len(spans) != expected_cols
                        or any(type(v) is not int or v < 1 for v in spans)
                        or sum(spans) + 2 + block.get('indent', 0) > 16384):
                    raise ValueError('column_spans 仅用于关系表或正交矩阵，须为与渲染列数一一对应的正整数列表，且不超出Excel列数')
            if block["presentation"] in ("prose", "compact-rules"):
                depth = block.get("hierarchy_columns", 1)
                if type(depth) is not int or not 1 <= depth < len(block["columns"]):
                    raise ValueError("正文 hierarchy_columns 必须为正整数，且小于列数")
                if block["presentation"] == "compact-rules" and len(block["columns"]) != depth + 1:
                    raise ValueError("compact-rules 使用分类列加一列完整规则；多属性内容使用 prose 或 table")
                if block.get("inline_labels") and (depth != 1 or len(block["columns"]) != 2):
                    raise ValueError("inline_labels 只适用于一列编号/标签加一列正文")
