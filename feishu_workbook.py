"""Map the converter's XLSX subset to lark-cli Sheets payloads."""
from dataclasses import dataclass
from hashlib import sha256
from io import BytesIO
from itertools import groupby

from openpyxl import load_workbook
from openpyxl.utils import coordinate_to_tuple, get_column_letter as letter
from openpyxl.utils.units import EMU_to_pixels


def rgb(color):
    if color and color.type == "rgb":
        return "#" + color.rgb[-6:]


def cell_payload(cell):
    out = {}
    if cell.value is not None:
        if cell.data_type not in ("s", "n", "b"):
            raise ValueError(f"{cell.parent.title}!{cell.coordinate} 含公式、日期或不支持的值，请先转为普通文本")
        if isinstance(cell.value, str) and cell.value.lstrip().startswith("="):
            # The CLI interprets a plain leading '=' as an executable formula.
            out["rich_text"] = [{"type": "text", "text": cell.value}]
        else:
            out["value"] = cell.value
    if not cell.has_style:
        return out
    font, align = cell.font, cell.alignment
    style = {}
    if cell.value is not None:
        if font.name:
            style["font_family"] = font.name
        if font.sz:
            style["font_size"] = font.sz
        if font.b:
            style["font_weight"] = "bold"
        if font.i:
            style["font_style"] = "italic"
        if font.u:
            style["font_line"] = "underline"
        if rgb(font.color):
            style["font_color"] = rgb(font.color)
        if align.horizontal in ("left", "center", "right"):
            style["horizontal_alignment"] = align.horizontal
        style["vertical_alignment"] = {"center": "middle", "top": "top"}.get(align.vertical, "bottom")
        style["word_wrap"] = "auto-wrap" if align.wrap_text else "overflow"
    if cell.fill.patternType == "solid" and rgb(cell.fill.fgColor):
        style["background_color"] = rgb(cell.fill.fgColor)
    if style:
        out["cell_styles"] = style
    for side in ("left", "right", "top", "bottom"):
        edge = getattr(cell.border, side)
        if edge and edge.style:
            out.setdefault("border_styles", {})[side] = {
                "style": "solid", "weight": "thin", "color": rgb(edge.color) or "#000000"}
    return out


def sizes(values, label=str):
    result = []
    start = 1
    for size, group in groupby(values):
        end = start + sum(1 for _ in group) - 1
        result.append({"range": f"{label(start)}:{label(end)}", "size": size})
        start = end + 1
    return result


def layout(ws, rows, cols):
    heights = [ws.sheet_format.defaultRowHeight or 15] * rows
    widths = [ws.sheet_format.defaultColWidth or 8.43] * cols
    for index, dim in ws.row_dimensions.items():
        if dim.height:
            heights[index - 1] = dim.height
    for dim in ws.column_dimensions.values():
        if dim.width:
            for index in range(dim.min, dim.max + 1):
                widths[index - 1] = dim.width
    # Match Feishu's Excel import scale (18 pt -> 30 px, 8.43 -> 80.31625 px).
    result = {"row_sizes": sizes(max(1, int(h * 1.68)) for h in heights)}
    result["col_sizes"] = sizes((int(w * 8.875 + 5.5) for w in widths), letter)
    if ws.merged_cells.ranges:
        result["cell_merges"] = [{"range": r} for r in sorted(map(str, ws.merged_cells.ranges))]
    if ws.freeze_panes:
        row, col = coordinate_to_tuple(ws.freeze_panes)
        result["freeze"] = {"rows": row - 1, "cols": col - 1}
    return result


@dataclass
class Picture:
    data: bytes
    extension: str
    col: str
    row: int
    width: int
    height: int

    @classmethod
    def read(cls, image):
        anchor = image.anchor
        if image.format not in ("png", "jpeg") or not hasattr(anchor, "ext"):
            raise ValueError("仅支持转换器生成的单点定位 PNG / JPEG 图片")
        return cls(image._data(), image.format, letter(anchor._from.col + 1), anchor._from.row,
                   EMU_to_pixels(anchor.ext.cx), EMU_to_pixels(anchor.ext.cy))


def contents(ws):
    return {c.coordinate: c.value for c in ws._cells.values() if c.value is not None}


def image_keys(images):
    return sorted((p.col, p.row, sha256(p.data).digest()) for p in images)


@dataclass
class Page:
    title: str
    rows: int
    cols: int
    cells: list
    values: dict
    styles: dict
    pictures: list
    hide_grid: bool

    def writes(self, sheet_id):
        step = max(1, 1200 // self.cols)
        for offset in range(0, len(self.cells), step):
            block = self.cells[offset:offset + step]
            if any(any(row) for row in block):
                yield {"sheet_id": sheet_id, "cells": block,
                       "range": f"A{offset + 1}:{letter(len(block[0]))}{offset + len(block)}"}

    def verify(self, ws):
        live = contents(ws)
        # Feishu exports boolean literals as native booleans in Luban data rows.
        if [self.values.get(k) for k in ("A1", "A2", "A3")] == ["##var", "##type", "##"]:
            for address, value in live.items():
                if type(value) is not bool:
                    continue
                row, col = coordinate_to_tuple(address)
                expected = self.values.get(address)
                if (row >= 4 and self.values.get(f"{letter(col)}2") == "bool"
                        and isinstance(expected, str) and expected.lower() == str(value).lower()):
                    live[address] = expected
        if live != self.values:
            address = next(k for k in self.values.keys() | live.keys() if live.get(k) != self.values.get(k))
            raise ValueError(f"回读内容不一致：{self.title}!{address}")
        if set(map(str, ws.merged_cells.ranges)) != {m["range"] for m in self.styles.get("cell_merges", [])}:
            raise ValueError(f"回读合并区域不一致：{self.title}")
        freeze = self.styles.get("freeze")
        if freeze and ws.freeze_panes != letter(freeze["cols"] + 1) + str(freeze["rows"] + 1):
            raise ValueError(f"回读冻结行列不一致：{self.title}")
        if self.hide_grid and ws.sheet_view.showGridLines is not False:
            raise ValueError(f"回读网格线设置不一致：{self.title}")
        # Feishu exports new floating pictures with two-cell anchors.
        actual = sorted((letter(i.anchor._from.col + 1), i.anchor._from.row,
                         sha256(i._data()).digest()) for i in ws._images)
        if actual != image_keys(self.pictures):
            raise ValueError(f"回读图片内容或锚点不一致：{self.title}")


def read_pages(data):
    wb = load_workbook(BytesIO(data))
    pages = []
    for ws in wb:
        if ws.title.startswith("_mdxlsx_"):
            raise ValueError("工作表名不能使用预留的 _mdxlsx_ 前缀")
        rows = max(ws.max_row, max(ws.row_dimensions, default=0))
        cols = max(ws.max_column, max((d.max for d in ws.column_dimensions.values()), default=0))
        if rows > 50000 or cols > 200 or rows * cols > 500000:
            raise ValueError(f"工作表过大：{ws.title}（{rows} 行 × {cols} 列）")
        if ws.sheet_state != "visible" or ws._charts or ws.tables or ws.data_validations.count:
            raise ValueError(f"{ws.title} 含隐藏页、图表、结构化表或数据验证，请使用转换器导出的工作簿")
        cells = [[cell_payload(c) for c in row] for row in ws.iter_rows()]
        pages.append(Page(ws.title, rows, cols, cells, contents(ws), layout(ws, rows, cols),
                          [Picture.read(im) for im in ws._images], ws.sheet_view.showGridLines is False))
    if not pages or not any(p.values or p.pictures for p in pages):
        raise ValueError("不能用空工作簿替换飞书文档")
    return pages
