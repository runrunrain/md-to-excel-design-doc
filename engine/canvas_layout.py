"""The sole XLSX renderer: editable document blocks on ordinary spreadsheet columns."""
import json
import math
import os
import re
import unicodedata
from functools import lru_cache
from pathlib import Path
from column_metrics import column_pixels, calibrated_widths, width_from_pixels, width_increment_pixels

THEME = {
    "font": "Microsoft YaHei", "size": 10.5,
    "text": "252A30", "section": "252A30", "section_text": "FFFFFF",
    "title": "304259", "title_text": "FFFFFF", "header": "E5EDF5", "border": "D9DDDF",
    "record_border": "000000",
    "matrix_border": "8C959F", "matrix_stub": "F4F7FA",
    "pending": "FFF2A6", "link": "0563C1",
}
DEFAULT_COLUMN_WIDTH = 8.43
BODY_START = 3
BODY_PIXEL_BUDGET = 1100
CELL_PADDING_PX = 10
INDENT_STEP_PX = 14


@lru_cache(maxsize=16)
def _yahei_fonts(size):
    """Measure the default face when available; keep Pillow optional."""
    try:
        from PIL import ImageFont
        folder = Path(os.environ.get('WINDIR', 'C:/Windows')) / 'Fonts'
        return tuple(ImageFont.truetype(str(folder / name), max(1, round(size * 96 / 72)))
                     for name in ('msyh.ttc', 'msyhbd.ttc'))
    except (ImportError, OSError):
        return ()


def text_pixels(text, size=10.5):
    """96-DPI glyph width. Padding is applied once by the caller."""
    fonts = _yahei_fonts(size)
    if fonts:
        return max(font.getlength(str(text)) for font in fonts)
    units = sum(2 if (unicodedata.east_asian_width(c) in ("W", "F", "A")
                     or c in "MWmw@%") else 1 for c in str(text))
    return units * 7 * (size / 10.5) * 1.04


def content_capacity(width_pixels):
    return max(1, width_pixels - CELL_PADDING_PX)


def text_geometry(text, width_pixels, size=10.5, enforce_limit=True):
    """Estimate wrapping cost for width planning; output rows are uniformly sized."""
    capacity = content_capacity(width_pixels)
    lines = str(text if text is not None else "").split("\n")
    wraps = any(text_pixels(line, size) > capacity for line in lines)
    count = 0
    for line in lines:
        used = 0
        count += 1
        # Latin identifiers may move as a word; simple total-width division
        # undercounts those breaks in mixed Chinese/English paragraphs.
        for token in re.findall(r"[A-Za-z0-9_]+|.", line):
            width = text_pixels(token, size)
            if used and used + width > capacity:
                count += 1
                used = 0
            if width > capacity:
                extra = math.ceil(width / capacity) - 1
                count += extra
                used = width - extra * capacity
            else:
                used += width
    # Width already includes a conservative portability budget. Do not add a
    # whole empty line on top of it: keep the line pitch and small point padding.
    height = math.ceil(count * size * 1.8 + 4 + (3 if wraps else 0))
    if height > 409 and enforce_limit:
        raise ValueError("内容超过 Excel 单行高度上限；请将该内容块明确拆分后再导出，不能截断或缩小字号")
    return wraps or len(lines) > 1, height


def block_indent(block):
    value = block.get('indent', 0)
    if type(value) is not int or not 0 <= value <= 2:
        raise ValueError('内容缩进仅支持 0、1、2 级')
    return value


def table_widths_conflict(sheet, size=10.5):
    """Detect incompatible width demands across tables sharing physical columns."""
    demands={};tables=0
    for block in sheet.get('blocks',[]):
        if block.get('type','table')!='table' or block.get('presentation')!='table':continue
        tables+=1;start=BODY_START+block_indent(block)
        for i,col in enumerate(block['columns']):
            header=col['name'] if isinstance(col,dict) else col
            values=[header]+[row[i] for row in block.get('rows',[])]
            lengths=sorted(max(text_pixels(s,size) for s in str(v or '').split('\n')) for v in values)
            need=max(text_pixels(header,size),lengths[min(len(lengths)-1,int(len(lengths)*.9))])+CELL_PADDING_PX
            demands.setdefault(start+i,[]).append(max(column_pixels(DEFAULT_COLUMN_WIDTH),need))
    return tables>1 and any(max(v)>min(v)*1.8 and max(v)-min(v)>96 for v in demands.values())


def local_table_ranges(block, start, end, widths, default, size=10.5):
    """Independent field widths that hold complete statements on one row."""
    columns=block['columns']
    rows=[[c['name'] if isinstance(c,dict) else c for c in columns]]+block.get('rows',[])
    ranges=[];left=start
    for i in range(len(columns)):
        need=max(text_pixels(line,size) for row in rows for line in str(row[i] if row[i] is not None else '').split('\n'))
        spans=block.get('column_spans')
        right=left+(spans[i]-1 if spans else 0)
        available=sum(column_pixels(widths.get(c,default)) for c in range(left,right+1))
        if spans and content_capacity(available)<need:
            raise ValueError(f"列「{columns[i]['name'] if isinstance(columns[i],dict) else columns[i]}」的 column_spans={spans[i]} 放不下完整文字；请检查显式换行或局部跨度，不会自动撑宽")
        while content_capacity(available)<need:
            right+=1
            if right>16384:raise ValueError('完整表述超过Excel列数限制，请先按语义整理源稿')
            available+=column_pixels(widths.get(right,default))
        ranges.append((left,right));left=right+1
    return ranges


def _max_line_pixels(text, size=10.5):
    return max((text_pixels(line, size) for line in str('' if text is None else text).split('\n')), default=0.0)


def _matrix_geometry(block, size=10.5):
    from semantic_layout import matrix_structure
    ms = matrix_structure(block)
    col_needs = [0.0] * ms['total_cols']

    def bump(ci, text):
        px = _max_line_pixels(text, size)
        if px > col_needs[ci]:
            col_needs[ci] = px

    stub_cols = ms['stub_cols']
    for vi, (leaf_text, _, _) in enumerate(ms['leaf_col_headers']):
        bump(stub_cols + vi, leaf_text)
        for row in ms['body_rows']:
            bump(stub_cols + vi, row[vi])

    if stub_cols == 1:
        if ms['stub_header_mode'] == 'corner' and ms['corner_text']:
            bump(0, ms['corner_text'])
        for leaf_text, _, _ in ms['leaf_row_stubs']:
            bump(0, leaf_text)
    else:
        if ms['stub_header_mode'] == 'split_corner':
            bump(0, ms['stub_cols_spec'][0]['name'])
            bump(1, ms['stub_cols_spec'][1]['name'])
        for grp_text, _, _ in ms['stub_row_groups']:
            bump(0, grp_text)
        for leaf_text, _, _ in ms['leaf_row_stubs']:
            bump(1, leaf_text)

    span_needs = []
    if stub_cols == 2 and ms['corner_text']:
        span_needs.append((0, 1, _max_line_pixels(ms['corner_text'], size), ms['corner_text']))
    for grp_text, s_vi, e_vi in ms['top_col_groups']:
        span_needs.append((stub_cols + s_vi, stub_cols + e_vi, _max_line_pixels(grp_text, size), grp_text))
    return ms, col_needs, span_needs


def matrix_column_needs(block, size=10.5):
    """Required pixel width per rendered matrix column, absorbing merged span widths."""
    _, col_needs, span_needs = _matrix_geometry(block, size)
    per_col = [math.ceil(px + CELL_PADDING_PX + 1) for px in col_needs]
    for s_ci, e_ci, need_px, _ in span_needs:
        if need_px <= 0:
            continue
        required = math.ceil(need_px + CELL_PADDING_PX + 1)
        current = sum(per_col[s_ci:e_ci + 1])
        if current < required:
            per_col[e_ci] += required - current
    return per_col


def local_matrix_ranges(block, start, widths, default, size=10.5):
    """Local column spans for a matrix block, fitting all single and merged spans."""
    ms, col_needs, span_needs = _matrix_geometry(block, size)
    total_cols = ms['total_cols']

    def span_pixels(c_left, c_right):
        return sum(column_pixels(widths.get(c, default)) for c in range(c_left, c_right + 1))

    def min_right(c_left, need_px):
        c_right = c_left
        while content_capacity(span_pixels(c_left, c_right)) + 0.001 < need_px:
            c_right += 1
            if c_right > 16384:
                raise ValueError('完整表述超过Excel列数限制，请先按语义整理源稿')
        return c_right

    spans = block.get('column_spans')
    if spans:
        ranges = []
        left = start
        for ci, span in enumerate(spans):
            right = left + span - 1
            if content_capacity(span_pixels(left, right)) + 0.001 < col_needs[ci]:
                raise ValueError(f'正交矩阵第{ci + 1}列的 column_spans={span} 放不下完整文字；请检查显式换行或局部跨度，不会自动撑宽')
            ranges.append((left, right))
            left = right + 1
        for s_ci, e_ci, need_px, label in span_needs:
            if content_capacity(span_pixels(ranges[s_ci][0], ranges[e_ci][1])) + 0.001 < need_px:
                raise ValueError(f'正交矩阵合并表头「{label}」的 column_spans 放不下完整文字；请检查显式换行或局部跨度，不会自动撑宽')
        return ranges

    ranges = []
    cursor = start
    for ci in range(total_cols):
        right = min_right(cursor, col_needs[ci])
        ranges.append((cursor, right))
        cursor = right + 1

    for s_ci, e_ci, need_px, _ in span_needs:
        if need_px <= 0:
            continue
        while content_capacity(span_pixels(ranges[s_ci][0], ranges[e_ci][1])) + 0.001 < need_px:
            new_r = ranges[e_ci][1] + 1
            if new_r > 16384:
                raise ValueError('完整表述超过Excel列数限制，请先按语义整理源稿')
            ranges[e_ci] = (ranges[e_ci][0], new_r)
            cursor = new_r + 1
            for k in range(e_ci + 1, total_cols):
                right = min_right(cursor, col_needs[k])
                ranges[k] = (cursor, right)
                cursor = right + 1
    return ranges


def sheet_widths(sheet, size=10.5):
    """Only real table cells justify width overrides, shared by the whole sheet.

    Existing explicit widths are lower bounds; prose never widens columns.
    Automatic widths are used only if every table still fits native cells.
    """
    from openpyxl.utils import column_index_from_string
    default = sheet.get('default_column_width', DEFAULT_COLUMN_WIDTH)
    original = {column_index_from_string(k): float(v) for k, v in sheet.get('column_widths', {}).items()}
    if (sheet.get('layout') == 'concept-panels'
            or table_widths_conflict(sheet, size)
            or any(b.get('column_spans') for b in sheet.get('blocks', []))):
        return default, original
    physical_rows = []
    values = {}
    for block in sheet.get('blocks', []):
        if block.get('type', 'table') != 'table' or block.get('presentation') != 'table':
            continue
        start = BODY_START + block_indent(block)
        cols = block['columns']
        rows = [[c['name'] if isinstance(c, dict) else c for c in cols]] + block.get('rows', [])
        for row in rows:
            record = []
            for i, value in enumerate(row):
                col = start+i
                record.append((col, value))
                values.setdefault(col, []).append(value)
            physical_rows.append(record)
    if not values:
        return default, original
    lower = {c: original.get(c, default) for c in values}
    widths = dict(original)
    for col, texts in values.items():
        lengths = sorted(max(text_pixels(s, size) for s in str(t).split('\n')) for t in texts)
        required = lengths[min(len(lengths)-1, int(len(lengths)*.9))]+CELL_PADDING_PX
        # Avoid one exceptional paragraph dictating a whole worksheet's width.
        desired = max(lower[col], min(52, math.ceil(width_from_pixels(required))))
        widths[col] = desired
    last = max(values)
    minimum = sum(column_pixels(original.get(c, default)) for c in range(BODY_START, last+1))
    budget = max(BODY_PIXEL_BUDGET, minimum)

    @lru_cache(None)
    def heights(col, width):
        return {t: text_geometry(t, column_pixels(width), size, False)[1] for t in values[col]}

    def cost(candidate):
        row_heights = []; total = 0
        for row in physical_rows:
            hs = [heights(c, candidate.get(c, default))[t] for c, t in row]
            row_heights.append(max(hs)); total += sum(hs)
        return sum(row_heights), total

    def total(candidate):
        return sum(column_pixels(candidate.get(c, default)) for c in range(BODY_START, last+1))

    while total(widths) > budget+.01:
        choices = []
        for col in values:
            if widths[col] <= lower[col]:
                continue
            candidate = {**widths, col: max(lower[col], widths[col]-1)}
            choices.append((cost(candidate), -widths[col], col, candidate))
        if not choices:
            break
        widths = min(choices, key=lambda x: x[:3])[3]
    # Spare space is used only when it makes the table rows shorter, not to fill a page.
    while True:
        remaining = int((budget-total(widths))/width_increment_pixels())
        current = cost(widths)[0]
        choices = []
        for col in values:
            for extra in range(1, remaining+1):
                candidate = {**widths, col: widths[col]+extra}
                saving = current-cost(candidate)[0]
                if saving > 0:
                    choices.append((saving/extra, saving, -extra, -col, candidate))
        if not choices:
            break
        widths = max(choices, key=lambda x: x[:4])[4]
    # Local merges must start from the original grid, not already-widened
    # automatic columns: combining those columns otherwise compounds width
    # and shifts later fields far past their own content requirements.
    if any(text_pixels(line, size) > content_capacity(column_pixels(widths.get(col, default)))
           for col, texts in values.items() for value in texts
           for line in str(value if value is not None else '').split('\n')):
        return default, original
    return default, {c: w for c, w in widths.items() if c in original or abs(w-default)>.001}


UNIFORM_ROW_HEIGHT = 18


def text_lines(text, width_pixels, size=10.5):
    """Preserve source line boundaries only; never cut a statement to fit."""
    lines=str(text if text is not None else '').split('\n')
    if any(text_pixels(line,size)>content_capacity(width_pixels)+.001 for line in lines):
        raise ValueError('完整表述超出预留宽度：请扩展局部显示范围或先按语义整理源稿，禁止自动拆句')
    return [(line,'\n' if i else '') for i,line in enumerate(lines)]


def uniform_rows(wb, source, evidence, placements, row_limit):
    """Preserve authored line boundaries in equal-height rows; never soft-wrap.

    A relationship record occupies one row band. Its cells share the same
    band's start/end, with outside borders and no artificial internal borders.
    Content-map parts reconstruct the exact source, including explicit breaks.
    """
    from copy import copy
    from openpyxl.styles import Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    name = source.title
    ws = wb.create_sheet(index=wb.index(source)+1)
    ws.views = copy(source.views)
    ws.sheet_format = copy(source.sheet_format)
    ws.sheet_format.defaultRowHeight = UNIFORM_ROW_HEIGHT
    ws.sheet_format.customHeight = True
    ws.sheet_properties = copy(source.sheet_properties)
    for key, dim in source.column_dimensions.items():
        ws.column_dimensions[key] = copy(dim)
    prepared = {}; row_counts = {}; row_starts = {}; row_cursor = 1
    for address, placement in placements.items():
        cell = source[address]
        if cell.font.sz*1.25+2>UNIFORM_ROW_HEIGHT:
            raise ValueError('字号超过统一默认行高的承载能力，请统一调整整簿行高基准，不能截字')
        width = 0
        for col in range(cell.column, placement['end_col']+1):
            dim = source.column_dimensions.get(get_column_letter(col))
            width += column_pixels(dim.width if dim else source.sheet_format.defaultColWidth)
        indent_px = placement.get('indent', 0) * INDENT_STEP_PX
        lines = text_lines(cell.value, max(1, width - indent_px), cell.font.sz)
        prepared[address] = lines
        if placement.get('end_row', cell.row) == cell.row:
            row_counts[cell.row] = max(row_counts.get(cell.row, 1), len(lines))
    for address, placement in placements.items():
        cell = source[address]
        end_old = placement.get('end_row', cell.row)
        if end_old > cell.row:
            span_rows = sum(row_counts.get(rr, 1) for rr in range(cell.row, end_old + 1))
            need_rows = len(prepared[address])
            if need_rows > span_rows:
                row_counts[end_old] = row_counts.get(end_old, 1) + (need_rows - span_rows)
    for old_row in range(1, row_limit):
        row_starts[old_row] = row_cursor
        row_cursor += row_counts.get(old_row, 1)
    # A default height alone may be recalculated from the client font metrics.
    # Persist the SAME height for content, image reservation and blank rows so
    # fixed-size drawings cannot outgrow their row reservation in Excel.
    for row in range(1, row_cursor):
        ws.row_dimensions[row].height = UNIFORM_ROW_HEIGHT
    # Copy all visible styles, but outer record/panel borders only at the ends.
    for row in source:
        for cell in row:
            if cell.row not in row_starts:
                continue
            count = row_counts.get(cell.row, 1);start=row_starts[cell.row]
            for offset in range(count):
                target = ws.cell(start+offset, cell.column)
                target._style = copy(cell._style)
                border = copy(cell.border)
                if offset: border.top=Side()
                if offset<count-1: border.bottom=Side()
                target.border = border
                target.alignment = Alignment(horizontal=cell.alignment.horizontal or 'left',vertical='center',wrap_text=False,shrink_to_fit=False,indent=cell.alignment.indent or 0)
            if cell.comment: ws.cell(start,cell.column).comment=copy(cell.comment)
            if cell.hyperlink:
                target=ws.cell(start,cell.column);link=copy(cell.hyperlink);link.ref=target.coordinate;target._hyperlink=link
    mapped = {}
    for address, lines in prepared.items():
        old = source[address]; start = row_starts[old.row]; parts = []
        placement = placements[address]
        end_col = placement['end_col']
        end_old = placement.get('end_row', old.row)
        phys_end = row_starts[end_old] + row_counts.get(end_old, 1) - 1
        if placement.get('matrix_cell'):
            edge = Side(style='thin', color=placement.get('border_color', THEME['matrix_border']))
            align_h = old.alignment.horizontal or 'left'
            for rr in range(start, phys_end + 1):
                for cc in range(old.column, end_col + 1):
                    mcell = ws.cell(rr, cc)
                    if old.fill and old.fill.patternType:
                        mcell.fill = copy(old.fill)
                    mcell.font = copy(old.font)
                    mcell.alignment = Alignment(horizontal=align_h, vertical='center', wrap_text=False, shrink_to_fit=False)
                    mcell.border = Border(
                        left=edge if cc == old.column else Side(),
                        right=edge if cc == end_col else Side(),
                        top=edge if rr == start else Side(),
                        bottom=edge if rr == phys_end else Side(),
                    )
        bs = placement.get('bold_spans')
        for offset,(value,join) in enumerate(lines):
            cell=ws.cell(start+offset,old.column)
            line_spans = bs[offset] if (bs and offset < len(bs) and bs[offset]) else None
            if len(lines) == 1 and not isinstance(old.value, str):
                cell.value = old.value
            else:
                # Feishu's XLSX importer can drop cells written as inline rich text.
                cell.value = value
                cell.data_type = 's'
                text_length = len(value.rstrip(':：'))
                if (line_spans and len(line_spans) == 1 and not old.font.bold
                        and not value.startswith('=') and line_spans[0][0] == 0
                        and 0 < text_length <= line_spans[0][1]):
                    bold_font = copy(cell.font)
                    bold_font.bold = True
                    cell.font = bold_font
            parts.append({'cell':cell.coordinate,'join_before':join})
        if placement.get('matrix_cell'):
            if len(lines) == 1 and (phys_end > start or end_col > old.column):
                ws.merge_cells(start_row=start, start_column=old.column, end_row=phys_end, end_column=end_col)
            elif len(lines) > 1 and end_col > old.column:
                for offset in range(len(lines)):
                    ws.merge_cells(start_row=start+offset, start_column=old.column, end_row=start+offset, end_column=end_col)
        elif placement['table_cell'] and end_col>old.column:
            for offset in range(row_counts.get(old.row,1)):
                ws.merge_cells(start_row=start+offset,start_column=old.column,end_row=start+offset,end_column=end_col)
        mapped[address] = {'cell':parts[0]['cell'],'end_col':end_col,
                           'mode':'matrix' if placement.get('matrix_cell') else ('table' if placement['table_cell'] else ('lines' if len(parts)>1 else 'spill')),
                           'parts':parts,
                           'record_end_row':phys_end}
    for entry in evidence:
        if entry.get('kind') == 'composite':
            parts = []
            first_mapped = None
            end_col = 0
            end_row = 0
            for old_addr, join_prefix in entry['segments']:
                m = mapped[old_addr]
                if first_mapped is None:
                    first_mapped = m
                end_col = max(end_col, m['end_col'])
                end_row = max(end_row, m['record_end_row'])
                for idx, part in enumerate(m['parts']):
                    parts.append({'cell': part['cell'], 'join_before': join_prefix if idx == 0 else part['join_before']})
            entry.clear()
            entry.update({'cell': first_mapped['cell'], 'end_col': end_col, 'mode': 'matrix', 'parts': parts, 'record_end_row': end_row})
            continue
        old=entry['cell']
        if entry.get('kind') == 'image':
            from openpyxl.drawing.image import Image
            old_cell = source[old]
            entry['cell'] = f'{get_column_letter(old_cell.column)}{row_starts[old_cell.row]}'
            entry['end_row'] = row_starts[entry['end_row']]
            im = Image(entry['asset'])
            im.width, im.height = entry['width_px'], entry['height_px']
            ws.add_image(im, entry['cell'])
            ws.cell(entry['end_row'], entry['end_col'])
            continue
        if entry.get('comment'):
            entry['cell']=mapped[old]['cell']
        else:
            entry.clear();entry.update(mapped[old])
    wb.remove(source);ws.title=name
    return ws,row_cursor-1


def validate_image_clearance(ws, evidence):
    """Check actual saved row geometry, including a full blank row either side."""
    for entry in evidence:
        if entry.get('kind') != 'image':
            continue
        start = ws[entry['cell']].row
        end = entry['end_row']
        heights = [ws.row_dimensions[r].height for r in range(start-1, end+2)]
        if any(h != UNIFORM_ROW_HEIGHT for h in heights):
            raise ValueError('图片及上下空行必须明确写入统一行高，不能仅依赖默认高度')
        if sum(heights[1:-1]) * 96 / 72 + .001 < entry['height_px']:
            raise ValueError('图片高度超出预留行，可能遮蔽后续文字')
        if any(cell.value is not None for row in ws.iter_rows(min_row=start-1, max_row=end+1) for cell in row):
            raise ValueError('图片区域及上下间隔必须为空白行，不能遮蔽文字')


def render(spec, out_path, content_map_path=None):
    with calibrated_widths(spec.get('column_width_calibration')):
        return _render(spec, out_path, content_map_path)


def _render_config_table(wb, sheet, theme, content_map):
    from copy import copy
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    blocks = sheet.get('blocks', [])
    if len(blocks) != 1 or blocks[0].get('type', 'table') != 'table':
        raise ValueError(f"[{sheet['name']}] 正式配置表页须且仅须包含一张表格")
    block = blocks[0]
    header = [c['name'] if isinstance(c, dict) else str(c) for c in block.get('columns', [])]
    rows = block.get('rows', [])
    if len(header) < 2 or header[0] != '##var' or len(rows) < 2 or str(rows[0][0]) != '##type' or str(rows[1][0]) != '##':
        raise ValueError(f"[{sheet['name']}] 正式配置表首列前三行须依次为 ##var、##type、##")
    all_rows = [header] + rows
    ncols = len(header)
    if any(len(row) != ncols for row in all_rows):
        raise ValueError(f"[{sheet['name']}] 正式配置表各行列数须与表头一致")

    ws = wb.create_sheet(sheet['name'])
    ws.sheet_view.showGridLines = True
    ws.sheet_view.zoomScale = 100
    ws.freeze_panes = 'A4'
    ws.sheet_format.defaultRowHeight = 20

    font_size = 10
    base_font = Font(name=theme['font'], size=font_size, bold=False, color=theme['text'])
    header_fill = PatternFill('solid', fgColor=theme['header'])

    col_widths = []
    data_aligns = []
    for ci in range(ncols):
        max_px = max((text_pixels(line, font_size)
                      for row in all_rows
                      for line in str('' if row[ci] is None else row[ci]).split('\n')), default=0) + 16
        col_w = max(10, min(48, math.ceil(width_from_pixels(max_px))))
        col_widths.append(col_w)
        ws.column_dimensions[get_column_letter(ci + 1)].width = col_w
        max_data_disp = max((sum(2 if unicodedata.east_asian_width(ch) in ('W', 'F') else 1
                                 for ch in str('' if row[ci] is None else row[ci]))
                             for row in all_rows[3:]), default=0)
        data_aligns.append('left' if max_data_disp > 18 else 'center')

    evidence = content_map.setdefault(sheet['name'], [])
    for r_idx, row in enumerate(all_rows, start=1):
        max_h = 20
        for ci, raw_val in enumerate(row):
            cell = ws.cell(r_idx, ci + 1)
            text = '' if raw_val is None else str(raw_val)
            if text != '':
                cell.value = text
                cell.data_type = 's'
                evidence.append({'cell': cell.coordinate, 'end_col': ci + 1, 'mode': 'config', 'table_cell': True})
                _, h = text_geometry(text, column_pixels(col_widths[ci]), font_size, enforce_limit=False)
                if h > max_h:
                    max_h = h
            cell.font = copy(base_font)
            if r_idx <= 3:
                cell.fill = copy(header_fill)
                cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            else:
                cell.alignment = Alignment(horizontal=data_aligns[ci], vertical='center', wrap_text=True)
        ws.row_dimensions[r_idx].height = max_h

    ws.print_options.gridLines = True
    ws.print_area = f'A1:{get_column_letter(ncols)}{len(all_rows)}'
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A3
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


def _render(spec, out_path, content_map_path=None):
    from copy import copy
    from document_profiles import validate_profile
    from semantic_layout import validate_presentations
    from openpyxl import Workbook
    from openpyxl.comments import Comment
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    errors = validate_profile(spec)
    if errors:
        raise ValueError('；'.join(errors))
    validate_presentations(spec)
    theme = {**THEME, **spec.get('theme', {})}
    wb = Workbook(); wb.remove(wb.active)
    wb._named_styles['Normal'].font = Font(name='Calibri', size=11)
    sheets = list(spec['sheets'])
    if spec.get('toc', False) and len(sheets)>1:
        sheets.insert(0, {'name': spec.get('toc_name', '目录'), 'title': spec.get('title', '设计文档'), '_toc': True})
    content_map = {}
    for sheet in sheets:
        if sheet.get('layout') not in (None, 'concept-panels', 'config-table'):
            raise ValueError('未知工作表布局')
        if sheet.get('layout') == 'config-table':
            _render_config_table(wb, sheet, theme, content_map)
            continue
        panels = sheet.get('layout') == 'concept-panels'
        ws = wb.create_sheet(sheet['name'])
        ws.sheet_view.showGridLines = spec.get('show_grid_lines', False); ws.sheet_view.zoomScale = 100
        ws.sheet_format.defaultRowHeight = 18
        default, widths = sheet_widths(sheet, theme['size'])
        local_tables = panels or table_widths_conflict(sheet,theme['size'])
        ws.sheet_format.defaultColWidth = default
        for col, width in widths.items():
            ws.column_dimensions[get_column_letter(col)].width = width
        def pixels(start, end):
            return sum(column_pixels(widths.get(c, default)) for c in range(start, end+1))
        last_col = max([BODY_START+3]+list(widths))
        while pixels(BODY_START, last_col) < BODY_PIXEL_BUDGET:
            last_col += 1
        banner_pixels = 22 * column_pixels(DEFAULT_COLUMN_WIDTH)
        panel_right = last_col + int(panels)
        while pixels(2, panel_right) < banner_pixels:
            panel_right += 1
        ws.freeze_panes = 'B4'
        r = 2; block_start = BODY_START; last_was_heading = False
        panel_start = None; panel_header = None
        evidence = content_map.setdefault(sheet['name'], [])
        placements = {}
        image_rows = set()
        panel_padding_rows = set()

        def ref(cell, comment=False):
            if comment:
                return {'cell': cell.coordinate, 'comment': True}
            return {'cell': cell.coordinate, **placements[cell.coordinate]}

        def end_for(text, col, size=None, limit=None, indent=0):
            need=max(text_pixels(line,size or theme['size']) for line in str(text if text is not None else '').split('\n')) + indent * INDENT_STEP_PX
            end=col
            while content_capacity(pixels(col,end))<need:
                end+=1
                if end>16384:raise ValueError('完整表述超过Excel列数限制，请先整理源稿')
            return end

        def box(row, col, end, text, *, bold=False, fill=None, color=None, size=None, table_cell=False, indent=0, bold_spans=None):
            end=max(col,end)
            size=size or theme['size']
            end=max(end,end_for(text,col,size,indent=indent))
            cell=ws.cell(row,col,text)
            if isinstance(text,str):cell.data_type='s'
            cell.font=Font(name=theme['font'],size=size,bold=bold,color=color or theme['text'])
            cell.alignment=Alignment(horizontal='left',vertical='center',wrap_text=False,shrink_to_fit=False,indent=indent)
            for c in range(col,end+1):
                part=ws.cell(row,c)
                if fill:part.fill=PatternFill('solid',fgColor=fill)
            placement={'end_col':end,'mode':'spill','table_cell':table_cell}
            if indent:
                placement['indent']=indent
            if bold_spans:
                placement['bold_spans']=bold_spans
            placements[cell.coordinate]=placement
            return cell

        def gap(count=1):
            nonlocal r
            trailing=0
            for rr in range(r-1,3,-1):
                if rr in image_rows or rr in panel_padding_rows or any(ws.cell(rr,c).value is not None for c in range(1,panel_right+1)):break
                trailing+=1
            r+=max(0,count-trailing)

        def prose(text, *, bold=False, fill=None, col=None, size=None, track=True, indent=0, gap_after=None, bold_spans=None):
            nonlocal r, last_was_heading
            last_was_heading = False
            col = block_start if col is None else col
            cell = box(r, col, last_col, text, bold=bold, fill=fill, size=size, indent=indent, bold_spans=bold_spans)
            if track: evidence.append(ref(cell))
            r += 1
            if (bold if gap_after is None else gap_after): gap()
            return cell

        def heading(text, major, col=None):
            nonlocal r, last_was_heading
            if r>4 and not last_was_heading: gap(2 if major else 1)
            last_was_heading = True
            col = col if col is not None else (BODY_START if panels or not major else 2)
            size = 10.5 if major else 11
            end = end_for(text, col, size)
            cell = box(r,col,end,text,bold=True,size=size,
                       fill=theme['section'] if major and not panels else None,
                       color=theme['section_text'] if major and not panels else None)
            evidence.append(ref(cell)); r += 1
            gap()

        def table(block):
            nonlocal r, last_was_heading
            if block.get('title'): heading(block['title'],False)
            gap()
            columns = [c if isinstance(c,dict) else {'name':c} for c in block['columns']]
            native=[(block_start+i,block_start+i) for i in range(len(columns))]
            values=[[c['name'] for c in columns]]+block.get('rows',[])
            fits=all(end_for(row[i],a)<=b for row in values for i,(a,b) in enumerate(native))
            ranges=native if fits and not local_tables and not block.get('column_spans') else local_table_ranges(block,block_start,last_col,widths,default,theme['size'])
            table_left, table_right = ranges[0][0], ranges[-1][1]
            record_edge = Side(style='thin', color=theme['record_border']) if spec.get('table_borders', True) else None
            for ci,col in enumerate(columns):
                cell=box(r,*ranges[ci],col['name'],fill=theme['header'],table_cell=True)
                evidence.append(ref(cell))
            r+=1
            cell_spans = block.get('cell_bold_spans') or {}
            for ri, values in enumerate(block.get('rows',[])):
                for ci,value in enumerate(values):
                    pending=isinstance(value,str) and ('【待定】' in value or value in ('待定','待评审','待核对'))
                    cell=box(r,*ranges[ci],value,bold=columns[ci].get('role') in ('key','group'),
                             fill=theme['pending'] if pending else None,table_cell=True,
                             bold_spans=cell_spans.get(f'{ri},{ci}'))
                    evidence.append(ref(cell))
                if record_edge is not None:
                    for c in range(table_left, table_right + 1):
                        ws.cell(r, c).border = Border(
                            left=record_edge if c == table_left else Side(),
                            right=record_edge if c == table_right else Side(),
                            top=record_edge,
                            bottom=record_edge,
                        )
                r+=1
            last_was_heading=False;gap()

        def matrix_box(row, end_row, col, end_col, text, *, bold=False, fill='FFFFFF', align='left'):
            cell = ws.cell(row, col, text)
            if isinstance(text, str):
                cell.data_type = 's'
            cell.font = Font(name=theme['font'], size=theme['size'], bold=bold, color=theme['text'])
            cell.alignment = Alignment(horizontal=align, vertical='center', wrap_text=False, shrink_to_fit=False)
            pfill = PatternFill('solid', fgColor=fill)
            for c in range(col, end_col + 1):
                ws.cell(row, c).fill = pfill
            placements[cell.coordinate] = {
                'end_col': end_col,
                'end_row': end_row,
                'mode': 'matrix',
                'table_cell': False,
                'matrix_cell': True,
                'border_color': theme['matrix_border'],
            }
            return cell

        def matrix(block):
            nonlocal r, last_was_heading
            from semantic_layout import matrix_structure
            ms = matrix_structure(block)
            if ms['heading_above']:
                heading(ms['heading_above'], False)
            gap()
            ranges = local_matrix_ranges(block, block_start, widths, default, theme['size'])
            stub_cols = ms['stub_cols']
            header_rows = ms['header_rows']
            n_rows = ms['n_rows']
            top_r = r
            leaf_r = r + header_rows - 1
            data_r = r + header_rows

            corner_cell = None
            split_corner_cells = []
            if ms['stub_header_mode'] == 'split_corner':
                for ci in range(stub_cols):
                    split_corner_cells.append(
                        matrix_box(top_r, leaf_r, ranges[ci][0], ranges[ci][1],
                                   ms['stub_cols_spec'][ci]['name'],
                                   bold=True, fill=theme['header'], align='center')
                    )
            else:
                corner_cell = matrix_box(
                    top_r, leaf_r, ranges[0][0], ranges[stub_cols - 1][1],
                    '' if ms['corner_text'] is None else ms['corner_text'],
                    bold=True, fill=theme['header'], align='center',
                )

            top_group_cells = []
            if header_rows == 2:
                for grp_text, s_vi, e_vi in ms['top_col_groups']:
                    top_group_cells.append(
                        matrix_box(top_r, top_r,
                                   ranges[stub_cols + s_vi][0], ranges[stub_cols + e_vi][1],
                                   grp_text, bold=True, fill=theme['header'], align='center')
                    )

            leaf_hdr_cells = []
            for vi, (leaf_text, _, _) in enumerate(ms['leaf_col_headers']):
                ci = stub_cols + vi
                leaf_hdr_cells.append(
                    matrix_box(leaf_r, leaf_r, ranges[ci][0], ranges[ci][1],
                               leaf_text, bold=True, fill=theme['header'], align='center')
                )

            stub_group_cells = []
            row_to_stub_group_cell = {}
            if stub_cols == 2:
                for grp_text, s_ri, e_ri in ms['stub_row_groups']:
                    gcell = matrix_box(
                        data_r + s_ri, data_r + e_ri, ranges[0][0], ranges[0][1],
                        grp_text, bold=True, fill=theme['matrix_stub'], align='center',
                    )
                    stub_group_cells.append(gcell)
                    for ri in range(s_ri, e_ri + 1):
                        row_to_stub_group_cell[ri] = gcell

            leaf_stub_col = 1 if stub_cols == 2 else 0
            leaf_stub_cells = []
            for ri, (leaf_text, _, _) in enumerate(ms['leaf_row_stubs']):
                leaf_stub_cells.append(
                    matrix_box(data_r + ri, data_r + ri,
                               ranges[leaf_stub_col][0], ranges[leaf_stub_col][1],
                               leaf_text, bold=True, fill=theme['matrix_stub'], align='center')
                )

            body_cells = []
            for ri, body_row in enumerate(ms['body_rows']):
                row_refs = []
                for vi, value in enumerate(body_row):
                    ci = stub_cols + vi
                    pending = isinstance(value, str) and ('【待定】' in value or value in ('待定', '待评审', '待核对'))
                    stripped = '' if value is None else str(value).strip()
                    align = 'center' if stripped in ('', '—', '-', '–') else 'left'
                    bcell = matrix_box(
                        data_r + ri, data_r + ri, ranges[ci][0], ranges[ci][1],
                        value, bold=False, fill=theme['pending'] if pending else 'FFFFFF', align=align,
                    )
                    row_refs.append(bcell)
                body_cells.append(row_refs)

            if ms['title'] and not ms['heading_above'] and corner_cell is not None:
                evidence.append(ref(corner_cell))

            depth = ms['depth']
            mode = ms['stub_header_mode']
            if mode == 'corner':
                evidence.append(ref(corner_cell))
            elif mode == 'split_corner':
                for scell in split_corner_cells:
                    evidence.append(ref(scell))
            elif mode == 'axis_composite':
                evidence.append({
                    'kind': 'composite',
                    'segments': [
                        (stub_group_cells[0].coordinate, ''),
                        (top_group_cells[0].coordinate, ms['axis_sep']),
                    ],
                })
            elif mode == 'comment':
                targets = [stub_group_cells[0]] if depth == 1 else [stub_group_cells[0], leaf_stub_cells[0]]
                for col_spec, target in zip(ms['stub_cols_spec'], targets):
                    target.comment = Comment(col_spec['name'], '原文列名')
                    evidence.append(ref(target, True))

            for vi, (_, leaf_sep, g_idx) in enumerate(ms['leaf_col_headers']):
                if leaf_sep is not None:
                    evidence.append({
                        'kind': 'composite',
                        'segments': [
                            (top_group_cells[g_idx].coordinate, ''),
                            (leaf_hdr_cells[vi].coordinate, leaf_sep),
                        ],
                    })
                else:
                    evidence.append(ref(leaf_hdr_cells[vi]))

            for ri, (_, row_sep, _) in enumerate(ms['leaf_row_stubs']):
                if depth == 2:
                    evidence.append(ref(row_to_stub_group_cell[ri]))
                    evidence.append(ref(leaf_stub_cells[ri]))
                elif row_sep is not None:
                    evidence.append({
                        'kind': 'composite',
                        'segments': [
                            (row_to_stub_group_cell[ri].coordinate, ''),
                            (leaf_stub_cells[ri].coordinate, row_sep),
                        ],
                    })
                else:
                    evidence.append(ref(leaf_stub_cells[ri]))
                for bcell in body_cells[ri]:
                    evidence.append(ref(bcell))

            r = data_r + n_rows
            last_was_heading = False
            gap()

        def inline_start(pairs, col):
            # A stable sibling anchor, with each label intact on its own row.
            return max([col]+[end_for(label,col) for label,body in pairs])+1

        def inline_pair(label, body, col, start):
            first=box(r,col,start-1,label,bold=True)
            second=box(r,start,last_col,body)
            return first,second

        def narrative(block):
            nonlocal r,last_was_heading
            if block.get('title'):heading(block['title'],False)
            columns=[c['name'] if isinstance(c,dict) else c for c in block['columns']]
            depth=block.get('hierarchy_columns',1)
            headers=[None]*len(columns);data=[];previous=None;labels=[None]*depth
            shared_start=inline_start([(v[0],v[1]) for v in block.get('rows',[])],block_start) if block.get('inline_labels') else None
            for values in block.get('rows',[]):
                refs=[]
                if block.get('inline_labels'):
                    cells=inline_pair(values[0],values[1],block_start,shared_start);r+=1
                    for i,cell in enumerate(cells):
                        if headers[i] is None:
                            cell.comment=Comment(columns[i],'原文列名');headers[i]=ref(cell,True)
                        refs.append(ref(cell))
                else:
                    for i in range(depth):
                        if previous is None or values[:i+1]!=previous[:i+1]:
                            if previous is not None and i==0:gap()
                            labels[i]=prose(values[i],bold=True,col=block_start+i,track=False)
                        if headers[i] is None:
                            labels[i].comment=Comment(columns[i],'原文列名');headers[i]=ref(labels[i],True)
                        refs.append(ref(labels[i]))
                    for i in range(depth,len(columns)):
                        if len(columns)-depth>1:
                            label=prose(columns[i],bold=True,col=block_start+depth,size=9.5,track=False)
                            headers[i]=headers[i] or ref(label)
                        cell=prose(values[i],col=block_start+depth+(len(columns)-depth>1),track=False)
                        if headers[i] is None:
                            cell.comment=Comment(columns[i],'原文列名');headers[i]=ref(cell,True)
                        refs.append(ref(cell))
                    previous=values
                data.extend(refs)
            for i,item in enumerate(headers):
                if item is None:headers[i]=ref(prose(columns[i],track=False))
            evidence.extend(headers);evidence.extend(data);last_was_heading=False;gap()

        def compact_rules(block):
            nonlocal r,last_was_heading
            if block.get('title'):heading(block['title'],False)
            columns=[c['name'] if isinstance(c,dict) else c for c in block['columns']]
            rows=block.get('rows',[]);depth=block.get('hierarchy_columns',1)
            headers=[None]*len(columns);labels=[None]*depth;data=[];previous=None;runs={}
            for level in range(depth):
                begin=0
                for end in range(1,len(rows)+1):
                    if end==len(rows) or rows[end][:level+1]!=rows[begin][:level+1]:
                        for i in range(begin,end):runs[i,level]=end-begin
                        begin=end
            sibling_pairs={}
            for ri,values in enumerate(rows):
                if runs[ri,depth-1]==1:
                    sibling_pairs.setdefault(tuple(values[:depth-1]),[]).append((values[depth-1],values[-1]))
            shared_starts={}
            for ri,values in enumerate(rows):
                refs=[];col=block_start
                for i in range(depth):
                    changed=previous is None or values[:i+1]!=previous[:i+1]
                    if runs[ri,i]>1:
                        if changed:labels[i]=prose(values[i],bold=True,col=col,track=False)
                        col+=1
                    elif i==depth-1:
                        key=(tuple(values[:i]),col)
                        if key not in shared_starts:
                            shared_starts[key]=inline_start(sibling_pairs[tuple(values[:i])],col)
                        labels[i],cell=inline_pair(values[i],values[-1],col,shared_starts[key])
                        col=None
                    else:
                        end=end_for(values[i],col,limit=max(col,last_col-3))
                        labels[i]=box(r,col,end,values[i],bold=True);col=end+1
                    if headers[i] is None:
                        labels[i].comment=Comment(columns[i],'原文列名');headers[i]=ref(labels[i],True)
                    refs.append(ref(labels[i]))
                if col is not None:cell=box(r,col,last_col,values[-1])
                if isinstance(values[-1],str) and ('【待定】' in values[-1] or values[-1] in ('待定','待评审','待核对')):
                    cell.fill=PatternFill('solid',fgColor=theme['pending'])
                if headers[-1] is None:
                    cell.comment=Comment(columns[-1],'原文列名');headers[-1]=ref(cell,True)
                refs.append(ref(cell));r+=1;data.extend(refs);previous=values
            for i,item in enumerate(headers):
                if item is None:headers[i]=ref(prose(columns[i],track=False))
            evidence.extend(headers);evidence.extend(data);last_was_heading=False;gap()

        def diagram(block):
            nonlocal r, last_was_heading
            from image_assets import inspect_image
            info = inspect_image(block, spec.get('_source_dir'), BODY_PIXEL_BUDGET)
            gap()
            count = math.ceil(info['height_px'] / (UNIFORM_ROW_HEIGHT * 96 / 72))
            end = block_start
            while pixels(block_start, end) < info['width_px']:
                end += 1
            evidence.append({'kind': 'image', 'cell': f'{get_column_letter(block_start)}{r}',
                             'end_col': end, 'end_row': r + count - 1, **info})
            image_rows.update(range(r, r + count))
            r += count
            last_was_heading = False
            gap()

        def close_panel():
            nonlocal panel_start,panel_header,r
            if panel_start is None:return
            right=max([panel_right]+[p['end_col']+(1 if p.get('table_cell') or p.get('matrix_cell') else 0)
                                     for addr,p in placements.items() if panel_start<=ws[addr].row<r]+
                      [e['end_col'] for e in evidence if e.get('kind')=='image' and panel_start<=ws[e['cell']].row<r])
            end=r-1
            while end>panel_start and end not in image_rows and not any(ws.cell(end,c).value is not None for c in range(1,right+1)):end-=1
            if any(placements.get(ws.cell(end,c).coordinate,{}).get('table_cell')
                   or placements.get(ws.cell(end,c).coordinate,{}).get('matrix_cell')
                   for c in range(2,right+1)):
                end+=1
                panel_padding_rows.add(end)
                r=max(r,end+1)
            edge=Side(style='thin',color='68727C')
            for rr in range(panel_start,end+1):
                for cc in range(2,right+1):
                    cell=ws.cell(rr,cc)
                    if cell.fill.patternType is None:cell.fill=PatternFill('solid',fgColor='FFFFFF')
                    border=copy(cell.border)
                    if cc==2:border.left=edge
                    if cc==right:border.right=edge
                    if rr==panel_start:border.top=edge
                    if rr in (panel_header,end):border.bottom=edge
                    cell.border=border
            panel_start=None;panel_header=None

        title=sheet.get('title') or sheet['name']
        title_cell=box(r,2,panel_right,title,bold=True,fill=theme['title'],color=theme['title_text'],size=12)
        evidence.append(ref(title_cell))
        r+=2
        if sheet.get('_toc'):
            for line in spec.get('summary','').splitlines():prose(line)
            for item in spec['sheets']:
                cell=prose(item['name']);cell.hyperlink=f"#'{item['name'].replace(chr(39),chr(39)*2)}'!B2"
                cell.font=Font(name=theme['font'],size=theme['size'],color=theme['link'],underline='single')
                if item.get('purpose'):prose(item['purpose'],col=BODY_START+1)
                gap()
        else:
            if sheet is sheets[0] and spec.get('summary'):
                for line in spec['summary'].splitlines():prose(line)
                gap()
            if sheet.get('purpose'):prose(sheet['purpose']);gap()
            prev_kind=None; prev_list_item=False
            for block in sheet.get('blocks',[]):
                kind=block.get('type','table');block_start=BODY_START+block_indent(block)
                if panels and kind=='h1':
                    close_panel()
                    if r>4:gap(2)
                    panel_start=r;panel_header=r
                if kind=='table':
                    {'table':table,'matrix':matrix,'prose':narrative,'compact-rules':compact_rules}[block['presentation']](block)
                elif kind in ('h1','h2'):heading(block['text'],kind=='h1',block_start if block.get('indent') else None)
                elif kind=='callout':
                    if r>4 and not last_was_heading: gap()
                    prose(block['text'],bold=True,fill=theme['pending'])
                elif kind=='note':
                    if prev_kind=='note' and not (prev_list_item and bool(block.get('list_item'))):
                        gap()
                    if block.get('lead_in') and '\n' in block['text']:
                        head, body = block['text'].split('\n', 1)
                        body_spans = block['bold_spans'][1:] if block.get('bold_spans') else None
                        prose(head, bold=True, gap_after=False)
                        prose(body, indent=2, bold_spans=body_spans)
                    else:
                        prose(block['text'],bold=block.get('emphasis',False),bold_spans=block.get('bold_spans'))
                elif kind=='image':diagram(block)
                elif kind=='spacer':gap()
                else:raise ValueError(f'未知内容块：{kind}')
                prev_kind=kind
                prev_list_item=bool(block.get('list_item')) if kind=='note' else False
        close_panel()
        sheet_right=max([panel_right]+[p['end_col'] for p in placements.values()]+
                        [e['end_col'] for e in evidence if e.get('kind')=='image'])
        if sheet_right>placements[title_cell.coordinate]['end_col']:
            for c in range(placements[title_cell.coordinate]['end_col']+1,sheet_right+1):
                ws.cell(title_cell.row,c).fill=PatternFill('solid',fgColor=theme['title'])
            placements[title_cell.coordinate]['end_col']=sheet_right
        ws,final_row=uniform_rows(wb,ws,evidence,placements,r)
        validate_image_clearance(ws,evidence)
        ws.print_options.gridLines=False;ws.print_area=f'A1:{get_column_letter(max(sheet_right,ws.max_column))}{final_row}'
        ws.sheet_properties.pageSetUpPr.fitToPage=True
        ws.page_setup.orientation='landscape';ws.page_setup.paperSize=ws.PAPERSIZE_A3
        ws.page_setup.fitToWidth=1;ws.page_setup.fitToHeight=0
    layout_rows={ws.title:ws.max_row for ws in wb}
    wb.save(out_path)
    if content_map_path:
        from pathlib import Path
        Path(content_map_path).write_text(json.dumps(content_map,ensure_ascii=False,indent=2),encoding='utf-8')
    return layout_rows
