#!/usr/bin/env python3
"""把 Excel 表达稿（.md）或工作簿规格（.json）渲染为排版规范的 Excel 设计文档，并在渲染前做内容体检。

用法：
  python3 build_xlsx.py 稿.md --lint-only                # 审核阶段：只体检表达稿
  python3 build_xlsx.py 稿.md --plan-template layout.json # 模型逐块填写语义布局
  python3 build_xlsx.py 稿.md -o out.xlsx --layout-plan layout.json # 执行布局
  python3 build_xlsx.py 稿.md --dump-spec spec.json      # 导出中间规格（调试用）
  python3 build_xlsx.py 新稿.md --lint-only --compare 旧稿.md
                                                         # 修订时核对旧稿的键是否都还在
  python3 build_xlsx.py spec.json -o out.xlsx            # 也可直接给 JSON 规格
  python3 build_xlsx.py spec.json -o out.xlsx --source a.md [--source b.md]
                                                         # 额外核对源 md 标题覆盖

表达稿格式见 references/review-md-format.md，JSON 规格见 references/spec-format.md。依赖 openpyxl（缺失时给出安装提示）。
体检分 ERROR / WARN / INFO 三级：ERROR 阻止渲染（可用 --force 越过），WARN/INFO 只报告。
"""
import argparse
import json
import os
import re
import sys
import unicodedata
from collections import defaultdict

# ---------------------------------------------------------------- 体检规则

PROCESS_WORDS = re.compile(r"本轮|上一轮|上轮|上一版|上版|本次新增|本次修改|本次补充|新版|旧版")
DOC_META = re.compile(r"文档组织|文档结构|工作表分工|检验方式|编写方式|编写方法|阅读方式|阅读指引|本文档|本规范|本工作簿")
VAGUE_PHRASES = [
    "尽可能", "适当", "合理处理", "根据实际情况", "相关逻辑", "实现相应功能",
    "保证良好的体验", "良好的体验", "视情况", "酌情", "等等", "相应处理",
]
PENDING_MARK = "【待定】"
SHEET_NAME_ILLEGAL = re.compile(r"[\[\]\*\?/\\:]")


def disp_len(text):
    """显示宽度：全角计 2，半角计 1。"""
    n = 0
    for ch in str(text):
        n += 2 if unicodedata.east_asian_width(ch) in ("W", "F") else 1
    return n


def han_len(text):
    """按“汉字当量”计长度（半角字符折半），用于行长度建议。"""
    return disp_len(text) / 2


def sentence_count(text):
    parts = [p for p in re.split(r"[。！？；;]", str(text)) if p.strip()]
    return len(parts)


def _lint_config_table(sheet, add):
    name = sheet.get("name", "")
    where = f"[{name}]"
    if sheet.get("purpose"):
        add("ERROR", where, "正式配置表页仅保留单张 Luban 配置表，不能包含说明段落")
    blocks = sheet.get("blocks", [])
    if len(blocks) != 1 or blocks[0].get("type", "table") != "table":
        add("ERROR", where, "正式配置表页须且仅须包含一张表格")
        return
    block = blocks[0]
    cols = block.get("columns", [])
    rows = block.get("rows", [])
    if len(cols) < 2:
        add("ERROR", where, "正式配置表至少需要首列标记列与一列字段")
        return
    col_names = [c["name"] if isinstance(c, dict) else str(c) for c in cols]
    if col_names[0] != "##var":
        add("ERROR", where, "正式配置表首行首列须为 ##var")
    if any(not str(n).strip() for n in col_names[1:]):
        add("ERROR", where, "正式配置表 ##var 行存在空字段名")
    if len(set(col_names)) != len(col_names):
        add("ERROR", where, "正式配置表 ##var 行存在重名字段")
    if len(rows) < 2 or str(rows[0][0]) != "##type" or str(rows[1][0]) != "##":
        add("ERROR", where, "正式配置表第 2、3 行首列须依次为 ##type 与 ##")
        return
    for ri, row in enumerate(rows):
        if len(row) != len(cols):
            add("ERROR", f"{where} 第{ri + 2}行", f"列数 {len(row)} 与表头 {len(cols)} 不一致")
    if any(not str(v or "").strip() for v in rows[0][1:]):
        add("ERROR", where, "正式配置表 ##type 行存在空类型")
    for ri, row in enumerate(rows[2:], start=4):
        marker = str(row[0] or "").strip()
        if marker and not marker.startswith("#"):
            add("WARN", f"{where} 第{ri}行", f"数据行首列仅建议留空或填 # 注释，当前为「{marker}」")


def iter_tables(spec):
    for si, sheet in enumerate(spec.get("sheets", [])):
        if sheet.get("layout") == "config-table":
            continue
        for bi, block in enumerate(sheet.get("blocks", [])):
            if block.get("type", "table") == "table":
                yield si, sheet, bi, block


def lint(spec, sources=None, max_len=60, soft_len=30):
    issues = []  # (level, where, message)

    def add(level, where, msg):
        issues.append((level, where, msg))

    from document_profiles import validate_profile
    for message in validate_profile(spec):
        add("ERROR", "workbook", message)

    sheets = spec.get("sheets", [])
    if not sheets:
        add("ERROR", "workbook", "没有任何工作表")
    names = set()
    for sheet in sheets:
        name = sheet.get("name", "")
        if not name:
            add("ERROR", "workbook", "存在未命名工作表")
        if len(name) > 31:
            add("ERROR", f"[{name}]", "工作表名超过 31 字符（Excel 上限）")
        if SHEET_NAME_ILLEGAL.search(name):
            add("ERROR", f"[{name}]", "工作表名含非法字符 []*?/\\:")
        if name in names:
            add("ERROR", f"[{name}]", "工作表重名")
        names.add(name)
        if sheet.get("layout") == "config-table":
            _lint_config_table(sheet, add)
            continue
        if not sheet.get("blocks") and not sheet.get("purpose"):
            add("WARN", f"[{name}]", "工作表没有内容块")
        for block in sheet.get('blocks', []):
            if block.get('type') == 'image':
                from image_assets import inspect_image
                try:
                    inspect_image(block, spec.get('_source_dir'))
                except ValueError as exc:
                    add('ERROR', f'[{name}]图片', str(exc))

    for _, sheet, _, block in iter_tables(spec):
        if block.get("autofilter"):
            add("WARN", f"[{sheet.get('name')}]", "文档画板不自动启用 autofilter；本技能不提供数据筛选布局")

    seen_text = defaultdict(list)
    # 设计概要写成了文档说明：检验方式、文档组织、工作表分工等
    for si, sheet, bi, block in iter_tables(spec):
        if "概要" not in str(sheet.get("name", "")):
            continue
        cols = block.get("columns", [])
        idx = [i for i, c in enumerate(cols) if isinstance(c, dict) and c.get("role") in ("group", "key")]
        hits = []
        for row in block.get("rows", []):
            for i in idx:
                v = str(row[i] or "") if i < len(row) else ""
                if DOC_META.search(v) and v not in hits:
                    hits.append(v)
        if hits:
            add("WARN", f"[{sheet.get('name')}]", f"概要含文档编写／组织类条目（{'、'.join(hits[:5])}）——概要只讲设计：配套关系使用简短引用，编写过程留在【审核说明】，不另增目录页")
    # 过程措辞：业务正文不写修订过程，标准修订记录页允许真实变更历史。
    for sheet in sheets:
        if sheet.get("layout") == "config-table" or sheet.get("name") in {"日志", "日志（修订记录）", "修订记录", "文档修订记录"}:
            continue
        hits = []
        for bi, block in enumerate(sheet.get("blocks", [])):
            texts = []
            if block.get("type", "table") == "table":
                for row in block.get("rows", []):
                    texts.extend(str(c) for c in row if c)
            else:
                texts.append(str(block.get("text") or ""))
            for t in texts:
                m = PROCESS_WORDS.search(t)
                if m:
                    hits.append(f"「{m.group(0)}」{t[:16]}…")
        for k in ("intro", "desc", "description"):
            if sheet.get(k) and PROCESS_WORDS.search(str(sheet[k])):
                hits.append(f"「{PROCESS_WORDS.search(str(sheet[k])).group(0)}」（工作表说明）")
        if hits:
            add("WARN", f"[{sheet.get('name')}]", f"导出内容含修订过程措辞 {len(hits)} 处（{'；'.join(hits[:3])}）——真实修订历史归修订记录页，编辑说明留在【审核说明】，业务正文写成一次成型的结论")
    for si, sheet, bi, block in iter_tables(spec):
        is_matrix = block.get("presentation") == "matrix" or bool(block.get("_matrix_hint"))
        stub_count = block.get("hierarchy_columns", 1) if is_matrix else 0
        cols = block.get("columns", [])
        first = cols[0] if cols else ""
        first = first.get("name", "") if isinstance(first, dict) else first
        title = block.get("title") or f"第{bi + 1}块（首列「{first}」）"
        where0 = f"[{sheet.get('name')}]{title}"
        if not cols:
            add("ERROR", where0, "表格没有列定义")
            continue
        col_names = [c["name"] if isinstance(c, dict) else c for c in cols]
        roles = [(c.get("role", "text") if isinstance(c, dict) else "text") for c in cols]
        if len(set(col_names)) != len(col_names):
            add("ERROR", where0, "表头重名")
        group_idx = [i for i, r in enumerate(roles) if r == "group"]
        if len(group_idx) > 2:
            add("WARN", where0, f"分组列 {len(group_idx)} 个，检查是否存在必要且独立的分类维度；优先减少无效分类")
        rows = block.get("rows", [])
        if not rows:
            add("WARN", where0, "表格没有数据行")
        # 二级及以下分组列留空沿用：常见于一段话被切成续行
        if len(group_idx) >= 2:
            sub = set(group_idx[1:])
            cont = sorted({ri + 1 for ri, ci in block.get("_inherited", []) if ci in sub})
            if cont:
                add("INFO", where0, f"二级分类留空沿用上一行（第{'、'.join(map(str, cont[:8]))}{'…' if len(cont) > 8 else ''}行），检查归属是否明确；共享分类合理时沿用，不必为每条规则新建分类")
        # 键列为空：几乎总是续行
        key_idx = [i for i, r in enumerate(roles) if r == "key"]
        empty_key = [ri + 1 for ri, row in enumerate(rows) if len(row) == len(cols)
                     and any(not str(row[k] or "").strip() for k in key_idx)]
        if empty_key:
            add("WARN", where0, f"键列为空（第{'、'.join(map(str, empty_key[:8]))}行），关系表的键需明确；正文续行可以并入完整规则，不强制新增分类")
        # 字段表只有名字没有定义
        field_col = any(re.search(r"字段|参数", n) and r in ("key", "group", "short") for n, r in zip(col_names, roles))
        is_example = any(re.search(r"示例|样例|实例值", n) for n in col_names)
        model_profile = spec.get("structure_profile") == "designer-200"
        model_dictionary = model_profile and sheet.get("name") == "②数据设计"
        model_usage = (model_profile and sheet.get("name") == "①设计概要"
                       and any(re.search(r"要求|填写规则", n) for n in col_names))
        if field_col and not is_example and len(rows) >= 3:
            if not model_usage and not any(re.search(r"含义|作用|定义|说明|用途", n) for n in col_names):
                add("WARN", where0, "字段表没有含义／作用列——检查业务含义是否明确；仅补必要定义，不自动展开条件、来源或要求等级")
            elif not model_dictionary and not any(re.search(r"要求|必填|必需|必须|填写", n) for n in col_names):
                add("INFO", where0, "字段表没有要求列——仅检查是否遗漏影响设计结果的条件；无独立差异时无需新增要求列")
        # 未决选择按实际需要交代范围或影响，不强制分级
        if re.search(r"待定|待决|未决", f"{sheet.get('name', '')}{block.get('title') or ''}") and len(rows) >= 5:
            if not any(re.search(r"级别|优先|阻塞|分级|范围|影响|状态|选择|需要决定", n) for n in col_names):
                add("INFO", where0, f"待定事项 {len(rows)} 项——检查是否均为本期真实设计选择，按需说明范围与影响；不强制分级或补齐模板")
        for ri, row in enumerate(rows):
            where = f"{where0} 第{ri + 1}行"
            if len(row) != len(cols):
                add("ERROR", where, f"列数 {len(row)} 与表头 {len(cols)} 不一致")
                continue
            for ci, cell in enumerate(row):
                text = "" if cell is None else str(cell)
                role = roles[ci]
                if role == "group" and not text.strip():
                    add("ERROR", where, f"分组列「{col_names[ci]}」为空——请显式写出所属分类（相同值会自动合并）")
                if is_matrix and ci < stub_count:
                    if role not in ("group", "key") and not text.strip():
                        add("WARN", where, f"正交矩阵轴键「{col_names[ci]}」为空")
                elif not is_matrix and role in ("text",) and not text.strip():
                    add("WARN", where, f"「{col_names[ci]}」为空")
                if role == "text" and text.strip():
                    L = han_len(text)
                    if L > max_len:
                        add("INFO", where, f"「{col_names[ci]}」约 {L:.0f} 字，检查换行与行高；不为行长拆散完整规则")
                    elif L > soft_len:
                        add("INFO", where, f"「{col_names[ci]}」约 {L:.0f} 字，按完整设计单元组织")
                    if sentence_count(text) >= 3:
                        add("INFO", where, f"「{col_names[ci]}」含 {sentence_count(text)} 个分句，确认是否为同一完整规则；无需按标点拆行")
                    for p in VAGUE_PHRASES:
                        if p in text:
                            add("WARN", where, f"含空泛表述「{p}」，补判断标准或改写")
                    if len(text) >= 12 and block.get("presentation") not in ("table", "matrix") and not is_matrix:
                        seen_text[text.strip()].append(where)
        # 同表首个分组列只有 1 行的分类
        if group_idx and rows:
            g = group_idx[0]
            counts = defaultdict(int)
            for row in rows:
                if len(row) == len(cols):
                    counts[row[g]] += 1
            singles = [k for k, v in counts.items() if v == 1]
            if len(counts) > 3 and len(singles) / len(counts) > 0.6:
                add("INFO", where0, f"「{col_names[g]}」多数分类只有一行（{len(singles)}/{len(counts)}），检查是否为单条规则建了无意义分类")
            # 分组值不连续（同一分类被打散）
            order, last = [], None
            for row in rows:
                if len(row) != len(cols):
                    continue
                if row[g] != last:
                    order.append(row[g])
                    last = row[g]
            dup = {k for k in order if order.count(k) > 1}
            if dup:
                add("WARN", where0, f"分类被打散为不连续的多段：{'、'.join(map(str, dup))}——同类内容应集中")

    for text, wheres in seen_text.items():
        if len(wheres) > 1:
            add("WARN", "；".join(wheres[:3]), f"相同内容重复出现 {len(wheres)} 次：{text[:30]}…——同一规则只在权威位置定义")

    # 待定项统计
    pending = []
    for si, sheet, bi, block in iter_tables(spec):
        for ri, row in enumerate(block.get("rows", [])):
            for cell in row:
                if cell and PENDING_MARK in str(cell):
                    pending.append(f"[{sheet.get('name')}]{block.get('title') or ''} 第{ri + 1}行")
    if pending:
        add("INFO", "workbook", f"待定项 {len(pending)} 处：" + "；".join(pending[:8]) + ("…" if len(pending) > 8 else ""))

    # 源文档标题覆盖
    if sources:
        covered = set()
        for si, sheet in enumerate(spec.get("sheets", [])):
            for block in sheet.get("blocks", []):
                for s in block.get("source", []) or []:
                    covered.add(normalize_heading(s))
        all_headings = set()
        for path in sources:
            for level, heading in md_headings(path):
                if level == 1:
                    continue
                all_headings.add(normalize_heading(heading))
                if normalize_heading(heading) not in covered:
                    add("WARN", f"源:{path.split('/')[-1]}", f"标题「{heading}」未被任何块的 source 引用——确认已转写、已合并或有意不收录")
        stray = sorted(covered - all_headings)
        if stray:
            add("INFO", "source", "以下 source 条目不是任何源文档的 2～4 级标题，不参与覆盖核对（描述性条目可保留）：" + "、".join(stray[:10]))
    return issues


def normalize_heading(s):
    s = re.sub(r"^#+\s*", "", str(s)).strip()
    s = s.split("/")[-1].split("›")[-1].strip()
    return re.sub(r"\s+", "", s)


def md_headings(path):
    out, in_code = [], False
    with open(path, encoding="utf-8") as f:
        for line in f:
            if line.lstrip().startswith("```"):
                in_code = not in_code
                continue
            if in_code:
                continue
            m = re.match(r"^(#{1,4})\s+(.+?)\s*#*\s*$", line)
            if m:
                out.append((len(m.group(1)), m.group(2)))
    return out


# ---------------------------------------------------------------- 渲染

from canvas_layout import THEME, render


def require_openpyxl():
    try:
        import openpyxl  # noqa: F401
    except ImportError:
        sys.stderr.write(
            "缺少 openpyxl。安装任选其一：\n"
            "  python3 -m pip install --user openpyxl\n"
            "  python3 -m venv /tmp/xlsxenv && /tmp/xlsxenv/bin/pip install openpyxl  # 然后用 /tmp/xlsxenv/bin/python 运行本脚本\n"
        )
        sys.exit(2)


# ---------------------------------------------------------------- 入口

def _keys_and_text(spec):
    """收集各表键列（无键列时取首个分组列）的值，以及全稿文字。"""
    keys, text = {}, []
    for si, sheet, bi, block in iter_tables(spec):
        is_matrix = block.get("presentation") == "matrix" or bool(block.get("_matrix_hint"))
        stub_count = block.get("hierarchy_columns", 1) if is_matrix else 0
        cols = block.get("columns", [])
        roles = [(c.get("role", "text") if isinstance(c, dict) else "text") for c in cols]
        idx = [i for i, r in enumerate(roles) if r == "key"] or [i for i, r in enumerate(roles) if r == "group"][:1]
        for row in block.get("rows", []):
            text.extend(str(c) for c in row if c)
            for i in idx:
                if i < len(row) and row[i]:
                    keys.setdefault(str(row[i]).strip(), f"[{sheet.get('name')}]{block.get('title') or ''}")
    return keys, "\n".join(text)


def compare_keys(old_spec, new_spec):
    """旧稿的键在新稿中消失：拆开合并键（、，）后逐项找。"""
    old_keys, _ = _keys_and_text(old_spec)
    new_keys, new_text = _keys_and_text(new_spec)
    new_parts = set()
    for k in new_keys:
        new_parts.update(x.strip() for x in re.split(r"[、，,／/]", k) if x.strip())
    gone, demoted = defaultdict(list), defaultdict(list)
    for k, where in old_keys.items():
        if k in new_keys:
            continue
        parts = [x.strip() for x in re.split(r"[、，,／/]", k) if x.strip()]
        if all(x in new_parts for x in parts):
            continue
        (demoted if all(x in new_text for x in parts) else gone)[where].append(k)
    out = []
    for where, ks in gone.items():
        out.append(("WARN", f"对比旧稿 {where}", f"{len(ks)} 个键在新稿中不再出现（{'、'.join(ks[:10])}{'…' if len(ks) > 10 else ''}）——确认是合并、迁移还是经裁定删除"))
    for where, ks in demoted.items():
        out.append(("INFO", f"对比旧稿 {where}", f"{len(ks)} 个键不再作为键，只出现在其他单元格（{'、'.join(ks[:10])}{'…' if len(ks) > 10 else ''}）"))
    if not gone and not demoted:
        out.append(("INFO", "对比旧稿", f"旧稿 {len(old_keys)} 个键均在新稿中保留"))
    return out


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("spec")
    ap.add_argument("-o", "--out")
    ap.add_argument("--source", action="append", help="源 md 文件，核对标题覆盖（可多次）")
    ap.add_argument("--lint-only", action="store_true")
    ap.add_argument("--force", action="store_true", help="存在 ERROR 仍渲染")
    ap.add_argument("--quiet-info", action="store_true", help="不打印 INFO")
    ap.add_argument("--dump-spec", help="把解析得到的规格写成 JSON")
    ap.add_argument("--layout-plan", help="逐块语义排版方案 JSON")
    ap.add_argument("--plan-template", help="导出待逐块判断的排版清单，不渲染")
    ap.add_argument("--content-map", help="导出源内容到单元格/批注的核对映射")
    ap.add_argument("--compare", help="旧稿（.md/.json）：列出旧稿中有、新稿中消失的键，核对精炼时是否丢了定义")
    args = ap.parse_args()

    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    from excel_md import load_spec
    spec, parse_warns = load_spec(args.spec)
    from semantic_layout import inventory, apply_plan
    if args.plan_template:
        with open(args.plan_template, "w", encoding="utf-8") as f:
            json.dump({"blocks": inventory(spec)}, f, ensure_ascii=False, indent=2)
        return
    if args.layout_plan:
        with open(args.layout_plan, encoding="utf-8") as f:
            apply_plan(spec, json.load(f))
    if args.dump_spec:
        with open(args.dump_spec, "w", encoding="utf-8") as f:
            json.dump(spec, f, ensure_ascii=False, indent=2)

    issues = [("WARN", "解析", w) for w in parse_warns] + lint(spec, sources=args.source)
    if args.compare:
        old_spec, _ = load_spec(args.compare)
        issues += compare_keys(old_spec, spec)
    counts = defaultdict(int)
    for level, where, msg in issues:
        counts[level] += 1
        if level == "INFO" and args.quiet_info:
            continue
        print(f"{level:5} {where}: {msg}")
    print(f"体检：ERROR {counts['ERROR']} / WARN {counts['WARN']} / INFO {counts['INFO']}")

    if args.lint_only or (args.dump_spec and not args.out):
        sys.exit(1 if counts["ERROR"] else 0)
    if not args.out:
        ap.error("渲染需要 -o 输出路径")
    if counts["ERROR"] and not args.force:
        print("存在 ERROR，未渲染（修正规格或加 --force）")
        sys.exit(1)
    require_openpyxl()
    layout_rows = render(spec, args.out, content_map_path=args.content_map)
    print("版面行数：" + "；".join(f"{name} {rows}" for name, rows in layout_rows.items()))
    for name, rows in layout_rows.items():
        if "概要" in name and rows > 100:
            print(f"INFO  [{name}] 占用 {rows} 行：检查是否存在无独立价值的分类和重复；不得为缩短版面删除必要规则或缩小字号")
    print(f"已生成：{args.out}")


if __name__ == "__main__":
    main()
