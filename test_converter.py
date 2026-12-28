from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
from unittest import TestCase, main
from zipfile import ZipFile

from openpyxl import load_workbook
from PIL import Image
from converter import convert, manuscript


class ManuscriptTest(TestCase):
    def test_desktop_batch_overwrites_existing_workbook(self):
        with TemporaryDirectory() as folder:
            root = Path(folder).resolve()
            source = root / "sample.md"
            source.write_text("# Sample\n\n## Rules\n\nUpdated content\n", encoding="utf-8")
            output = root / "sample.xlsx"
            output.write_bytes(b"old output")
            app = Path(__file__).with_name("app.py")
            subprocess.run([sys.executable, str(app), "--output", str(root), str(source)], check=True)
            workbook = load_workbook(output)
            self.assertIn("Updated content", [cell.value for row in workbook.active for cell in row])
            workbook.close()
            self.assertEqual(set(root.iterdir()), {source, output})

    def test_images_and_editable_fields_survive_repeat_export(self):
        with TemporaryDirectory() as folder:
            root = Path(folder)
            image = root / "图 1.png"
            Image.new("RGB", (48, 32), "#127064").save(image)
            path = root / "示例-待转化.md"
            path.write_text(
                "# 示例\n\n# 工作表：数据\n\n## 字段\n\n"
                "| 名称 | 值 |\n| --- | --- |\n| 示例 | =1+1 |\n\n"
                "![图](<图 1.png>)\n\n[矢量原图](图.svg)\n\n"
                "# 【审核说明】\n\n依据见[字段](#字段)。\n", encoding="utf-8-sig")
            out = root / "工作簿"
            first, _ = convert(path, out)
            edited = path.read_text(encoding="utf-8-sig").replace("=1+1", "=2+2")
            path.write_text(edited, encoding="utf-8-sig")
            second, _ = convert(path, out)
            self.assertEqual(first, out.resolve() / "示例.xlsx")
            self.assertEqual(first, second)
            workbook = load_workbook(second)
            values = {c.value: c for row in workbook.active for c in row if c.value is not None}
            workbook.close()
            self.assertEqual(values["=2+2"].data_type, "s")
            self.assertNotIn("=1+1", values)
            self.assertNotIn("审核说明", values)
            self.assertFalse(any("矢量原图" in str(value) for value in values))
            with ZipFile(first) as workbook:
                self.assertEqual(workbook.read("xl/media/image1.png"), image.read_bytes())
            saved = second.read_bytes()
            image.unlink()
            with self.assertRaisesRegex(ValueError, "图片不存在"):
                convert(path, out)
            self.assertEqual(second.read_bytes(), saved)
            self.assertEqual(list(out.resolve().iterdir()), [second])

    def test_top_level_review_in_legacy_manuscript(self):
        spec, _ = manuscript("# 旧稿\n## 数据\n正文\n# 【审核说明】\n## 来源\n仅限审核")
        self.assertEqual([sheet["name"] for sheet in spec["sheets"]], ["数据"])
        self.assertNotIn("仅限审核", str(spec))

    def test_review_is_skipped_and_following_sheet_resumes(self):
        with TemporaryDirectory() as folder:
            root = Path(folder)
            path = root / "文档.md"
            path.write_text(
                "# 主稿\n\n# 工作表：正文\n\n选择[移动](#移动)和[等待](规则.md)。\n\n"
                "| 参数 | 意义 |\n| --- | --- |\n| 速度 | [每秒距离](a.md) |\n\n"
                "# 【审核说明】\n## 来源\n[仅供审核](来源.md)\n"
                "![仅供审核](缺失的审核配图.png)\n"
                "```\n# 工作表：示例伪标题\n```\n"
                "# 工作表：后续\n\n恢复导出\n", encoding="utf-8")
            output, _ = convert(path, root)
            book = load_workbook(output)
            self.assertEqual(book.sheetnames, ["正文", "后续"])
            cells = [c for sheet in book for row in sheet for c in row if c.value is not None]
            values = [str(c.value) for c in cells]
            self.assertIn("选择移动和等待。", values)
            self.assertIn("每秒距离", values)
            self.assertIn("恢复导出", values)
            self.assertFalse(any(c.hyperlink for c in cells))
            self.assertNotRegex("\n".join(values), r"审核|引用索引|来源|〔\d+〕")
            book.close()

    def test_table_renders_per_record_outer_borders_without_header_or_internal_lines(self):
        with TemporaryDirectory() as folder:
            root = Path(folder)
            path = root / "语句空位-待转化.md"
            path.write_text(
                "# 示例\n\n# 工作表：细节设计\n\n## 语句空位填写规则\n\n"
                "<!-- roles: group, key, short, text, text -->\n"
                "| 所属段落 | 语句空位 | 空位形态 | 标签填入规则 | 运行值填入规则 |\n"
                "| --- | --- | --- | --- | --- |\n"
                "| 开始段 | 开始时间 | 值空位 | — | 必填：<br>1. 填入当前回合与逻辑步。<br>2. 指定起播秒时一并填入。 |\n"
                "| 过程段 | 持续时间 | 标签空位 | 指定持续时长时填入。 | — |\n",
                encoding="utf-8",
            )
            output, _ = convert(path, root)
            wb = load_workbook(output)
            ws = wb["细节设计"]
            cells = {c.value: c for row in ws for c in row if c.value is not None}
            header_row = cells["所属段落"].row
            first_start = cells["开始时间"].row
            second_row = cells["持续时间"].row
            self.assertEqual(first_start, header_row + 1)
            self.assertEqual(second_row, first_start + 3)

            table_cols = [c.column for c in ws[header_row] if c.fill.fgColor.rgb[-6:] == "E5EDF5"]
            left_col, right_col = min(table_cols), max(table_cols)

            # 表头保持浅蓝底，不画上/左/右外框线
            for col in range(left_col, right_col + 1):
                hb = ws.cell(header_row, col).border
                self.assertIsNone(hb.top.style)
                self.assertIsNone(hb.left.style)
                self.assertIsNone(hb.right.style)

            # 第一条逻辑记录展开为 3 个物理行：整体画一圈细外框，内部无行间横线与列间竖线
            for r in range(first_start, first_start + 3):
                self.assertEqual(ws.cell(r, left_col).border.left.style, "thin")
                self.assertEqual(ws.cell(r, right_col).border.right.style, "thin")
                for col in range(left_col, right_col + 1):
                    b = ws.cell(r, col).border
                    if col > left_col:
                        self.assertIsNone(b.left.style)
                    if col < right_col and (r, col) not in {
                        (rng.min_row, rng.min_col)
                        for rng in ws.merged_cells.ranges
                        if rng.max_col == right_col
                    }:
                        self.assertIsNone(b.right.style)
                    if r == first_start:
                        self.assertEqual(b.top.style, "thin")
                        self.assertIsNone(b.bottom.style)
                    elif r == first_start + 1:
                        self.assertIsNone(b.top.style)
                        self.assertIsNone(b.bottom.style)
                    else:
                        self.assertIsNone(b.top.style)
                        self.assertEqual(b.bottom.style, "thin")

            # 第二条单行逻辑记录：同样完整闭合上下左右外框，内部无列竖线
            self.assertEqual(ws.cell(second_row, left_col).border.left.style, "thin")
            self.assertEqual(ws.cell(second_row, right_col).border.right.style, "thin")
            for col in range(left_col, right_col + 1):
                b = ws.cell(second_row, col).border
                self.assertEqual(b.top.style, "thin")
                self.assertEqual(b.bottom.style, "thin")
                if col > left_col:
                    self.assertIsNone(b.left.style)
            wb.close()

    def test_concept_panel_with_table_keeps_standard_pixel_width_and_bottom_clearance(self):
        with TemporaryDirectory() as folder:
            root = Path(folder)
            path = root / "概念页测试-待转化.md"
            path.write_text(
                "# 300-测试\n\n"
                "# 工作表：②Concept-概念（文本&关键字设定）\n\n"
                "<!-- sheet-layout: concept-panels -->\n\n"
                "## 设计目的思考\n\n"
                "本系统是唯一读取上游事件与实体数据的入口。\n\n"
                "## 系统关系思考\n\n"
                "| 系统或模型 | 职责与关系 |\n"
                "| --- | --- |\n"
                "| 实体行为决策、部队移动、技能 | 状态切换或行动发起时发出演出请求。 |\n"
                "| 演出任务转译 | 只读本系统输出的演出语句与演出任务定义表，直接换算主干任务实例字段。 |\n\n"
                "## 重要度思考\n\n"
                "集中收口实体读取与标签切档。\n",
                encoding="utf-8",
            )
            output, _ = convert(path, root)
            wb = load_workbook(output)
            ws = wb["②Concept-概念（文本&关键字设定）"]
            # Concept 页保持默认 8.43 列宽网格，面板右缘稳定在 W 列（23），不被内嵌表撑爆到 2000px+
            self.assertFalse(ws.column_dimensions)
            self.assertEqual(ws.max_column, 23)
            cells = {c.value: c for row in ws for c in row if c.value is not None}
            last_table_row = cells["演出任务转译"].row
            # 内嵌表末行保留黑色记录底框，其下一行作为面板内底留白承接灰色面板底框，两者不重合粘连
            self.assertEqual(ws.cell(last_table_row, 3).border.bottom.color.rgb[-6:], "000000")
            self.assertIsNone(ws.cell(last_table_row, 20).border.bottom.style)
            self.assertEqual(ws.cell(last_table_row + 1, 20).border.bottom.style, "thin")
            self.assertEqual(ws.cell(last_table_row + 1, 20).border.bottom.color.rgb[-6:], "68727C")
            # 相邻 Concept 分区之间仍保持 2 个空白行
            next_panel_row = cells["重要度思考"].row
            self.assertEqual(next_panel_row, last_table_row + 4)
            wb.close()

    def test_note_paragraph_spacing_and_bold_lead_in_indent(self):
        with TemporaryDirectory() as folder:
            root = Path(folder)
            path = root / "段落层次测试.md"
            path.write_text(
                "# 示例\n\n# 工作表：流程\n\n## 多段正文\n\n"
                "**1. 小标题一**：\\\n第一行正文\\\n第二行正文\n\n"
                "**2. 小标题二**：\\\n另一段正文\n\n"
                "普通第一段\n\n普通第二段\n\n"
                "- 列表甲\n- 列表乙\n",
                encoding="utf-8",
            )
            output, _ = convert(path, root)
            wb = load_workbook(output)
            ws = wb["流程"]
            cells = {c.value: c for row in ws for c in row if c.value is not None}

            h1 = cells["1. 小标题一："]
            b1_1 = cells["第一行正文"]
            b1_2 = cells["第二行正文"]
            h2 = cells["2. 小标题二："]
            b2_1 = cells["另一段正文"]
            p1 = cells["普通第一段"]
            p2 = cells["普通第二段"]
            li1 = cells["- 列表甲"]
            li2 = cells["- 列表乙"]

            # 首行加粗且不缩进，正文紧贴其下且轻缩进 indent=2
            self.assertTrue(h1.font.bold)
            self.assertEqual(h1.alignment.indent, 0)
            self.assertEqual(b1_1.row, h1.row + 1)
            self.assertEqual(b1_2.row, h1.row + 2)
            self.assertFalse(b1_1.font.bold)
            self.assertEqual(b1_1.alignment.indent, 2)
            self.assertEqual(b1_2.alignment.indent, 2)

            # 独立正文段落之间保留 1 个空白行
            self.assertEqual(h2.row, b1_2.row + 2)
            self.assertEqual(b2_1.row, h2.row + 1)
            self.assertEqual(p1.row, b2_1.row + 2)
            self.assertEqual(p2.row, p1.row + 2)

            # 段落与列表间保留空行，相邻列表项保持紧凑不额外加空行
            self.assertEqual(li1.row, p2.row + 2)
            self.assertEqual(li2.row, li1.row + 1)
            wb.close()

    def test_inline_bold_exports_as_plain_text_and_full_line_bold_keeps_its_style(self):
        with TemporaryDirectory() as folder:
            root = Path(folder)
            path = root / "行内加粗测试.md"
            path.write_text(
                "# 示例\n\n# 工作表：明细\n\n## 规则\n\n"
                "**1. 必填项**：说明包含 `代码词` 正文。\n\n"
                "<!-- roles: key, text -->\n"
                "| 字段 | 规则 |\n"
                "| --- | --- |\n"
                "| 开始时间 | **必填**：<br>1. **动作**：按规则填。<br>沿阵前进补入 `阵位槽位模式` 区分 `沿寻路／沿方阵` 。 |\n"
                "| 混排 | 保留 `A + B` 表达式，and `two words` here。<br>填入 **执行状态** 后结束。<br>原文 分隔 |\n"
                "| 公式护栏 | =1+1 |\n",
                encoding="utf-8",
            )
            output, _ = convert(path, root)

            # 即使读取器保留富文本，也应读到普通字符串。
            workbook = load_workbook(output, rich_text=True)
            cells = {c.value: c for row in workbook["明细"] for c in row if c.value is not None}
            plain_vals = list(cells)
            self.assertTrue(all(isinstance(value, str) for value in plain_vals))
            self.assertIn("1. 必填项：说明包含代码词正文。", plain_vals)
            self.assertIn("必填：", plain_vals)
            self.assertIn("1. 动作：按规则填。", plain_vals)
            self.assertIn("沿阵前进补入阵位槽位模式区分沿寻路／沿方阵。", plain_vals)
            self.assertIn("保留 A + B 表达式，and two words here。", plain_vals)
            self.assertIn("填入执行状态后结束。", plain_vals)
            self.assertIn("原文 分隔", plain_vals)
            self.assertFalse(any("**" in v for v in plain_vals))
            self.assertEqual(cells["=1+1"].data_type, "s")
            self.assertTrue(cells["必填："].font.bold)
            self.assertFalse(cells["1. 必填项：说明包含代码词正文。"].font.bold)
            self.assertFalse(cells["1. 动作：按规则填。"].font.bold)
            self.assertFalse(cells["填入执行状态后结束。"].font.bold)
            workbook.close()

    def test_config_table_sheet_in_standard_profile_renders_luban_grid_and_feishu_pages(self):
        from converter import inspect_source
        from feishu_workbook import read_pages

        with TemporaryDirectory() as folder:
            root = Path(folder)
            path = root / "配置测试-待转化.md"
            path.write_text(
                "# 200-配置测试\n\n"
                "<!-- structure-profile: designer-200 -->\n\n"
                "# 工作表：日志\n\n"
                "# 工作表：①设计概要\n\n概要\n\n"
                "# 工作表：②数据设计\n\n数据\n\n"
                "# 工作表：③配置表设计（回填）\n\n说明\n\n"
                "# 工作表：statement_mapping\n\n"
                "<!-- sheet-layout: config-table -->\n\n"
                "| ##var | id | name | enabled | note |\n"
                "| --- | --- | --- | --- | --- |\n"
                "| ##type | int | string | bool | string |\n"
                "| ## | 编号 | 名称 | 启用 | 备注 |\n"
                "|  | 1 | 持续移动 | true |  |\n"
                "|  | 2 | 近战主动配对 | false | 仅作说明 |\n\n"
                "# 工作表：④编辑功能设计\n\n"
                "# 工作表：⑤GM指令&日志需求\n",
                encoding="utf-8",
            )
            spec, warnings = inspect_source(path)
            self.assertEqual(warnings, [])
            self.assertIn("statement_mapping", [s["name"] for s in spec["sheets"]])

            output, convert_warnings = convert(path, root)
            self.assertEqual(convert_warnings, [])

            wb = load_workbook(output)
            self.assertEqual(
                wb.sheetnames,
                ["日志", "①设计概要", "②数据设计", "③配置表设计（回填）", "statement_mapping", "④编辑功能设计", "⑤GM指令&日志需求"],
            )
            ws = wb["statement_mapping"]
            self.assertEqual(ws["A1"].value, "##var")
            self.assertEqual(ws["A2"].value, "##type")
            self.assertEqual(ws["A3"].value, "##")
            self.assertIsNone(ws["A4"].value)
            self.assertEqual(ws["B4"].value, "1")
            self.assertEqual(ws["D4"].value, "true")
            self.assertEqual(ws["D5"].value, "false")
            self.assertIsNone(ws["E4"].value)
            self.assertEqual(list(ws.merged_cells.ranges), [])
            self.assertTrue(ws.sheet_view.showGridLines)
            self.assertEqual(ws.freeze_panes, "A4")
            for r in (1, 2, 3):
                for c in range(1, 6):
                    self.assertEqual(ws.cell(r, c).fill.fgColor.rgb[-6:], "DEE0E3")
            for c in range(1, 6):
                self.assertIsNone(ws.cell(4, c).fill.patternType)

            pages = read_pages(output.read_bytes())
            cfg_page = next(p for p in pages if p.title == "statement_mapping")
            cfg_page.verify(ws)
            wb.close()

    def test_config_table_validation_rejects_invalid_headers_and_keeps_extra_tab_guard(self):
        from converter import inspect_source

        with TemporaryDirectory() as folder:
            root = Path(folder)
            extra_tab = root / "越界页签.md"
            extra_tab.write_text(
                "# 200-越界测试\n\n"
                "<!-- structure-profile: designer-200 -->\n\n"
                "# 工作表：日志\n\n# 工作表：①设计概要\n\n# 工作表：②数据设计\n\n"
                "# 工作表：③配置表设计（回填）\n\n# 工作表：自定义页\n\n正文\n\n"
                "# 工作表：④编辑功能设计\n\n# 工作表：⑤GM指令&日志需求\n",
                encoding="utf-8",
            )
            with self.assertRaisesRegex(ValueError, "框架外子表"):
                inspect_source(extra_tab)

            bad_header = root / "坏表头.md"
            bad_header.write_text(
                "# 200-坏表头\n\n"
                "<!-- structure-profile: designer-200 -->\n\n"
                "# 工作表：日志\n\n# 工作表：①设计概要\n\n# 工作表：②数据设计\n\n"
                "# 工作表：③配置表设计（回填）\n\n"
                "# 工作表：bad_cfg\n\n<!-- sheet-layout: config-table -->\n\n"
                "| ##var | id |\n| --- | --- |\n| ## | 编号 |\n|  | 1 |\n\n"
                "# 工作表：④编辑功能设计\n\n# 工作表：⑤GM指令&日志需求\n",
                encoding="utf-8",
            )
            with self.assertRaisesRegex(ValueError, "##type"):
                inspect_source(bad_header)

            with_prose = root / "含说明段.md"
            with_prose.write_text(
                "# 200-含说明段\n\n"
                "<!-- structure-profile: designer-200 -->\n\n"
                "# 工作表：日志\n\n# 工作表：①设计概要\n\n# 工作表：②数据设计\n\n"
                "# 工作表：③配置表设计（回填）\n\n"
                "# 工作表：bad_cfg\n\n<!-- sheet-layout: config-table -->\n\n说明文字\n\n"
                "| ##var | id |\n| --- | --- |\n| ##type | int |\n| ## | 编号 |\n|  | 1 |\n\n"
                "# 工作表：④编辑功能设计\n\n# 工作表：⑤GM指令&日志需求\n",
                encoding="utf-8",
            )
            with self.assertRaisesRegex(ValueError, "不能包含说明段落"):
                inspect_source(with_prose)


if __name__ == "__main__":
    main()
