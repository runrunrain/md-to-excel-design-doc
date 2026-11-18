import hashlib
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase, main
from zipfile import ZipFile

from openpyxl import load_workbook
from PIL import Image
from converter import convert, manuscript


class ManuscriptTest(TestCase):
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
            digest = hashlib.sha256(first.read_bytes()).digest()
            second, _ = convert(path, out)
            self.assertNotEqual(first, second)
            self.assertEqual(digest, hashlib.sha256(first.read_bytes()).digest())
            sheet = load_workbook(first).active
            values = {c.value: c for row in sheet for c in row if c.value is not None}
            self.assertEqual(values["=1+1"].data_type, "s")
            self.assertNotIn("审核说明", values)
            self.assertFalse(any("矢量原图" in str(value) for value in values))
            with ZipFile(first) as workbook:
                self.assertEqual(workbook.read("xl/media/image1.png"), image.read_bytes())
            image.unlink()
            with self.assertRaisesRegex(ValueError, "图片不存在"):
                convert(path, out)
            self.assertEqual({p.resolve() for p in out.iterdir()}, {first, second})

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


if __name__ == "__main__":
    main()
