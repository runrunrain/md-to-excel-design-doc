"""Offline tests. No test may edit a real spreadsheet."""
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch
import subprocess

from openpyxl import Workbook, load_workbook
from PIL import Image

from commands import parser, execute
from converter import convert
from feishu import Publication, call, resolve, style_batches
from feishu_workbook import read_pages


URL = "https://example.feishu.cn/wiki/ABC123?sheet=xyz"


class WorkbookTests(TestCase):
    def test_luban_bool_readback_only_accepts_matching_typed_fields(self):
        with TemporaryDirectory() as folder:
            path = Path(folder) / "config.xlsx"
            wb = Workbook()
            ws = wb.active
            for row in (["##var", "enabled", "label"], ["##type", "bool", "string"],
                        ["##", "启用", "标签"], [None, "false", "true"], [None, "true", "note"]):
                ws.append(row)
            wb.save(path)
            page, = read_pages(path.read_bytes())
            ws["B4"], ws["B5"] = False, True
            page.verify(ws)
            ws["B4"] = True
            with self.assertRaisesRegex(ValueError, "B4"):
                page.verify(ws)
            ws["B4"], ws["C4"] = False, True
            with self.assertRaisesRegex(ValueError, "C4"):
                page.verify(ws)

    def test_large_sheet_splits_without_repeating_merges_or_freeze(self):
        from types import SimpleNamespace
        merges = [{"range": f"A{i}:B{i}"} for i in range(1, 1036)]
        page = SimpleNamespace(styles={"cell_merges": merges, "freeze": {"rows": 3}})
        batches = list(style_batches([page], ["临时页"]))
        self.assertEqual([len(batch[0]["cell_merges"]) for batch in batches], [800, 235])
        self.assertEqual([m for batch in batches for m in batch[0]["cell_merges"]], merges)
        self.assertNotIn("freeze", batches[0][0])
        self.assertEqual(batches[1][0]["freeze"], {"rows": 3})

    def test_converted_manuscript_roundtrip(self):
        with TemporaryDirectory() as folder:
            src = Path(folder) / "示例.md"
            Image.new("RGB", (60, 32), "white").save(src.parent / "diagram.png")
            src.write_text("# 示例\n# 工作表：数据\n## 样例\n| 内容 | 值 |\n| --- | --- |\n"
                           "| 示例 | =1+1 |\n\n![图](diagram.png)\n", encoding="utf-8")
            book, _ = convert(src, folder)
            page, = read_pages(book.read_bytes())
            self.assertEqual(len(page.pictures), 1)
            self.assertEqual(page.styles["freeze"], {"rows": 3, "cols": 1})
            self.assertEqual(page.styles["row_sizes"][0]["size"], 30)
            cells = [c for block in page.writes("id") for row in block["cells"] for c in row]
            self.assertIn([{"type": "text", "text": "=1+1"}], [c.get("rich_text") for c in cells])
            self.assertFalse(any(c.get("value") == "=1+1" for c in cells))
            page.verify(load_workbook(book).active)
            changed = load_workbook(book).active
            changed._images.clear()
            with self.assertRaisesRegex(ValueError, "图片"):
                page.verify(changed)

    def test_block_empty_formula_and_unsupported_target(self):
        with TemporaryDirectory() as folder:
            file = Path(folder) / "book.xlsx"
            for value in (None, "=1+1"):
                wb = Workbook()
                wb.active["A1"] = value
                wb.save(file)
                with self.assertRaises(ValueError):
                    read_pages(file.read_bytes())
        for url in ("http://a.feishu.cn/wiki/a", "https://a.feishu.cn.evil.net/wiki/a",
                    "https://a.feishu.cn/docx/a", "https://a.feishu.cn/sheets/a/b"):
            with self.assertRaises(ValueError):
                resolve(url)
        self.assertEqual(resolve("https://t.feishu.cn/sheets/AbC?sheet=test"), "AbC")
        with patch("feishu.call", return_value={"node": {"obj_type": "docx"}}):
            with self.assertRaisesRegex(ValueError, "docx"):
                resolve(URL)

    @patch("feishu.locate_cli", return_value="lark-cli")
    @patch("feishu.subprocess.run")
    def test_cli_checks_envelope_and_keeps_data_off_command_line(self, run, _):
        run.return_value = subprocess.CompletedProcess([], 0, b'{"ok":false,"error":{"message":"denied"}}', b"")
        with self.assertRaisesRegex(RuntimeError, "denied"):
            call("sheets", "+cells-set", "--writes", "-", payload=["private&text"])
        self.assertNotIn("private", str(run.call_args.args))
        self.assertIn(b"private", run.call_args.kwargs["input"])


class PublishTests(TestCase):
    def setUp(self):
        directory = TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.source = Path(directory.name) / "文档 & QA.xlsx"
        wb = Workbook()
        wb.active.title = "正文"
        wb.active["A1"] = "新版"
        wb.active.merge_cells("A1:B1")
        wb.save(self.source)
        self.old = {"sheet_id": "old", "sheet_name": "正文", "resource_type": "sheet"}
        self.tabs = [self.old]
        self.revision = 0
        self.mutations = []
        self.deny = self.changed = self.corrupt = self.conflict = self.export_error = False
        mock = patch("feishu.call", side_effect=self.fake_cli)
        self.calls = mock.start()
        self.addCleanup(mock.stop)

    def fake_cli(self, domain, cmd, *args, payload=None, cwd=None):
        if domain == "wiki":
            return {"node": {"obj_type": "sheet", "obj_token": "book"}}
        if domain == "drive":
            return {"auth_result": not self.deny}
        if cmd == "+workbook-info":
            return {"revision": self.revision, "token": "book", "title": "文档", "sheets": self.tabs}
        if cmd == "+revision-get":
            return {"revision": self.revision + int(self.conflict)}
        if cmd == "+workbook-export":
            if self.export_error:
                return {}
            wb = Workbook()
            wb.remove(wb.active)
            for tab in self.tabs:
                ws = wb.create_sheet(tab["sheet_name"])
                if tab["sheet_id"] == "old":
                    ws["A1"] = "他人修改" if self.changed and self.revision else "原稿"
                else:
                    ws["A1"] = "错误" if self.corrupt else "新版"
                    ws.merge_cells("A1:B1")
            wb.save(cwd / args[-1])
            return {}
        if "--dry-run" in args:
            return {"api": [{}]}
        self.revision += 1
        if cmd == "+batch-update":
            self.assertIn("--yes", args)
            self.mutations.extend(op["shortcut"] for op in payload)
            if payload[0]["shortcut"] == "+sheet-create":
                self.tabs = [self.old, dict(self.old, sheet_name=payload[0]["input"]["title"], sheet_id="new")]
            else:
                self.assertEqual(payload[-1], {"shortcut": "+sheet-delete", "input": {"sheet_id": "old"}})
                self.tabs = [dict(self.old, sheet_id="new")]
        else:
            self.mutations.append(cmd)
        return {}

    def cli(self, *flags):
        options = parser().parse_args(["publish", str(self.source), "--url", URL, *flags])
        return execute(options, Path("app.exe"))[0]

    def test_default_preview_and_version_lock_never_write(self):
        plan = self.cli()
        self.assertFalse(plan["applied"])
        self.assertEqual(plan["merges"], 1)
        with self.assertRaisesRegex(ValueError, "版本"):
            self.cli("--yes", "--expected-revision", "1")
        with self.assertRaisesRegex(ValueError, "工作簿"):
            self.cli("--yes", "--expected-sha256", "wrong")
        self.assertFalse(self.mutations)
        self.assertFalse((self.source.parent / "飞书备份").exists())

    def test_replace_after_backup_and_verified_staging(self):
        result = self.cli("--yes", "--expected-revision", "0")
        self.assertTrue(result["applied"])
        self.assertEqual(load_workbook(result["backup"]).active["A1"].value, "原稿")
        self.assertEqual(self.mutations[-1], "+sheet-delete")
        self.assertEqual(self.tabs[0]["sheet_id"], "new")

    @patch("feishu.time.sleep")
    def test_export_throttle_retries_only_read(self, sleep):
        task = Publication(self.source, URL)
        with patch.object(task, "sheets", side_effect=[RuntimeError("too many request"),
                                                      RuntimeError("429 Too Many Requests"),
                                                      RuntimeError("permission denied")]) as request:
            with self.assertRaisesRegex(RuntimeError, "permission denied"):
                task.export(self.source.parent / "backup.xlsx", [])
        self.assertEqual([c.args[0] for c in sleep.call_args_list], [5, 15])
        self.assertEqual([c.args[0] for c in request.call_args_list], ["workbook-export"] * 3)

    @patch("feishu.time.sleep")
    def test_export_throttle_is_bounded(self, sleep):
        task = Publication(self.source, URL)
        with patch.object(task, "sheets", side_effect=RuntimeError("too many request")):
            with self.assertRaisesRegex(RuntimeError, "持续限流"):
                task.export(self.source.parent / "backup.xlsx", [])
        self.assertEqual(sleep.call_count, 4)

    def test_missing_permission_or_backup_fails_before_writes(self):
        self.deny = True
        with self.assertRaises(PermissionError):
            self.cli("--yes")
        self.deny = False
        self.export_error = True
        with self.assertRaisesRegex(RuntimeError, "导出"):
            self.cli("--yes")
        self.assertFalse(self.mutations)

    def test_failed_style_preflight_creates_no_temporary_tabs(self):
        with patch.object(Publication, "plan_styles", side_effect=RuntimeError("styles-put")):
            with self.assertRaisesRegex(RuntimeError, "styles-put"):
                self.cli("--yes")
        self.assertFalse(self.mutations)

    def test_bad_readback_preserves_original(self):
        self.corrupt = True
        with self.assertRaisesRegex(RuntimeError, "回读内容"):
            self.cli("--yes")
        self.assertNotIn("+sheet-delete", self.mutations)

    def test_changed_old_tab_preserves_original(self):
        self.changed = True
        with self.assertRaisesRegex(RuntimeError, "原表发生变化"):
            self.cli("--yes")
        self.assertNotIn("+sheet-delete", self.mutations)

    def test_concurrent_edit_aborts_switch(self):
        self.conflict = True
        with self.assertRaisesRegex(RuntimeError, "版本发生变化"):
            self.cli("--yes")
        self.assertNotIn("+sheet-delete", self.mutations)

    def test_file_changed_after_preview(self):
        task = Publication(self.source, URL)
        self.source.write_bytes(b"changed")
        with self.assertRaisesRegex(ValueError, "源文件"):
            task.publish()
        self.assertFalse(self.mutations)
