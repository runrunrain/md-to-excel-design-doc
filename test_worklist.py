import os
from pathlib import Path
from tempfile import TemporaryDirectory
import time
import tkinter as tk
from unittest import TestCase
from unittest.mock import patch

from PIL import Image
from openpyxl import load_workbook
from app import Window
from bindings import Binding, digest
from worklist import Item, conflicts, update


class QueueTests(TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name).resolve()
        self.path = self.folder / "例.md"
        self.image = self.folder / "图 1.png"
        Image.new("RGB", (48, 32), "red").save(self.image)
        self.path.write_text("# Test\n\n## Rules\n\n![a](<图 1.png>)\n", encoding="utf-8")
        self.out = self.folder / "out"

    def test_cache_integrity(self):
        first = update(self.path, self.out, Item(), True)
        with patch("worklist.convert", side_effect=AssertionError):
            self.assertEqual(update(self.path, self.out, first, True).state, "未变化")
        self.path.write_text("# Other\n\n## Rules\n\nNew content", encoding="utf-8")
        second = update(self.path, self.out, first, True)
        self.assertNotEqual(first.manuscript, second.manuscript)
        second.output.write_bytes(b"edited")
        for item in (second, Item()):
            with self.assertRaises(ValueError):
                update(self.path, self.out, item, True)
            self.assertEqual(second.output.read_bytes(), b"edited")
        second.output.unlink()
        self.assertTrue(update(self.path, self.out, second, True).output.exists())
        paths = [self.path, self.folder / "例-待转化.md"]
        self.assertEqual(conflicts(paths, self.out), set(paths))

    def window(self):
        root = tk.Tk()
        root.withdraw()
        self.addCleanup(root.destroy)
        return Window(root)

    def quick(self, win):
        win.quick.invoke()
        end = time.monotonic() + 10
        while win.busy and time.monotonic() < end:
            win.root.update()
            time.sleep(.01)
        self.assertFalse(win.busy)

    @patch("bindings.Publication")
    @patch("binding_ui.confirm_batch")
    def test_uncertain_write_requires_review(self, confirm, publication):
        self.enterContext(patch.dict(os.environ, LOCALAPPDATA=str(self.folder)))
        win = self.window()
        key = str(self.path)
        win.store.save(Binding(key, "https://example.org", "target", "Test"))
        win.enqueue([key])
        task = publication.return_value
        task.token = "target"
        task.publish.side_effect = TimeoutError("timeout")

        def approve(root, jobs, skipped):
            task.digest = digest(jobs[0].output)
            return True

        confirm.side_effect = approve
        self.quick(win)
        self.assertEqual(win.entries[key].state, "同步失败")
        win = self.window()
        self.quick(win)
        self.assertEqual(win.entries[key].state, "待核对")
        task.publish.assert_called_once()
        confirm.assert_called_once()

    @patch("bindings.Publication")
    @patch("binding_ui.confirm_batch")
    def test_desktop(self, confirm, publication):
        self.enterContext(patch.dict(os.environ, LOCALAPPDATA=str(self.folder)))
        win = self.window()
        key = str(self.path)
        win.store.save(Binding(key, "https://example.org", "target", "Test"))
        other = self.folder / "other.md"
        other.write_text("# Other\n\n## Rules\n\nBody", encoding="utf-8")
        win.enqueue([key, other])
        confirm.return_value = False
        self.quick(win)
        self.assertEqual(len(confirm.call_args.args[1]), 1)
        publication.assert_not_called()
        win = self.window()
        self.assertEqual(list(win.entries), [key, str(other)])
        book = win.entries[key].output
        task = publication.return_value
        task.token = "target"
        task.digest = digest(book)
        task.publish.return_value = dict(title="Test", final_revision=2, backup="backup")
        confirm.return_value = True
        self.quick(win)
        task.publish.assert_called_once()
        win = self.window()
        self.quick(win)
        self.assertEqual(confirm.call_count, 2)
        Image.new("RGB", (64, 40), "blue").save(self.image)
        confirm.return_value = False
        self.quick(win)
        self.assertEqual(confirm.call_count, 3)
        wb = load_workbook(book)
        self.assertEqual(wb.active._images[0].width, 64)
        wb.close()
        self.image.unlink()
        self.quick(win)
        self.assertEqual(win.entries[key].state, "失败")
        self.assertEqual(confirm.call_count, 3)
        task.publish.assert_called_once()
        win.table.selection_set(key)
        win.remove_selected()
        self.assertNotIn(key, self.window().entries)
