import gc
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
        self.addCleanup(gc.collect)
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

    @patch("bindings.Publication")
    @patch("binding_ui.confirm_batch")
    def test_selected_only(self, confirm, publication):
        self.enterContext(patch.dict(os.environ, LOCALAPPDATA=str(self.folder)))
        win = self.window()
        other = self.folder / "other.md"
        other.write_text("# Other\n\n## Rules\n\nBody", encoding="utf8")
        for path in (self.path, other):
            win.store.save(Binding(str(path), "https://example.org", path.stem, "Test"))
        win.enqueue([self.path, other])
        win.table.selection_set(str(self.path))
        win.root.update()
        self.assertEqual(win.only["state"], "normal")

        def invoke(button):
            button.invoke()
            end = time.monotonic() + 10
            while win.busy and time.monotonic() < end:
                win.root.update()
                time.sleep(.01)
            self.assertFalse(win.busy)

        invoke(win.only)
        self.assertIsNone(win.entries[str(other)].output)
        self.assertFalse((Path(win.folder.get()) / "other.xlsx").exists())
        invoke(win.start)
        self.assertEqual(win.entries[str(self.path)].state, "未变化")
        self.assertTrue(win.entries[str(other)].output.exists())
        confirm.return_value = True
        task = publication.return_value
        task.token = self.path.stem
        task.digest = win.entries[str(self.path)].checksum
        task.publish.return_value = dict(title="Test", final_revision=2, backup="backup")
        invoke(win.sync)
        task.publish.assert_called_once()
        self.assertEqual([j.binding.path for j in confirm.call_args.args[1]], [str(self.path)])
        self.assertEqual(win.entries[str(self.path)].state, "已同步")
        self.assertFalse(win.entries[str(other)].published)

    def test_change_during_render_preserves_previous_file(self):
        import converter
        original = update(self.path, self.out, Item(), False)
        render = converter.render

        def mutate(*args):
            render(*args)
            Image.new("RGB", (48, 32), "green").save(self.image)

        Image.new("RGB", (48, 32), "blue").save(self.image)
        with patch("converter.render", side_effect=mutate):
            with self.assertRaisesRegex(ValueError, "转换期间"):
                update(self.path, self.out, original, True)
        self.assertEqual(digest(original.output), original.checksum)

    def test_persisted_cache_and_parallel_failures(self):
        from worklist import batch, save_queue, load_queue
        # Include a large ignored review section to exercise the process pool.
        with self.path.open("a", encoding="utf8") as file:
            file.write("\n# 【审核说明】\n" + "x" * 9000)
        broken = self.folder / "bad.md"
        broken.write_text("# Bad\n\n## Rules\n\n![missing](no.png)", encoding="utf8")
        paths = [str(self.path), str(broken)]
        items = dict(batch(paths, self.out, dict.fromkeys(paths, Item()), False))
        self.assertEqual(items[paths[0]].state, "已完成")
        self.assertEqual(items[paths[1]].state, "失败")
        file = self.folder / "queue.json"
        save_queue(file, items, str(self.out))
        _, restored = load_queue(file)
        with patch("worklist.inspect_source", side_effect=AssertionError):
            result = dict(batch(paths[:1], self.out, restored, False))
        self.assertEqual(result[paths[0]].state, "未变化")
        with patch("worklist.VERSION", "next"):
            result = dict(batch(paths[:1], self.out, restored, False))
        self.assertEqual(result[paths[0]].state, "已完成")
