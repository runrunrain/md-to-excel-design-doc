from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch

from bindings import Binding, BindingStore, SyncJob, digest, key, sync_batch


class BindingTests(TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name)
        self.store = BindingStore(self.folder / "data" / "links.sqlite3")

    def job(self, name):
        md = self.folder / name / "同名.md"
        md.parent.mkdir()
        md.write_text("# 示例", encoding="utf-8")
        output = md.with_suffix(".xlsx")
        output.write_bytes(name.encode())
        binding = Binding(str(md), "https://team.feishu.cn/wiki/" + name, name, name)
        self.store.save(binding)
        return SyncJob(binding, output, digest(output), digest(md))

    def test_restart_rebind_and_unbind(self):
        a, b = self.job("a"), self.job("b")
        reopened = BindingStore(self.store.path)
        self.assertEqual(len(reopened.all()), 2)
        with self.assertRaisesRegex(ValueError, "已绑定"):
            reopened.save(Binding(a.binding.path, "other", b.binding.token, "标题"))
        self.assertEqual(reopened.all()[key(a.binding.path)], a.binding)
        reopened.remove(b.binding.path)
        reopened.save(Binding(a.binding.path, "new", b.binding.token, "新目标"))
        self.assertEqual(self.store.all()[key(a.binding.path)].title, "新目标")
        with self.assertRaisesRegex(ValueError, "绑定已变化"):
            a.validate(self.store)

    @patch("bindings.Publication")
    def test_independent_results(self, publication):
        a, b, c = [self.job(n) for n in "abc"]
        a.output.write_bytes(b"overwrite")
        Path(b.binding.path).write_text("changed")
        task = publication.return_value
        task.token, task.digest = c.binding.token, c.checksum
        task.publish.return_value = dict(title="C", final_revision=99, backup="backup.xlsx")
        results = []
        sync_batch(self.store, [a,b,c], lambda job,state,msg: results.append(state))
        self.assertEqual(results, ["同步失败", "同步失败", "已同步"])
        publication.assert_called_once_with(c.output, c.binding.url)

    @patch("bindings.Publication")
    def test_redirect_and_duplicate_outputs_never_write(self, publication):
        a, b = self.job("a"), self.job("b")
        b.output = a.output
        sync_batch(self.store, [a,b], lambda *_: None)
        publication.assert_not_called()
        publication.return_value.token = "other"
        with self.assertRaisesRegex(ValueError, "链接指向"):
            a.run(self.store, print)
        publication.return_value.publish.assert_not_called()
