import hashlib
import json
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch

from release_manager import ASSET, PRODUCT, check, change


class ReleaseTests(TestCase):
    def test_check_orders_versions_numerically_and_rejects_other_products(self):
        with TemporaryDirectory() as d:
            manifest=Path(d)/"release.json"
            m=dict(product=PRODUCT,version="1.10.0",asset=ASSET,sha256="a"*64)
            manifest.write_text(json.dumps(m))
            self.assertTrue(check(str(manifest),"1.9.9")["available"])
            self.assertFalse(check(str(manifest),"2.0.0")["available"])
            m["product"]="other";manifest.write_text(json.dumps(m))
            with self.assertRaises(ValueError):check(str(manifest))

    @patch("release_manager.file_version", return_value="1.0.0")
    def test_bad_download_preserves_current_and_previous(self, _):
        with TemporaryDirectory() as d:
            root=Path(d);release=root/"release";release.mkdir()
            program=root/ASSET;program.write_bytes(b"running application")
            prior=program.with_suffix(".previous.exe");prior.write_bytes(b"older application")
            manifest=release/"release.json"
            manifest.write_text(json.dumps(dict(product=PRODUCT,version="1.0.1",asset=ASSET,
                sha256=hashlib.sha256(b"authored package").hexdigest())))
            (release/ASSET).write_bytes(b"incomplete package")
            with self.assertRaisesRegex(ValueError,"SHA-256"):change(program,str(manifest))
            self.assertEqual(program.read_bytes(),b"running application")
            self.assertEqual(prior.read_bytes(),b"older application")


class SettingsTests(TestCase):
    def test_preferences_survive_restart_and_legacy_source_migrates(self):
        from settings import SettingsStore

        with TemporaryDirectory() as directory:
            root = Path(directory)
            target = root / ASSET
            legacy = target.with_suffix(".source.txt")
            legacy.write_text("https://example.com/release.json\n", encoding="utf-8")
            location = root / "data" / "settings.json"
            store = SettingsStore(target, path=location)
            self.assertEqual(store.load().update_source, "https://example.com/release.json")
            docs = root / "中文目录"
            docs.mkdir()
            store.update(document_dir=str(docs), output_dir=str(root / "工作簿"))
            reopened = SettingsStore(root / "new-folder" / ASSET, path=location).load()
            self.assertEqual(reopened.document_picker_dir(), str(docs))
            self.assertEqual(reopened.output_dir, str(root / "工作簿"))
            self.assertEqual(reopened.update_source, "https://example.com/release.json")
            store.update(document_dir="", last_document_dir=str(docs), output_dir="")
            reset = store.load()
            self.assertEqual(reset.document_picker_dir(), str(docs))
            self.assertEqual(reset.output_dir, "")
