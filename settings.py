"""Per-user desktop preferences shared by all installed copies."""
from dataclasses import asdict, dataclass, fields, replace
import json
import os
from pathlib import Path
import tempfile

from release_manager import DEFAULT_UPDATE_SOURCE


@dataclass(frozen=True)
class Preferences:
    document_dir: str = ""
    last_document_dir: str = ""
    output_dir: str = ""
    update_source: str = DEFAULT_UPDATE_SOURCE

    def document_picker_dir(self):
        for value in (self.document_dir, self.last_document_dir):
            if value and Path(value).is_dir():
                return value
        return None


class SettingsStore:
    def __init__(self, target, path=None):
        user_data = Path(os.environ.get("LOCALAPPDATA") or Path.home() / "AppData" / "Local")
        self.path = path if path is not None else user_data / "MD-to-Excel" / "settings.json"
        self.legacy_source = target.with_suffix(".source.txt")

    def load(self):
        try:
            data = json.loads(self.path.read_text(encoding="utf-8"))
        except FileNotFoundError:
            # 1.0.0 stored the update source alongside the EXE.
            try:
                source = self.legacy_source.read_text(encoding="utf-8").strip()
            except (OSError, UnicodeError):
                source = ""
            return Preferences(update_source=source or DEFAULT_UPDATE_SOURCE)
        except (OSError, UnicodeError, ValueError):
            return Preferences()
        if not isinstance(data, dict):
            return Preferences()
        values = {field.name: data[field.name] for field in fields(Preferences)
                  if isinstance(data.get(field.name), str)}
        if not values.get("update_source", "").strip():
            values["update_source"] = DEFAULT_UPDATE_SOURCE
        return Preferences(**values)

    def update(self, **changes):
        """Merge changed controls with the most recently saved settings."""
        preferences = replace(self.load(), **changes)
        self.path.parent.mkdir(parents=True, exist_ok=True)
        with tempfile.NamedTemporaryFile(dir=self.path.parent, delete=False) as file:
            temporary = Path(file.name)
        try:
            temporary.write_text(json.dumps(asdict(preferences), ensure_ascii=False, indent=2) + "\n",
                                 encoding="utf-8")
            os.replace(temporary, self.path)
        finally:
            temporary.unlink(missing_ok=True)
        return preferences
