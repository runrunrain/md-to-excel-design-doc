"""Run in a clean scratch directory, comparing desktop conversion workers."""
from pathlib import Path
import hashlib
import json
import statistics
import sys
import time
import zipfile

from PIL import Image
import worklist as w


def content(path):
    with zipfile.ZipFile(path) as z:
        return {n: hashlib.sha256(z.read(n)).hexdigest() for n in z.namelist()
                if n != "docProps/core.xml"}


def run(root, rows, rounds):
    root.mkdir(parents=True, exist_ok=False)
    Image.new("RGB", (320, 180), "blue").save(root / "diagram.png")
    paths = [root / f"doc{i}.md" for i in range(12)]
    samples = {}
    for turn in range(rounds):
        out = root / str(turn)
        entries = {str(p): w.Item() for p in paths}
        for i, p in enumerate(paths):
            body = "".join(f"| {j} | value{j} | 说明 {i} | {j+2} |\n" for j in range(rows))
            p.write_text(f"# Doc {i}\n\n## Rules\n\n| ID | Name | Text | Value |\n|---|---|---|---|\n{body}\n![Diagram](diagram.png)\n", encoding="utf8")
        for mode in ("cold", "repeat", "quick", "partial"):
            if mode == "partial":
                for p in paths[:2]:
                    with p.open("a", encoding="utf8") as stream:
                        stream.write("\nUpdated\n")
            quick = mode in ("quick", "partial")
            start = time.perf_counter()
            if hasattr(w, "batch"):
                entries.update(w.batch(entries, out, entries, quick))
            else:
                entries = {k: w.update(k, out, v, quick) for k,v in entries.items()}
            elapsed = time.perf_counter() - start
            assert all(i.state in ("未变化", "已完成") for i in entries.values()), entries
            samples.setdefault(mode, []).append(elapsed)
            print(turn, mode, round(elapsed, 4), flush=True)
            if turn == 0:
                (root / (mode+".json")).write_text(json.dumps([content(i.output) for i in entries.values()], sort_keys=True))
    print({k: statistics.median(v) for k,v in samples.items()})


if __name__ == "__main__":
    run(Path(sys.argv[1]).resolve(), int(sys.argv[2]), int(sys.argv[3]))
