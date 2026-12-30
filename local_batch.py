"""Bounded parallelism for independent local workbooks only."""
from concurrent.futures import ProcessPoolExecutor, as_completed
import os
from pathlib import Path


def size(path):
    try:
        return Path(path).stat().st_size
    except OSError:
        return 0


def dispatch(fn, jobs):
    """Yield (key, result, exception). Never replay an uncertain write."""
    workers = min(4, len(jobs), os.cpu_count() or 1)
    if workers < 2 or sum(size(args[0]) for args in jobs.values()) < 8192:
        for key, args in jobs.items():
            try:
                result = fn(*args)
            except Exception as exc:
                yield key, None, exc
            else:
                yield key, result, None
        return
    remaining = set(jobs)
    try:
        with ProcessPoolExecutor(max_workers=workers) as pool:
            futures = {pool.submit(fn, *args): key for key, args in jobs.items()}
            for future in as_completed(futures):
                key = futures[future]
                remaining.remove(key)
                try:
                    result = future.result()
                except Exception as exc:
                    yield key, None, exc
                else:
                    yield key, result, None
    except Exception as exc:
        for key in remaining:
            yield key, None, exc
