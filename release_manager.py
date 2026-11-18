"""Portable Windows releases. The trusted source supplies release.json and its sibling EXE."""
import contextlib
import ctypes
from ctypes import wintypes
import hashlib
import json
import os
from pathlib import Path
import re
import shutil
import tempfile
import time
from urllib.parse import urljoin, urlsplit
from urllib.request import HTTPRedirectHandler, build_opener

ROOT = Path(__file__).resolve().parent
VERSION = (ROOT / "VERSION").read_text(encoding="utf-8").strip()
PRODUCT = "md-to-excel-design-doc"
ASSET = "MD-to-Excel.exe"
DEFAULT_UPDATE_SOURCE = "https://github.com/runrunrain/md-to-excel-design-doc/releases/latest/download/release.json"
LIMIT = 128 * 1024 * 1024


def version_key(value):
    if not isinstance(value, str) or not re.fullmatch(r"(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)", value):
        raise ValueError("版本号须为三段数字，如 1.2.0")
    return tuple(map(int, value.split(".")))


def digest(path):
    with path.open("rb") as f:
        return hashlib.file_digest(f, "sha256").hexdigest()


class SecureRedirect(HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        if urlsplit(newurl).scheme != "https":
            raise ValueError("更新地址须使用 HTTPS")
        return super().redirect_request(req, fp, code, msg, headers, newurl)


def stream(source):
    if source.lower().startswith("https://"):
        return build_opener(SecureRedirect()).open(source, timeout=20)
    if "://" in source:
        raise ValueError("请选择本地 release.json 或输入 HTTPS 地址")
    return Path(source).expanduser().open("rb")


def check(source, current=VERSION):
    with stream(source) as f:
        data = f.read(65537)
    if len(data) > 65536:
        raise ValueError("发布清单过大")
    m = json.loads(data.decode("utf-8-sig"))
    if not isinstance(m, dict) or m.get("product") != PRODUCT or m.get("asset") != ASSET:
        raise ValueError("清单不属于此 Windows 转换器")
    available = version_key(m.get("version")) > version_key(current)
    if not re.fullmatch("[a-fA-F0-9]{64}", str(m.get("sha256", ""))):
        raise ValueError("清单缺少有效的 SHA-256")
    return {"current": current, "version": m["version"], "available": available,
            "sha256": m["sha256"].lower(), "notes": str(m.get("notes", ""))}


def file_version(path):
    """Read the release identity from the PE resource without launching it."""
    lib = ctypes.windll.version
    size = lib.GetFileVersionInfoSizeW(str(path), None)
    if not size:
        raise ValueError(f"无法识别程序版本：{path.name}")
    buf = ctypes.create_string_buffer(size)
    if not lib.GetFileVersionInfoW(str(path), 0, size, buf):
        raise ctypes.WinError()
    def string(field):
        ptr = ctypes.c_void_p()
        length = wintypes.UINT()
        key = "\\StringFileInfo\\040904B0\\" + field
        if not lib.VerQueryValueW(buf, key, ctypes.byref(ptr), ctypes.byref(length)):
            raise ValueError("发布文件缺少版本信息")
        return ctypes.wstring_at(ptr)
    if string("ProductName") != PRODUCT:
        raise ValueError("程序文件的产品标识不匹配")
    ver = string("ProductVersion")
    version_key(ver)
    return ver


@contextlib.contextmanager
def exclusive(target):
    import msvcrt
    with target.with_suffix(".update.lock").open("a+b") as f:
        f.seek(0)
        try:
            msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, 1)
        except OSError as exc:
            raise RuntimeError("另一个升级任务正在进行") from exc
        try:
            yield
        finally:
            f.seek(0)
            msvcrt.locking(f.fileno(), msvcrt.LK_UNLCK, 1)


def previous(target):
    return target.with_suffix(".previous.exe")


def replace_program(target, staged, backup):
    lib = ctypes.WinDLL("kernel32", use_last_error=True)
    replace = lib.ReplaceFileW
    replace.argtypes = [wintypes.LPCWSTR]*3 + [wintypes.DWORD, ctypes.c_void_p, ctypes.c_void_p]
    for attempt in range(25):
        if replace(str(target), str(staged), str(backup) if backup else None, 0, None, None):
            return
        error = ctypes.get_last_error()
        if error not in (5, 32, 33) or attempt == 24:
            raise OSError(f"无法替换程序（Windows {error}），请关闭其他转换窗口并检查目录权限")
        time.sleep(.2)


def change(target, source=None, expected=None):
    with exclusive(target), tempfile.TemporaryDirectory(prefix=".mdxlsx-update-", dir=target.parent) as tmp:
        current = file_version(target)
        staged = Path(tmp) / ASSET
        backup = previous(target)
        if source is None:
            if not backup.is_file() or version_key(file_version(backup)) >= version_key(current):
                raise ValueError("没有可回退的上一版本")
            shutil.copyfile(backup, staged)
            wanted = file_version(staged)
            replace_program(target, staged, None)
        else:
            m = check(source, current)
            if expected and m["sha256"] != expected:
                raise ValueError("发布清单已变化，请重新检查")
            if not m["available"]:
                raise ValueError("发布版本须高于已安装版本")
            url = urljoin(source, ASSET) if source.lower().startswith("https://") else str(Path(source).expanduser().with_name(ASSET))
            with stream(url) as reader, staged.open("wb") as writer:
                while chunk := reader.read(1024*1024):
                    if writer.tell()+len(chunk) > LIMIT:
                        raise ValueError("发布程序超出大小限制")
                    writer.write(chunk)
            if digest(staged) != m["sha256"]:
                raise ValueError("SHA-256 校验失败")
            wanted = file_version(staged)
            if wanted != m["version"]:
                raise ValueError("程序内置版本与清单不一致")
            replace_program(target, staged, backup)
        return {"from": current, "version": wanted, "path": str(target)}
