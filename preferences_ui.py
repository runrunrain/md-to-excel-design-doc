"""Desktop preferences and update checking."""
import os
from pathlib import Path
from queue import Empty, Queue
import subprocess
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from commands import cli_path, skill
from release_manager import DEFAULT_UPDATE_SOURCE, VERSION, check, file_version, previous, version_key


def show_settings(root, target, preferences, save, open_updates=False):
    window = tk.Toplevel(root)
    window.title("设置")
    window.transient(root)
    window.geometry("650x440")
    window.minsize(575, 410)
    window.grab_set()
    window.bind("<Escape>", lambda _: window.destroy())

    tabs = ttk.Notebook(window)
    tabs.pack(fill="both", expand=True, padx=16, pady=16)
    general = ttk.Frame(tabs, padding=18)
    updates = ttk.Frame(tabs, padding=18)
    tools = ttk.Frame(tabs, padding=18)
    tabs.add(general, text="常规")
    tabs.add(updates, text="版本更新")
    tabs.add(tools, text="CLI 与 Skill")

    document = tk.StringVar(value=preferences.document_dir)
    output = tk.StringVar(value=preferences.output_dir)

    def path_row(title, value, hint):
        ttk.Label(general, text=title).pack(anchor="w")
        row = ttk.Frame(general)
        row.pack(fill="x", pady=(4, 2))
        ttk.Entry(row, textvariable=value).pack(side="left", fill="x", expand=True)
        def browse():
            current = value.get()
            path = filedialog.askdirectory(parent=window, mustexist=True,
                                          initialdir=current if current and Path(current).is_dir() else None)
            if path:
                value.set(path)
        ttk.Button(row, text="浏览…", command=browse).pack(side="left", padx=(6, 0))
        ttk.Button(row, text="清空", command=lambda: value.set("")).pack(side="left", padx=(6, 0))
        ttk.Label(general, text=hint, foreground="#626b62").pack(anchor="w", pady=(2, 16))

    path_row("添加文档的默认目录", document, "留空时打开上次添加文档的目录。")
    path_row("工作簿输出目录", output, "留空时使用第一份文档所在目录下的 xlsx版本。")

    def save_directories():
        paths = {"document_dir": document.get().strip(), "output_dir": output.get().strip()}
        for key, value in paths.items():
            if not value:
                continue
            path = Path(value).expanduser()
            if not path.is_absolute() or (path.exists() and not path.is_dir()):
                messagebox.showerror("目录无效", "请选择有效的绝对目录路径。", parent=window)
                return
            paths[key] = str(path)
        if save(**paths):
            directory_status.configure(text="已保存")
    ttk.Button(general, text="保存目录", command=save_directories).pack(anchor="w")
    directory_status = ttk.Label(general, text="")
    directory_status.pack(anchor="w", pady=8)

    ttk.Label(updates, text=f"当前版本  v{VERSION}").pack(anchor="w", pady=(0, 12))
    ttk.Label(updates, text="更新源").pack(anchor="w")
    source = tk.StringVar(value=preferences.update_source)
    source_row = ttk.Frame(updates)
    source_row.pack(fill="x", pady=(4, 6))
    ttk.Entry(source_row, textvariable=source).pack(side="left", fill="x", expand=True)

    def browse_manifest():
        selected = filedialog.askopenfilename(parent=window, filetypes=[("发布清单", "*.json")])
        if selected:
            source.set(selected)
    ttk.Button(source_row, text="浏览…", command=browse_manifest).pack(side="left", padx=(6, 0))
    source_actions = ttk.Frame(updates)
    source_actions.pack(fill="x", pady=(0, 8))
    status = ttk.Label(updates, text="点击「检查更新」查询发布版本。", wraplength=475, justify="left")
    status.pack(fill="x", pady=(0, 10))
    update_actions = ttk.Frame(updates)
    update_actions.pack(fill="x")

    event_queue = Queue()
    verified = None

    def clear_result(*_):
        nonlocal verified
        verified = None
        install_button.state(["disabled"])

    def save_source(value):
        value = value or DEFAULT_UPDATE_SOURCE
        if save(update_source=value):
            source.set(value)
            status.configure(text="更新源已保存。")
            return True
        return False
    ttk.Button(source_actions, text="保存更新源", command=lambda: save_source(source.get().strip())).pack(side="left")
    ttk.Button(source_actions, text="恢复官方源", command=lambda: save_source(DEFAULT_UPDATE_SOURCE)).pack(side="left", padx=6)

    def receive(checked_source):
        nonlocal verified
        if not window.winfo_exists():
            return
        try:
            release, error = event_queue.get_nowait()
        except Empty:
            window.after(120, receive, checked_source)
            return
        check_button.state(["!disabled"])
        if (source.get().strip() or DEFAULT_UPDATE_SOURCE) != checked_source:
            status.configure(text="更新源已更改，请重新检查。")
            return
        if error:
            status.configure(text=f"检查更新失败：{error}")
            return
        verified = checked_source, release
        if release["available"]:
            status.configure(text=f"可升级至 v{release['version']}\n{release['notes'][:160]}")
            install_button.state(["!disabled"])
        else:
            status.configure(text=f"当前已是最新版本。发布源版本 v{release['version']}。")

    def inspect():
        checked_source = source.get().strip() or DEFAULT_UPDATE_SOURCE
        clear_result()
        status.configure(text="正在检查更新…")
        check_button.state(["disabled"])
        def worker():
            try:
                event_queue.put((check(checked_source), None))
            except Exception as exc:
                event_queue.put((None, str(exc)))
        threading.Thread(target=worker, daemon=True).start()
        receive(checked_source)

    def perform(action):
        args = ["update", action]
        title = "回退至上一版"
        if action == "apply":
            if verified is None:
                return
            checked_source, release = verified
            args.extend([checked_source, "--expected-sha256", release["sha256"]])
            title = f"升级至 v{release['version']}"
        if not messagebox.askokcancel(title, "程序会关闭并在操作完成后重新打开。", parent=window):
            return
        try:
            # The launcher restarts the GUI after this one-file process exits.
            env = {**os.environ, "PYINSTALLER_RESET_ENVIRONMENT": "1"}
            subprocess.Popen([str(cli_path(target)), "--gui-maintenance", *args],
                             creationflags=subprocess.CREATE_NO_WINDOW, env=env)
        except OSError as exc:
            messagebox.showerror(title, str(exc), parent=window)
            return
        root.destroy()

    check_button = ttk.Button(update_actions, text="检查更新", command=inspect)
    check_button.pack(side="left")
    install_button = ttk.Button(update_actions, text="安装新版", command=lambda: perform("apply"))
    install_button.pack(side="left", padx=6)
    rollback = ttk.Button(update_actions, text="回退上一版", command=lambda: perform("rollback"))
    rollback.pack(side="left")
    try:
        can_rollback = version_key(file_version(previous(target))) < version_key(VERSION)
    except (ValueError, OSError):
        can_rollback = False
    if not can_rollback:
        rollback.state(["disabled"])
    clear_result()
    source.trace_add("write", clear_result)

    ttk.Label(tools, text="启用后可在终端或 Agent 中调用转换器。").pack(anchor="w", pady=(0, 8))
    tool_status = ttk.Label(tools, wraplength=490, justify="left")
    def install_skill():
        try:
            result = skill(target, True)
            tool_status.configure(text=f"已安装至 {result['path']}")
        except Exception as exc:
            tool_status.configure(text=str(exc))
    ttk.Button(tools, text="启用 CLI 并安装 Skill", command=install_skill).pack(anchor="w")
    tool_status.pack(fill="x", pady=12)

    if open_updates:
        tabs.select(updates)
        inspect()
    return window
