"""Manage saved bindings without editing Markdown or contacting Feishu on startup."""
import queue
from pathlib import Path
import threading
import tkinter as tk
from tkinter import messagebox, ttk

from bindings import Binding, key


def manage_bindings(app):
    win = tk.Toplevel(app.root)
    win.title("飞书绑定")
    win.transient(app.root)
    win.grab_set()
    win.geometry("720x475")
    win.minsize(610, 430)
    box = ttk.Frame(win, padding=16)
    box.pack(fill="both", expand=True)
    ttk.Label(box, text="选择文档后粘贴飞书链接，可逐份绑定或更换目标。移出队列不会解除绑定。").pack(anchor="w")
    panel = ttk.Frame(box)
    panel.pack(fill="both", expand=True, pady=10)
    table = ttk.Treeview(panel, columns=("file", "title"), show="headings", selectmode="browse", height=6)
    for col, title in (("file", "Markdown 文档"), ("title", "飞书电子表格")):
        table.heading(col, text=title, anchor="w")
        table.column(col, width=260)
    scroll = ttk.Scrollbar(panel, command=table.yview)
    table.configure(yscrollcommand=scroll.set)
    scroll.pack(side="right", fill="y")
    table.pack(fill="both", expand=True)
    path_label = ttk.Label(box, wraplength=560)
    path_label.pack(anchor="w")
    entry = ttk.Entry(box)
    entry.pack(fill="x", pady=8)
    status = ttk.Label(box, foreground="#214d3b", text="支持 /wiki/ 和 /sheets/ 链接。绑定只检查权限，不修改云端。")
    status.pack(anchor="w")
    bar = ttk.Frame(box)
    bar.pack(fill="x", pady=(10, 0))
    paths = {key(p): p for p in app.entries}
    for index, binding in app.bindings.items():
        paths.setdefault(index, binding.path)
    busy = False

    def select(_=None):
        if busy or not table.selection():
            return
        index = table.selection()[0]
        binding = app.bindings.get(index)
        path_label.configure(text=paths[index])
        entry.delete(0, "end")
        entry.insert(0, binding.url if binding else "")
        remove.configure(state="normal" if binding else "disabled")

    def refresh():
        app.refresh_bindings()
        for index, path in paths.items():
            binding = app.bindings.get(index)
            values = (Path(path).name, binding.title if binding else "未绑定")
            if table.exists(index):
                table.item(index, values=values)
            else:
                table.insert("", "end", iid=index, values=values)
        select()

    def unbind():
        path = paths[table.selection()[0]]
        if messagebox.askyesno("解除绑定", f"解除《{Path(path).name}》的本机绑定？飞书文档会保留。", parent=win):
            try:
                app.store.remove(path)
                refresh()
                status.configure(text="已解除绑定。")
            except Exception as exc:
                messagebox.showerror("解绑失败", str(exc), parent=win)

    def check():
        nonlocal busy
        if not table.selection() or not entry.get().strip():
            status.configure(text="请选择一份文档，并粘贴完整链接。")
            return
        index = table.selection()[0]
        path, link = paths[index], entry.get()
        busy = True
        status.configure(text="正在检查飞书链接和权限…")
        for control in (save, remove, entry, restore):
            control.configure(state="disabled")
        table.state(["disabled"])
        result = queue.Queue()

        def worker():
            try:
                result.put(Binding.check(path, link))
            except Exception as exc:
                result.put(exc)

        def finish():
            nonlocal busy
            if result.empty():
                win.after(100, finish)
                return
            binding = result.get()
            try:
                if isinstance(binding, Exception):
                    raise binding
                app.store.save(binding)
                refresh()
                status.configure(text=f"已保存绑定 · {binding.title}")
            except Exception as exc:
                status.configure(text="绑定未更改。")
                messagebox.showerror("绑定失败", str(exc), parent=win)
            finally:
                busy = False
                table.state(["!disabled"])
                if table.selection() != (index,):
                    table.selection_set(index)
                for control in (save, entry, restore):
                    control.configure(state="normal")
                remove.configure(state="normal" if index in app.bindings else "disabled")

        threading.Thread(target=worker, daemon=True).start()
        win.after(100, finish)

    def add_bound():
        files = [b.path for b in app.bindings.values() if Path(b.path).is_file()]
        app.enqueue(files)
        if len(files) != len(app.bindings):
            messagebox.showwarning("部分原稿不存在", "已跳过找不到的原稿。文件移动后请解除旧绑定并重新添加。", parent=win)
        win.destroy()

    save = ttk.Button(bar, text="检查并保存绑定", command=check)
    save.pack(side="right")
    remove = ttk.Button(bar, text="解除绑定", command=unbind, state="disabled")
    remove.pack(side="right", padx=8)
    restore = ttk.Button(bar, text="将全部已绑定文档加入队列", command=add_bound)
    restore.pack(side="left")
    table.bind("<<TreeviewSelect>>", select)
    win.protocol("WM_DELETE_WINDOW", lambda: None if busy else win.destroy())
    refresh()
    if paths:
        selected = app.table.selection()
        current = key(selected[0]) if selected else next(iter(paths))
        table.selection_set(current)
        table.see(current)
        entry.focus_set()
    else:
        status.configure(text="请先在主窗口添加 Markdown 文档。")
        save.configure(state="disabled")


def confirm_batch(root, jobs, skipped):
    win = tk.Toplevel(root)
    win.title("确认同步到飞书")
    win.transient(root)
    win.grab_set()
    box = ttk.Frame(win, padding=16)
    box.pack(fill="both", expand=True)
    ttk.Label(box, text=f"同步 {len(jobs)} 份，跳过 {len(skipped)} 份。每份先备份，再替换目标表格的全部页签。").pack(anchor="w")
    ttk.Label(box, text="旧页签链接、引用和评论可能失效。请勿同时编辑。", foreground="#994321").pack(anchor="w")
    panel = ttk.Frame(box)
    panel.pack(fill="both", expand=True, pady=12)
    text = tk.Text(panel, width=72, height=13, wrap="char", relief="flat", padx=10, pady=8)
    scroll = ttk.Scrollbar(panel, command=text.yview)
    text.configure(yscrollcommand=scroll.set)
    scroll.pack(side="right", fill="y")
    text.pack(fill="both", expand=True)
    for job in jobs:
        text.insert("end", f"{job.output.name}  →  {job.binding.title}\n{job.binding.url}\n\n")
        if job.warnings:
            text.insert("end", f"转换提示 · {job.warnings}\n\n")
    for name in skipped:
        text.insert("end", f"跳过  {name}\n")
    text.configure(state="disabled")
    approved = False

    def accept():
        nonlocal approved
        approved = True
        win.destroy()

    ttk.Button(box, text=f"确认同步 {len(jobs)} 份", command=accept).pack(side="right")
    ttk.Button(box, text="取消", command=win.destroy).pack(side="right", padx=8)
    win.bind("<Escape>", lambda _: win.destroy())
    root.wait_window(win)
    return approved
