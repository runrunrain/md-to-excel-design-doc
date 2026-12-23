"""Desktop publication dialog. All Tk operations stay on the UI thread."""
from pathlib import Path
from queue import Empty, Queue
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from feishu import Publication


def show_publish(root, workbook, directory):
    window = tk.Toplevel(root)
    window.title("发布到飞书")
    window.transient(root)
    window.grab_set()
    frame = ttk.Frame(window, padding=20)
    frame.pack(fill="both", expand=True)
    frame.columnconfigure(0, weight=1)
    frame.rowconfigure(5, weight=1)
    source = tk.StringVar(value=str(workbook or ""))
    url = tk.StringVar()
    status = tk.StringVar(value="使用本机 lark-cli 的当前用户，检查目标时不会写入飞书。")
    events = Queue()
    busy = False

    def choose():
        path = filedialog.askopenfilename(parent=window, initialdir=directory or None,
                                          filetypes=[("Excel 工作簿", "*.xlsx")])
        if path:
            source.set(path)

    ttk.Label(frame, text="本地工作簿").grid(row=0, column=0, sticky="w")
    file_box = ttk.Entry(frame, textvariable=source, width=64, state="readonly")
    file_box.grid(row=1, column=0, sticky="ew", pady=(5, 14))
    file_box.xview_moveto(1)
    browse = ttk.Button(frame, text="选择文件…", command=choose)
    browse.grid(row=1, column=1, padx=(8, 0), pady=(5, 14))
    ttk.Label(frame, text="飞书知识库或电子表格链接").grid(row=2, column=0, sticky="w")
    entry = ttk.Entry(frame, textvariable=url)
    entry.grid(row=3, column=0, columnspan=2, sticky="ew", pady=(5, 10))
    entry.focus_set()
    ttk.Label(frame, text="将替换整本表格，包括隐藏页。原文档链接保留，旧页签链接、评论和引用可能失效。",
              foreground="#994321").grid(row=4, column=0, columnspan=2, sticky="w")
    detail = tk.Text(frame, wrap="char", width=72, height=9, padx=10, pady=8, relief="flat",
                     background="#f6f4ee", state="disabled")
    detail.grid(row=5, column=0, columnspan=2, sticky="nsew", pady=12)
    ttk.Label(frame, textvariable=status, foreground="#214d3b", wraplength=420).grid(row=6, column=0, sticky="w")

    def display(text):
        detail.configure(state="normal")
        detail.delete("1.0", "end")
        detail.insert("1.0", text)
        detail.configure(state="disabled")

    def start():
        nonlocal busy
        path, link = source.get(), url.get().strip()
        if busy:
            return
        if not path or not link:
            status.set("请先选择工作簿并填写飞书链接。")
            return
        busy = True
        for widget in (browse, entry, submit):
            widget.configure(state="disabled")
        display("")
        status.set("正在检查本地工作簿和飞书权限…")

        def run(job):
            try:
                result = job()
                events.put(("done", result))
            except Exception as exc:
                events.put(("error", str(exc)))

        def poll():
            nonlocal busy
            try:
                event, result = events.get_nowait()
            except Empty:
                window.after(100, poll)
                return
            if event == "progress":
                status.set(result)
                window.after(50, poll)
                return
            if event == "error":
                status.set("发布未完成，请查看详情。")
                display(result)
            elif isinstance(result, Publication):
                plan = result.preview()
                summary = (f"目标  {plan['title']}  ·  版本 {plan['revision']}\n"
                           f"原有 {len(plan['old_sheets'])} 页  →  新版 {len(plan['new_sheets'])} 页\n"
                           f"{plan['cells']} 个非空单元格  ·  {plan['merges']} 处合并  ·  {plan['images']} 张图片\n"
                           f"新页签  {'、'.join(plan['new_sheets'])}\n备份目录  {Path(path).parent / '飞书备份'}")
                display(summary)
                status.set("预检通过，等待确认。")
                if messagebox.askyesno("确认整簿替换",
                        f"用《{Path(path).name}》替换飞书《{plan['title']}》的全部 {len(plan['old_sheets'])} 个页签？\n\n"
                        "旧页签将被删除。程序会先保存本地备份，请勿同时编辑飞书表格。",
                        icon="warning", default="no", parent=window):
                    def publish():
                        return result.publish(progress=lambda text: events.put(("progress", text)))
                    threading.Thread(target=run, args=(publish,), daemon=True).start()
                    window.after(100, poll)
                    return
                status.set("已取消，未写入飞书。")
            else:
                display(f"已替换《{result['title']}》  ·  版本 {result['final_revision']}\n\n"
                        f"原链接  {result['url']}\n\n原表备份  {result['backup']}")
                status.set("发布成功，已核对页签、单元格、合并区域和图片。")
            busy = False
            for widget in (browse, entry, submit):
                widget.configure(state="normal")

        threading.Thread(target=run, args=(lambda: Publication(path, link),), daemon=True).start()
        window.after(100, poll)

    submit = ttk.Button(frame, text="检查目标", command=start)
    submit.grid(row=6, column=1, sticky="e")
    window.protocol("WM_DELETE_WINDOW", lambda: None if busy else window.destroy())
    window.bind("<Escape>", lambda _: None if busy else window.destroy())
