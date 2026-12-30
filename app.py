"""Portable design manuscript converter. Desktop, console and legacy batch share one engine."""
if __name__ == "__main__":
    import multiprocessing
    multiprocessing.freeze_support()

import argparse
from dataclasses import replace
from pathlib import Path
import os
import queue
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from worklist import batch, fingerprint, load_queue, save_queue, Item
from bindings import BindingStore, SyncJob, key as binding_key, sync_batch
from release_manager import VERSION
from settings import SettingsStore

PAPER="#f6f4ee"
WHITE="#fffefa"
INK="#202d28"
MUTED="#626b62"
LINE="#d9dbcf"
FOREST="#214d3b"
ACCENT="#af572c"
FONT="Microsoft YaHei UI"


def label(parent,text,size=10,color=INK,bold=False,**kw):
    return tk.Label(parent,text=text,bg=parent["bg"],fg=color,
                    font=(FONT,size,"bold" if bold else "normal"),**kw)


def button(parent,text,command,primary=False):
    return tk.Button(parent,text=text,command=command,bg=FOREST if primary else parent["bg"],
                     fg="white" if primary else FOREST,activebackground="#386349" if primary else "#e7eadd",
                     activeforeground="white" if primary else INK,disabledforeground="#95a197",
                     relief="flat",overrelief="flat",borderwidth=0,highlightthickness=1,
                     highlightbackground=FOREST if primary else LINE,highlightcolor=ACCENT,
                     font=(FONT,10,"bold" if primary else "normal"),padx=12,pady=6,cursor="hand2")


def rule(parent):
    tk.Frame(parent,bg=LINE,height=1).pack(fill="x")


def emblem(parent,large=False):
    scale=2 if large else 1
    c=tk.Canvas(parent,width=42*scale,height=42*scale,bg=parent["bg"],highlightthickness=0)
    def line(*points,**kw):
        c.create_line(*[p*scale for p in points],width=scale*1.5,**kw)
    c.create_rectangle(4*scale,5*scale,28*scale,32*scale,outline=FOREST,width=scale*1.5,fill="#ebeee4")
    for y in (11,15,19):line(9,y,22,y,fill=FOREST)
    c.create_rectangle(15*scale,18*scale,38*scale,37*scale,outline=FOREST,width=scale*1.5,fill=WHITE)
    for y in (24,30):line(15,y,38,y,fill=FOREST)
    line(23,18,23,37,fill=FOREST);line(30,18,30,37,fill=FOREST)
    c.create_rectangle(16*scale,19*scale,22*scale,23*scale,outline="",fill=ACCENT)
    return c


class Window:
    def __init__(self,root):
        self.root=root; root.title("设计文档转换器")
        root.iconbitmap(default=str(Path(__file__).resolve().parent/"assets"/"folio.ico"))
        root.geometry("980x640");root.minsize(835,545);root.configure(bg=PAPER)
        root.option_add("*Font",(FONT,10))
        self.entries={};self.events=queue.Queue();self.busy=False
        self.target = (Path(sys.executable) if getattr(sys, "frozen", False)
                       else Path(__file__).with_name("MD-to-Excel.exe"))
        self.settings_store = SettingsStore(self.target)
        self.store = BindingStore(self.settings_store.path.with_name("bindings.sqlite3"))
        self.bindings = {}
        self.preferences = self.settings_store.load()
        self.folder = tk.StringVar(value=self.preferences.output_dir)
        self.status = tk.StringVar(value="就绪")
        style=ttk.Style();style.theme_use("clam")
        style.configure("Queue.Treeview",background=WHITE,fieldbackground=WHITE,
                        foreground=INK,rowheight=39,borderwidth=0,font=(FONT,10))
        style.configure("Queue.Treeview.Heading",background="#eeefe6",foreground=MUTED,
                        relief="flat",font=(FONT,9),padding=(7,5))
        style.map("Queue.Treeview",background=[("selected","#dce8db")],foreground=[("selected",INK)])
        style.configure("Horizontal.TProgressbar",thickness=4,troughcolor=LINE,background=FOREST,borderwidth=0)
        head=tk.Frame(root,bg=PAPER,padx=23,pady=9);head.pack(fill="x")
        emblem(head).pack(side="left")
        identity = tk.Frame(head, bg=PAPER)
        identity.pack(side="left", padx=8)
        label(identity, "设计文档转换器", 13, bold=True).pack(anchor="w")
        self.version_button = button(identity, f"v{VERSION}  ↻", self.check_updates)
        self.version_button.configure(font=(FONT, 9), padx=2, pady=0, highlightbackground=PAPER)
        self.version_button.pack(anchor="w")
        self.settings_button = button(head, "设置", self.manage)
        self.settings_button.pack(side="right")
        rule(root)
        work=tk.Frame(root,bg=PAPER,padx=24,pady=16);work.pack(fill="both",expand=True)
        work.columnconfigure(0,weight=1);work.rowconfigure(1,weight=1)
        title=tk.Frame(work,bg=PAPER);title.grid(row=0,column=0,columnspan=2,sticky="ew",pady=(0,13))
        label(title,"Markdown  →  Excel",16,bold=True).pack(side="left")
        self.sync = button(title, "同步选中", self.sync_selected, True)
        self.sync.pack(side="right")
        self.bind_button = button(title, "飞书绑定…", self.manage_bindings)
        self.bind_button.pack(side="right", padx=6)
        self.publish = button(title, "单独发布 XLSX…", self.publish_workbook)
        self.publish.pack(side="right")
        left=tk.Frame(work,bg=WHITE,highlightthickness=1,highlightbackground=LINE)
        left.grid(row=1,column=0,sticky="nsew",padx=(0,14))
        bar=tk.Frame(left,bg=WHITE,padx=12,pady=9);bar.pack(fill="x")
        self.count=label(bar,"文档队列",11,bold=True);self.count.pack(side="left")
        self.add=button(bar,"＋ 添加文档",self.choose);self.add.pack(side="right")
        self.remove=button(bar,"移除",self.remove_selected);self.remove.pack(side="right",padx=6)
        button(bar,"全选",lambda: self.table.selection_set(self.table.get_children())).pack(side="right")
        pane=tk.Frame(left,bg=WHITE);pane.pack(fill="both",expand=True)
        self.table=ttk.Treeview(pane,style="Queue.Treeview",columns=("name","state","cloud"),show="headings",selectmode="extended")
        for col,title,width in (("name","文件名",215),("state","状态",90),("cloud","飞书目标",140)):
            self.table.heading(col,text=title,anchor="w")
            self.table.column(col,width=width,minwidth=55,stretch=col=="name",anchor="w")
        scroll=ttk.Scrollbar(pane,command=self.table.yview)
        self.table.configure(yscrollcommand=scroll.set);scroll.pack(side="right",fill="y")
        self.table.pack(fill="both",expand=True)
        self.table.tag_configure("失败",foreground="#aa4224")
        self.table.tag_configure("已完成",foreground=FOREST)
        self.empty=tk.Frame(pane,bg=WHITE)
        emblem(self.empty,True).pack()
        label(self.empty,"添加待转换的 Markdown 文档",11,bold=True).pack(pady=(8,3))
        label(self.empty,"可多选文件   ·   Ctrl + O",9,MUTED).pack()
        for widget in (self.empty,*self.empty.winfo_children()):
            widget.bind("<Button-1>",lambda _:self.choose());widget.configure(cursor="hand2")
        self.table.bind("<<TreeviewSelect>>",lambda _:self.selection())
        self.table.bind("<Control-a>", lambda _: self.table.selection_set(self.table.get_children()))
        self.table.bind("<Double-1>",lambda _:self.open_result())
        self.table.bind("<Return>",lambda _:self.open_result())
        side=tk.Frame(work,bg="#eeefe7",width=252,padx=17,pady=14);side.grid(row=1,column=1,sticky="nsew")
        side.grid_propagate(False);side.columnconfigure(0,weight=1);side.rowconfigure(6,weight=1)
        label(side,"输出设置",13,bold=True).grid(row=0,column=0,sticky="w")
        label(side,"保存目录",9,MUTED).grid(row=1,column=0,sticky="w",pady=(16,4))
        self.folder_label=label(side,"添加文件后自动选择",10,wraplength=213,justify="left",anchor="w")
        self.folder_label.grid(row=2,column=0,sticky="ew")
        self.browse=button(side,"选择目录…",self.destination);self.browse.grid(row=3,column=0,sticky="w",pady=(8,14))
        tk.Frame(side,bg=LINE,height=1).grid(row=4,column=0,sticky="ew")
        label(side,"文件详情",9,MUTED).grid(row=5,column=0,sticky="w",pady=(14,3))
        self.detail=tk.Text(side,bg=side["bg"],fg=INK,font=(FONT,9),wrap="char",height=3,width=23,
                            bd=0,highlightthickness=0,state="disabled")
        self.detail.grid(row=6,column=0,sticky="nsew")
        self.openfile=button(side,"打开工作簿",self.open_result);self.openfile.grid(row=7,column=0,sticky="w",pady=(7,0))
        bottom=tk.Frame(work,bg=PAPER);bottom.grid(row=2,column=0,columnspan=2,sticky="ew",pady=(13,0))
        self.quick = button(bottom, "更新并同步", lambda: self.run(quick=True), True)
        self.quick.pack(side="right", padx=(6, 0))
        self.start=button(bottom,"转换全部",self.run);self.start.pack(side="right")
        self.only = button(bottom, "转换选中", lambda: self.run(selected=True))
        self.only.pack(side="right", padx=6)
        self.open=button(bottom,"打开输出目录",self.open_folder);self.open.pack(side="right",padx=8)
        self.retry=button(bottom,"重试失败项",lambda:self.run(True))
        tk.Label(work,textvariable=self.status,bg=PAPER,fg=MUTED,font=(FONT,10)).grid(row=4,column=0,columnspan=2,sticky="w")
        self.progress=ttk.Progressbar(work,mode="determinate");self.progress.grid(row=3,column=0,columnspan=2,sticky="ew",pady=(9,0))
        root.bind("<Control-o>",lambda _:self.choose());root.bind("<Control-Return>",lambda _:self.run())
        root.bind("<Delete>",lambda _:self.remove_selected() if root.focus_get()==self.table else None)
        root.protocol("WM_DELETE_WINDOW",self.close);self.controls();self.selection()
        self.refresh_bindings()
        self.active_paths = []
        self.pending_sync = False
        self.queue_file = self.settings_store.path.with_name("queue.json")
        try:
            folder, entries = load_queue(self.queue_file)
            if entries and not self.folder.get():
                self.folder.set(folder)
            self.enqueue(entries, restore=entries)
        except Exception as exc:
            messagebox.showerror("恢复队列失败", str(exc), parent=root)

    def persist(self):
        try:
            save_queue(self.queue_file, self.entries, self.folder.get())
        except OSError as exc:
            messagebox.showerror("保存队列失败", str(exc), parent=self.root)

    def selection(self):
        selected=self.table.selection()
        self.only.configure(state="normal" if selected and not self.busy and self.folder.get() else "disabled",
                            text=f"转换选中 ({len(selected)})" if selected else "转换选中")
        key=selected[0] if selected else None
        item=self.entries.get(key)
        text=(item.detail or key) if item else "选择文档后可查看路径、转换结果和错误详情。"
        binding = self.bindings.get(binding_key(key)) if key else None
        if binding:
            text += f"\n\n飞书 · {binding.title}\n{binding.url}"
        self.sync.configure(text=f"同步选中 ({len(selected)})" if selected else "同步选中",
                            state="normal" if selected and not self.busy else "disabled")
        self.detail.configure(state="normal");self.detail.delete("1.0","end")
        self.detail.insert("1.0",text);self.detail.configure(state="disabled")
        self.openfile.configure(state="normal" if item and item.output else "disabled")
        self.remove.configure(state="normal" if selected and not self.busy else "disabled")

    def controls(self):
        for widget in (self.add,self.browse,self.settings_button,self.version_button,self.publish,self.bind_button):
            widget.configure(state="disabled" if self.busy else "normal")
        self.start.configure(state="normal" if self.entries and self.folder.get() and not self.busy else "disabled")
        self.quick.configure(state=self.start["state"])
        self.open.configure(state="normal" if self.folder.get() and Path(self.folder.get()).is_dir() else "disabled")
        self.count.configure(text=f"文档队列  /  {len(self.entries)}")
        if self.entries:self.empty.place_forget()
        else:self.empty.place(relx=.5,rely=.55,anchor="center")
        self.folder_label.configure(text=self.folder.get() or "添加文件后自动选择")
        if not self.busy and any(x.state=="失败" for x in self.entries.values()):self.retry.pack(side="right",padx=4)
        else:self.retry.pack_forget()
        self.selection()

    def refresh_bindings(self):
        try:
            self.bindings = self.store.all()
        except Exception as exc:
            self.bindings = {}
            messagebox.showerror("读取飞书绑定失败", str(exc), parent=self.root)
        for path in self.entries:
            binding = self.bindings.get(binding_key(path))
            self.table.set(path, "cloud", binding.title if binding else "未绑定")
        self.selection()

    def manage_bindings(self):
        from binding_ui import manage_bindings
        manage_bindings(self)

    def sync_selected(self, quick=False):
        from binding_ui import confirm_batch
        if self.busy:
            return
        self.refresh_bindings()
        jobs, skipped = [], []
        candidates = []
        for path in (self.entries if quick else self.table.selection()):
            binding = self.bindings.get(binding_key(path))
            item = self.entries[path]
            if item.state == "失败":
                skipped.append(f"{Path(path).name} · {item.detail}")
                continue
            if quick and binding and item.review_target == binding.token:
                item.state = "待核对"
                item.detail = "上次同步未确认成功。请先核对云端状态，再使用“同步选中”。"
                self.table.set(path, "state", item.state)
                skipped.append(f"{Path(path).name} · {item.detail}")
                continue
            if quick and binding and item.published == binding.token:
                skipped.append(Path(path).name + " · 本地未变化，已同步")
                continue
            if not binding or not item.output:
                skipped.append(Path(path).name + (" · 未绑定" if not binding else " · 请先转换"))
                continue
            candidates.append(path)
            jobs.append(SyncJob(binding, item.output, item.checksum, item.manuscript, fingerprint, item.warnings))
        if quick:
            self.table.selection_set(candidates)
        if not jobs:
            if quick:
                failed = sum(i.state == "失败" for i in self.entries.values())
                self.status.set(f"无待同步项 · 跳过 {len(skipped)} 份 / 失败 {failed} 份")
                return
            messagebox.showinfo("没有可同步的文档", "请先完成转换与飞书绑定，再选择要同步的文档。", parent=self.root)
            return
        if not confirm_batch(self.root, jobs, skipped):
            self.status.set("已取消同步，保留本地结果")
            return
        self.busy = True
        self.controls()
        self.status.set("正在同步到飞书…")
        self.progress.configure(maximum=len(jobs), value=0)
        paths = {binding_key(p): p for p in self.entries}
        originals = {p: self.entries[p] for p in paths.values()}
        for job in jobs:
            path = paths[binding_key(job.binding.path)]
            self.table.set(path, "state", "等待同步")
            self.entries[path] = replace(originals[path], review_target=job.binding.token)
        self.persist()

        def worker():
            good = 0
            def notify(job, state, msg):
                nonlocal good
                path = paths[binding_key(job.binding.path)]
                original = originals[path]
                good += int(state == "已同步")
                detail = f"{original.output}\n{msg}"
                self.events.put((path, replace(original, state=state, detail=detail,
                                               published=job.binding.token if state == "已同步" else "",
                                               review_target="" if state == "已同步" else job.binding.token)))
            sync_batch(self.store, jobs, notify)
            self.events.put((None, (good, len(jobs), len(skipped))))

        threading.Thread(target=worker, daemon=True).start()
        self.poll()

    def publish_workbook(self):
        from publish_ui import show_publish
        selected = self.table.selection()
        workbook = self.entries[selected[0]].output if len(selected) == 1 else None
        show_publish(self.root, workbook, self.folder.get())

    def manage(self, updates=False):
        from preferences_ui import show_settings
        show_settings(self.root, self.target, self.preferences, self.save_preferences, updates)

    def check_updates(self):
        self.manage(updates=True)

    def save_preferences(self, **changes):
        try:
            self.preferences = self.settings_store.update(**changes)
        except OSError as exc:
            messagebox.showerror("设置保存失败", str(exc), parent=self.root)
            return False
        if "output_dir" in changes:
            first_document = next(iter(self.entries), None)
            fallback = str(Path(first_document).parent / "xlsx版本") if first_document else ""
            self.folder.set(self.preferences.output_dir or fallback)
            self.persist()
        self.controls()
        return True

    def choose(self):
        if self.busy:
            return
        paths = filedialog.askopenfilenames(
            parent=self.root, initialdir=self.preferences.document_picker_dir(),
            filetypes=[("Markdown 文档", "*.md *.markdown")])
        if paths:
            self.enqueue(paths)
            self.save_preferences(last_document_dir=str(Path(paths[0]).parent))

    def enqueue(self,paths,restore=None):
        for name in paths:
            p=Path(name).resolve();key=str(p)
            if key in self.entries:continue
            self.entries[key]=restore[name] if restore else Item()
            binding = self.bindings.get(binding_key(p))
            self.table.insert("","end",iid=key,values=(p.name,self.entries[key].state,binding.title if binding else "未绑定"))
            if not self.folder.get():self.folder.set(str(p.parent/"xlsx版本"))
        if paths and restore is None:self.persist()
        self.controls()

    def remove_selected(self):
        if self.busy:return
        for key in self.table.selection():
            self.entries.pop(key,None);self.table.delete(key)
        self.persist()
        self.controls()

    def destination(self):
        current = self.folder.get()
        path = filedialog.askdirectory(parent=self.root,
                                      initialdir=current if current and Path(current).is_dir() else None,
                                      mustexist=True)
        if path:
            self.save_preferences(output_dir=path)

    def launch(self,path):
        try:os.startfile(path)
        except OSError as exc:messagebox.showerror("打开失败",str(exc),parent=self.root)

    def open_result(self):
        selected=self.table.selection()
        if selected and self.entries[selected[0]].output:self.launch(self.entries[selected[0]].output)

    def open_folder(self):
        self.launch(self.folder.get())

    def close(self):
        if self.busy:self.status.set("写入完成后可关闭窗口")
        else:self.root.destroy()

    def run(self,failed_only=False,quick=False,selected=False):
        paths = list(self.table.selection()) if selected else [
            k for k,v in self.entries.items() if not failed_only or v.state=="失败"]
        if self.busy or not paths or not self.folder.get():return
        folder=self.folder.get()
        originals = self.entries.copy()
        self.busy=True
        self.active_paths = paths
        self.pending_sync = quick
        self.progress.configure(maximum=len(paths),value=0)
        for key in paths:
            self.table.set(key,"state","等待中")
        self.controls();self.status.set("正在转换…")
        def worker():
            good = 0
            for key, item in batch(paths, folder, originals, quick):
                good += item.state != "失败"
                self.events.put((key,item))
            self.events.put((None,(good,len(paths))))
        threading.Thread(target=worker,daemon=True).start()
        self.poll()

    def poll(self):
        while not self.events.empty():
            key,item=self.events.get()
            if key is None:
                good,total,*skipped=item;self.busy=False
                if skipped:
                    self.status.set(f"已同步 {good} 份 / 失败 {total-good} 份 / 跳过 {skipped[0]} 份")
                else:
                    reused = sum(self.entries[p].state == "未变化" for p in self.active_paths)
                    self.status.set(f"新生成 {good-reused} 份 / 复用 {reused} 份 / 失败 {total-good} 份")
                self.persist()
                self.controls()
                if self.pending_sync:
                    self.pending_sync = False
                    self.sync_selected(quick=True)
                return
            self.entries[key]=item
            self.table.set(key,"state",item.state)
            self.table.item(key,tags=("失败" if item.state=="同步失败" else item.state,))
            self.table.see(key)
            if item.state not in ("转换中","同步中"):self.progress.configure(value=self.progress["value"]+1)
            if not self.table.selection():self.table.selection_set(key)
            self.selection()
        self.root.after(100,self.poll)


def main():
    if sys.argv[1:2]==["--cli-worker"]:
        from commands import run_worker
        return run_worker(sys.argv[2:])
    parser=argparse.ArgumentParser()
    parser.add_argument("files",nargs="*",type=Path)
    parser.add_argument("--output",type=Path)
    args=parser.parse_args()
    if args.output:
        if not args.files:return 2
        from commands import execute
        args.command="convert"
        return execute(args,Path(sys.executable))[1]
    from ctypes import windll
    windll.user32.SetProcessDPIAware()
    root=tk.Tk()
    window=Window(root);window.enqueue(args.files);root.mainloop()
    return 0


if __name__=="__main__":raise SystemExit(main())
