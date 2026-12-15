#!/usr/bin/env python3
"""doc2docx 圖形介面。需與 doc2docx.py 放在同一個資料夾。"""

import os
import queue
import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import doc2docx as core

DEFAULT_OUTPUT = Path(__file__).resolve().parent
ENGINE_CHOICES = {
    "自動（優先使用 Word）": "auto",
    "Microsoft Word": "word",
    "LibreOffice": "libreoffice",
}
STATUS_TEXT = {
    core.OK: "完成",
    core.REVIEW: "需人工確認",
    core.SKIPPED: "略過",
    core.FAILED: "失敗",
}
STATUS_COLOR = {
    core.OK: "#1b7f3b",
    core.REVIEW: "#a85b00",
    core.SKIPPED: "#6b6b6b",
    core.FAILED: "#c02020",
}
HINT = "請加入 .doc 檔案或資料夾。"


def open_path(path):
    if sys.platform == "win32":
        os.startfile(path)
    else:
        subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", str(path)])


def plan_outputs(items, out_dir):
    """
    items: [(來源檔, 輸出時的相對路徑), ...]，回傳對應的目的檔清單。
    不同資料夾的同名檔案會加上 _2、_3，避免互相覆寫。
    """
    used, result = set(), []
    for _, rel in items:
        base = (out_dir / rel).with_suffix(".docx")
        dst, n = base, 2
        while os.path.normcase(dst) in used:
            dst = base.with_name(f"{base.stem}_{n}.docx")
            n += 1
        used.add(os.path.normcase(dst))
        result.append(dst)
    return result


class App(tk.Tk):
    def __init__(self, initial=()):
        super().__init__()
        self.title("Word 轉檔工具（.doc → .docx）")
        self.geometry("900x620")
        self.minsize(720, 480)

        self.items = {}              # 列 id -> (來源檔, 相對路徑)
        self.outputs = {}            # 列 id -> 已產生的目的檔
        self.events = queue.Queue()  # 背景執行緒 -> 介面
        self.cancel = threading.Event()
        self.worker = None
        self.closing = False

        self.output = tk.StringVar(value=str(DEFAULT_OUTPUT))
        self.engine = tk.StringVar(value=next(iter(ENGINE_CHOICES)))
        self.recursive = tk.BooleanVar(value=False)
        self.overwrite = tk.BooleanVar(value=False)
        self.verify = tk.BooleanVar(value=True)
        self.status = tk.StringVar(value=HINT)
        self.notice = tk.StringVar()

        self._build()
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        if initial:
            self._add_paths([Path(p) for p in initial])

    # ---- 畫面 ----------------------------------------------------------
    def _build(self):
        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)
        pad = {"padx": 12}

        bar = ttk.Frame(self)
        bar.grid(row=0, column=0, sticky="ew", pady=(12, 6), **pad)
        self.inputs = [
            ttk.Button(bar, text="加入檔案…", command=self._pick_files),
            ttk.Button(bar, text="加入資料夾…", command=self._pick_folder),
            ttk.Checkbutton(bar, text="加入資料夾時包含子資料夾", variable=self.recursive),
        ]
        for w in self.inputs:
            w.pack(side="left", padx=(0, 8))
        clear = ttk.Button(bar, text="全部清除", command=self._clear)
        remove = ttk.Button(bar, text="移除選取", command=self._remove)
        clear.pack(side="right")
        remove.pack(side="right", padx=(0, 8))
        self.inputs += [clear, remove]

        table = ttk.Frame(self)
        table.grid(row=1, column=0, sticky="nsew", **pad)
        table.columnconfigure(0, weight=1)
        table.rowconfigure(0, weight=1)
        self.tree = ttk.Treeview(table, columns=("file", "status", "note"), show="headings")
        for col, text, width, stretch in (
            ("file", "來源檔案", 400, True), ("status", "狀態", 100, False), ("note", "說明", 320, True),
        ):
            self.tree.heading(col, text=text, anchor="w")
            self.tree.column(col, width=width, minwidth=80, stretch=stretch)
        for key, color in STATUS_COLOR.items():
            self.tree.tag_configure(key, foreground=color)
        scroll = ttk.Scrollbar(table, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        scroll.grid(row=0, column=1, sticky="ns")
        self.tree.bind("<<TreeviewSelect>>", self._show_detail)
        self.tree.bind("<Double-1>", self._open_row)
        self.tree.bind("<Delete>", lambda _e: self._remove())

        form = ttk.Frame(self)
        form.grid(row=2, column=0, sticky="ew", pady=(10, 4), **pad)
        form.columnconfigure(1, weight=1)
        ttk.Label(form, text="輸出資料夾").grid(row=0, column=0, sticky="w", padx=(0, 8))
        entry = ttk.Entry(form, textvariable=self.output)
        entry.grid(row=0, column=1, sticky="ew")
        browse = ttk.Button(form, text="瀏覽…", command=self._pick_output)
        browse.grid(row=0, column=2, padx=(8, 0))
        ttk.Button(form, text="開啟資料夾", command=self._open_output).grid(row=0, column=3, padx=(8, 0))
        ttk.Label(form, text="轉換引擎").grid(row=1, column=0, sticky="w", pady=(8, 0))
        opts = ttk.Frame(form)
        opts.grid(row=1, column=1, columnspan=3, sticky="w", pady=(8, 0))
        self.combo = ttk.Combobox(opts, textvariable=self.engine, values=list(ENGINE_CHOICES),
                                  state="readonly", width=24)
        self.combo.pack(side="left", padx=(0, 16))
        verify = ttk.Checkbutton(opts, text="轉檔後比對內容（建議）", variable=self.verify)
        overwrite = ttk.Checkbutton(opts, text="覆寫已存在的 .docx", variable=self.overwrite)
        verify.pack(side="left", padx=(0, 16))
        overwrite.pack(side="left")
        self.inputs += [entry, browse, self.combo, verify, overwrite]

        foot = ttk.Frame(self)
        foot.grid(row=3, column=0, sticky="ew", pady=(8, 12), **pad)
        foot.columnconfigure(0, weight=1)
        self.progress = ttk.Progressbar(foot)
        self.progress.grid(row=0, column=0, sticky="ew", padx=(0, 12))
        self.stop_btn = ttk.Button(foot, text="停止", command=self._stop, state="disabled")
        self.stop_btn.grid(row=0, column=1, padx=(0, 8))
        self.start_btn = ttk.Button(foot, text="開始轉換", command=self._start)
        self.start_btn.grid(row=0, column=2)
        status = ttk.Label(foot, textvariable=self.status, justify="left")
        status.grid(row=1, column=0, columnspan=3, sticky="ew", pady=(8, 0))
        notice = ttk.Label(foot, textvariable=self.notice, justify="left",
                           foreground=STATUS_COLOR[core.REVIEW])
        notice.grid(row=2, column=0, columnspan=3, sticky="ew")
        foot.bind("<Configure>", lambda e: [w.configure(wraplength=e.width) for w in (status, notice)])

    # ---- 檔案清單 ------------------------------------------------------
    def _pick_files(self):
        names = filedialog.askopenfilenames(
            parent=self, title="選擇 .doc 檔案", filetypes=[("Word 97-2003 文件", "*.doc")])
        # Windows 的 *.doc 篩選有時也會列出 .docx，交由 _add_paths 過濾
        self._add_paths([Path(n) for n in names])

    def _pick_folder(self):
        name = filedialog.askdirectory(parent=self, title="選擇包含 .doc 的資料夾", mustexist=True)
        if name:
            self._add_paths([Path(name)])

    def _add_paths(self, paths):
        if not paths:
            return
        known = {os.path.normcase(src) for src, _ in self.items.values()}
        added, problems = 0, []
        for path in paths:
            try:
                path = path.resolve()
                if path.is_dir():
                    found = [(s, d.relative_to(path)) for s, d in
                             core.build_jobs(path, str(path), self.recursive.get())]
                    if not found:
                        hint = "" if self.recursive.get() else "（未包含子資料夾）"
                        problems.append(f"資料夾內沒有 .doc 檔案{hint}：{path}")
                elif core.is_doc(path):
                    found = [(path, Path(path.name))]
                else:
                    found = []
                    problems.append(f"不是 .doc 檔案：{path}")
            except (OSError, ValueError) as e:
                found = []
                problems.append(str(e))
            for src, rel in found:
                if os.path.normcase(src) not in known:
                    known.add(os.path.normcase(src))
                    row = self.tree.insert("", "end", values=(str(src), "等待中", ""))
                    self.items[row] = (src, rel)
                    added += 1
        self.status.set(f"已加入 {added} 個檔案，共 {len(self.items)} 個。")
        if problems:
            more = f"\n…另有 {len(problems) - 8} 項" if len(problems) > 8 else ""
            messagebox.showwarning("部分項目未加入", "\n".join(problems[:8]) + more, parent=self)

    def _remove(self):
        if self.worker:
            return
        for row in self.tree.selection():
            self.tree.delete(row)
            self.items.pop(row)
            self.outputs.pop(row, None)
        self.status.set(f"共 {len(self.items)} 個檔案。" if self.items else HINT)

    def _clear(self):
        self.tree.selection_set(self.tree.get_children())
        self._remove()
        self.progress["value"] = 0
        self.notice.set("")

    def _show_detail(self, _event=None):
        rows = self.tree.selection()
        if self.worker or len(rows) != 1:
            return
        note = self.tree.set(rows[0], "note")
        self.status.set(f"{self.items[rows[0]][0].name}：{note or self.tree.set(rows[0], 'status')}")

    # ---- 輸出 ----------------------------------------------------------
    def _output_dir(self):
        text = self.output.get().strip().strip('"')
        return Path(text).expanduser().resolve() if text else DEFAULT_OUTPUT

    def _pick_output(self):
        name = filedialog.askdirectory(parent=self, title="選擇輸出資料夾", initialdir=str(self._output_dir()))
        if name:
            self.output.set(str(Path(name)))

    def _open_output(self):
        path = self._output_dir()
        if path.is_dir():
            open_path(path)
        else:
            messagebox.showinfo("尚未建立", f"資料夾還不存在，開始轉換後會自動建立：\n{path}", parent=self)

    def _open_row(self, event):
        dst = self.outputs.get(self.tree.identify_row(event.y))
        if dst and dst.exists():
            open_path(dst)

    # ---- 轉換 ----------------------------------------------------------
    def _start(self):
        if not self.items:
            messagebox.showinfo("沒有檔案", HINT, parent=self)
            return
        out_dir = self._output_dir()
        if out_dir.is_file():
            messagebox.showerror("輸出位置錯誤", f"這是檔案，不是資料夾：\n{out_dir}", parent=self)
            return
        if self.overwrite.get() and not messagebox.askokcancel(
                "確認覆寫", f"輸出資料夾中同名的 .docx 會被取代，且無法復原。\n\n{out_dir}\n\n要繼續嗎？",
                icon="warning", parent=self):
            return
        self.output.set(str(out_dir))
        rows = list(self.tree.get_children())
        items = [self.items[r] for r in rows]
        jobs = [(r, src, dst) for r, (src, _), dst in zip(rows, items, plan_outputs(items, out_dir))]
        self.outputs.clear()
        for row in rows:
            self.tree.item(row, values=(self.tree.set(row, "file"), "等待中", ""), tags=())

        self.cancel.clear()
        self.notice.set("")
        self.status.set("正在啟動轉換引擎…")
        self.progress.configure(maximum=len(jobs), value=0)
        self._set_running(True)
        self.worker = threading.Thread(
            target=self._work, daemon=True,
            args=(jobs, ENGINE_CHOICES[self.engine.get()], self.overwrite.get(), self.verify.get()))
        self.worker.start()
        self.after(100, self._poll)

    def _set_running(self, running):
        for w in self.inputs:
            w.configure(state="disabled" if running else "readonly" if w is self.combo else "normal")
        self.start_btn.configure(state="disabled" if running else "normal")
        self.stop_btn.configure(state="normal" if running else "disabled")

    def _stop(self):
        self.cancel.set()
        self.stop_btn.configure(state="disabled")
        self.status.set("正在停止，會先完成目前的檔案…")

    def _work(self, jobs, choice, overwrite, verify):
        """背景執行緒：不可直接操作介面，一律透過 self.events 回報。"""
        try:
            import pythoncom  # Word COM 必須在使用它的執行緒內初始化
            pythoncom.CoInitialize()
        except ImportError:
            pythoncom = None
        engine, error = None, None
        counts = dict.fromkeys(STATUS_TEXT, 0)
        try:
            engine, notices = core.create_engine(choice)
            self.events.put(("engine", engine.name, notices))
            for i, (row, src, dst) in enumerate(jobs):
                if self.cancel.is_set():
                    break
                self.events.put(("begin", row, i + 1, len(jobs), src.name))
                status, note = core.convert_one(engine, src, dst, overwrite, verify)
                counts[status] += 1
                self.events.put(("result", row, status, note, dst))
        except core.EngineUnavailable as e:
            error = str(e)
        except Exception as e:
            error = f"未預期的錯誤：{type(e).__name__}: {e}"
        finally:
            if engine:
                engine.close()
            engine = None
            if pythoncom:
                pythoncom.CoUninitialize()
            self.events.put(("done", counts, len(jobs), error))

    def _poll(self):
        while True:
            try:
                kind, *data = self.events.get_nowait()
            except queue.Empty:
                break
            if kind == "engine":
                name, notices = data
                self.notice.set("\n".join(f"注意：{n}" for n in notices))
                self.title(f"Word 轉檔工具（.doc → .docx）－ {name}")
            elif kind == "begin":
                row, i, total, name = data
                self.tree.set(row, "status", "轉換中…")
                self.tree.see(row)
                if not self.cancel.is_set():
                    self.status.set(f"正在轉換 {i}/{total}：{name}")
            elif kind == "result":
                row, status, note, dst = data
                if status == core.OK:
                    note = f"{note} → {dst.name}" if note else f"→ {dst.name}"
                self.tree.item(row, values=(self.tree.set(row, "file"), STATUS_TEXT[status], note), tags=(status,))
                if status != core.FAILED:
                    self.outputs[row] = dst
                self.progress["value"] += 1
            elif kind == "done":
                self._finish(*data)
                return
        self.after(100, self._poll)

    def _finish(self, counts, total, error):
        self.worker = None
        if self.closing:
            self.destroy()
            return
        self._set_running(False)
        if error:
            self.status.set("轉換未完成。")
            messagebox.showerror("轉換未完成", error, parent=self)
            return
        rest = total - sum(counts.values())
        summary = "，".join(f"{STATUS_TEXT[k]} {n}" for k, n in counts.items())
        self.status.set(("已停止：" if rest else "轉換結束：") + summary + (f"，未處理 {rest}" if rest else ""))

    def _on_close(self):
        if not self.worker:
            self.destroy()
        elif not self.closing and messagebox.askokcancel(
                "轉換進行中", "要停止轉換並關閉嗎？會先完成目前的檔案。", parent=self):
            # 等背景執行緒關閉 Word 後才結束，避免殘留 WINWORD.EXE
            self.closing = True
            self._stop()
            if not self.worker:
                self.destroy()


def main():
    if sys.platform == "win32":
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)  # 高 DPI 螢幕不模糊
        except Exception:
            pass
    app = App(sys.argv[1:])
    if sys.platform == "win32":
        # 列高隨 DPI 調整，避免中文字被裁切
        from tkinter import font
        ttk.Style().configure("Treeview", rowheight=font.nametofont("TkDefaultFont").metrics("linespace") + 8)
    app.mainloop()


if __name__ == "__main__":
    main()
