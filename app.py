"""ToolNest Excel Merge - Windows GUI (tkinter)."""
from __future__ import annotations

import os
import queue
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from merge_core import VERSION, MergeOptions, detect_language, merge_folder

UI = {
    "ko": {
        "title": "툴네스트 엑셀 합치기",
        "folder": "합칠 파일이 있는 폴더",
        "browse": "폴더 선택…",
        "opt_totals": "합계·소계 행은 빼고 따로 모으기",
        "opt_source": "맨 앞에 원본 파일명·시트명 붙이기",
        "opt_row": "원본 행 번호도 붙이기",
        "run": "합치기",
        "open": "결과 폴더 열기",
        "need_folder": "먼저 폴더를 골라 주세요.",
        "privacy": "파일은 이 PC 안에서만 처리돼요. 인터넷으로 보내지 않아요.",
        "error": "오류가 났어요",
        "lang": "언어",
    },
    "en": {
        "title": "ToolNest Excel Merge",
        "folder": "Folder with the files to merge",
        "browse": "Choose folder…",
        "opt_totals": "Move Total / Subtotal rows to a separate sheet",
        "opt_source": "Add source file and sheet name columns",
        "opt_row": "Also add the source row number",
        "run": "Merge",
        "open": "Open output folder",
        "need_folder": "Please choose a folder first.",
        "privacy": "Files are processed on this PC only. Nothing is uploaded.",
        "error": "Something went wrong",
        "lang": "Language",
    },
    "ja": {
        "title": "ツールネスト Excel結合",
        "folder": "結合するファイルがあるフォルダー",
        "browse": "フォルダーを選択…",
        "opt_totals": "合計・小計の行は別シートに分ける",
        "opt_source": "先頭に元のファイル名・シート名を付ける",
        "opt_row": "元の行番号も付ける",
        "run": "結合する",
        "open": "出力フォルダーを開く",
        "need_folder": "先にフォルダーを選んでください。",
        "privacy": "ファイルはこのPC内だけで処理されます。アップロードはしません。",
        "error": "エラーが発生しました",
        "lang": "言語",
    },
}
LANG_NAMES = {"ko": "한국어", "en": "English", "ja": "日本語"}


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.lang = detect_language()
        self.q: queue.Queue = queue.Queue()
        self.last_output = None
        self.folder = tk.StringVar(value=sys.argv[1] if len(sys.argv) > 1 else "")
        self.v_totals = tk.BooleanVar(value=True)
        self.v_source = tk.BooleanVar(value=True)
        self.v_row = tk.BooleanVar(value=False)
        self.v_lang = tk.StringVar(value=LANG_NAMES[self.lang])
        self.geometry("620x460")
        self.minsize(520, 400)
        self._build()
        self._apply_text()
        self.after(100, self._drain)

    def _build(self):
        pad = {"padx": 12, "pady": 4}
        top = ttk.Frame(self)
        top.pack(fill="x", **pad)
        self.lbl_folder = ttk.Label(top)
        self.lbl_folder.pack(side="left")
        self.lbl_lang = ttk.Label(top)
        cb = ttk.Combobox(top, textvariable=self.v_lang, values=list(LANG_NAMES.values()),
                          width=9, state="readonly")
        cb.pack(side="right")
        cb.bind("<<ComboboxSelected>>", self._on_lang)
        self.lbl_lang.pack(side="right", padx=6)

        row = ttk.Frame(self)
        row.pack(fill="x", **pad)
        ttk.Entry(row, textvariable=self.folder).pack(side="left", fill="x", expand=True)
        self.btn_browse = ttk.Button(row, command=self._browse)
        self.btn_browse.pack(side="left", padx=6)

        self.chk_totals = ttk.Checkbutton(self, variable=self.v_totals)
        self.chk_source = ttk.Checkbutton(self, variable=self.v_source)
        self.chk_row = ttk.Checkbutton(self, variable=self.v_row)
        for c in (self.chk_totals, self.chk_source, self.chk_row):
            c.pack(anchor="w", **pad)

        btns = ttk.Frame(self)
        btns.pack(fill="x", **pad)
        self.btn_run = ttk.Button(btns, command=self._run)
        self.btn_run.pack(side="left")
        self.btn_open = ttk.Button(btns, command=self._open, state="disabled")
        self.btn_open.pack(side="left", padx=6)

        self.log = tk.Text(self, height=10, state="disabled", wrap="word")
        self.log.pack(fill="both", expand=True, **pad)
        self.lbl_privacy = ttk.Label(self, foreground="#666")
        self.lbl_privacy.pack(anchor="w", padx=12, pady=(0, 8))

    def _apply_text(self):
        u = UI[self.lang]
        self.title(f"{u['title']}  v{VERSION}")
        self.lbl_folder.config(text=u["folder"])
        self.lbl_lang.config(text=u["lang"])
        self.btn_browse.config(text=u["browse"])
        self.chk_totals.config(text=u["opt_totals"])
        self.chk_source.config(text=u["opt_source"])
        self.chk_row.config(text=u["opt_row"])
        self.btn_run.config(text=u["run"])
        self.btn_open.config(text=u["open"])
        self.lbl_privacy.config(text=u["privacy"])

    def _on_lang(self, _e=None):
        inv = {v: k for k, v in LANG_NAMES.items()}
        self.lang = inv[self.v_lang.get()]
        self._apply_text()

    def _browse(self):
        d = filedialog.askdirectory()
        if d:
            self.folder.set(d)

    def _write(self, msg):
        self.log.config(state="normal")
        self.log.insert("end", msg + "\n")
        self.log.see("end")
        self.log.config(state="disabled")

    def _run(self):
        folder = self.folder.get().strip()
        if not folder or not os.path.isdir(folder):
            messagebox.showinfo(UI[self.lang]["title"], UI[self.lang]["need_folder"])
            return
        self.btn_run.config(state="disabled")
        opts = MergeOptions(
            exclude_totals=self.v_totals.get(),
            add_source_columns=self.v_source.get(),
            add_source_row=self.v_row.get(),
            language=self.lang,
        )

        def work():
            try:
                res = merge_folder(folder, opts, log=lambda m: self.q.put(("log", m)))
                self.q.put(("done", res.output_path if res else None))
            except Exception as e:  # noqa: BLE001
                self.q.put(("error", str(e)))

        threading.Thread(target=work, daemon=True).start()

    def _drain(self):
        try:
            while True:
                kind, val = self.q.get_nowait()
                if kind == "log":
                    self._write(val)
                elif kind == "done":
                    self.btn_run.config(state="normal")
                    if val:
                        self.last_output = val
                        self.btn_open.config(state="normal")
                elif kind == "error":
                    self.btn_run.config(state="normal")
                    self._write(f"{UI[self.lang]['error']}: {val}")
        except queue.Empty:
            pass
        self.after(100, self._drain)

    def _open(self):
        if self.last_output and os.name == "nt":
            os.startfile(os.path.dirname(self.last_output))  # noqa: S606


if __name__ == "__main__":
    App().mainloop()
