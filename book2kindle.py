# -*- coding: utf-8 -*-
"""
Book2Kindle — GUI + CLI front-end for b2k_core.
Convert TXT / DOCX / DOC / PDF / HTML / Markdown to EPUB 3 / MOBI / AZW3
for Kindle Paperwhite 3.

Run without arguments to open the GUI; pass input files to use CLI mode.
"""

from __future__ import annotations

import argparse
import os
import queue
import sys
import threading
import traceback
import webbrowser
from pathlib import Path

import b2k_core as core

APP_TITLE = "Book2Kindle — Kindle Paperwhite 3 电子书转换器"
FILETYPES = [
    ("电子书与文档", "*.txt *.docx *.doc *.pdf *.html *.htm *.md *.markdown *.epub"),
    ("PDF 文件", "*.pdf"),
    ("Word 文档", "*.docx *.doc"),
    ("纯文本", "*.txt"),
    ("HTML / Markdown", "*.html *.htm *.md *.markdown"),
    ("EPUB", "*.epub"),
    ("所有文件", "*.*"),
]


def _unique_stem(path: str, used: set[str]) -> str:
    base = Path(path).stem or "book"
    cand = base
    n = 2
    while cand.lower() in used:
        cand = f"{base}_{n}"
        n += 1
    used.add(cand.lower())
    return cand


def _enable_dpi_awareness() -> None:
    if os.name == "nt":
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            try:
                ctypes.windll.user32.SetProcessDPIAware()
            except Exception:
                pass


def launch_gui() -> None:
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    _enable_dpi_awareness()

    root = tk.Tk()
    root.title(APP_TITLE)
    root.geometry("960x720")
    root.minsize(860, 600)

    style = ttk.Style(root)
    try:
        style.theme_use("clam")
    except Exception:
        pass
    style.configure("Title.TLabel", font=("Microsoft YaHei UI", 15, "bold"))
    style.configure("Hint.TLabel", foreground="#555555")
    style.configure("Accent.TButton", font=("Microsoft YaHei UI", 10, "bold"), padding=(14, 8))

    files: list[str] = []
    q: "queue.Queue[tuple]" = queue.Queue()
    converting = False
    out_dir_var = tk.StringVar(value=str(Path(__file__).resolve().parent / "输出"))
    title_var = tk.StringVar()
    author_var = tk.StringVar()
    lang_var = tk.StringVar(value="zh")
    pdf_mode_var = tk.StringVar(value="auto")
    fmt_epub = tk.BooleanVar(value=True)
    fmt_mobi = tk.BooleanVar(value=True)
    fmt_azw3 = tk.BooleanVar(value=False)
    status_var = tk.StringVar(value="就绪")

    # ---------------- layout ----------------
    top = ttk.Frame(root, padding=(16, 12, 16, 6))
    top.pack(fill="x")
    ttk.Label(top, text="Book2Kindle", style="Title.TLabel").pack(anchor="w")
    ttk.Label(
        top,
        text="把 TXT / Word / PDF / HTML / Markdown 转成适合 Kindle Paperwhite 3 的 EPUB、MOBI、AZW3。"
             "EPUB 由本软件直接生成；MOBI / AZW3 通过 Calibre 的 ebook-convert 生成。",
        style="Hint.TLabel", wraplength=900, justify="left",
    ).pack(anchor="w", pady=(2, 0))

    # file list
    file_frame = ttk.LabelFrame(root, text="待转换文件", padding=8)
    file_frame.pack(fill="both", expand=False, padx=16, pady=(8, 6))
    list_wrap = ttk.Frame(file_frame)
    list_wrap.pack(fill="both", expand=True)
    listbox = tk.Listbox(list_wrap, height=6, selectmode="extended", activestyle="none")
    listbox.pack(side="left", fill="both", expand=True)
    sb = ttk.Scrollbar(list_wrap, orient="vertical", command=listbox.yview)
    sb.pack(side="right", fill="y")
    listbox.configure(yscrollcommand=sb.set)

    file_btns = ttk.Frame(file_frame)
    file_btns.pack(fill="x", pady=(6, 0))

    def refresh_list() -> None:
        listbox.delete(0, "end")
        for f in files:
            listbox.insert("end", f)
        if files:
            status_var.set(f"已添加 {len(files)} 个文件")

    def add_files() -> None:
        paths = filedialog.askopenfilenames(title="选择要转换的电子书或文档", filetypes=FILETYPES)
        for p in paths:
            if p not in files:
                files.append(p)
        refresh_list()

    def remove_selected() -> None:
        sel = list(listbox.curselection())
        for idx in reversed(sel):
            del files[idx]
        refresh_list()

    def clear_files() -> None:
        files.clear()
        refresh_list()

    ttk.Button(file_btns, text="添加文件…", command=add_files).pack(side="left")
    ttk.Button(file_btns, text="移除选中", command=remove_selected).pack(side="left", padx=(6, 0))
    ttk.Button(file_btns, text="清空", command=clear_files).pack(side="left", padx=(6, 0))
    ttk.Label(file_btns, text="可一次添加多本，重复文件自动跳过", style="Hint.TLabel").pack(side="right")

    # options
    opt = ttk.LabelFrame(root, text="转换设置", padding=10)
    opt.pack(fill="x", padx=16, pady=(4, 6))
    opt.columnconfigure(1, weight=1)

    ttk.Label(opt, text="输出目录：").grid(row=0, column=0, sticky="w", pady=3)
    ttk.Entry(opt, textvariable=out_dir_var).grid(row=0, column=1, sticky="ew", padx=(4, 6))
    ttk.Button(opt, text="浏览…", command=lambda: _choose_dir()).grid(row=0, column=2, sticky="e")

    def _choose_dir() -> None:
        d = filedialog.askdirectory(title="选择输出目录", initialdir=out_dir_var.get() or str(Path.home()))
        if d:
            out_dir_var.set(d)

    ttk.Label(opt, text="书名 / 作者（可选，仅单本时生效）：").grid(row=1, column=0, sticky="w", pady=3)
    name_row = ttk.Frame(opt)
    name_row.grid(row=1, column=1, columnspan=2, sticky="ew", padx=(4, 0))
    ttk.Entry(name_row, textvariable=title_var, width=26).pack(side="left", fill="x", expand=True)
    ttk.Label(name_row, text=" / ").pack(side="left")
    ttk.Entry(name_row, textvariable=author_var, width=16).pack(side="left", padx=(0, 0))

    ttk.Label(opt, text="语言 / PDF 模式：").grid(row=2, column=0, sticky="w", pady=3)
    row2 = ttk.Frame(opt)
    row2.grid(row=2, column=1, columnspan=2, sticky="w", padx=(4, 0))
    ttk.Combobox(row2, textvariable=lang_var, values=("zh", "en"), width=6, state="readonly").pack(side="left")
    ttk.Label(row2, text="   PDF：").pack(side="left")
    pdf_combo = ttk.Combobox(
        row2, textvariable=pdf_mode_var, width=26, state="readonly",
        values=("auto", "text", "image"),
    )
    pdf_combo.pack(side="left")
    ttk.Label(row2, text="（auto=文字重排；image=页面图片）", style="Hint.TLabel").pack(side="left", padx=(6, 0))

    ttk.Label(opt, text="输出格式：").grid(row=3, column=0, sticky="w", pady=3)
    fmt_row = ttk.Frame(opt)
    fmt_row.grid(row=3, column=1, columnspan=2, sticky="w", padx=(4, 0))
    ttk.Checkbutton(fmt_row, text="EPUB（内置生成，可 Send to Kindle）", variable=fmt_epub).pack(side="left")
    ttk.Checkbutton(fmt_row, text="MOBI（USB 直传，需 Calibre）", variable=fmt_mobi).pack(side="left", padx=(10, 0))
    ttk.Checkbutton(fmt_row, text="AZW3（排版更好，需 Calibre）", variable=fmt_azw3).pack(side="left", padx=(10, 0))

    cal_display = tk.StringVar()
    cal_row = ttk.Frame(opt)
    cal_row.grid(row=4, column=0, columnspan=3, sticky="ew", pady=(6, 0))

    def refresh_calibre_label() -> None:
        c = core.find_calibre()
        if c:
            cal_display.set(f"Calibre：已找到 — {c}")
        else:
            cal_display.set("Calibre：未检测到（无法生成 MOBI / AZW3；可只生成 EPUB 用 Send to Kindle 推送）")

    def choose_calibre() -> None:
        p = filedialog.askopenfilename(
            title="选择 Calibre 的 ebook-convert.exe",
            filetypes=[("ebook-convert.exe", "ebook-convert.exe"), ("可执行文件", "*.exe"), ("所有文件", "*.*")],
        )
        if p:
            cfg = core._load_config()
            cfg["calibre_path"] = p
            core.save_config(cfg)
            refresh_calibre_label()
            append_log(f"已设置 Calibre 路径：{p}")

    ttk.Label(cal_row, textvariable=cal_display, style="Hint.TLabel").pack(side="left", fill="x", expand=True)
    ttk.Button(cal_row, text="指定路径…", command=choose_calibre).pack(side="right", padx=(6, 0))
    ttk.Button(cal_row, text="获取 Calibre", command=lambda: webbrowser.open("https://calibre-ebook.com/download_windows")).pack(side="right")

    # action
    action = ttk.Frame(root, padding=(16, 4, 16, 4))
    action.pack(fill="x")
    convert_btn = ttk.Button(action, text="开始转换", style="Accent.TButton")
    convert_btn.pack(side="left")
    progress = ttk.Progressbar(action, mode="determinate", maximum=100)
    progress.pack(side="left", fill="x", expand=True, padx=10)

    # log
    log_frame = ttk.LabelFrame(root, text="转换日志", padding=6)
    log_frame.pack(fill="both", expand=True, padx=16, pady=(4, 4))
    log_text = tk.Text(log_frame, wrap="word", height=12, state="disabled", font=("Consolas", 9))
    log_text.pack(side="left", fill="both", expand=True)
    log_sb = ttk.Scrollbar(log_frame, orient="vertical", command=log_text.yview)
    log_sb.pack(side="right", fill="y")
    log_text.configure(yscrollcommand=log_sb.set)
    status_bar = ttk.Label(root, textvariable=status_var, padding=(16, 4, 16, 8), style="Hint.TLabel")
    status_bar.pack(fill="x")

    def append_log(msg: str) -> None:
        log_text.configure(state="normal")
        log_text.insert("end", msg + "\n")
        log_text.see("end")
        log_text.configure(state="disabled")

    # drag and drop (optional, works when tkinterdnd2 is installed)
    try:
        # no external dependency by default
        pass
    except Exception:
        pass

    def poll_queue() -> None:
        nonlocal converting
        try:
            while True:
                kind, payload = q.get_nowait()
                if kind == "log":
                    append_log(payload)
                elif kind == "status":
                    status_var.set(payload)
                elif kind == "progress":
                    progress["value"] = payload
                elif kind == "done":
                    converting = False
                    convert_btn.configure(state="normal")
                    results = payload
                    ok = len(results)
                    warns = sum(len(r.get("warnings", [])) for r in results)
                    errs = sum(len(r.get("errors", [])) for r in results)
                    progress["value"] = 100
                    status_var.set(f"完成：{ok} 个文件已处理" + (f"，{errs} 项未生成（见日志）" if errs else ""))
                    append_log("\n===== 全部完成 =====")
                    # summary
                    for r in results:
                        append_log(f"[输出] {Path(r['source']).name} → " + "、".join(Path(x).name for x in r.get("outputs", [])))
                    if errs:
                        messagebox.showwarning("部分完成", "EPUB 已生成，但部分格式未生成（通常是未安装 Calibre）。\n请查看日志与说明。")
                    else:
                        messagebox.showinfo("完成", "转换完成！文件在输出目录中。")
        except queue.Empty:
            pass
        root.after(100, poll_queue)

    def start_convert() -> None:
        nonlocal converting
        if converting:
            return
        if not files:
            messagebox.showwarning("提示", "请先添加要转换的文件。")
            return
        if not (fmt_epub.get() or fmt_mobi.get() or fmt_azw3.get()):
            messagebox.showwarning("提示", "至少选择一种输出格式。")
            return
        out_dir = out_dir_var.get().strip()
        if not out_dir:
            messagebox.showwarning("提示", "请选择输出目录。")
            return
        formats = []
        if fmt_epub.get():
            formats.append("epub")
        if fmt_mobi.get():
            formats.append("mobi")
        if fmt_azw3.get():
            formats.append("azw3")
        if not fmt_epub.get() and not core.find_calibre():
            messagebox.showwarning("提示", "未检测到 Calibre：当前只能生成 EPUB。请勾选 EPUB 或先安装/指定 Calibre。")
            return

        converting = True
        convert_btn.configure(state="disabled")
        progress["value"] = 0
        append_log("\n" + "=" * 60 + f"\n开始转换 {len(files)} 个文件\n输出目录：{out_dir}")

        src_list = list(files)
        custom_title = title_var.get().strip() if len(src_list) == 1 else None
        custom_author = author_var.get().strip() if len(src_list) == 1 else None
        lang = lang_var.get()
        pdf_mode = pdf_mode_var.get()

        def worker() -> None:
            results = []
            total = len(src_list)
            used: set[str] = set()
            for i, src in enumerate(src_list, 1):
                q.put(("status", f"正在处理 {i}/{total}：{Path(src).name}"))
                q.put(("log", f"\n--- [{i}/{total}] {Path(src).name} ---"))
                stem = _unique_stem(src, used)
                try:
                    res = core.convert_file(
                        src, out_dir, formats=formats, pdf_mode=pdf_mode,
                        title=custom_title, author=custom_author, language=lang,
                        log=lambda m: q.put(("log", m)), output_stem=stem,
                    )
                    results.append(res)
                except Exception as exc:
                    q.put(("log", f"[错误] {exc}"))
                    q.put(("log", traceback.format_exc()))
                    results.append({"source": src, "outputs": [], "warnings": [], "errors": [str(exc)]})
                q.put(("progress", int(i / total * 100)))
            q.put(("done", results))

        threading.Thread(target=worker, daemon=True).start()

    convert_btn.configure(command=start_convert)
    refresh_calibre_label()
    root.after(100, poll_queue)
    root.mainloop()


def run_cli(argv: list[str]) -> int:
    parser = argparse.ArgumentParser(
        prog="book2kindle",
        description="把 TXT/DOCX/DOC/PDF/HTML/Markdown 转成适合 Kindle Paperwhite 3 的 EPUB/MOBI/AZW3",
    )
    parser.add_argument("inputs", nargs="*", help="输入文件；留空则打开图形界面")
    parser.add_argument("-o", "--out", default=None, help="输出目录（默认：输入文件同级的 输出 文件夹）")
    parser.add_argument("-f", "--formats", default="epub,mobi", help="输出格式，逗号分隔：epub,mobi,azw3（默认 epub,mobi）")
    parser.add_argument("--pdf-mode", choices=("auto", "text", "image"), default="auto",
                        help="PDF 模式：auto/text=文字重排，image=每页图片")
    parser.add_argument("--title", default=None, help="覆盖书名（仅单本）")
    parser.add_argument("--author", default=None, help="覆盖作者（仅单本）")
    parser.add_argument("--lang", default="zh", help="语言：zh 或 en（默认 zh）")
    parser.add_argument("--calibre", default=None, help="指定 ebook-convert.exe 路径并保存到 config.json")
    args = parser.parse_args(argv)

    if args.calibre:
        cfg = core._load_config()
        cfg["calibre_path"] = str(Path(args.calibre).resolve())
        core.save_config(cfg)
        print(f"已保存 Calibre 路径：{args.calibre}")

    if not args.inputs:
        if args.calibre:
            return 0
        launch_gui()
        return 0

    formats = [x.strip() for x in args.formats.split(",") if x.strip()]
    all_ok = True
    used_stems: set[str] = set()
    for idx, f in enumerate(args.inputs, 1):
        src = Path(f)
        out_dir = Path(args.out) if args.out else (src.parent / "输出")
        print(f"\n[{idx}/{len(args.inputs)}] {src.name}")
        try:
            res = core.convert_file(
                src, out_dir, formats=formats, pdf_mode=args.pdf_mode,
                title=args.title if len(args.inputs) == 1 else None,
                author=args.author if len(args.inputs) == 1 else None,
                language=args.lang, log=print,
                output_stem=_unique_stem(str(src), used_stems),
            )
            print("输出：", ", ".join(res.get("outputs", [])) or "（无）")
            for w in res.get("warnings", []):
                print("警告：", w)
            if res.get("errors"):
                all_ok = False
        except Exception as exc:
            all_ok = False
            print(f"错误：{exc}")
    return 0 if all_ok else 1


if __name__ == "__main__":
    sys.exit(run_cli(sys.argv[1:]))