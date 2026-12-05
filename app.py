"""Offline Convert for Windows."""

import argparse
from datetime import datetime
import json
import os
from pathlib import Path
from queue import Empty, Queue
import sqlite3
import sys
from threading import Thread
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from conversion import ALIASES, LABELS, convert_file, downloads_directory, selected_path, source_format, targets
from documents import default_pdf_author

APP_NAME = "Offline Convert"
BG = "#f3f6f9"
PAPER = "#ffffff"
INK = "#14263a"
MUTED = "#455a6e"
LINE = "#cfdae4"
ACCENT = "#0b5b50"
ACCENT_HOVER = "#08483f"
MINT = "#e0f3ed"
ERROR = "#8c272d"
FONT = "Segoe UI"


class History:
    def __init__(self, database=None):
        if database is None:
            local = Path(os.environ.get("LOCALAPPDATA") or Path.home() / "AppData" / "Local")
            database = local / "Offline Convert" / "history.sqlite3"
        database = Path(database)
        database.parent.mkdir(parents=True, exist_ok=True)
        self.db = sqlite3.connect(database)
        with self.db:
            self.db.execute(
                "CREATE TABLE IF NOT EXISTS conversions ("
                "id INTEGER PRIMARY KEY, converted_at TEXT NOT NULL, source TEXT NOT NULL, "
                "target TEXT NOT NULL, result TEXT NOT NULL)"
            )

    def add(self, source, target, result):
        with self.db:
            self.db.execute("INSERT INTO conversions(converted_at, source, target, result) VALUES (?, ?, ?, ?)",
                            (datetime.now().astimezone().isoformat(timespec="seconds"), str(source), target, str(result)))
            self.db.execute("DELETE FROM conversions WHERE id IN "
                            "(SELECT id FROM conversions ORDER BY id DESC LIMIT -1 OFFSET 250)")

    def recent(self):
        return self.db.execute(
            "SELECT id, converted_at, source, result FROM conversions ORDER BY id DESC"
        ).fetchall()

    def clear(self):
        with self.db:
            self.db.execute("DELETE FROM conversions")


def label(parent, text="", size=11, weight="normal", fg=INK, bg=PAPER, **options):
    return tk.Label(parent, text=text, font=(FONT, size, weight), foreground=fg,
                    background=bg, anchor="w", **options)


def button(parent, text, action, kind="secondary", **options):
    background, foreground, active, edge = {
        "primary": (ACCENT, PAPER, ACCENT_HOVER, ACCENT),
        "secondary": (PAPER, INK, "#edf2f6", LINE),
        "plain": (BG, INK, "#e7edf2", BG),
    }[kind]
    return tk.Button(
        parent, text=text, command=action, font=(FONT, 10, "bold"), cursor="hand2",
        background=background, foreground=foreground, activebackground=active,
        activeforeground=foreground, disabledforeground="#677888", relief="flat",
        highlightthickness=1, highlightbackground=edge, highlightcolor=ACCENT, borderwidth=0,
        padx=15, pady=8, takefocus=True, **options,
    )


def card(parent):
    return tk.Frame(parent, background=PAPER, highlightbackground=LINE, highlightcolor=LINE, highlightthickness=1)


def text_entry(parent, variable):
    return tk.Entry(
        parent, textvariable=variable, font=(FONT, 11), foreground=INK, background=PAPER,
        insertbackground=INK, selectbackground=MINT, selectforeground=INK, relief="flat",
        highlightthickness=1, highlightbackground=LINE, highlightcolor=ACCENT,
        disabledbackground=BG, disabledforeground=MUTED,
    )


class ConverterApp:
    def __init__(self, root, initial_file=None, history_database=None):
        self.root = root
        root.title(APP_NAME)
        root.geometry("790x650")
        root.minsize(650, 650)
        root.configure(background=BG)
        asset_root = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
        if (asset_root / "converter.ico").exists():
            root.iconbitmap(str(asset_root / "converter.ico"))
        self.history = None
        self.history_error = ""
        try:
            self.history = History(history_database)
        except (sqlite3.Error, OSError) as error:
            self.history_error = str(error)
        self.queue = Queue()
        self.file = tk.StringVar(value=str(initial_file or ""))
        self.output_label = tk.StringVar()
        self.visual = tk.BooleanVar()
        self.author = tk.StringVar(value=default_pdf_author())
        self.target_by_label = {}
        self.history_paths = {}
        self.busy = False
        self.latest = None
        self.tab = None
        self._styles()
        self._header()
        self.content = tk.Frame(root, background=BG)
        self.content.pack(fill="both", expand=True, padx=32, pady=(16, 19))
        self.convert_page = tk.Frame(self.content, background=BG)
        self.history_page = tk.Frame(self.content, background=BG)
        self._conversion_page()
        self._history_page()
        self.file.trace_add("write", self._refresh_targets)
        self.format_menu.bind("<<ComboboxSelected>>", self._refresh_conversion)
        self.root.bind("<Control-o>", lambda _: self._browse() if not self.busy else None)
        self.entry.bind("<Return>", lambda _: self._start() if not self.busy and self.target_by_label else None)
        root.protocol("WM_DELETE_WINDOW", self._close)
        self._refresh_targets()
        self.show("convert")
        self.entry.focus_set()

    def _styles(self):
        style = ttk.Style(self.root)
        style.theme_use("clam")
        style.configure("Local.TCombobox", fieldbackground=PAPER, background=BG, foreground=INK,
                        bordercolor=LINE, arrowcolor=INK, lightcolor=PAPER, darkcolor=PAPER,
                        padding=(10, 8), font=(FONT, 11))
        style.map("Local.TCombobox", fieldbackground=[("readonly", PAPER), ("disabled", BG)],
                  foreground=[("disabled", MUTED), ("readonly", INK)],
                  bordercolor=[("focus", ACCENT)], selectbackground=[("readonly", PAPER)],
                  selectforeground=[("readonly", INK)])
        self.root.option_add("*TCombobox*Listbox.font", (FONT, 11))
        self.root.option_add("*TCombobox*Listbox.selectBackground", ACCENT)
        self.root.option_add("*TCombobox*Listbox.selectForeground", PAPER)
        style.configure("History.Treeview", background=PAPER, fieldbackground=PAPER, foreground=INK,
                        borderwidth=0, rowheight=34, font=(FONT, 10))
        style.configure("History.Treeview.Heading", background=BG, foreground=INK, relief="flat",
                        font=(FONT, 10, "bold"), padding=(7, 8))
        style.map("History.Treeview", background=[("selected", MINT)], foreground=[("selected", INK)])
        style.configure("Local.Vertical.TScrollbar", background="#d7e1e8", bordercolor=LINE,
                        troughcolor=BG, lightcolor="#d7e1e8", darkcolor="#d7e1e8", arrowcolor=MUTED)
        style.configure("Local.Horizontal.TProgressbar", troughcolor="#e3ecef", bordercolor="#e3ecef",
                        background=ACCENT, lightcolor=ACCENT, darkcolor=ACCENT, thickness=5)

    def _header(self):
        header = tk.Frame(self.root, background=BG)
        header.pack(fill="x", padx=32, pady=(22, 0))
        logo = tk.Canvas(header, width=46, height=46, highlightthickness=0, background=ACCENT)
        logo.pack(side="left", padx=(0, 13))
        logo.create_line(13, 14, 32, 14, 26, 8, fill=PAPER, width=2, capstyle="round", joinstyle="round")
        logo.create_line(33, 31, 14, 31, 20, 37, fill=PAPER, width=2, capstyle="round", joinstyle="round")
        logo.create_line(32, 14, 26, 20, fill=PAPER, width=2, capstyle="round")
        logo.create_line(14, 31, 20, 25, fill=PAPER, width=2, capstyle="round")
        naming = tk.Frame(header, background=BG)
        naming.pack(side="left")
        label(naming, APP_NAME, 24, "bold", bg=BG).pack(anchor="w")
        label(naming, "Files are processed on this PC.", 10, fg=MUTED, bg=BG).pack(anchor="w")
        privacy = label(header, "●  Offline", 10, "bold", fg=ACCENT, bg=MINT, padx=10, pady=5)
        privacy.pack(side="right")
        nav = tk.Frame(self.root, background=BG)
        nav.pack(fill="x", padx=32, pady=(17, 0))
        self.convert_tab = button(nav, "Convert", lambda: self.show("convert"), "plain")
        self.convert_tab.pack(side="left")
        self.history_tab = button(nav, "History", lambda: self.show("history"), "plain")
        self.history_tab.pack(side="left", padx=(5, 0))
        button(nav, "Open Downloads", self._open_downloads).pack(side="right")
        tk.Frame(self.root, height=1, background=LINE).pack(fill="x", padx=32)

    def _conversion_page(self):
        panel = card(self.convert_page)
        panel.pack(fill="x")
        panel.columnconfigure(0, weight=1)
        label(panel, "Convert a file", 18, "bold").grid(row=0, column=0, sticky="ew", padx=23, pady=(15, 11))
        label(panel, "Source file", 10, "bold").grid(row=1, column=0, sticky="ew", padx=23, pady=(0, 5))
        chooser = tk.Frame(panel, background=PAPER)
        chooser.grid(row=2, column=0, sticky="ew", padx=23)
        chooser.columnconfigure(0, weight=1)
        self.entry = text_entry(chooser, self.file)
        self.entry.grid(row=0, column=0, sticky="nsew", ipady=7, ipadx=7)
        self.browse = button(chooser, "Browse…", self._browse)
        self.browse.grid(row=0, column=1, padx=(9, 0), sticky="ns")
        self.source_hint = label(panel, "Browse for a file or paste its full path.", 9, fg=MUTED)
        self.source_hint.grid(row=3, column=0, sticky="ew", padx=23, pady=(5, 13))
        label(panel, "Convert to", 10, "bold").grid(row=4, column=0, sticky="ew", padx=23, pady=(0, 5))
        self.format_menu = ttk.Combobox(
            panel, textvariable=self.output_label, style="Local.TCombobox", state="disabled",
            font=(FONT, 11), height=14,
        )
        self.format_menu.grid(row=5, column=0, sticky="ew", padx=23)
        extras = tk.Frame(panel, background=PAPER)
        extras.grid(row=6, column=0, sticky="ew", padx=23, pady=(5, 7))
        self.author_row = tk.Frame(extras, background=PAPER)
        label(self.author_row, "PDF author", 10, "bold").pack(side="left", padx=(0, 10))
        self.author_entry = text_entry(self.author_row, self.author)
        self.author_entry.pack(side="left", fill="x", expand=True, ipady=4, ipadx=4)
        self.author_entry.bind("<Return>", lambda _: self._start())
        self.reset_author = button(self.author_row, "Use Windows name", lambda: self.author.set(default_pdf_author()))
        self.reset_author.pack(side="left", padx=(8, 0))
        self.visual_box = tk.Checkbutton(
            extras, text="Keep PDF pages as images", variable=self.visual, command=self._refresh_conversion,
            font=(FONT, 10), bg=PAPER, fg=INK, selectcolor=PAPER, activebackground=PAPER,
            activeforeground=INK, highlightcolor=ACCENT, highlightbackground=PAPER, padx=0, pady=0,
        )
        self.option_hint = label(extras, "", 9, fg=MUTED, justify="left", wraplength=590)
        self.option_hint.pack(anchor="w")
        panel.bind("<Configure>", lambda event: self.option_hint.configure(wraplength=max(420, event.width - 48)))
        actions = tk.Frame(panel, background=PAPER)
        actions.grid(row=7, column=0, sticky="ew", padx=23, pady=(0, 16))
        self.submit = button(actions, "Convert file", self._start, "primary", width=15)
        self.submit.pack(side="left")
        self.progress = ttk.Progressbar(actions, mode="indeterminate", style="Local.Horizontal.TProgressbar",
                                       length=160)
        self.destination_hint = label(actions, "Saves to Downloads", 9, fg=MUTED)
        self.destination_hint.pack(side="left", padx=13)
        self.result = card(self.convert_page)
        self.result.columnconfigure(0, weight=1)
        self.result_title = label(self.result, "", 11, "bold", justify="left", wraplength=530)
        self.result_title.grid(row=0, column=0, sticky="ew", padx=16, pady=(8, 0))
        self.result_message = label(self.result, "", 9, fg=MUTED, justify="left", wraplength=530)
        self.result_message.grid(row=1, column=0, sticky="ew", padx=16, pady=(2, 8))
        self.open_result = button(self.result, "Open file", self._open_result)
        self.open_result.grid(row=0, column=1, rowspan=2, sticky="e", padx=12, pady=7)
        self.result.bind("<Configure>", self._wrap_result)

    def _history_page(self):
        self.history_panel = card(self.history_page)
        self.history_panel.pack(fill="both", expand=True)
        history_header = tk.Frame(self.history_panel, background=PAPER)
        history_header.pack(fill="x", padx=19, pady=(15, 12))
        label(history_header, "Conversion history", 17, "bold").pack(side="left")
        self.clear_history = button(history_header, "Clear history", self._clear_history)
        self.clear_history.pack(side="right")
        bottom = tk.Frame(self.history_panel, background=PAPER)
        bottom.pack(side="bottom", fill="x", padx=19, pady=(6, 13))
        self.history_hint = label(bottom, "", 9, fg=MUTED)
        self.history_hint.pack(side="left", fill="x", expand=True)
        self.open_history = button(bottom, "Open file", self._open_history, state="disabled")
        self.open_history.pack(side="right")
        list_area = tk.Frame(self.history_panel, background=PAPER)
        list_area.pack(fill="both", expand=True, padx=19, pady=(0, 2))
        list_area.columnconfigure(0, weight=1)
        list_area.rowconfigure(0, weight=1)
        self.rows = ttk.Treeview(
            list_area, columns=("source", "result", "time"), show="headings",
            style="History.Treeview", selectmode="browse",
        )
        for name, title, width, min_width in (
            ("source", "Source file", 225, 110), ("result", "Saved file", 235, 110),
            ("time", "Converted", 155, 145),
        ):
            self.rows.heading(name, text=title, anchor="w")
            self.rows.column(name, width=width, minwidth=min_width, stretch=name != "time", anchor="w")
        self.rows.grid(row=0, column=0, sticky="nsew")
        scrollbar = ttk.Scrollbar(list_area, orient="vertical", style="Local.Vertical.TScrollbar",
                                  command=self.rows.yview)
        scrollbar.grid(row=0, column=1, sticky="ns")
        self.rows.configure(yscrollcommand=scrollbar.set)
        self.rows.tag_configure("stripe", background="#f6f9fb")
        self.rows.bind("<<TreeviewSelect>>", self._highlight_history)
        self.rows.bind("<Double-1>", lambda event: self._open_history() if self.rows.identify_row(event.y) else None)
        self.rows.bind("<Return>", lambda _: self._open_history())

    def show(self, tab):
        if self.tab == tab:
            return
        for name, page, control in (
            ("convert", self.convert_page, self.convert_tab), ("history", self.history_page, self.history_tab),
        ):
            if name == tab:
                page.pack(fill="both", expand=True)
            else:
                page.pack_forget()
            control.configure(background=INK if name == tab else BG, foreground=PAPER if name == tab else INK,
                              activebackground=INK if name == tab else "#e7edf2",
                              activeforeground=PAPER if name == tab else INK)
        self.tab = tab
        if tab == "history":
            self._reload_history()

    def _browse(self):
        found = filedialog.askopenfilename(
            parent=self.root, title="Choose a file",
            filetypes=[
                ("All files", "*.*"), ("Documents", "*.pdf *.docx *.odt *.rtf *.md *.txt *.htm *.html"),
                ("Images", "*.png *.jpg *.jpeg *.webp *.gif *.bmp *.tif *.tiff *.avif *.heic *.ico"),
                ("Media", "*.mp4 *.mkv *.mov *.avi *.webm *.mp3 *.wav *.m4a *.flac *.ogg *.opus"),
                ("Spreadsheets and slides", "*.xlsx *.xls *.xlsm *.ods *.csv *.tsv *.json *.pptx"),
                ("Archives", "*.zip *.tar *.gz *.bz2 *.xz *.tgz"),
            ],
        )
        if found:
            self.file.set(str(Path(found)))

    def _refresh_targets(self, *_):
        name = self.file.get().strip().strip('"')
        kind = source_format(name) if name else ""
        available = targets(kind)
        self.target_by_label = {f"{LABELS[target]}  (.{target})": target for target in available}
        choices = tuple(self.target_by_label)
        previous = self.output_label.get()
        self.format_menu.configure(values=choices, state="readonly" if choices else "disabled")
        if choices:
            self.output_label.set(previous if previous in self.target_by_label else choices[0])
            self.source_hint.configure(text=f"Detected {LABELS.get(kind, kind.upper())}", fg=MUTED)
        elif kind:
            self.output_label.set("No output formats available")
            self.source_hint.configure(text=f"Unsupported source format (.{kind}).", fg=ERROR)
        else:
            self.output_label.set("Choose a source file first")
            self.source_hint.configure(text="Browse for a file or paste its full path.", fg=MUTED)
        if not self.busy:
            self.result.pack_forget()
            self.latest = None
        self._refresh_conversion()

    def _refresh_conversion(self, *_):
        kind = source_format(self.file.get().strip().strip('"'))
        target = self.target_by_label.get(self.output_label.get())
        if (kind, target) == ("docx", "pdf"):
            self.author_row.pack(before=self.option_hint, fill="x", pady=(3, 4))
        else:
            self.author_row.pack_forget()
        show_visual = kind == "pdf" and target == "docx"
        if show_visual:
            self.visual_box.pack(before=self.option_hint, anchor="w")
        else:
            self.visual_box.pack_forget()
            self.visual.set(False)
        notes = {
            ("docx", "pdf"): "ReportLab renders the PDF. Complex Word layouts may shift.",
            ("pdf", "docx"): "Text is editable when available. Scanned pages are saved as images.",
            ("pdf", "png"): "Multi-page PDFs are saved as a ZIP of numbered PNG files.",
            ("pdf", "jpg"): "Multi-page PDFs are saved as a ZIP of numbered JPEG files.",
            ("pptx", "pdf"): "Exports basic slide elements. Complex slide layouts may shift.",
        }
        message = notes.get((kind, target), "")
        if show_visual and self.visual.get():
            message = "Each page will be an image inside the Word document."
        self.option_hint.configure(text=message)
        self.submit.configure(state="normal" if target and not self.busy else "disabled")

    def _start(self):
        if self.busy:
            return
        target = self.target_by_label.get(self.output_label.get())
        if target is None:
            return
        try:
            source = selected_path(self.file.get())
            if not source.is_file():
                raise ValueError("The source file could not be found. Choose it again or check the path.")
        except (ValueError, OSError, RuntimeError) as error:
            self._set_result("Could not open the source", str(error), error=True)
            return
        visual = self.visual.get()
        author = self.author.get() if (source_format(source), target) == ("docx", "pdf") else None
        self.busy = True
        self.latest = None
        self.result.pack_forget()
        self.entry.configure(state="disabled")
        self.browse.configure(state="disabled")
        self.format_menu.configure(state="disabled")
        self.visual_box.configure(state="disabled")
        self.author_entry.configure(state="disabled")
        self.reset_author.configure(state="disabled")
        self.submit.configure(state="disabled", text="Converting…")
        self.destination_hint.pack_forget()
        self.progress.pack(side="left", padx=13)
        self.progress.start(13)
        Thread(target=self._worker, args=(source, target, visual, author), daemon=True).start()
        self.root.after(85, self._finish)

    def _worker(self, source, target, visual, author):
        try:
            result, note = convert_file(source, target, visual_pdf=visual, author=author)
            self.queue.put((source, target, result, note, None))
        except Exception as error:
            self.queue.put((source, target, None, "", error))

    def _finish(self):
        try:
            source, target, result, note, error = self.queue.get_nowait()
        except Empty:
            self.root.after(85, self._finish)
            return
        self.busy = False
        self.progress.stop()
        self.progress.pack_forget()
        self.destination_hint.pack(side="left", padx=13)
        self.submit.configure(text="Convert file")
        self.entry.configure(state="normal")
        self.browse.configure(state="normal")
        self.format_menu.configure(state="readonly")
        self.visual_box.configure(state="normal")
        self.author_entry.configure(state="normal")
        self.reset_author.configure(state="normal")
        self._refresh_conversion()
        if error is not None:
            self._set_result("Conversion failed", str(error)[:360] or type(error).__name__, error=True)
            return
        self.latest = result
        try:
            if self.history is not None:
                self.history.add(source, target, result)
            else:
                note = f"{note} History is unavailable.".strip()
        except sqlite3.Error:
            note = f"{note} History could not be saved.".strip()
        self._set_result(f"Saved {result.name}", note or "Your file is in Downloads.")
        if self.tab == "history":
            self._reload_history()

    def _wrap_result(self, event):
        width = max(230, event.width - (148 if self.latest else 34))
        self.result_title.configure(wraplength=width)
        self.result_message.configure(wraplength=width)

    def _set_result(self, headline, detail, error=False):
        self.result_title.configure(text=headline, fg=ERROR if error else ACCENT)
        self.result_message.configure(text=detail)
        if self.latest is None or error:
            self.open_result.grid_remove()
        else:
            self.open_result.grid()
        self.result.pack(fill="x", pady=(10, 0))

    def _reload_history(self):
        current = self.rows.get_children()
        if current:
            self.rows.delete(*current)
        self.history_paths.clear()
        try:
            records = self.history.recent() if self.history is not None else []
        except sqlite3.Error as error:
            self.history_error = str(error)
            records = []
        for index, (key, timestamp, source, result) in enumerate(records):
            key = str(key)
            self.history_paths[key] = Path(result)
            when = datetime.fromisoformat(timestamp).astimezone().strftime("%b %d, %Y  %I:%M %p")
            self.rows.insert("", "end", iid=key, values=(Path(source).name, Path(result).name, when),
                             tags=("stripe",) if index % 2 else ())
        self.clear_history.configure(state="normal" if records else "disabled")
        self._highlight_history()

    def _highlight_history(self, *_):
        enabled = bool(self.rows.selection())
        self.open_history.configure(state="normal" if enabled else "disabled")
        self.history_hint.configure(text=(
            "History is unavailable." if self.history_error else
            "Select a conversion to open its saved file." if self.history_paths else "No conversions yet."
        ))

    def _clear_history(self):
        if self.history and messagebox.askyesno(
            "Clear conversion history", "Remove all entries from conversion history?", parent=self.root,
        ):
            try:
                self.history.clear()
            except sqlite3.Error as error:
                messagebox.showerror("Could not clear history", str(error), parent=self.root)
            self._reload_history()

    def _open_file(self, file):
        if file is None:
            return
        try:
            if not file.is_file():
                raise OSError("The file was moved or deleted.")
            os.startfile(file)
        except OSError as error:
            messagebox.showerror("Could not open the file", str(error), parent=self.root)

    def _open_result(self):
        self._open_file(self.latest)

    def _open_history(self):
        selection = self.rows.selection()
        if selection:
            self._open_file(self.history_paths.get(selection[0]))

    def _open_downloads(self):
        try:
            path = downloads_directory()
            path.mkdir(parents=True, exist_ok=True)
            os.startfile(path)
        except OSError as error:
            messagebox.showerror("Could not open Downloads", str(error), parent=self.root)

    def _close(self):
        if self.busy:
            messagebox.showinfo("Conversion in progress", "Close the app after the conversion finishes.",
                                parent=self.root)
            return
        if self.history is not None:
            self.history.db.close()
        self.root.destroy()


def main():
    parser = argparse.ArgumentParser(description=APP_NAME)
    parser.add_argument("file", nargs="?", help="preselect a file in the Windows app")
    parser.add_argument("--convert", metavar="INPUT", help="convert a file without opening the window")
    parser.add_argument("--to", metavar="FORMAT", help="output extension, such as pdf or mp3")
    parser.add_argument("--output-dir", type=Path, help="output directory for the scripted conversion")
    parser.add_argument("--visual-pdf", action="store_true", help="embed PDF pages as images in DOCX")
    parser.add_argument("--author", help="override the Windows username for DOCX to PDF")
    parser.add_argument("--report", type=Path, help="write the scripted result as JSON")
    args = parser.parse_args()
    if args.convert:
        if not args.to:
            parser.error("--to is required with --convert")
        try:
            source = selected_path(args.convert)
            extension = args.to.casefold().lstrip(".")
            target = ALIASES.get(extension, extension)
            output, note = convert_file(source, target, args.output_dir, args.visual_pdf, author=args.author)
            outcome = {"ok": True, "output": str(output), "note": note}
        except Exception as error:
            outcome = {"ok": False, "error": str(error) or type(error).__name__}
        report = json.dumps(outcome, ensure_ascii=False) + "\n"
        if args.report:
            args.report.write_text(report, encoding="utf-8")
        if sys.stdout:
            sys.stdout.write(report)
        return 0 if outcome["ok"] else 1
    if args.author is not None:
        parser.error("--author is available with --convert")
    root = tk.Tk()
    ConverterApp(root, initial_file=args.file)
    root.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
