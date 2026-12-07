"""
app.py - Document Generator (Excel data + Word template  ->  .docx / .pdf)

Run:  python app.py
"""
import os
import queue
import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import engine

AUTO_NAME = "(automatic numbering)"


# ==========================================================================
# Popup: show the template and let the user choose what goes where
# ==========================================================================
AUTHOR = "Pragshu Deb"
COPYRIGHT = f"© 2026 {AUTHOR}.  Free for everyone to use."
DISCLAIMER = ("Disclaimer: This software is free for anyone to use. It runs entirely on your own computer and "
              "does NOT store, collect or send any of your data anywhere. Your Excel and Word files are only "
              "read to create the documents you ask for. Please check generated documents before official "
              "use – the software is provided “as is”, without warranty.")

# ---------------------------------------------------------------------------
# THEMES  -  the user can switch System / Light / Dark from the main window
# ---------------------------------------------------------------------------
DEFAULT_THEME = "light"          # "system" | "light" | "dark"   (used when the app starts)
THEME_NAMES = {"System": "system", "Light": "light", "Dark": "dark"}

PALETTES = {
    "light": dict(bg="#ffffff", fg="#0f172a", muted="#475569", ok="#166534", link="#1d4ed8",
                  field="#ffffff", button="#f1f5f9", button_hot="#e2e8f0", line="#cbd5e1",
                  text_bg="#ffffff", text_fg="#111827", accent="#2563eb", accent_hot="#1d4ed8",
                  trough="#e2e8f0"),
    "dark": dict(bg="#1f2937", fg="#f3f4f6", muted="#9ca3af", ok="#4ade80", link="#60a5fa",
                 field="#111827", button="#374151", button_hot="#4b5563", line="#4b5563",
                 text_bg="#111827", text_fg="#e5e7eb", accent="#3b82f6", accent_hot="#2563eb",
                 trough="#374151"),
}
SYSTEM_EXTRA = dict(muted="#6b7280", ok="#2e9e5b", link="#3b82f6")   # readable on light & dark systems

THEME = None        # the ThemeManager, created by App


def F(delta=0, bold=False):
    """System default font, optionally larger/smaller/bold."""
    from tkinter import font as tkfont
    base = tkfont.nametofont("TkDefaultFont")
    return (base.actual("family"), int(base.actual("size")) + delta) + (("bold",) if bold else ())


class ThemeManager:
    """Switches colours of ttk styles AND of plain tk widgets (Text, windows) while the app runs."""

    def __init__(self, root):
        self.root = root
        self.style = ttk.Style(root)
        self.native = self.style.theme_use()          # e.g. "aqua" on macOS
        self.sys_bg = root.cget("bg")
        probe = tk.Text(root)
        self.sys_text = (probe.cget("background"), probe.cget("foreground"))
        probe.destroy()
        self.name, self.pal = "system", {}

    # ---- apply a theme everywhere ----
    def apply(self, name: str):
        st = self.style
        if name == "system" and sys.platform.startswith("linux"):
            name = "light"                              # no native look on plain Linux
        self.name = name
        if name == "system":
            st.theme_use(self.native)
            pal = dict(bg=self.sys_bg, text_bg=self.sys_text[0], text_fg=self.sys_text[1], **SYSTEM_EXTRA)
            st.configure("Accent.TButton", font=F(1, True), padding=(14, 6))
        else:
            pal = PALETTES[name]
            st.theme_use("clam")
            self._style_clam(pal)
        for style, key in (("Muted.TLabel", "muted"), ("Ok.TLabel", "ok"), ("Link.TLabel", "link")):
            st.configure(style, foreground=pal[key])
        self.pal = pal
        self.recolor(self.root)
        self.root.update_idletasks()

    def _style_clam(self, p):
        st = self.style
        st.configure(".", background=p["bg"], foreground=p["fg"], fieldbackground=p["field"], font=F(),
                     bordercolor=p["line"], lightcolor=p["bg"], darkcolor=p["bg"], troughcolor=p["trough"],
                     insertcolor=p["fg"])
        st.configure("TLabelframe", background=p["bg"], bordercolor=p["line"])
        st.configure("TLabelframe.Label", background=p["bg"], foreground=p["fg"], font=F(0, True))
        st.configure("TButton", background=p["button"], foreground=p["fg"], padding=(10, 5),
                     bordercolor=p["line"])
        st.map("TButton", background=[("active", p["button_hot"]), ("disabled", p["bg"])],
               foreground=[("disabled", p["muted"])])
        st.configure("Accent.TButton", background=p["accent"], foreground="white", padding=(18, 9),
                     font=F(1, True), bordercolor=p["accent"])
        st.map("Accent.TButton", background=[("active", p["accent_hot"]), ("disabled", p["trough"])],
               foreground=[("disabled", p["muted"])])
        st.configure("TRadiobutton", background=p["bg"], foreground=p["fg"])
        st.map("TRadiobutton", background=[("active", p["bg"])],
               indicatorbackground=[("selected", p["accent"]), ("!selected", p["field"])],
               indicatorforeground=[("selected", "white"), ("!selected", p["field"])])
        st.configure("TCombobox", fieldbackground=p["field"], background=p["button"], foreground=p["fg"],
                     arrowcolor=p["fg"], bordercolor=p["line"])
        st.map("TCombobox", fieldbackground=[("readonly", p["field"]), ("disabled", p["bg"])],
               foreground=[("readonly", p["fg"])], selectbackground=[("readonly", p["field"])],
               selectforeground=[("readonly", p["fg"])])
        st.configure("TEntry", fieldbackground=p["field"], foreground=p["fg"], insertcolor=p["fg"])
        st.configure("Treeview", background=p["field"], fieldbackground=p["field"], foreground=p["fg"],
                     rowheight=24)
        st.map("Treeview", background=[("selected", p["accent"])], foreground=[("selected", "white")])
        st.configure("Treeview.Heading", background=p["button"], foreground=p["fg"], font=F(0, True))
        st.configure("Horizontal.TProgressbar", background=p["accent"], troughcolor=p["trough"])
        st.configure("TScrollbar", background=p["button"], troughcolor=p["trough"], arrowcolor=p["fg"],
                     bordercolor=p["line"])
        st.configure("TSeparator", background=p["line"])
        st.configure("TPanedwindow", background=p["bg"])

    # ---- recolour plain tk widgets (windows, Text boxes, combobox drop-downs) ----
    def recolor(self, w):
        p = self.pal
        cls = w.winfo_class()
        try:
            if cls in ("Tk", "Toplevel"):
                w.configure(bg=p["bg"])
            elif cls == "Text":
                w.configure(bg=p["text_bg"], fg=p["text_fg"], insertbackground=p["text_fg"])
                tags = w.tag_names()
                if "h" in tags:
                    w.tag_configure("h", foreground=p["link"])
                if "foot" in tags:
                    w.tag_configure("foot", foreground=p["muted"])
                if "table" in tags:
                    w.tag_configure("table", foreground=p["muted"])
            elif cls == "TCombobox":
                pd = self.root.tk.call("ttk::combobox::PopdownWindow", str(w))
                self.root.tk.call(f"{pd}.f.l", "configure",
                                  "-background", p.get("field", "white"), "-foreground", p.get("fg", "black"),
                                  "-selectbackground", p.get("accent", "#3b82f6"), "-selectforeground", "white")
        except tk.TclError:
            pass
        for child in w.winfo_children():
            self.recolor(child)


HELP_STEPS = [
    ("Before you start", [
        "Excel file (.xlsx): the FIRST row must contain the column names (for example Name, Roll No, Date). "
        "Every following row is one record.",
        "Word template (.docx): write your document normally. Where data must appear, type a placeholder such "
        "as {{Name}}  (also <<Name>>, [[Name]] or {Name}) – or any text / blank you will select later. "
        "Placeholders named exactly like an Excel column are matched automatically.",
    ]),
    ("Step by step", [
        "1.  Click “Upload Excel…” and choose your data file. If it has several sheets, pick the sheet.",
        "2.  Click “Upload Template…” and choose your Word template.",
        "3.  Choose the OUTPUT TYPE: Word document (.docx) or PDF (.pdf).",
        "4.  Choose the GENERATE TYPE: one single document containing all records, or a separate document "
        "for every record.",
        "5.  Check the “Save to folder” – this is where the generated files will be created.",
        "6.  Click “Load Template & Choose Fields”. A window opens showing the text of your template.",
        "7.  Choose the fields:  press “Auto-detect” to match placeholders automatically, and/or drag the "
        "mouse over any text in the preview, pick the Excel column on the right and press "
        "“Map selected text → column”.",
        "      Green = ready.   Yellow = still needs an Excel column (double-click it in the list).   "
        "Use “Remove” or “Clear all” to correct mistakes.",
        "8.  For separate documents, choose which Excel column should be used to name each file.",
        "9.  Click “Generate”. A progress bar shows the work; when it finishes you can open the folder.",
    ]),
    ("Good to know", [
        "•  Every occurrence of a mapped text is replaced – in the body, tables, headers and footers – and "
        "the template’s fonts and formatting are kept.",
        "•  Dates are written as dd-mm-yyyy.",
        "•  PDF output needs LibreOffice (free, libreoffice.org) or Microsoft Word with “pip install docx2pdf”.",
        "•  In ONE combined Word file only a single header/footer is possible, so it shows the first record’s "
        "data. Combined PDF and separate files do not have this limit.",
        "•  Text inside text-boxes or shapes is not replaced.",
        "•  Press “Close” on the main window whenever you want to quit.",
    ]),
]


class HelpDialog(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.title("Instructions – how to use")
        self.geometry("760x680")
        self.minsize(560, 440)
        self.transient(parent)
        ttk.Button(self, text="Close", command=self.destroy).pack(side="bottom", pady=10)
        ttk.Label(self, text="How to use Document Generator", font=F(6, True)).pack(pady=(14, 4))
        ttk.Label(self, text="Excel data  +  Word template  →  Word / PDF documents",
                  style="Muted.TLabel").pack(pady=(0, 8))
        frame = ttk.Frame(self)
        frame.pack(fill="both", expand=True, padx=14)
        txt = tk.Text(frame, wrap="word", relief="flat", padx=10, pady=6,
                      font=F(), spacing1=2, spacing3=4, cursor="arrow", highlightthickness=0)
        sb = ttk.Scrollbar(frame, command=txt.yview)
        txt.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        txt.pack(fill="both", expand=True)
        txt.tag_configure("h", font=F(2, True), foreground="#2563eb", spacing1=12, spacing3=4)
        txt.tag_configure("i", lmargin1=8, lmargin2=26)
        txt.tag_configure("foot", foreground="#6b7280", font=F(-2), spacing1=14)
        for title, items in HELP_STEPS:
            txt.insert("end", title + "\n", "h")
            for it in items:
                txt.insert("end", it + "\n", "i")
        txt.insert("end", COPYRIGHT + "\n" + DISCLAIMER + "\n", "foot")
        txt.configure(state="disabled")
        THEME.recolor(self)


class MappingDialog(tk.Toplevel):
    def __init__(self, app: "App"):
        super().__init__(app)
        self.app = app
        self.title("Map Excel columns to the template")
        self.geometry("1200x780")
        self.minsize(1000, 680)
        self.transient(app)
        self.grab_set()
        self.protocol("WM_DELETE_WINDOW", self._close)

        self.columns = list(app.df.columns)
        self.msgs: "queue.Queue" = queue.Queue()
        self.busy = False

        self._build()
        self._fill_preview()
        self._refresh_tree()
        self._refresh_highlights()
        self._update_summary()
        app.out_mode.trace_add("write", lambda *_: self._update_summary())
        app.out_type.trace_add("write", lambda *_: self._update_summary())
        THEME.recolor(self)

    # ---------------- layout ----------------
    def _build(self):
        pad = {"padx": 8, "pady": 4}
        ttk.Label(self, text="1) Drag the mouse over the text in the template that should be replaced "
                             "by Excel data, 2) pick the Excel column, 3) press “Map”.",
                  wraplength=1050).pack(anchor="w", **pad)

        body = ttk.PanedWindow(self, orient="horizontal")
        body.pack(fill="both", expand=True, padx=8, pady=4)

        # ---- left: template preview ----
        left = ttk.LabelFrame(body, text="Template preview")
        body.add(left, weight=3)
        self.text = tk.Text(left, wrap="word", font=F(1), padx=12, pady=10,
                            undo=False, cursor="xterm", exportselection=False,
                            inactiveselectbackground="#3b82f6", selectbackground="#3b82f6",
                            selectforeground="white")
        sb = ttk.Scrollbar(left, command=self.text.yview)
        self.text.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.text.pack(fill="both", expand=True)
        self.text.tag_configure("mapped", background="#bbf7d0", foreground="#111827")
        self.text.tag_configure("pending", background="#fde68a", foreground="#111827")
        self.text.tag_configure("table", foreground="#6b7280")
        self.text.tag_raise("mapped")
        self.text.tag_raise("pending")
        self.text.tag_raise("sel")
        # read-only but still selectable / copyable
        self.text.bind("<Key>", lambda e: None if (e.state & 4 and e.keysym.lower() in "ca") else "break")
        self.text.bind("<<Selection>>", lambda e: self._on_select())

        # ---- right: controls ----
        right = ttk.Frame(body)
        body.add(right, weight=2)

        box = ttk.LabelFrame(right, text="New mapping")
        box.pack(fill="x", pady=(0, 8))
        ttk.Label(box, text="Selected text:").grid(row=0, column=0, sticky="w", **pad)
        self.sel_var = tk.StringVar(value="(nothing selected)")
        ttk.Label(box, textvariable=self.sel_var, style="Link.TLabel", wraplength=300).grid(
            row=0, column=1, sticky="w", **pad)
        ttk.Label(box, text="Excel column:").grid(row=1, column=0, sticky="w", **pad)
        self.col_var = tk.StringVar()
        self.col_box = ttk.Combobox(box, textvariable=self.col_var, values=self.columns, state="readonly")
        self.col_box.grid(row=1, column=1, sticky="ew", **pad)
        box.columnconfigure(1, weight=1)
        ttk.Button(box, text="➕  Map selected text → column", command=self._map_selection).grid(
            row=2, column=0, columnspan=2, sticky="ew", **pad)
        ttk.Button(box, text="🔍  Auto-detect placeholders",
                   command=self._auto_detect).grid(row=3, column=0, columnspan=2, sticky="ew", **pad)

        lst = ttk.LabelFrame(right, text="Mappings  (green = ready, yellow = needs a column)")
        lst.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(lst, columns=("text", "col"), show="headings", height=8, selectmode="browse")
        self.tree.heading("text", text="Template text")
        self.tree.heading("col", text="Excel column")
        self.tree.column("text", width=170)
        self.tree.column("col", width=150)
        self.tree.pack(fill="both", expand=True, padx=6, pady=6)
        self.tree.bind("<Double-1>", lambda e: self._assign_to_row())
        row = ttk.Frame(lst)
        row.pack(fill="x", padx=6, pady=(0, 6))
        ttk.Button(row, text="Set column for row", command=self._assign_to_row).pack(side="left")
        ttk.Button(row, text="Remove", command=self._remove_row).pack(side="left", padx=6)
        ttk.Button(row, text="Clear all", command=self._clear_all).pack(side="left")

        # file-name option (only for separate files)
        nm = ttk.LabelFrame(right, text="File names (for separate files)")
        nm.pack(fill="x", pady=8)
        ttk.Label(nm, text="Name each file using:").pack(side="left", padx=8, pady=6)
        self.name_var = tk.StringVar(value=self.app.name_col or AUTO_NAME)
        self.name_box = ttk.Combobox(nm, textvariable=self.name_var, state="readonly",
                                     values=[AUTO_NAME] + self.columns)
        self.name_box.pack(side="left", fill="x", expand=True, padx=8, pady=6)

        # ---- bottom ----
        bottom = ttk.Frame(self)
        bottom.pack(fill="x", padx=8, pady=8)
        self.summary = tk.StringVar()
        ttk.Label(bottom, textvariable=self.summary, style="Muted.TLabel").pack(anchor="w")
        self.progress = ttk.Progressbar(bottom, mode="determinate")
        self.progress.pack(fill="x", pady=4)
        self.status = tk.StringVar(value="Ready")
        ttk.Label(bottom, textvariable=self.status).pack(anchor="w")
        btns = ttk.Frame(bottom)
        btns.pack(fill="x", pady=(6, 0))
        self.gen_btn = ttk.Button(btns, text="⚙  Generate", command=self._generate)
        self.gen_btn.pack(side="right")
        self.close_btn = ttk.Button(btns, text="Close", command=self._close)
        self.close_btn.pack(side="right", padx=8)

    # ---------------- preview ----------------
    def _fill_preview(self):
        self.text.delete("1.0", "end")
        for line in self.app.lines:
            tag = "table" if line.startswith(("│", "┌", "└")) else ()
            self.text.insert("end", line + "\n", tag)

    def _refresh_highlights(self):
        self.text.tag_remove("mapped", "1.0", "end")
        self.text.tag_remove("pending", "1.0", "end")
        for key, col in self.app.mappings.items():
            tag = "mapped" if col else "pending"
            start = "1.0"
            while True:
                idx = self.text.search(key, start, stopindex="end", exact=True)
                if not idx:
                    break
                end = f"{idx}+{len(key)}c"
                self.text.tag_add(tag, idx, end)
                start = end

    def _on_select(self):
        sel = self._selected_text()
        self.sel_var.set(sel if sel else "(nothing selected)")

    def _selected_text(self) -> str:
        if not self.text.tag_ranges("sel"):
            return ""
        return self.text.get("sel.first", "sel.last").strip()

    # ---------------- mapping actions ----------------
    def _map_selection(self):
        sel = self._selected_text()
        if not sel:
            return messagebox.showinfo("Select text", "First select (drag over) the text in the template "
                                       "that must be replaced.", parent=self)
        if "\n" in sel:
            return messagebox.showwarning("One line only", "Please select text inside a single line / cell.",
                                          parent=self)
        if not self.col_var.get():
            return messagebox.showinfo("Choose column", "Choose the Excel column first.", parent=self)
        self.app.mappings[sel] = self.col_var.get()
        self.text.tag_remove("sel", "1.0", "end")
        self._refresh_tree()
        self._refresh_highlights()

    def _auto_detect(self):
        found = engine.detect_placeholders(self.app.lines)
        if not found:
            return messagebox.showinfo("Nothing found", "No placeholders such as {{Name}}, <<Name>> or [[Name]] "
                                       "were found. Select the text manually instead.", parent=self)
        matched = 0
        for ph in found:
            if ph in self.app.mappings and self.app.mappings[ph]:
                continue
            col = engine.guess_column(ph, self.columns)
            self.app.mappings[ph] = col or ""
            matched += bool(col)
        self._refresh_tree()
        self._refresh_highlights()
        missing = len(found) - matched
        msg = f"Found {len(found)} placeholder(s); {matched} matched a column automatically."
        if missing:
            msg += f"\n{missing} (yellow) still need a column – double-click them in the list."
        messagebox.showinfo("Auto-detect", msg, parent=self)

    def _assign_to_row(self):
        item = self.tree.focus()
        if not item:
            return messagebox.showinfo("Select a row", "Click a row in the list first.", parent=self)
        if not self.col_var.get():
            return messagebox.showinfo("Choose column", "Choose the Excel column on the right first.", parent=self)
        self.app.mappings[self.tree.item(item, "values")[0]] = self.col_var.get()
        self._refresh_tree()
        self._refresh_highlights()

    def _remove_row(self):
        item = self.tree.focus()
        if item:
            self.app.mappings.pop(self.tree.item(item, "values")[0], None)
            self._refresh_tree()
            self._refresh_highlights()

    def _clear_all(self):
        self.app.mappings.clear()
        self._refresh_tree()
        self._refresh_highlights()

    def _refresh_tree(self):
        self.tree.delete(*self.tree.get_children())
        for key, col in self.app.mappings.items():
            self.tree.insert("", "end", values=(key, col or "— choose a column —"))

    def _update_summary(self):
        a = self.app
        kind = "Word (.docx)" if a.out_type.get() == "docx" else "PDF"
        mode = "one combined document" if a.out_mode.get() == "single" else "separate documents"
        self.summary.set(f"{len(a.df)} record(s)  •  Output: {kind}, {mode}  •  Folder: {a.out_dir.get() or '(not set)'}")
        self.name_box.configure(state="readonly" if a.out_mode.get() == "separate" else "disabled")

    # ---------------- generate ----------------
    def _generate(self):
        a = self.app
        if self.busy:
            return
        if not a.mappings:
            return messagebox.showwarning("Nothing mapped", "Map at least one piece of text first.", parent=self)
        unset = [k for k, v in a.mappings.items() if not v]
        if unset:
            return messagebox.showwarning("Missing column", "These still have no Excel column:\n\n  " +
                                          "\n  ".join(unset), parent=self)
        if not a.out_dir.get():
            folder = filedialog.askdirectory(title="Choose output folder", parent=self)
            if not folder:
                return
            a.out_dir.set(folder)
        if (a.out_type.get() == "pdf" and not engine.find_soffice()
                and not _has_docx2pdf()):
            return messagebox.showerror("PDF needs LibreOffice",
                                        "PDF output needs LibreOffice (free) or Microsoft Word.\n"
                                        "Install LibreOffice from https://www.libreoffice.org and try again,\n"
                                        "or choose Word (.docx) output.", parent=self)
        if (a.out_type.get() == "docx" and a.out_mode.get() == "single"
                and engine.used_in_header_footer(a.template_path, list(a.mappings))):
            if not messagebox.askyesno(
                    "Header / footer notice",
                    "Some mapped text is inside the template's header or footer.\n\n"
                    "In ONE combined Word file, Word can only keep a single header/footer, so it will "
                    "show the first record's data on every page.\n\n"
                    "(Combined PDF and separate files do not have this limit.)\n\nContinue anyway?",
                    parent=self):
                return

        name = self.name_var.get()
        a.name_col = None if name == AUTO_NAME or a.out_mode.get() == "single" else name
        args = dict(template_path=a.template_path, df=a.df, mappings=dict(a.mappings),
                    out_type=a.out_type.get(), mode=a.out_mode.get(), out_dir=a.out_dir.get(),
                    name_column=a.name_col, base_name=f"{Path(a.template_path).stem}_combined"
                    if a.out_mode.get() == "single" else Path(a.template_path).stem)
        self.busy = True
        self.gen_btn.state(["disabled"])
        self.close_btn.state(["disabled"])
        self.progress["value"] = 0
        self.configure(cursor="watch")
        threading.Thread(target=self._worker, args=(args,), daemon=True).start()
        self.after(100, self._poll)

    def _worker(self, args):
        try:
            files = engine.generate(
                **args, progress=lambda i, n, msg: self.msgs.put(("progress", i, n, msg)))
            self.msgs.put(("done", files))
        except Exception as exc:                       # show any error to the user
            self.msgs.put(("error", str(exc)))

    def _poll(self):
        try:
            while True:
                m = self.msgs.get_nowait()
                if m[0] == "progress":
                    _, i, n, msg = m
                    self.progress["maximum"], self.progress["value"] = n, i
                    self.status.set(msg)
                elif m[0] == "done":
                    return self._finished(m[1])
                elif m[0] == "error":
                    return self._failed(m[1])
        except queue.Empty:
            pass
        self.after(100, self._poll)

    def _end_busy(self):
        self.busy = False
        self.gen_btn.state(["!disabled"])
        self.close_btn.state(["!disabled"])
        self.configure(cursor="")

    def _finished(self, files):
        self._end_busy()
        self.status.set(f"Done – {len(files)} file(s) created.")
        folder = str(Path(files[0]).parent)
        if messagebox.askyesno("Finished", f"{len(files)} file(s) created in:\n{folder}\n\nOpen the folder?",
                               parent=self):
            _open_folder(folder)

    def _failed(self, err):
        self._end_busy()
        self.status.set("Failed")
        messagebox.showerror("Could not generate", err, parent=self)

    def _close(self):
        if not self.busy:
            self.destroy()


def _has_docx2pdf() -> bool:
    try:
        import docx2pdf  # noqa: F401
        return True
    except ImportError:
        return False


def _open_folder(path: str):
    if sys.platform.startswith("win"):
        os.startfile(path)                                   # type: ignore[attr-defined]
    elif sys.platform == "darwin":
        subprocess.Popen(["open", path])
    else:
        subprocess.Popen(["xdg-open", path])


# ==========================================================================
# Main window
# ==========================================================================
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Document Generator – Excel → Word / PDF")
        self.geometry("800x800")
        self.minsize(760, 760)
        global THEME
        THEME = ThemeManager(self)
        THEME.apply(DEFAULT_THEME)

        # state
        self.excel_path = ""
        self.template_path = ""
        self.df = None
        self.lines = []
        self.mappings = {}          # template text -> excel column
        self.name_col = None
        self.out_type = tk.StringVar(value="docx")
        self.out_mode = tk.StringVar(value="separate")
        self.out_dir = tk.StringVar()
        self.sheet_var = tk.StringVar()

        self._build()

    def _build(self):
        pad = {"padx": 16, "pady": 3}

        # ---- footer: copyright + disclaimer (packed first so it is never cut off) ----
        foot = ttk.Frame(self)
        foot.pack(side="bottom", fill="x", padx=16)
        ttk.Label(foot, text=DISCLAIMER, style="Muted.TLabel", font=F(-2), anchor="center",
                  justify="center", wraplength=760).pack(side="bottom", fill="x", pady=(2, 8))
        ttk.Label(foot, text=COPYRIGHT, font=F(0, True), anchor="center",
                  justify="center").pack(side="bottom", fill="x")
        ttk.Separator(self).pack(side="bottom", fill="x", padx=16, pady=(8, 6))

        # ---- title (centered) ----
        ttk.Label(self, text="Document Generator", font=F(9, True),
                  anchor="center", justify="center").pack(fill="x", pady=(10, 0))
        ttk.Label(self, text="Fill a Word template with the rows of an Excel sheet.",
                  style="Muted.TLabel", anchor="center", justify="center").pack(fill="x", pady=(0, 2))

        # ---- theme selector (top-right) ----
        tf = ttk.Frame(self)
        tf.place(relx=1.0, x=-16, y=10, anchor="ne")
        ttk.Label(tf, text="Theme:").pack(side="left", padx=(0, 6))
        self.theme_var = tk.StringVar(value=next(k for k, v in THEME_NAMES.items() if v == DEFAULT_THEME))
        theme_box = ttk.Combobox(tf, textvariable=self.theme_var, values=list(THEME_NAMES),
                                 state="readonly", width=8)
        theme_box.pack(side="left")
        theme_box.bind("<<ComboboxSelected>>",
                       lambda e: (THEME.apply(THEME_NAMES[self.theme_var.get()]), theme_box.selection_clear()))

        # ---- instructions ----
        fi = ttk.LabelFrame(self, text="Instructions")
        fi.pack(fill="x", **pad)
        ttk.Label(fi, text="New here? Read the step-by-step guide.", style="Muted.TLabel").pack(
            side="left", padx=10, pady=8)
        ttk.Button(fi, text="📖  How to use", command=lambda: HelpDialog(self)).pack(side="right", padx=10, pady=8)

        # 1) Excel
        f1 = ttk.LabelFrame(self, text="1.  Data file (.xlsx)")
        f1.pack(fill="x", **pad)
        self.excel_lbl = ttk.Label(f1, text="No file selected", style="Muted.TLabel")
        self.excel_lbl.grid(row=0, column=0, sticky="w", padx=8, pady=6)
        ttk.Button(f1, text="Upload Excel…", command=self._pick_excel).grid(row=0, column=1, padx=8)
        ttk.Label(f1, text="Sheet:").grid(row=1, column=0, sticky="e", padx=8)
        self.sheet_box = ttk.Combobox(f1, textvariable=self.sheet_var, state="disabled", width=24)
        self.sheet_box.grid(row=1, column=1, sticky="w", padx=8, pady=(0, 6))
        self.sheet_box.bind("<<ComboboxSelected>>", lambda e: self._load_excel(self.excel_path, self.sheet_var.get()))
        f1.columnconfigure(0, weight=1)

        # 2) Template
        f2 = ttk.LabelFrame(self, text="2.  Template file (.docx)")
        f2.pack(fill="x", **pad)
        self.tpl_lbl = ttk.Label(f2, text="No file selected", style="Muted.TLabel")
        self.tpl_lbl.grid(row=0, column=0, sticky="w", padx=8, pady=6)
        ttk.Button(f2, text="Upload Template…", command=self._pick_template).grid(row=0, column=1, padx=8)
        f2.columnconfigure(0, weight=1)

        # 3) + 4) side by side
        row = ttk.Frame(self)
        row.pack(fill="x", **pad)
        row.columnconfigure((0, 1), weight=1, uniform="opt")
        f3 = ttk.LabelFrame(row, text="3.  Output type")
        f3.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
        ttk.Radiobutton(f3, text="Word document (.docx)", variable=self.out_type, value="docx").pack(anchor="w", padx=12, pady=(8, 2))
        ttk.Radiobutton(f3, text="PDF (.pdf)", variable=self.out_type, value="pdf").pack(anchor="w", padx=12, pady=(2, 8))
        f4 = ttk.LabelFrame(row, text="4.  Generate type")
        f4.grid(row=0, column=1, sticky="nsew", padx=(6, 0))
        ttk.Radiobutton(f4, text="Single document (all records)", variable=self.out_mode,
                        value="single").pack(anchor="w", padx=12, pady=(8, 2))
        ttk.Radiobutton(f4, text="Separate document per record", variable=self.out_mode,
                        value="separate").pack(anchor="w", padx=12, pady=(2, 8))

        # output folder
        f5 = ttk.LabelFrame(self, text="Save to folder")
        f5.pack(fill="x", **pad)
        ttk.Entry(f5, textvariable=self.out_dir).grid(row=0, column=0, sticky="ew", padx=8, pady=6)
        ttk.Button(f5, text="Browse…", command=self._pick_out_dir).grid(row=0, column=1, padx=8)
        f5.columnconfigure(0, weight=1)

        # ---- action buttons: Load + Close ----
        btns = ttk.Frame(self)
        btns.pack(pady=(10, 4))
        self.next_btn = ttk.Button(btns, text="Load Template & Choose Fields  ▶", style="Accent.TButton",
                                   command=self.open_mapping, state="disabled")
        self.next_btn.pack(side="left", padx=6)
        ttk.Button(btns, text="Close", command=self.destroy).pack(side="left", padx=6, ipady=4)
        self.info = tk.StringVar(value="Upload both files to continue.")
        ttk.Label(self, textvariable=self.info, style="Muted.TLabel", anchor="center",
                  justify="center").pack(fill="x")

    # ---------------- file pickers ----------------
    def _pick_excel(self):
        p = filedialog.askopenfilename(title="Choose Excel data file",
                                       filetypes=[("Excel workbook", "*.xlsx *.xlsm"), ("All files", "*.*")])
        if p:
            self._load_excel(p)

    def _load_excel(self, path, sheet=None):
        self.config(cursor="watch"); self.update_idletasks()
        try:
            sheets = engine.list_sheets(path)
            sheet = sheet or sheets[0]
            df = engine.load_excel(path, sheet)
        except Exception as exc:
            self.config(cursor="")
            return messagebox.showerror("Cannot read Excel file", str(exc))
        self.config(cursor="")
        self.excel_path, self.df = path, df
        self.excel_lbl.config(text=f"{Path(path).name}   ({len(df)} rows, {len(df.columns)} columns)", style="Ok.TLabel")
        self.sheet_box.config(values=sheets, state="readonly" if len(sheets) > 1 else "disabled")
        self.sheet_var.set(sheet)
        # keep only mappings whose column still exists
        self.mappings = {k: (v if v in df.columns else "") for k, v in self.mappings.items()}
        if not self.out_dir.get():
            self.out_dir.set(str(Path(path).parent / "Generated"))
        self._update_ready()

    def _pick_template(self):
        p = filedialog.askopenfilename(title="Choose Word template",
                                       filetypes=[("Word document", "*.docx"), ("All files", "*.*")])
        if not p:
            return
        self.config(cursor="watch"); self.update_idletasks()
        try:
            lines = engine.template_preview(p)
        except Exception as exc:
            self.config(cursor="")
            return messagebox.showerror("Cannot read template",
                                        f"{exc}\n\nOnly .docx files are supported (save .doc files as .docx).")
        self.config(cursor="")
        self.template_path, self.lines = p, lines
        self.mappings = {}
        self.tpl_lbl.config(text=Path(p).name, style="Ok.TLabel")
        self._update_ready()

    def _pick_out_dir(self):
        d = filedialog.askdirectory(title="Choose output folder")
        if d:
            self.out_dir.set(d)

    def _update_ready(self):
        """Only enables the Load button - the popup never opens by itself."""
        ready = self.df is not None and bool(self.template_path)
        self.next_btn.config(state="normal" if ready else "disabled")
        self.info.set("Both files are ready. Check the options above, then click “Load Template & Choose Fields”."
                      if ready else "Upload both files to continue.")

    def open_mapping(self):
        if self.df is None or not self.template_path:
            return
        dlg = MappingDialog(self)
        self.wait_window(dlg)


if __name__ == "__main__":
    App().mainloop()
