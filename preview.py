"""
preview.py - the two template viewers used inside the popup.

PagePreview : shows the template exactly as it looks in Word (rendered pages),
              you select text directly on the page.
TextPreview : plain-text fallback, used only if the page rendering is not possible.

Both offer the same small interface:
    get_selection() -> str      clear_selection()      set_highlights({text: column})
"""
import sys
import tkinter as tk
from tkinter import ttk
from typing import Callable, Dict, List, Optional


class PagePreview(ttk.Frame):
    PAD = 14

    def __init__(self, parent, on_select: Callable[[str], None]):
        super().__init__(parent)
        self.on_select = on_select
        self.zoom = 1.25
        self.doc = None
        self.lines: List[dict] = []
        self._images: list = []
        self._anchor: Optional[tuple] = None
        self._sel: Optional[tuple] = None          # (line_idx, i, j)
        self._mappings: Dict[str, str] = {}

        bar = ttk.Frame(self)
        bar.pack(fill="x")
        ttk.Button(bar, text="−", width=3, command=lambda: self._set_zoom(self.zoom / 1.2)).pack(side="left")
        ttk.Button(bar, text="+", width=3, command=lambda: self._set_zoom(self.zoom * 1.2)).pack(side="left", padx=2)
        ttk.Button(bar, text="Fit width", command=self.fit_width).pack(side="left", padx=2)
        self.zoom_lbl = ttk.Label(bar, text="")
        self.zoom_lbl.pack(side="left", padx=6)
        ttk.Label(bar, text="Drag to select text  •  double-click = one word",
                  foreground="#64748b").pack(side="right", padx=6)

        wrap = ttk.Frame(self)
        wrap.pack(fill="both", expand=True)
        self.canvas = tk.Canvas(wrap, background="#9aa3af", highlightthickness=0, cursor="xterm")
        vs = ttk.Scrollbar(wrap, orient="vertical", command=self.canvas.yview)
        hs = ttk.Scrollbar(wrap, orient="horizontal", command=self.canvas.xview)
        self.canvas.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
        vs.pack(side="right", fill="y")
        hs.pack(side="bottom", fill="x")
        self.canvas.pack(fill="both", expand=True)

        self.canvas.bind("<ButtonPress-1>", self._press)
        self.canvas.bind("<B1-Motion>", self._drag)
        self.canvas.bind("<ButtonRelease-1>", self._release)
        self.canvas.bind("<Double-Button-1>", self._double)
        self.canvas.bind("<MouseWheel>", self._wheel)                     # Windows / macOS
        self.canvas.bind("<Button-4>", lambda e: self.canvas.yview_scroll(-3, "units"))   # Linux
        self.canvas.bind("<Button-5>", lambda e: self.canvas.yview_scroll(3, "units"))
        self.canvas.bind("<Shift-MouseWheel>", lambda e: self.canvas.xview_scroll(-1 if e.delta > 0 else 1, "units"))

    # ------------------------------------------------------------ loading
    def load(self, pdf_path: str):
        import pymupdf
        self.doc = pymupdf.open(pdf_path)
        self.fit_width()

    def fit_width(self):
        """Zoom so the whole page width fits the visible area."""
        self.update_idletasks()
        w = self.canvas.winfo_width()
        if w > 150 and len(self.doc):
            self.zoom = max(0.5, min(3.0, (w - 2 * self.PAD - 6) / self.doc[0].rect.width))
        self._render()

    def _set_zoom(self, z: float):
        self.zoom = max(0.5, min(3.0, z))
        self._render()

    def _render(self):
        import pymupdf
        c = self.canvas
        c.delete("all")
        self._images, self.lines = [], []
        self._anchor = self._sel = None
        z, y, widest = self.zoom, self.PAD, 0
        for pno, page in enumerate(self.doc):
            pix = page.get_pixmap(matrix=pymupdf.Matrix(z, z), alpha=False)
            img = tk.PhotoImage(data=pix.tobytes("png"))
            self._images.append(img)
            x = self.PAD
            c.create_rectangle(x + 3, y + 3, x + pix.width + 3, y + pix.height + 3, fill="#6b7280", outline="")
            c.create_image(x, y, anchor="nw", image=img)
            for block in page.get_text("rawdict")["blocks"]:
                if block.get("type") != 0:
                    continue
                for ln in block["lines"]:
                    chars = [(ch["c"], tuple(v * z for v in ch["bbox"]))
                             for sp in ln["spans"] for ch in sp["chars"]]
                    if not chars:
                        continue
                    self.lines.append({
                        "ox": x, "oy": y, "chars": chars,
                        "text": "".join(ch for ch, _ in chars),
                        "y0": y + min(b[1] for _, b in chars), "y1": y + max(b[3] for _, b in chars),
                    })
            widest = max(widest, pix.width)
            y += pix.height + self.PAD
        c.configure(scrollregion=(0, 0, widest + 2 * self.PAD, y))
        self.zoom_lbl.config(text=f"{int(self.zoom * 100)}%  •  {len(self.doc)} page(s)")
        self.set_highlights(self._mappings)

    # ------------------------------------------------------------ geometry helpers
    def _cx(self, e):
        return self.canvas.canvasx(e.x), self.canvas.canvasy(e.y)

    def _line_at(self, cy: float) -> Optional[int]:
        best, best_d = None, 6.0
        for i, ln in enumerate(self.lines):
            d = 0 if ln["y0"] <= cy <= ln["y1"] else min(abs(cy - ln["y0"]), abs(cy - ln["y1"]))
            if d < best_d:
                best, best_d = i, d
        return best

    def _char_at(self, li: int, cx: float) -> int:
        ln = self.lines[li]
        ox = ln["ox"]
        for k, (_, b) in enumerate(ln["chars"]):
            if ox + b[0] <= cx <= ox + b[2]:
                return k
        return 0 if cx < ox + ln["chars"][0][1][0] else len(ln["chars"]) - 1

    # ------------------------------------------------------------ mouse
    def _press(self, e):
        cx, cy = self._cx(e)
        li = self._line_at(cy)
        self.clear_selection()
        if li is None:
            self._anchor = None
            return
        k = self._char_at(li, cx)
        self._anchor = (li, k)
        self._set_sel(li, k, k)

    def _drag(self, e):
        if not self._anchor:
            return
        cx, _ = self._cx(e)
        li, k0 = self._anchor
        k1 = self._char_at(li, cx)
        self._set_sel(li, min(k0, k1), max(k0, k1))

    def _release(self, e):
        self._anchor = None
        self._notify()

    def _double(self, e):
        cx, cy = self._cx(e)
        li = self._line_at(cy)
        if li is None:
            return
        text = self.lines[li]["text"]
        k = self._char_at(li, cx)
        i = j = k
        while i > 0 and not text[i - 1].isspace():
            i -= 1
        while j < len(text) - 1 and not text[j + 1].isspace():
            j += 1
        while j > i and text[j] in ".,;:":          # keep sentence punctuation out of the field
            j -= 1
        self._set_sel(li, i, j)
        self._notify()

    def _wheel(self, e):
        step = -1 if e.delta > 0 else 1
        self.canvas.yview_scroll(step * (1 if sys.platform == "darwin" else 3), "units")

    # ------------------------------------------------------------ selection
    def _set_sel(self, li, i, j):
        text = self.lines[li]["text"]
        while i < j and text[i].isspace():
            i += 1
        while j > i and text[j].isspace():
            j -= 1
        self._sel = (li, i, j)
        self.canvas.delete("sel")
        ln = self.lines[li]
        x0 = ln["ox"] + ln["chars"][i][1][0]
        x1 = ln["ox"] + ln["chars"][j][1][2]
        self.canvas.create_rectangle(x0, ln["y0"], x1, ln["y1"], fill="#3b82f6", stipple="gray25",
                                     outline="#1d4ed8", width=1, tags="sel")

    def _notify(self):
        self.on_select(self.get_selection())

    def get_selection(self) -> str:
        if not self._sel:
            return ""
        li, i, j = self._sel
        return self.lines[li]["text"][i:j + 1].strip()

    def clear_selection(self):
        self._sel = None
        self.canvas.delete("sel")
        self.on_select("")

    # ------------------------------------------------------------ highlights
    def set_highlights(self, mappings: Dict[str, str]):
        self._mappings = mappings
        self.canvas.delete("hl")
        keys = sorted((k for k in mappings if k), key=len, reverse=True)
        for ln in self.lines:
            taken = [False] * len(ln["text"])
            for key in keys:
                start = 0
                while True:
                    pos = ln["text"].find(key, start)
                    if pos < 0:
                        break
                    start = pos + len(key)
                    if any(taken[pos:pos + len(key)]):
                        continue
                    for t in range(pos, pos + len(key)):
                        taken[t] = True
                    b0, b1 = ln["chars"][pos][1], ln["chars"][pos + len(key) - 1][1]
                    color = "#16a34a" if mappings[key] else "#f59e0b"
                    self.canvas.create_rectangle(ln["ox"] + b0[0] - 1, ln["y0"] - 1, ln["ox"] + b1[2] + 1,
                                                 ln["y1"] + 1, outline=color, width=2, tags="hl")
        self.canvas.tag_raise("sel")


class TextPreview(ttk.Frame):
    """Plain-text fallback viewer."""

    def __init__(self, parent, lines: List[str], on_select: Callable[[str], None]):
        super().__init__(parent)
        self.on_select = on_select
        self.text = tk.Text(self, wrap="word", font=("Helvetica", 12), padx=12, pady=10, cursor="xterm",
                            background="white", foreground="#111827", highlightthickness=0,
                            exportselection=False, inactiveselectbackground="#3b82f6",
                            selectbackground="#3b82f6", selectforeground="white")
        sb = ttk.Scrollbar(self, command=self.text.yview)
        self.text.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.text.pack(fill="both", expand=True)
        self.text.tag_configure("mapped", background="#bbf7d0")
        self.text.tag_configure("pending", background="#fde68a")
        self.text.tag_configure("table", foreground="#475569")
        self.text.tag_raise("sel")
        for line in lines:
            self.text.insert("end", line + "\n", "table" if line.startswith(("│", "┌", "└")) else ())
        self.text.bind("<Key>", lambda e: None if (e.state & 4 and e.keysym.lower() in "ca") else "break")
        self.text.bind("<<Selection>>", lambda e: on_select(self.get_selection()))

    def get_selection(self) -> str:
        return self.text.get("sel.first", "sel.last").strip() if self.text.tag_ranges("sel") else ""

    def clear_selection(self):
        self.text.tag_remove("sel", "1.0", "end")

    def set_highlights(self, mappings: Dict[str, str]):
        for t in ("mapped", "pending"):
            self.text.tag_remove(t, "1.0", "end")
        for key, col in mappings.items():
            start = "1.0"
            while key:
                idx = self.text.search(key, start, stopindex="end", exact=True)
                if not idx:
                    break
                end = f"{idx}+{len(key)}c"
                self.text.tag_add("mapped" if col else "pending", idx, end)
                start = end
