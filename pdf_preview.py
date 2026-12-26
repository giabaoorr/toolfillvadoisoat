"""Khung xem trước PDF tổng: xếp dọc, lazy render, zoom, bôi đen & copy lớp chữ OCR."""

from __future__ import annotations

import tkinter as tk
from tkinter import ttk
import pymupdf

from pdf_page_convert import PageCountInfo, classify_page_size, count_pages_converted
from ui_scale import px

SEL_TAG = "textsel"
SEL_COLOR = "#1e66f5"
ZOOM_MIN = 0.25
ZOOM_MAX = 4.0
ZOOM_STEP = 1.2


class TextSelector:
    """Bôi đen & copy chữ từ lớp OCR của file PDF trên Canvas."""

    def __init__(self, preview: "PdfPreview") -> None:
        self.preview = preview
        self.canvas = preview.canvas
        self.words: dict[int, list[tuple[pymupdf.Rect, str, tuple[int, int]]]] = {}
        self.selection: tuple[int, int, int] | None = None
        self._anchor: tuple[int, int] | None = None
        self._menu_page: int | None = None

        self.canvas.bind("<ButtonPress-1>", self._on_press)
        self.canvas.bind("<B1-Motion>", self._on_drag)
        self.canvas.bind("<Double-Button-1>", self._on_double)
        self.canvas.bind("<Motion>", self._on_motion)
        self.canvas.bind("<Control-c>", lambda _e: self.copy())
        self.canvas.bind("<Control-C>", lambda _e: self.copy())
        self.canvas.bind("<Control-a>", lambda _e: self.select_page())
        self.canvas.bind("<Control-A>", lambda _e: self.select_page())
        self.canvas.bind("<Button-3>", self._on_right_click)

        self.menu = tk.Menu(self.canvas, tearoff=False)
        self.menu.add_command(label="Copy", accelerator="Ctrl+C", command=self.copy)
        self.menu.add_command(
            label="Chọn hết trang này",
            accelerator="Ctrl+A",
            command=lambda: self.select_page(self._menu_page),
        )

    def reset(self) -> None:
        self.words.clear()
        self.selection = None
        self._anchor = None
        self.canvas.delete(SEL_TAG)

    def page_words(self, index: int):
        if index in self.words:
            return self.words[index]
        if not self.preview.doc or index < 0 or index >= len(self.preview.doc):
            return []
        page = self.preview.doc[index]
        matrix = page.rotation_matrix if page.rotation else None
        items = []
        for x0, y0, x1, y1, text, block, line, _n in page.get_text("words"):
            rect = pymupdf.Rect(x0, y0, x1, y1)
            if matrix is not None:
                rect = rect * matrix
            items.append((rect, text, (block, line)))
        self.words[index] = items
        return items

    def selected_text(self) -> str:
        if not self.selection:
            return ""
        page, start, end = self.selection
        lo, hi = min(start, end), max(start, end)
        words = self.page_words(page)
        parts: list[str] = []
        prev_line = None
        for _rect, text, line in words[lo : hi + 1]:
            if prev_line is not None:
                parts.append("\n" if line != prev_line else " ")
            parts.append(text)
            prev_line = line
        return "".join(parts)

    def _hit_page(self, event):
        if not self.preview.layout or self.preview.scale <= 0:
            return None
        cx = self.canvas.canvasx(event.x)
        cy = self.canvas.canvasy(event.y)
        sc = self.preview.scale
        for i, (x, y, pw, ph) in enumerate(self.preview.layout):
            if x <= cx <= x + pw and y <= cy <= y + ph:
                return (i, (cx - x) / sc, (cy - y) / sc)
        return None

    def _page_point(self, index: int, event):
        x, y, _pw, _ph = self.preview.layout[index]
        sc = self.preview.scale
        return ((self.canvas.canvasx(event.x) - x) / sc, (self.canvas.canvasy(event.y) - y) / sc)

    def _word_at(self, index: int, px_: float, py_: float, nearest: bool = False) -> int | None:
        words = self.page_words(index)
        best = None
        best_score = float("inf")
        for i, (rect, _t, _l) in enumerate(words):
            if rect.x0 <= px_ <= rect.x1 and rect.y0 <= py_ <= rect.y1:
                return i
            if nearest:
                dx = max(rect.x0 - px_, 0.0, px_ - rect.x1)
                dy = max(rect.y0 - py_, 0.0, py_ - rect.y1)
                score = dy * 8.0 + dx
                if score < best_score:
                    best_score = score
                    best = i
        return best if nearest else None

    def _on_motion(self, event) -> None:
        hit = self._hit_page(event)
        over = False
        if hit is not None:
            over = self._word_at(*hit, nearest=False) is not None
        cursor = "xterm" if over else ""
        if self.canvas.cget("cursor") != cursor:
            self.canvas.configure(cursor=cursor)

    def _on_press(self, event) -> None:
        self.canvas.focus_set()
        hit = self._hit_page(event)
        if hit is None:
            self._anchor = None
            self.set_selection(None)
            return
        idx = self._word_at(*hit, nearest=True)
        if idx is None:
            self._anchor = None
            self.set_selection(None)
            return
        self._anchor = (hit[0], idx)
        self.set_selection(None)

    def _on_drag(self, event) -> None:
        if self._anchor is None:
            return
        page, start = self._anchor
        px_, py_ = self._page_point(page, event)
        end = self._word_at(page, px_, py_, nearest=True)
        if end is not None:
            self.set_selection((page, start, end))
        h = self.canvas.winfo_height()
        if event.y < 10:
            self.canvas.yview_scroll(-1, "units")
        elif event.y > h - 10:
            self.canvas.yview_scroll(1, "units")

    def _on_double(self, event) -> None:
        hit = self._hit_page(event)
        if hit is None:
            return
        idx = self._word_at(*hit, nearest=False)
        if idx is not None:
            self._anchor = (hit[0], idx)
            self.set_selection((hit[0], idx, idx))

    def _on_right_click(self, event) -> None:
        hit = self._hit_page(event)
        self._menu_page = hit[0] if hit is not None else self.preview.current_page()
        has_sel = self.selection is not None
        self.menu.entryconfigure(0, state="normal" if has_sel else "disabled")
        self.menu.entryconfigure(1, state="normal" if self.preview.doc else "disabled")
        self.menu.tk_popup(event.x_root, event.y_root)

    def select_page(self, page_index: int | None = None):
        if not self.preview.doc:
            return "break"
        idx = page_index if page_index is not None else self.preview.current_page()
        words = self.page_words(idx)
        if not words:
            self.preview.set_status(f"Trang {idx + 1} không có lớp chữ (chưa OCR).")
            return "break"
        self.set_selection((idx, 0, len(words) - 1))
        return "break"

    def copy(self):
        text = self.selected_text()
        if not text:
            return "break"
        self.canvas.clipboard_clear()
        self.canvas.clipboard_append(text)
        self.preview.set_status(f"Đã copy {len(text)} ký tự.")
        return "break"

    def set_selection(self, selection) -> None:
        self.selection = selection
        self.redraw()

    def redraw(self) -> None:
        self.canvas.delete(SEL_TAG)
        if not self.selection or not self.preview.layout:
            return
        page, start, end = self.selection
        if page >= len(self.preview.layout):
            return
        lo, hi = min(start, end), max(start, end)
        x, y, _pw, _ph = self.preview.layout[page]
        sc = self.preview.scale
        words = self.page_words(page)
        for rect, _t, _l in words[lo : hi + 1]:
            self.canvas.create_rectangle(
                x + rect.x0 * sc,
                y + rect.y0 * sc,
                x + rect.x1 * sc,
                y + rect.y1 * sc,
                fill=SEL_COLOR,
                outline="",
                stipple="gray50",
                tags=SEL_TAG,
            )


class PdfPreview(ttk.Frame):
    """Khung xem trước PDF với thanh zoom, thông tin quy đổi A3/A4/A5 và copy OCR."""

    def __init__(self, master) -> None:
        super().__init__(master)
        self.doc: pymupdf.Document | None = None
        self.page_sizes: list[tuple[float, float]] = []
        self.layout: list[tuple[float, float, float, float]] = []
        self.images: dict[int, tk.PhotoImage] = {}
        self.factor: float = 1.0
        self.scale: float = 1.0
        self._render_job = None
        self._resize_job = None
        self._last_width = 0
        self._status_job = None

        bar = ttk.Frame(self)
        bar.pack(fill="x", pady=(0, px(4)))

        ttk.Button(bar, text="−", width=3, command=lambda: self.zoom(1 / ZOOM_STEP)).pack(side="left")
        ttk.Button(bar, text="+", width=3, command=lambda: self.zoom(ZOOM_STEP)).pack(
            side="left", padx=(px(2), 0)
        )
        ttk.Button(bar, text="Vừa khung", command=self.fit).pack(side="left", padx=(px(4), 0))

        self.zoom_var = tk.StringVar(value="100%")
        ttk.Label(bar, textvariable=self.zoom_var, width=6).pack(side="left", padx=(px(6), 0))

        self.info_var = tk.StringVar(value="")
        ttk.Label(bar, textvariable=self.info_var).pack(side="left", padx=(px(8), 0))

        self.status_var = tk.StringVar(value="")
        ttk.Label(bar, textvariable=self.status_var, foreground="#2e7d32").pack(
            side="right", padx=(px(6), 0)
        )

        body = ttk.Frame(self)
        body.pack(fill="both", expand=True)
        body.rowconfigure(0, weight=1)
        body.columnconfigure(0, weight=1)

        self.canvas = tk.Canvas(
            body,
            background="#9a9a9a",
            highlightthickness=0,
            yscrollincrement=px(24),
            xscrollincrement=px(24),
        )
        self.vbar = ttk.Scrollbar(body, orient="vertical", command=self.canvas.yview)
        self.hbar = ttk.Scrollbar(body, orient="horizontal", command=self.canvas.xview)
        self.canvas.configure(
            yscrollcommand=self._on_yscroll,
            xscrollcommand=self.hbar.set,
        )
        self.canvas.grid(row=0, column=0, sticky="nsew")
        self.vbar.grid(row=0, column=1, sticky="ns")
        self.hbar.grid(row=1, column=0, sticky="ew")

        self.canvas.bind("<Configure>", self._on_configure)
        self.canvas.bind("<MouseWheel>", self._on_wheel)
        self.canvas.bind("<Shift-MouseWheel>", self._on_shift_wheel)
        self.canvas.bind("<Control-MouseWheel>", self._on_ctrl_wheel)

        self.selector = TextSelector(self)
        self.show_message("Chọn một hồ sơ ở danh sách bên trái để xem trước PDF tổng.")

    def open(self, path: str, page_info: PageCountInfo | None = None) -> None:
        self._close_doc()
        try:
            doc = pymupdf.open(path)
            if doc.needs_pass:
                doc.close()
                raise ValueError("file có mật khẩu")
        except Exception as exc:
            self.show_message(f"Không mở được file PDF:\n{path}\n\n{exc}")
            return

        self.doc = doc
        self.page_sizes = [(p.rect.width, p.rect.height) for p in doc]
        if page_info is None:
            try:
                page_info = count_pages_converted(path)
            except Exception:
                page_info = None
        if page_info is not None:
            self.info_var.set(page_info.breakdown_text())
        else:
            self.info_var.set(f"{doc.page_count} trang")

        self.factor = 1.0
        self.zoom_var.set("100%")
        self._relayout()
        self.canvas.yview_moveto(0)
        self.canvas.xview_moveto(0)

    def show_message(self, text: str) -> None:
        self._close_doc()
        self.info_var.set("")
        self.canvas.delete("all")
        self.canvas.configure(scrollregion=(0, 0, 0, 0))
        w = max(self.canvas.winfo_width() - px(40), px(200))
        self.canvas.create_text(
            px(20), px(20), text=text, anchor="nw", fill="white", width=w
        )

    def _close_doc(self) -> None:
        if self.doc is not None:
            try:
                self.doc.close()
            except Exception:
                pass
            self.doc = None
        self.page_sizes.clear()
        self.layout.clear()
        self.images.clear()
        self.selector.reset()

    def set_status(self, text: str) -> None:
        self.status_var.set(text)
        if self._status_job is not None:
            self.after_cancel(self._status_job)
        self._status_job = self.after(2500, lambda: self.status_var.set(""))

    def current_page(self) -> int:
        if not self.layout:
            return 0
        middle = self.canvas.canvasy(self.canvas.winfo_height() / 2)
        for i, (_x, y, _pw, ph) in enumerate(self.layout):
            if y <= middle <= y + ph:
                return i
        return 0

    def zoom(self, multiplier: float) -> None:
        if not self.doc:
            return
        self._set_factor(self.factor * multiplier)

    def fit(self) -> None:
        if not self.doc:
            return
        self._set_factor(1.0)

    def _set_factor(self, factor: float) -> None:
        y_frac = self.canvas.yview()[0]
        self.factor = max(ZOOM_MIN, min(ZOOM_MAX, factor))
        self.zoom_var.set(f"{int(round(self.factor * 100))}%")
        self._relayout()
        self.canvas.yview_moveto(y_frac)

    def _relayout(self) -> None:
        self.canvas.delete("all")
        self.images.clear()
        self.layout.clear()
        if not self.doc or not self.page_sizes:
            return

        margin = px(12)
        gap = px(10)
        canvas_w = max(self.canvas.winfo_width(), px(300))
        max_w = max(w for w, _h in self.page_sizes)
        base_scale = max(0.1, (canvas_w - 2 * margin) / max_w)
        self.scale = base_scale * self.factor

        total_w = max(canvas_w, int(max_w * self.scale) + 2 * margin)
        y = margin
        for idx, (w, h) in enumerate(self.page_sizes):
            pw = w * self.scale
            ph = h * self.scale
            x = max(margin, (total_w - pw) / 2)
            self.layout.append((x, y, pw, ph))
            self.canvas.create_rectangle(x, y, x + pw, y + ph, fill="white", outline="#666666")
            kind, _u = classify_page_size(w, h)
            self.canvas.create_text(
                x + px(6),
                y + px(4),
                text=f"Trang {idx + 1} ({kind})",
                anchor="nw",
                fill="#888888",
            )
            y += ph + gap

        self.canvas.configure(scrollregion=(0, 0, total_w, y + margin))
        self.selector.redraw()
        self._schedule_render()

    def _schedule_render(self) -> None:
        if self._render_job is not None:
            self.after_cancel(self._render_job)
        self._render_job = self.after_idle(self._render_visible)

    def _render_visible(self) -> None:
        self._render_job = None
        if not self.doc or not self.layout:
            return
        top = self.canvas.canvasy(0) - px(200)
        bottom = self.canvas.canvasy(self.canvas.winfo_height()) + px(200)
        matrix = pymupdf.Matrix(self.scale, self.scale)
        for i, (x, y, _pw, ph) in enumerate(self.layout):
            if y + ph < top or y > bottom:
                continue
            if i in self.images:
                continue
            pix = self.doc[i].get_pixmap(matrix=matrix, alpha=False)
            img = tk.PhotoImage(data=pix.tobytes("ppm"))
            self.images[i] = img
            self.canvas.create_image(x, y, image=img, anchor="nw")
        self.canvas.tag_raise(SEL_TAG)

    def _on_yscroll(self, first, last) -> None:
        self.vbar.set(first, last)
        self._schedule_render()

    def _on_configure(self, event) -> None:
        if event.width == self._last_width:
            self._schedule_render()
            return
        self._last_width = event.width
        if not self.doc:
            return
        if self._resize_job is not None:
            self.after_cancel(self._resize_job)
        self._resize_job = self.after(120, self._on_resized)

    def _on_resized(self) -> None:
        self._resize_job = None
        if not self.doc:
            return
        y_frac = self.canvas.yview()[0]
        self._relayout()
        self.canvas.yview_moveto(y_frac)

    def _on_wheel(self, event) -> None:
        self.canvas.yview_scroll(-1 * int(event.delta / 120) * 3, "units")

    def _on_shift_wheel(self, event) -> None:
        self.canvas.xview_scroll(-1 * int(event.delta / 120) * 3, "units")

    def _on_ctrl_wheel(self, event):
        self.zoom(ZOOM_STEP if event.delta > 0 else 1 / ZOOM_STEP)
        return "break"
