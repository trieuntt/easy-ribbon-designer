"""
Lean read-only VBA code surface: 1-pass VBA syntax highlighter (`SyntaxHighlighter`),
synchronized line-number gutter (`LineNumberGutter`), and grid builder
(`build_code_editor_surface`) shared by the VBA Macros workspace pane and Callback Stub dialog.
"""

from bisect import bisect_right
import re
import tkinter as tk
from tkinter import font as tkfont, ttk

from ..config import (
    C_BORDER,
    C_EDITOR_BG,
    C_GUTTER_ACTIVE_BG,
    C_GUTTER_ACTIVE_FG,
    C_GUTTER_BG,
    C_GUTTER_FG,
    C_SEL_BG,
    C_SEL_FG,
    C_TEXT_PRIMARY,
    C_VBA_COMMENT,
    C_VBA_KEYWORD,
    C_VBA_NUMBER,
    C_VBA_PROC,
    C_VBA_STRING,
    C_VBA_TYPE,
    FONT_CODE,
)

_VBA_TOKEN_RE = re.compile(
    r"(?P<COMMENT>'[^\n]*)"
    r"|(?P<REM_LINE>(?:^|:)\s*(?P<REM_BODY>\bRem\b[^\n]*))"
    r'|(?P<STRING>"(?:""|[^"\n])*"?)'
    r"|(?P<PROC_DECL>(?P<PROC_KW>\b(?:Sub|Function|Property\s+(?:Get|Let|Set))\s+)"
    r"(?P<PROC_NAME>[A-Za-z_][A-Za-z0-9_]*))"
    r"|(?P<KEYWORD>\b(?:Option|Explicit|Public|Private|Friend|Global|Static|Const|Declare|"
    r"PtrSafe|Lib|Alias|Sub|Function|Property|Get|Let|Set|End|Exit|Dim|ReDim|Preserve|"
    r"Erase|As|New|ByVal|ByRef|Optional|ParamArray|If|Then|Else|ElseIf|Select|Case|For|"
    r"To|Step|Each|In|Next|Do|While|Wend|Until|Loop|With|Call|Return|GoTo|GoSub|On|"
    r"Error|Resume|Type|Enum|And|Or|Xor|Not|Eqv|Imp|Mod|Is|Like|True|False|Nothing|"
    r"Empty|Null|Me|MsgBox|Debug)\b)"
    r"|(?P<TYPE>\b(?:IRibbonControl|IRibbonUI|String|Integer|Long|LongPtr|LongLong|Double|"
    r"Single|Boolean|Variant|Object|Byte|Currency|Date|Decimal|Collection|Workbook|"
    r"Worksheet|Range|Document|Presentation|Slide|vbInformation|vbCritical|vbExclamation|"
    r"vbYesNo|vbOKOnly|vbOKCancel|vbYes|vbNo|vbNullString)\b)"
    r"|(?P<NUMBER>&H[0-9A-Fa-f]+&?|\b\d+(?:\.\d+)?\b)",
    re.IGNORECASE | re.MULTILINE,
)

_VBA_TAGS = (
    "vba_comment",
    "vba_string",
    "vba_keyword",
    "vba_type",
    "vba_proc",
    "vba_number",
)

_RE_ASTRAL = re.compile("[\U00010000-\U0010ffff]")
_EDITOR_SPACING_ABOVE = 1
_EDITOR_SPACING_BELOW = 2


class _OffsetIndexMapper:
    """Fast O(log L) mapping from character offsets in normalized text to Tk `line.col`."""

    def __init__(self, text: str):
        line_starts = [0]
        pos = text.find("\n")
        while pos != -1:
            line_starts.append(pos + 1)
            pos = text.find("\n", pos + 1)
        self.line_starts = line_starts
        self.astral_offsets = [m.start() for m in _RE_ASTRAL.finditer(text)]

    def to_tk(self, offset: int) -> str:
        line_idx = bisect_right(self.line_starts, offset) - 1
        line_start = self.line_starts[line_idx]
        col = offset - line_start
        if self.astral_offsets:
            col += bisect_right(self.astral_offsets, offset - 1) - bisect_right(
                self.astral_offsets, line_start - 1
            )
        return f"{line_idx + 1}.{col}"


class SyntaxHighlighter:
    """Zero-dependency, single-pass regex tokenizer for VBA inside `tk.Text`."""

    def __init__(self, text_widget: tk.Text, language: str = "vba", font_family: str = "Consolas"):
        self.text_widget = text_widget
        self.language = "vba"
        self.font_family = font_family
        self._configure_tags()

    def _configure_tags(self) -> None:
        tw = self.text_widget
        tw.tag_configure("vba_keyword", foreground=C_VBA_KEYWORD, font=(self.font_family, 10, "bold"))
        tw.tag_configure("vba_type", foreground=C_VBA_TYPE)
        tw.tag_configure("vba_proc", foreground=C_VBA_PROC, font=(self.font_family, 10, "bold"))
        tw.tag_configure("vba_string", foreground=C_VBA_STRING)
        tw.tag_configure("vba_comment", foreground=C_VBA_COMMENT, font=(self.font_family, 10, "italic"))
        tw.tag_configure("vba_number", foreground=C_VBA_NUMBER)

    def _ensure_tag_priority(self) -> None:
        tw = self.text_widget
        for tag in _VBA_TAGS:
            tw.tag_raise(tag, "sel")

    def highlight(self) -> None:
        tw = self.text_widget
        for tag in _VBA_TAGS:
            tw.tag_remove(tag, "1.0", tk.END)

        content = tw.get("1.0", "end-1c")
        if not content:
            return

        mapper = _OffsetIndexMapper(content)
        ranges: dict[str, list[str]] = {tag: [] for tag in _VBA_TAGS}

        for match in _VBA_TOKEN_RE.finditer(content):
            kind = match.lastgroup
            if kind == "COMMENT":
                ranges["vba_comment"].extend((mapper.to_tk(match.start()), mapper.to_tk(match.end())))
            elif kind == "REM_LINE":
                r_s, r_e = match.span("REM_BODY")
                ranges["vba_comment"].extend((mapper.to_tk(r_s), mapper.to_tk(r_e)))
            elif kind == "STRING":
                ranges["vba_string"].extend((mapper.to_tk(match.start()), mapper.to_tk(match.end())))
            elif kind == "PROC_DECL":
                k_s, k_e = match.span("PROC_KW")
                n_s, n_e = match.span("PROC_NAME")
                ranges["vba_keyword"].extend((mapper.to_tk(k_s), mapper.to_tk(k_e)))
                ranges["vba_proc"].extend((mapper.to_tk(n_s), mapper.to_tk(n_e)))
            elif kind == "KEYWORD":
                ranges["vba_keyword"].extend((mapper.to_tk(match.start()), mapper.to_tk(match.end())))
            elif kind == "TYPE":
                ranges["vba_type"].extend((mapper.to_tk(match.start()), mapper.to_tk(match.end())))
            elif kind == "NUMBER":
                ranges["vba_number"].extend((mapper.to_tk(match.start()), mapper.to_tk(match.end())))

        for tag, pairs in ranges.items():
            if pairs:
                tw.tag_add(tag, *pairs)
        self._ensure_tag_priority()


class LineNumberGutter(tk.Canvas):
    """Lightweight synchronized line-number gutter attached to a `tk.Text` widget."""

    def __init__(
        self,
        master,
        text_widget: tk.Text,
        yscroll_target=None,
        font=("Consolas", 10),
        bg: str = C_GUTTER_BG,
        fg: str = C_GUTTER_FG,
        active_bg: str = C_GUTTER_ACTIVE_BG,
        active_fg: str = C_GUTTER_ACTIVE_FG,
        border_color: str = C_BORDER,
    ):
        super().__init__(
            master,
            width=42,
            bg=bg,
            bd=0,
            highlightthickness=0,
            takefocus=0,
        )
        self.text_widget = text_widget
        self._yscroll_target = yscroll_target
        self.font = font
        self.fg = fg
        self.active_bg = active_bg
        self.active_fg = active_fg
        self.border_color = border_color
        self._redraw_job: str | None = None
        self._current_width: int = 42
        self._drag_anchor_line: int | None = None
        self._last_text_height: int = 0

        try:
            self._char_width = max(6, tkfont.Font(text_widget, font=font).measure("0"))
        except tk.TclError:
            self._char_width = 7
        self._active_font = (font[0], font[1])

        for seq in (
            "<KeyPress>",
            "<KeyRelease>",
            "<Button-1>",
            "<ButtonRelease-1>",
            "<FocusIn>",
            "<MouseWheel>",
        ):
            self.text_widget.bind(seq, lambda _e: self.schedule_redraw(), add="+")
        self.text_widget.bind("<Configure>", self._on_text_configure, add="+")

        self.bind("<Configure>", self._on_self_configure)
        self.bind("<Button-1>", self._on_press)
        self.bind("<B1-Motion>", self._on_drag)
        self.bind("<ButtonRelease-1>", lambda _e: setattr(self, "_drag_anchor_line", None))
        self.bind("<MouseWheel>", self._on_mousewheel)
        self.bind("<Destroy>", self._on_destroy)

    def _on_text_configure(self, event) -> None:
        if event.height != self._last_text_height or str(self.text_widget.cget("wrap")) != "none":
            self._last_text_height = event.height
            self.schedule_redraw()

    def _on_self_configure(self, event) -> None:
        if event.height != self._last_text_height:
            self.schedule_redraw()

    def _on_destroy(self, _event=None) -> None:
        if self._redraw_job is not None:
            try:
                self.after_cancel(self._redraw_job)
            except tk.TclError:
                pass
            self._redraw_job = None

    def on_text_yscroll(self, first: str, last: str) -> None:
        if self._yscroll_target is not None:
            self._yscroll_target.set(first, last)
        self.schedule_redraw()

    def schedule_redraw(self) -> None:
        if self._redraw_job is not None:
            return
        try:
            self._redraw_job = self.after_idle(self.redraw)
        except tk.TclError:
            self._redraw_job = None

    def redraw(self) -> None:
        self._redraw_job = None
        try:
            if not self.winfo_exists() or not self.text_widget.winfo_exists():
                return
        except tk.TclError:
            return

        self.delete("all")

        total_lines = max(1, int(str(self.text_widget.index("end-1c")).split(".")[0]))
        digits = max(3, len(str(total_lines)))
        target_width = max(40, digits * self._char_width + 16)
        if target_width != self._current_width:
            self._current_width = target_width
            self.configure(width=target_width)

        canvas_h = max(self.winfo_height(), 1)
        active_line = int(str(self.text_widget.index("insert")).split(".")[0])

        try:
            first_visible = int(str(self.text_widget.index("@0,0")).split(".")[0])
        except tk.TclError:
            first_visible = 1

        line_num = max(1, first_visible)
        while line_num <= total_lines:
            dline = self.text_widget.dlineinfo(f"{line_num}.0")
            if dline is None:
                break
            y_top = dline[1]
            line_h = dline[3]
            if y_top > canvas_h:
                break

            is_active = line_num == active_line
            if is_active:
                self.create_rectangle(
                    0, y_top, target_width - 1, y_top + line_h, fill=self.active_bg, outline=""
                )

            self.create_text(
                target_width - 8,
                y_top + (line_h // 2),
                anchor="e",
                text=str(line_num),
                fill=self.active_fg if is_active else self.fg,
                font=self._active_font if is_active else self.font,
            )
            line_num += 1

        self.create_line(target_width - 1, 0, target_width - 1, canvas_h, fill=self.border_color)

    def _on_press(self, event) -> None:
        line_num = self._line_from_y(event.y)
        self._drag_anchor_line = line_num
        self._select_lines(line_num, line_num)

    def _on_drag(self, event) -> None:
        if self._drag_anchor_line is None:
            return
        line_num = self._line_from_y(max(0, event.y))
        self._select_lines(self._drag_anchor_line, line_num)

    def _on_mousewheel(self, event) -> None:
        delta_units = int(-1 * (event.delta / 120)) if event.delta else 0
        if delta_units:
            self.text_widget.yview_scroll(delta_units, "units")
            self.schedule_redraw()

    def _line_from_y(self, y: int) -> int:
        idx = self.text_widget.index(f"@0,{max(0, y)}")
        return int(str(idx).split(".")[0])

    def _select_lines(self, start_line: int, end_line: int) -> None:
        lo, hi = sorted((start_line, end_line))
        self.text_widget.tag_remove("sel", "1.0", tk.END)
        self.text_widget.tag_add("sel", f"{lo}.0", f"{hi}.end + 1c")
        if str(self.text_widget.cget("state")) != "disabled":
            self.text_widget.mark_set("insert", f"{hi}.0")
        self.text_widget.focus_set()
        self.schedule_redraw()


def build_code_editor_surface(
    container: tk.Frame,
    language: str = "vba",
    *,
    undo: bool = False,
    readonly: bool = False,
    height: int | None = None,
) -> tuple[tk.Text, LineNumberGutter, SyntaxHighlighter]:
    """Build a synchronized `LineNumberGutter` + `tk.Text` + Scrollbars + VBA `SyntaxHighlighter` grid."""
    text_opts: dict = {
        "font": FONT_CODE,
        "bg": C_EDITOR_BG,
        "fg": C_TEXT_PRIMARY,
        "insertbackground": C_TEXT_PRIMARY,
        "selectbackground": C_SEL_BG,
        "selectforeground": C_SEL_FG,
        "relief": "flat",
        "bd": 0,
        "highlightthickness": 0,
        "wrap": "none",
        "undo": undo,
        "spacing1": _EDITOR_SPACING_ABOVE,
        "spacing3": _EDITOR_SPACING_BELOW,
    }
    if height is not None:
        text_opts["height"] = height
    if readonly:
        text_opts["state"] = "disabled"

    text_widget = tk.Text(container, **text_opts)
    sb_y = ttk.Scrollbar(
        container, orient="vertical", command=text_widget.yview, style="Vertical.TScrollbar"
    )
    sb_x = ttk.Scrollbar(
        container, orient="horizontal", command=text_widget.xview, style="Horizontal.TScrollbar"
    )

    gutter = LineNumberGutter(container, text_widget=text_widget, yscroll_target=sb_y)
    text_widget.configure(yscrollcommand=gutter.on_text_yscroll, xscrollcommand=sb_x.set)

    gutter.grid(row=0, column=0, sticky="ns")
    text_widget.grid(row=0, column=1, sticky="nsew")
    sb_y.grid(row=0, column=2, sticky="ns")
    sb_x.grid(row=1, column=1, sticky="ew")

    container.columnconfigure(1, weight=1)
    container.rowconfigure(0, weight=1)

    highlighter = SyntaxHighlighter(text_widget, language=language)
    return text_widget, gutter, highlighter
