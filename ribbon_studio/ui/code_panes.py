"""
Code editor components: 1-pass XML/VBA syntax highlighter, interactive line-number
gutter (`LineNumberGutter`), the XML editor pane (`XmlEditorPane`) and the shared editor surface
(`build_code_editor_surface`, also used by the Macro Manager).
"""

from bisect import bisect_right
import re
import tkinter as tk
from tkinter import font as tkfont, ttk

from ..config import (
    C_ACCENT,
    C_BG_CARD,
    C_BORDER,
    C_BORDER_FOCUS,
    C_CODE_FOCUS_BG,
    C_DANGER,
    C_EDITOR_BG,
    C_ERROR_BG,
    C_GUTTER_ACTIVE_BG,
    C_GUTTER_ACTIVE_FG,
    C_GUTTER_BG,
    C_GUTTER_FG,
    C_SEARCH_ACTIVE_BG,
    C_SEARCH_MATCH_BG,
    C_SEL_BG,
    C_SEL_FG,
    C_TEXT_MUTED,
    C_TEXT_PRIMARY,
    C_TEXT_SECONDARY,
    C_VBA_COMMENT,
    C_VBA_KEYWORD,
    C_VBA_NUMBER,
    C_VBA_PROC,
    C_VBA_STRING,
    C_VBA_TYPE,
    C_XML_ATTR,
    C_XML_BRACKET,
    C_XML_COMMENT,
    C_XML_STRING,
    C_XML_TAG,
    FONT_CODE,
    FONT_CODE_SM,
    FONT_UI_BODY,
    FONT_UI_TREE,
)
from ..models.ribbon_node import RibbonNode
from .icons import UIIconVault
from .widgets import SmartHoverTooltip, bind_flat_entry_box, create_studio_button

_XML_TOKEN_RE = re.compile(
    r"(?P<COMMENT><!--[\s\S]*?-->)"
    r"|(?P<STRING>\"[^\"\n]*\"|'[^'\n]*')"
    r"|(?P<TAG_PAIR>(?P<TAG_BRACKET></?|</\?|<\?)(?P<TAG_NAME>[A-Za-z_][A-Za-z0-9_:.-]*))"
    r"|(?P<BRACKET>[/?]?>)"
    r"|(?P<ATTR>[A-Za-z_][A-Za-z0-9_:.-]*(?=\s*=))"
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

_XML_TAGS = ("xml_tag", "xml_attr", "xml_string", "xml_comment", "xml_bracket")
_VBA_TAGS = (
    "vba_comment",
    "vba_string",
    "vba_keyword",
    "vba_type",
    "vba_proc",
    "vba_number",
)


_RE_ASTRAL = re.compile("[\U00010000-\U0010ffff]")
_EDITOR_SPACING_ABOVE = 1  # px added above each line in the XML / VBA editors
_EDITOR_SPACING_BELOW = 2  # px added below each line
_RE_NON_TREE_XML = re.compile(
    r"<!--.*?-->"
    r"|<(commands|qat|contextualTabs|backstage)\b[^>]*?/>"
    r"|<(commands|qat|contextualTabs|backstage)\b[^>]*>.*?</\2>",
    re.DOTALL,
)


class _OffsetIndexMapper:
    """Fast O(log L) mapping from character offsets in normalized text to Tk `line.col`."""

    def __init__(self, text: str):
        line_starts = [0]
        pos = text.find("\n")
        while pos != -1:
            line_starts.append(pos + 1)
            pos = text.find("\n", pos + 1)
        self.line_starts = line_starts
        # Tk 8.6 counts characters outside the BMP (e.g. emoji) as 2 columns (UTF-16).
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
    """Zero-dependency, single-pass regex tokenizer for XML & VBA inside `tk.Text`."""

    def __init__(self, text_widget: tk.Text, language: str = "xml", font_family: str = "Consolas"):
        self.text_widget = text_widget
        self.language = language.lower()
        self.font_family = font_family
        self._configure_tags()

        self.text_widget.bind("<KeyRelease>", lambda _e: self.highlight(), add="+")
        self.text_widget.bind("<<Paste>>", lambda _e: self.text_widget.after(1, self.highlight), add="+")

    def _configure_tags(self) -> None:
        tw = self.text_widget
        if self.language == "xml":
            tw.tag_configure("xml_tag", foreground=C_XML_TAG)
            tw.tag_configure("xml_attr", foreground=C_XML_ATTR)
            tw.tag_configure("xml_string", foreground=C_XML_STRING)
            tw.tag_configure("xml_comment", foreground=C_XML_COMMENT, font=(self.font_family, 10, "italic"))
            tw.tag_configure("xml_bracket", foreground=C_XML_BRACKET)
        else:
            tw.tag_configure("vba_keyword", foreground=C_VBA_KEYWORD, font=(self.font_family, 10, "bold"))
            tw.tag_configure("vba_type", foreground=C_VBA_TYPE)
            tw.tag_configure("vba_proc", foreground=C_VBA_PROC, font=(self.font_family, 10, "bold"))
            tw.tag_configure("vba_string", foreground=C_VBA_STRING)
            tw.tag_configure("vba_comment", foreground=C_VBA_COMMENT, font=(self.font_family, 10, "italic"))
            tw.tag_configure("vba_number", foreground=C_VBA_NUMBER)

    def _active_tags(self) -> tuple[str, ...]:
        return _XML_TAGS if self.language == "xml" else _VBA_TAGS

    def _ensure_tag_priority(self) -> None:
        tw = self.text_widget
        if "xml_active_node" in tw.tag_names():
            tw.tag_lower("xml_active_node")
            tw.tag_raise("sel", "xml_active_node")
        if "xml_error_line" in tw.tag_names():
            tw.tag_lower("xml_error_line")
            tw.tag_raise("sel", "xml_error_line")
        if "xml_search_match" in tw.tag_names():
            tw.tag_raise("xml_search_match", "xml_active_node")
        if "xml_search_current" in tw.tag_names():
            tw.tag_raise("xml_search_current", "xml_search_match")
        for tag in self._active_tags():
            tw.tag_raise(tag, "sel")

    def highlight(self) -> None:
        tw = self.text_widget
        tags = self._active_tags()
        for tag in tags:
            tw.tag_remove(tag, "1.0", tk.END)

        content = tw.get("1.0", "end-1c")
        if not content:
            return

        mapper = _OffsetIndexMapper(content)
        ranges: dict[str, list[str]] = {tag: [] for tag in tags}

        if self.language == "xml":
            for match in _XML_TOKEN_RE.finditer(content):
                kind = match.lastgroup
                if kind == "COMMENT":
                    ranges["xml_comment"].extend((mapper.to_tk(match.start()), mapper.to_tk(match.end())))
                elif kind == "STRING":
                    ranges["xml_string"].extend((mapper.to_tk(match.start()), mapper.to_tk(match.end())))
                elif kind == "TAG_PAIR":
                    b_s, b_e = match.span("TAG_BRACKET")
                    t_s, t_e = match.span("TAG_NAME")
                    ranges["xml_bracket"].extend((mapper.to_tk(b_s), mapper.to_tk(b_e)))
                    ranges["xml_tag"].extend((mapper.to_tk(t_s), mapper.to_tk(t_e)))
                elif kind == "BRACKET":
                    ranges["xml_bracket"].extend((mapper.to_tk(match.start()), mapper.to_tk(match.end())))
                elif kind == "ATTR":
                    ranges["xml_attr"].extend((mapper.to_tk(match.start()), mapper.to_tk(match.end())))
        else:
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
        self.error_lines: dict[int, str] = {}

        try:
            self._char_width = max(6, tkfont.Font(text_widget, font=font).measure("0"))
        except Exception:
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
        self.bind("<Motion>", self._on_motion)
        self.bind("<Leave>", self._on_leave)
        self.bind("<MouseWheel>", self._on_mousewheel)
        self.bind("<Destroy>", self._on_destroy)
        self._error_tip = SmartHoverTooltip(self)
        self._tip_line: int | None = None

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

    def set_error_lines(self, error_lines: dict[int, str] | None) -> None:
        """Update 1-based line numbers with validation/syntax errors and redraw."""
        self.error_lines = dict(error_lines or {})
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
        except Exception:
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
            is_error = line_num in self.error_lines
            if is_error:
                self.create_rectangle(
                    0,
                    y_top,
                    target_width - 1,
                    y_top + line_h,
                    fill="#fecaca" if is_active else C_ERROR_BG,
                    outline="",
                )
                self.create_rectangle(
                    0, y_top, 3, y_top + line_h, fill=C_DANGER, outline=""
                )
            elif is_active:
                self.create_rectangle(
                    0, y_top, target_width - 1, y_top + line_h, fill=self.active_bg, outline=""
                )

            self.create_text(
                target_width - 8,
                y_top + (line_h // 2),
                anchor="e",
                text=str(line_num),
                fill=C_DANGER if is_error else (self.active_fg if is_active else self.fg),
                font=self._active_font if (is_active or is_error) else self.font,
            )
            line_num += 1

        self.create_line(target_width - 1, 0, target_width - 1, canvas_h, fill=self.border_color)

    def _on_motion(self, event) -> None:
        if not self.error_lines:
            if self._tip_line is not None:
                self._tip_line = None
                self._error_tip.hide()
            return
        line_num = self._line_from_y(event.y)
        msg = self.error_lines.get(line_num, "")
        if not msg:
            if self._tip_line is not None:
                self._tip_line = None
                self._error_tip.hide()
            return
        if self._tip_line != line_num:
            self._tip_line = line_num
            self._error_tip.schedule(f"Line {line_num}: {msg}", x=event.x_root, y=event.y_root, delay_ms=250)

    def _on_leave(self, _event=None) -> None:
        self._tip_line = None
        self._error_tip.hide()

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
    language: str,
    *,
    undo: bool = False,
    readonly: bool = False,
    height: int | None = None,
) -> tuple[tk.Text, LineNumberGutter, SyntaxHighlighter]:
    """Build a synchronized `LineNumberGutter` + `tk.Text` + Scrollbars + `SyntaxHighlighter` grid."""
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
        # Slightly roomier lines (+3px); the line-number gutter follows via dlineinfo().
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


class XmlEditorPane(tk.Frame):
    """XML Editor view with line numbers, WCAG syntax tags, Find/Replace, Go to Line, and active-node focus."""

    def __init__(self, master):
        super().__init__(master, bg=C_BG_CARD, highlightbackground=C_BORDER, highlightthickness=1)
        self._studio = None
        self.error_lines: dict[int, str] = {}
        self._search_matches: list[tuple[str, str]] = []
        self._search_index: int = -1
        self._find_bar_visible: bool = False
        self._find_mode: str = "find"
        self._build()

    def _build(self) -> None:
        self._build_find_bar()

        self.editor_container = tk.Frame(self, bg=C_BG_CARD, highlightthickness=0)
        self.editor_container.pack(fill="both", expand=True)

        self.txt_xml, self.line_gutter, self.highlighter = build_code_editor_surface(
            self.editor_container, language="xml", undo=True
        )
        self.txt_xml.tag_configure("xml_active_node", background=C_CODE_FOCUS_BG)
        self.txt_xml.tag_configure("xml_error_line", background=C_ERROR_BG)
        self.txt_xml.tag_configure("xml_search_match", background=C_SEARCH_MATCH_BG)
        self.txt_xml.tag_configure("xml_search_current", background=C_SEARCH_ACTIVE_BG)
        self.txt_xml.tag_lower("xml_active_node")
        self.txt_xml.tag_lower("xml_error_line")
        self.txt_xml.tag_raise("sel", "xml_active_node")
        self.txt_xml.tag_raise("sel", "xml_error_line")

        self.txt_xml.bind("<Button-3>", self._show_context_menu)
        self.txt_xml.bind("<Shift-F10>", self._show_context_menu_from_kbd)
        self.txt_xml.bind("<Menu>", self._show_context_menu_from_kbd)
        self.txt_xml.bind("<Control-f>", lambda _e: self.open_find_bar(replace=False) or "break")
        self.txt_xml.bind("<Control-F>", lambda _e: self.open_find_bar(replace=False) or "break")
        self.txt_xml.bind("<Control-h>", lambda _e: self.open_find_bar(replace=True) or "break")
        self.txt_xml.bind("<Control-H>", lambda _e: self.open_find_bar(replace=True) or "break")
        self.txt_xml.bind("<Control-g>", lambda _e: self.open_goto_bar() or "break")
        self.txt_xml.bind("<Control-G>", lambda _e: self.open_goto_bar() or "break")
        self.txt_xml.bind(
            "<Escape>",
            lambda _e: (self.close_find_bar() or "break") if self._find_bar_visible else None,
        )

    def _build_find_bar(self) -> None:
        self.find_bar = tk.Frame(
            self,
            bg=C_GUTTER_BG,
            highlightbackground=C_BORDER,
            highlightthickness=0,
            padx=10,
            pady=6,
        )
        self.var_find = tk.StringVar()
        self.var_replace = tk.StringVar()
        self.var_match_case = tk.BooleanVar(value=False)
        self.var_goto_line = tk.StringVar()
        self._bar_icons = UIIconVault.get_photos(16)

        # Find row
        self.find_row = tk.Frame(self.find_bar, bg=C_GUTTER_BG)
        tk.Label(
            self.find_row,
            text="Find:",
            font=("Segoe UI", 9),
            bg=C_GUTTER_BG,
            fg=C_TEXT_SECONDARY,
            width=9,
            anchor="w",
        ).pack(side="left")
        self.find_entry_box = tk.Frame(
            self.find_row,
            bg=C_BG_CARD,
            padx=6,
            pady=3,
        )
        self.find_entry_box.pack(side="left", padx=(0, 6))
        self.ent_find = tk.Entry(
            self.find_entry_box,
            textvariable=self.var_find,
            font=("Consolas", 9),
            width=24,
            bg=C_BG_CARD,
            fg=C_TEXT_PRIMARY,
            insertbackground=C_TEXT_PRIMARY,
            selectbackground=C_SEL_BG,
            selectforeground=C_SEL_FG,
            relief="flat",
            bd=0,
            highlightthickness=0,
        )
        self.ent_find.pack(fill="both", expand=True)
        bind_flat_entry_box(self.find_entry_box, self.ent_find)
        self.ent_find.bind("<Return>", lambda _e: self.find_next())
        self.ent_find.bind("<Shift-Return>", lambda _e: self.find_prev())
        self.ent_find.bind("<Escape>", lambda _e: self.close_find_bar())
        self.ent_find.bind("<KeyRelease>", self._on_find_entry_changed)

        self.btn_find_prev = create_studio_button(
            self.find_row,
            "Prev",
            self.find_prev,
        )
        self.btn_find_prev.pack(side="left", padx=(0, 4))
        self.btn_find_next = create_studio_button(
            self.find_row,
            "Next",
            self.find_next,
            primary=True,
        )
        self.btn_find_next.pack(side="left", padx=(0, 6))

        self.chk_match_case = tk.Checkbutton(
            self.find_row,
            text=" Match case",
            variable=self.var_match_case,
            command=self._update_search_matches,
            image=self._bar_icons["check_off"],
            selectimage=self._bar_icons["check_on"],
            indicatoron=False,
            compound="left",
            font=("Segoe UI", 9),
            bg=C_GUTTER_BG,
            fg=C_TEXT_SECONDARY,
            activebackground=C_GUTTER_BG,
            activeforeground=C_TEXT_PRIMARY,
            selectcolor=C_GUTTER_BG,
            relief="flat",
            overrelief="flat",
            offrelief="flat",
            bd=0,
            highlightthickness=0,
            padx=4,
            pady=2,
            cursor="hand2",
        )
        self.chk_match_case.pack(side="left", padx=(0, 8))

        self.lbl_find_count = tk.Label(
            self.find_row,
            text="",
            font=("Segoe UI", 9),
            bg=C_GUTTER_BG,
            fg=C_TEXT_MUTED,
        )
        self.lbl_find_count.pack(side="left", padx=(0, 6))

        self.btn_close_find = create_studio_button(
            self.find_row, "Close", self.close_find_bar
        )
        self.btn_close_find.pack(side="right")

        # Replace row
        self.replace_row = tk.Frame(self.find_bar, bg=C_GUTTER_BG)
        tk.Label(
            self.replace_row,
            text="Replace:",
            font=("Segoe UI", 9),
            bg=C_GUTTER_BG,
            fg=C_TEXT_SECONDARY,
            width=9,
            anchor="w",
        ).pack(side="left")
        self.replace_entry_box = tk.Frame(
            self.replace_row,
            bg=C_BG_CARD,
            padx=6,
            pady=3,
        )
        self.replace_entry_box.pack(side="left", padx=(0, 6))
        self.ent_replace = tk.Entry(
            self.replace_entry_box,
            textvariable=self.var_replace,
            font=("Consolas", 9),
            width=24,
            bg=C_BG_CARD,
            fg=C_TEXT_PRIMARY,
            insertbackground=C_TEXT_PRIMARY,
            selectbackground=C_SEL_BG,
            selectforeground=C_SEL_FG,
            relief="flat",
            bd=0,
            highlightthickness=0,
        )
        self.ent_replace.pack(fill="both", expand=True)
        bind_flat_entry_box(self.replace_entry_box, self.ent_replace)
        self.ent_replace.bind("<Return>", lambda _e: self.replace_one())
        self.ent_replace.bind("<Escape>", lambda _e: self.close_find_bar())

        self.btn_replace_one = create_studio_button(
            self.replace_row,
            "Replace",
            self.replace_one,
        )
        self.btn_replace_one.pack(side="left", padx=(0, 4))
        self.btn_replace_all = create_studio_button(
            self.replace_row,
            "Replace All",
            self.replace_all,
        )
        self.btn_replace_all.pack(side="left", padx=(0, 6))

        # Go to Line row
        self.goto_row = tk.Frame(self.find_bar, bg=C_GUTTER_BG)
        tk.Label(
            self.goto_row,
            text="Go to Line:",
            font=("Segoe UI", 9),
            bg=C_GUTTER_BG,
            fg=C_TEXT_SECONDARY,
            width=9,
            anchor="w",
        ).pack(side="left")
        self.goto_entry_box = tk.Frame(
            self.goto_row,
            bg=C_BG_CARD,
            padx=6,
            pady=3,
        )
        self.goto_entry_box.pack(side="left", padx=(0, 6))
        self.ent_goto = tk.Entry(
            self.goto_entry_box,
            textvariable=self.var_goto_line,
            font=("Consolas", 9),
            width=10,
            bg=C_BG_CARD,
            fg=C_TEXT_PRIMARY,
            insertbackground=C_TEXT_PRIMARY,
            selectbackground=C_SEL_BG,
            selectforeground=C_SEL_FG,
            relief="flat",
            bd=0,
            highlightthickness=0,
        )
        self.ent_goto.pack(fill="both", expand=True)
        bind_flat_entry_box(self.goto_entry_box, self.ent_goto)
        self.ent_goto.bind("<Return>", lambda _e: self._on_goto_submit())
        self.ent_goto.bind("<Escape>", lambda _e: self.close_find_bar())

        self.btn_goto_go = create_studio_button(
            self.goto_row,
            "Go",
            self._on_goto_submit,
            primary=True,
        )
        self.btn_goto_go.pack(side="left", padx=(0, 8))

        self.lbl_goto_info = tk.Label(
            self.goto_row,
            text="",
            font=("Segoe UI", 9),
            bg=C_GUTTER_BG,
            fg=C_TEXT_MUTED,
        )
        self.lbl_goto_info.pack(side="left")

        self.btn_close_goto = create_studio_button(
            self.goto_row, "Close", self.close_find_bar
        )
        self.btn_close_goto.pack(side="right")

        self.find_bar_divider = tk.Frame(self, bg=C_BORDER, height=1)

    def total_lines(self) -> int:
        """Return total number of lines in the XML editor."""
        return max(1, int(str(self.txt_xml.index("end-1c")).split(".")[0]))

    def open_find_bar(self, replace: bool = False) -> None:
        """Open the inline Find (or Find & Replace) bar at the top of the XML editor."""
        self._find_mode = "replace" if replace else "find"
        self.goto_row.pack_forget()
        self.find_row.pack(fill="x", pady=(0, 4 if replace else 0))
        if replace:
            self.replace_row.pack(fill="x")
        else:
            self.replace_row.pack_forget()

        if not self._find_bar_visible:
            self.find_bar.pack(side="top", fill="x", before=self.editor_container)
            self.find_bar_divider.pack(side="top", fill="x", before=self.editor_container)
            self._find_bar_visible = True

        if self.txt_xml.tag_ranges("sel"):
            sel_text = self.txt_xml.get("sel.first", "sel.last")
            if sel_text and "\n" not in sel_text:
                self.var_find.set(sel_text)

        self._update_search_matches()
        self.replace_entry_box.configure(highlightbackground=C_BORDER)
        self.find_entry_box.configure(highlightbackground=C_BORDER_FOCUS)
        self.ent_find.focus_set()
        self.ent_find.selection_range(0, tk.END)

    def open_replace_bar(self) -> None:
        """Open the inline Find & Replace bar."""
        self.open_find_bar(replace=True)

    def open_goto_bar(self) -> None:
        """Open the inline Go to Line bar."""
        self._find_mode = "goto"
        self.find_row.pack_forget()
        self.replace_row.pack_forget()
        self.goto_row.pack(fill="x")

        if not self._find_bar_visible:
            self.find_bar.pack(side="top", fill="x", before=self.editor_container)
            self.find_bar_divider.pack(side="top", fill="x", before=self.editor_container)
            self._find_bar_visible = True

        cur_line = str(self.txt_xml.index("insert")).split(".")[0]
        self.var_goto_line.set(cur_line)
        self.lbl_goto_info.configure(text=f"Line 1 - {self.total_lines()}", fg=C_TEXT_MUTED)
        self.goto_entry_box.configure(highlightbackground=C_BORDER_FOCUS)
        self.ent_goto.focus_set()
        self.ent_goto.selection_range(0, tk.END)

    def close_find_bar(self) -> None:
        """Hide the Find/Replace/Go-to-Line bar and clear search highlights."""
        if self._find_bar_visible:
            self.find_bar.pack_forget()
            self.find_bar_divider.pack_forget()
            self._find_bar_visible = False
        for box in (self.find_entry_box, self.replace_entry_box, self.goto_entry_box):
            box.configure(highlightbackground=C_BORDER)
        self.txt_xml.tag_remove("xml_search_match", "1.0", tk.END)
        self.txt_xml.tag_remove("xml_search_current", "1.0", tk.END)
        self._search_matches.clear()
        self._search_index = -1
        self.txt_xml.focus_set()

    def _on_find_entry_changed(self, event) -> None:
        if event.keysym in ("Return", "Escape", "Shift_L", "Shift_R", "Control_L", "Control_R"):
            return
        self._update_search_matches()

    def _update_search_matches(self, preserve_index: bool = False) -> list[tuple[str, str]]:
        """Locate all occurrences of `var_find` in `txt_xml` and highlight them."""
        self.txt_xml.tag_remove("xml_search_match", "1.0", tk.END)
        self.txt_xml.tag_remove("xml_search_current", "1.0", tk.END)
        self._search_matches.clear()

        query = self.var_find.get()
        if not query:
            self._search_index = -1
            self.lbl_find_count.configure(text="", fg=C_TEXT_MUTED)
            return []

        nocase = not self.var_match_case.get()
        start = "1.0"
        count_var = tk.IntVar()
        while True:
            pos = self.txt_xml.search(query, start, stopindex="end-1c", nocase=nocase, count=count_var)
            if not pos:
                break
            match_len = max(1, count_var.get() or len(query))
            end_pos = f"{pos}+{match_len}c"
            self._search_matches.append((pos, end_pos))
            self.txt_xml.tag_add("xml_search_match", pos, end_pos)
            start = end_pos

        total = len(self._search_matches)
        if total == 0:
            self._search_index = -1
            self.lbl_find_count.configure(text="0 results", fg=C_DANGER)
            return []

        if not preserve_index or self._search_index < 0 or self._search_index >= total:
            self._search_index = 0
        self._highlight_current_search_match(select_text=False)
        self.highlighter._ensure_tag_priority()
        return self._search_matches

    def _highlight_current_search_match(self, select_text: bool = True) -> None:
        self.txt_xml.tag_remove("xml_search_current", "1.0", tk.END)
        if not self._search_matches or not (0 <= self._search_index < len(self._search_matches)):
            return
        start_pos, end_pos = self._search_matches[self._search_index]
        self.txt_xml.tag_add("xml_search_current", start_pos, end_pos)
        if select_text:
            self.txt_xml.tag_remove("sel", "1.0", tk.END)
            self.txt_xml.tag_add("sel", start_pos, end_pos)
            self.txt_xml.mark_set("insert", end_pos)
        self.txt_xml.see(start_pos)
        self.lbl_find_count.configure(
            text=f"{self._search_index + 1} of {len(self._search_matches)}",
            fg=C_TEXT_SECONDARY,
        )
        self.line_gutter.schedule_redraw()

    def find_next(self, query: str | None = None, *, match_case: bool | None = None) -> int:
        """Advance to the next search match in `txt_xml` and return total match count."""
        if query is not None:
            self.var_find.set(query)
        if match_case is not None:
            self.var_match_case.set(match_case)
        if not self._search_matches or query is not None or match_case is not None:
            self._update_search_matches()
            if self._search_matches:
                self._highlight_current_search_match(select_text=True)
            return len(self._search_matches)

        self._search_index = (self._search_index + 1) % len(self._search_matches)
        self._highlight_current_search_match(select_text=True)
        return len(self._search_matches)

    def find_prev(self) -> int:
        """Move to the previous search match in `txt_xml` and return total match count."""
        if not self._search_matches:
            self._update_search_matches()
            if self._search_matches:
                self._highlight_current_search_match(select_text=True)
            return len(self._search_matches)

        self._search_index = (self._search_index - 1) % len(self._search_matches)
        self._highlight_current_search_match(select_text=True)
        return len(self._search_matches)

    def _notify_xml_modified(self) -> None:
        self.highlight_syntax()
        self.line_gutter.schedule_redraw()
        st = getattr(self, "_studio", None)
        if st is not None and hasattr(st, "_on_xml_edited"):
            st._on_xml_edited()

    def replace_one(self, find_text: str | None = None, replace_text: str | None = None) -> bool:
        """Replace the active search match (or first match) and advance to the next."""
        if find_text is not None:
            self.var_find.set(find_text)
        if replace_text is not None:
            self.var_replace.set(replace_text)

        if not self._search_matches or find_text is not None:
            self._update_search_matches()
        if not self._search_matches:
            return False

        if not (0 <= self._search_index < len(self._search_matches)):
            self._search_index = 0
        start_pos, end_pos = self._search_matches[self._search_index]
        replacement = self.var_replace.get()

        self.txt_xml.edit_separator()
        self.txt_xml.delete(start_pos, end_pos)
        self.txt_xml.insert(start_pos, replacement)
        self.txt_xml.edit_separator()

        self._notify_xml_modified()
        self._update_search_matches(preserve_index=True)
        if self._search_matches:
            self._highlight_current_search_match(select_text=True)
        return True

    def replace_all(self, find_text: str | None = None, replace_text: str | None = None) -> int:
        """Replace all occurrences of the search query in `txt_xml` and return replacement count."""
        if find_text is not None:
            self.var_find.set(find_text)
        if replace_text is not None:
            self.var_replace.set(replace_text)

        self._update_search_matches()
        if not self._search_matches:
            return 0

        replacement = self.var_replace.get()
        count = len(self._search_matches)
        self.txt_xml.edit_separator()
        for start_pos, end_pos in reversed(self._search_matches):
            self.txt_xml.delete(start_pos, end_pos)
            self.txt_xml.insert(start_pos, replacement)
        self.txt_xml.edit_separator()

        self._notify_xml_modified()
        self._update_search_matches()
        self.lbl_find_count.configure(text=f"Replaced {count}", fg=C_ACCENT)
        return count

    def _on_goto_submit(self) -> None:
        raw = self.var_goto_line.get().strip()
        try:
            line_no = int(raw)
        except ValueError:
            self.lbl_goto_info.configure(text="Enter a valid line number", fg=C_DANGER)
            return
        target = self.go_to_line(line_no)
        self.lbl_goto_info.configure(text=f"Line {target} of {self.total_lines()}", fg=C_ACCENT)

    def go_to_line(self, line_number: int) -> int:
        """Jump cursor and active line highlight to 1-based `line_number` (clamped)."""
        total = self.total_lines()
        target = max(1, min(int(line_number), total))
        self.txt_xml.tag_remove("sel", "1.0", tk.END)
        self.txt_xml.tag_remove("xml_active_node", "1.0", tk.END)
        self.txt_xml.mark_set("insert", f"{target}.0")
        self.txt_xml.tag_add("xml_active_node", f"{target}.0", f"{target}.end")
        self.txt_xml.tag_lower("xml_active_node")
        self.txt_xml.see(f"{target}.0")
        self.line_gutter.schedule_redraw()
        self.txt_xml.focus_set()
        return target

    def set_error_lines(self, error_lines: dict[int, str] | None) -> None:
        """Highlight 1-based error lines in the editor and line-number gutter."""
        self.error_lines = dict(error_lines or {})
        self.txt_xml.tag_remove("xml_error_line", "1.0", tk.END)
        total = self.total_lines()
        for line_no in self.error_lines:
            if 1 <= line_no <= total:
                self.txt_xml.tag_add("xml_error_line", f"{line_no}.0", f"{line_no}.end + 1c")
        self.txt_xml.tag_lower("xml_error_line")
        self.line_gutter.set_error_lines(self.error_lines)

    def jump_to_first_error(self) -> bool:
        """Scroll to and focus the first validation/syntax error line in `txt_xml`."""
        if not self.error_lines:
            return False
        first_line = min(self.error_lines)
        total = self.total_lines()
        if not (1 <= first_line <= total):
            return False
        pos = f"{first_line}.0"
        self.txt_xml.mark_set("insert", pos)
        self.txt_xml.see(pos)
        self.txt_xml.focus_set()
        self.line_gutter.schedule_redraw()
        return True

    def _show_context_menu(self, event) -> None:
        """Display right-click context menu for XML Editor."""
        menu = tk.Menu(
            self.txt_xml,
            tearoff=False,
            bg=C_BG_CARD,
            fg=C_TEXT_PRIMARY,
            bd=1,
            relief="flat",
            font=("Segoe UI", 10),
            activebackground=C_SEL_BG,
            activeforeground=C_SEL_FG,
        )

        has_sel = bool(self.txt_xml.tag_ranges("sel"))

        def cmd_undo():
            try:
                self.txt_xml.edit_undo()
            except tk.TclError:
                pass

        def cmd_redo():
            try:
                self.txt_xml.edit_redo()
            except tk.TclError:
                pass

        def cmd_cut():
            self.txt_xml.event_generate("<<Cut>>")

        def cmd_copy():
            self.txt_xml.event_generate("<<Copy>>")

        def cmd_paste():
            self.txt_xml.event_generate("<<Paste>>")

        def cmd_delete():
            if has_sel:
                self.txt_xml.delete("sel.first", "sel.last")

        def cmd_select_all():
            self.txt_xml.tag_add("sel", "1.0", "end")

        menu.add_command(label="Undo", accelerator="Ctrl+Z", command=cmd_undo)
        menu.add_command(label="Redo", accelerator="Ctrl+Y", command=cmd_redo)
        menu.add_separator()
        menu.add_command(
            label="Cut", accelerator="Ctrl+X", state="normal" if has_sel else "disabled", command=cmd_cut
        )
        menu.add_command(
            label="Copy", accelerator="Ctrl+C", state="normal" if has_sel else "disabled", command=cmd_copy
        )
        menu.add_command(label="Paste", accelerator="Ctrl+V", command=cmd_paste)
        menu.add_command(label="Delete", state="normal" if has_sel else "disabled", command=cmd_delete)
        menu.add_separator()
        menu.add_command(label="Select All", accelerator="Ctrl+A", command=cmd_select_all)
        menu.add_separator()
        menu.add_command(
            label="Find...", accelerator="Ctrl+F", command=lambda: self.open_find_bar(replace=False)
        )
        menu.add_command(
            label="Replace...", accelerator="Ctrl+H", command=lambda: self.open_find_bar(replace=True)
        )
        menu.add_command(label="Go to Line...", accelerator="Ctrl+G", command=self.open_goto_bar)

        st = getattr(self, "_studio", None)
        if st is not None:
            menu.add_separator()
            if hasattr(st, "on_sync_xml_to_model"):
                menu.add_command(
                    label="Sync to Visual", accelerator="F5", command=st.on_sync_xml_to_model
                )
            if hasattr(st, "on_validate_xml"):
                menu.add_command(
                    label="Validate Schema", accelerator="F7", command=st.on_validate_xml
                )
            if hasattr(st, "on_format_xml"):
                menu.add_command(
                    label="Format XML", accelerator="Ctrl+Shift+F", command=st.on_format_xml
                )
            if hasattr(st, "on_copy_xml"):
                menu.add_command(label="Copy XML", command=st.on_copy_xml)

        menu.tk_popup(event.x_root, event.y_root)

    def _show_context_menu_from_kbd(self, event) -> str:
        try:
            bbox = self.txt_xml.bbox(tk.INSERT)
            if bbox:
                x = self.txt_xml.winfo_rootx() + bbox[0]
                y = self.txt_xml.winfo_rooty() + bbox[1] + bbox[3]
            else:
                x = self.txt_xml.winfo_rootx() + 20
                y = self.txt_xml.winfo_rooty() + 20
        except Exception:
            x, y = getattr(event, "x_root", 100), getattr(event, "y_root", 100)
        fake_event = type("Event", (), {"x_root": x, "y_root": y})()
        self._show_context_menu(fake_event)
        return "break"

    def get_text(self) -> str:
        return self.txt_xml.get("1.0", tk.END).strip()

    def set_text(self, xml_str: str) -> None:
        self.txt_xml.delete("1.0", tk.END)
        self.txt_xml.insert("1.0", xml_str)
        # Programmatic replacement (file load, tree sync, template, format) starts a fresh undo
        # history: Ctrl+Z must never bring back another document's XML.
        self.txt_xml.edit_reset()
        self.txt_xml.mark_set("insert", "1.0")
        self.highlight_syntax()
        self.line_gutter.schedule_redraw()

    def highlight_syntax(self) -> None:
        self.txt_xml.tag_remove("xml_active_node", "1.0", tk.END)
        self.highlighter.highlight()

    def _apply_active_range(self, match: re.Match) -> str:
        """Apply soft active-node background to matched span and return 1-based line number."""
        start_idx = f"1.0 + {match.start()} chars"
        end_idx = f"1.0 + {match.end()} chars"
        self.txt_xml.tag_add("xml_active_node", start_idx, end_idx)
        self.txt_xml.tag_lower("xml_active_node")
        self.txt_xml.see(start_idx)
        self.line_gutter.schedule_redraw()
        return self.txt_xml.index(start_idx).split(".")[0]

    def highlight_node(self, node: RibbonNode, ensure_synced_cb=None) -> str | None:
        """Highlight the XML opening tag for `node` and return its line number if found."""
        self.txt_xml.tag_remove("xml_active_node", "1.0", tk.END)
        content = self.txt_xml.get("1.0", tk.END)
        if not content.strip() and ensure_synced_cb:
            ensure_synced_cb()
            content = self.txt_xml.get("1.0", tk.END)

        target_id = node.attributes.get("idMso") or node.attributes.get("idQ") or node.node_id
        if not target_id:
            return None

        pat = (
            rf'<([a-zA-Z0-9_:]+)\b(?=[^>]*?\b(?:id|idMso|idQ)\s*=\s*["\']'
            rf'{re.escape(str(target_id))}["\'])[^>]*?>'
        )
        # Tree nodes only come from <ribbon><tabs>: skip comments and preserved compartments
        # where the same idMso may also appear (e.g. <command idMso="FileSave">).
        skipped = [m.span() for m in _RE_NON_TREE_XML.finditer(content)]
        match = next(
            (
                m
                for m in re.finditer(pat, content, re.DOTALL)
                if not any(s <= m.start() < e for s, e in skipped)
            ),
            None,
        )
        if match:
            return self._apply_active_range(match)
        return None

    def highlight_preserved(self, block_name: str, ensure_synced_cb=None) -> str | None:
        """Highlight a preserved customUI14 schema block (`commands`, `qat`, `contextualTabs`, `backstage`)."""
        self.txt_xml.tag_remove("xml_active_node", "1.0", tk.END)
        content = self.txt_xml.get("1.0", tk.END)
        if not content.strip() and ensure_synced_cb:
            ensure_synced_cb()
            content = self.txt_xml.get("1.0", tk.END)

        pat = rf"<({block_name})\b[^>]*>.*?</\1>"
        match = re.search(pat, content, re.DOTALL)
        if not match:
            match = re.search(rf"<({block_name})\b[^>]*?/>", content)

        if match:
            return self._apply_active_range(match)
        return None
