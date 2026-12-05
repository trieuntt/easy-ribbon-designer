"""
Embeddable Custom PNG Icons Manager (`CustomIconsPane`) docked in Workspace Tab 3:
import PNG files, preview at 32px, inspect usage counts, assign directly to the selected
Ribbon control, and safely delete unused or referenced icons.
"""

import io
import os
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from PIL import Image, ImageTk

from ..config import (
    C_ACCENT,
    C_BG_CARD,
    C_BORDER,
    C_RADIO_SELECTED_BG,
    C_SURFACE_SUBTLE,
    C_TEXT_MUTED,
    C_TEXT_PRIMARY,
    FONT_UI_BODY,
    FONT_UI_BODY_BOLD,
    FONT_UI_CAPTION,
)
from ..models import RE_NODE_ID, RibbonNode, safe_xml_id
from .dialogs import prompt_text_dialog
from .widgets import create_studio_button

_ICON_CAPABLE_TYPES = ("button", "toggleButton", "menu", "splitButton")


class CustomIconsPane(tk.Frame):
    """Visual gallery for embedded `customUI/images/*.png` icons inside the Workspace tabs."""

    def __init__(self, master, studio):
        super().__init__(master, bg=C_BG_CARD)
        self.studio = studio
        self._selected_icon_id: str | None = None
        self._thumbs: dict[str, ImageTk.PhotoImage] = {}
        self._cards: dict[str, tk.Frame] = {}

        self._build_ui()
        self.refresh()

    def _build_ui(self) -> None:
        bar = tk.Frame(self, bg=C_SURFACE_SUBTLE, padx=10, pady=7)
        bar.pack(side="top", fill="x")
        tk.Frame(self, bg=C_BORDER, height=1).pack(side="top", fill="x")

        self._btn_import = create_studio_button(
            bar,
            "+ Import PNG...",
            self._on_import_png,
            primary=True,
        )
        self._btn_import.pack(side="left", padx=(0, 6))

        self._btn_assign = create_studio_button(
            bar,
            "Assign to Selected",
            self._on_assign_selected,
            variant="chip",
        )
        self._btn_assign.pack(side="left", padx=(0, 6))

        self._btn_rename = create_studio_button(
            bar,
            "Rename ID...",
            self._on_rename_selected,
            variant="chip",
        )
        self._btn_rename.pack(side="left", padx=(0, 6))

        self._btn_delete = create_studio_button(
            bar,
            "Delete Icon",
            self._on_delete_selected,
            variant="danger_subtle",
            icon=self.studio.ui_icons.get("delete"),
            disabled_icon=getattr(self.studio, "ui_disabled_icons", {}).get("delete"),
        )
        self._btn_delete.pack(side="left")

        self._lbl_hint = tk.Label(
            bar,
            text="",
            font=FONT_UI_CAPTION,
            bg=C_SURFACE_SUBTLE,
            fg=C_TEXT_MUTED,
            anchor="e",
        )
        self._lbl_hint.pack(side="right", fill="x", expand=True)

        body = tk.Frame(self, bg=C_BG_CARD)
        body.pack(side="top", fill="both", expand=True)

        self._canvas = tk.Canvas(body, bg=C_BG_CARD, bd=0, highlightthickness=0)
        self._sb = ttk.Scrollbar(body, orient="vertical", command=self._canvas.yview, style="Vertical.TScrollbar")
        self._canvas.configure(yscrollcommand=self._sb.set)
        self._canvas.pack(side="left", fill="both", expand=True)

        self._last_cols: int = 4
        self._reflow_job: str | None = None
        self._grid_host = tk.Frame(self._canvas, bg=C_BG_CARD, padx=14, pady=14)
        self._win_id = self._canvas.create_window((0, 0), window=self._grid_host, anchor="nw")
        self._grid_host.bind("<Configure>", self._on_grid_configure)
        self._canvas.bind("<Configure>", self._on_canvas_resize)
        self._canvas.bind("<MouseWheel>", self._on_mousewheel, add="+")
        self._grid_host.bind("<MouseWheel>", self._on_mousewheel, add="+")
        self.bind("<Destroy>", self._on_destroy, add="+")

    def _on_destroy(self, event=None) -> None:
        if event is not None and event.widget is not self:
            return
        if self._reflow_job is not None:
            try:
                self.after_cancel(self._reflow_job)
            except tk.TclError:
                pass
            self._reflow_job = None

    def _sync_scrollbar(self) -> None:
        bbox = self._canvas.bbox("all")
        content_h = (bbox[3] - bbox[1]) if bbox else 0
        view_h = self._canvas.winfo_height()
        if view_h > 1 and content_h > view_h + 2:
            if not self._sb.winfo_manager():
                self._sb.pack(side="right", fill="y")
        else:
            if self._sb.winfo_manager():
                self._sb.pack_forget()

    def _on_grid_configure(self, _event=None) -> None:
        self._canvas.configure(scrollregion=self._canvas.bbox("all"))
        self._sync_scrollbar()

    def _on_mousewheel(self, event) -> str | None:
        first, last = self._canvas.yview()
        if first <= 0.0 and last >= 1.0:
            return None
        delta = -1 if event.delta > 0 else 1
        self._canvas.yview_scroll(delta, "units")
        return "break"

    def _on_canvas_resize(self, event) -> None:
        self._canvas.itemconfigure(self._win_id, width=max(1, event.width))
        self._sync_scrollbar()
        new_cols = max(1, (event.width - 28) // 164)
        if new_cols != self._last_cols and self.studio.custom_icons:
            self._last_cols = new_cols
            if self._reflow_job is None:
                self._reflow_job = self.after_idle(self._run_reflow)

    def _run_reflow(self) -> None:
        self._reflow_job = None
        if self.winfo_exists():
            self.refresh()

    # ------------------------------------------------------------------ model helpers
    def icon_count(self) -> int:
        return len(self.studio.custom_icons)

    def _collect_usage_counts(self) -> dict[str, int]:
        counts: dict[str, int] = {}

        def walk(node: RibbonNode) -> None:
            img_id = (node.attributes.get("image") or "").strip()
            if img_id:
                counts[img_id] = counts.get(img_id, 0) + 1
            for ch in node.children:
                walk(ch)

        if getattr(self.studio, "ribbon_model", None) is not None:
            walk(self.studio.ribbon_model)
        return counts

    def usage_count(self, icon_id: str) -> int:
        return self._collect_usage_counts().get(icon_id, 0)

    def _clear_icon_references(self, icon_id: str) -> int:
        cleared = 0

        def walk(node: RibbonNode) -> None:
            nonlocal cleared
            if node.attributes.get("image") == icon_id:
                node.attributes.pop("image", None)
                cleared += 1
            for ch in node.children:
                walk(ch)

        walk(self.studio.ribbon_model)
        return cleared

    # ------------------------------------------------------------------ rendering
    def refresh(self) -> None:
        for child in self._grid_host.winfo_children():
            child.destroy()
        self._cards.clear()
        self._thumbs.clear()

        has_doc = getattr(self.studio, "work_copy", None) is not None
        self._btn_import.config(state="normal" if has_doc else "disabled")

        icons = self.studio.custom_icons
        if self._selected_icon_id not in icons:
            self._selected_icon_id = next(iter(sorted(icons.keys())), None)

        usage = self._collect_usage_counts()
        self._lbl_hint.config(text=f"{len(icons)} custom PNG icon(s)")

        if not icons:
            empty = tk.Frame(self._grid_host, bg=C_BG_CARD, pady=28)
            empty.grid(row=0, column=0, sticky="ew")
            self._grid_host.columnconfigure(0, weight=1)
            tk.Label(
                empty,
                text="No custom PNG icons imported yet",
                font=FONT_UI_BODY_BOLD,
                bg=C_BG_CARD,
                fg=C_TEXT_PRIMARY,
            ).pack()
            tk.Label(
                empty,
                text="Import transparent PNG files (32×32 or 64×64) to use custom icons on your Ribbon buttons.",
                font=FONT_UI_BODY,
                bg=C_BG_CARD,
                fg=C_TEXT_MUTED,
            ).pack(pady=(4, 10))
            self._update_action_states()
            return

        # Reset column weights so fixed-width cards never stretch
        self._grid_host.columnconfigure(0, weight=0)
        avail_w = self._canvas.winfo_width()
        cols = max(1, (avail_w - 28) // 164) if avail_w > 180 else self._last_cols
        self._last_cols = cols
        for idx, icon_id in enumerate(sorted(icons.keys())):
            raw = icons[icon_id]
            photo, dims = self._make_thumb_and_dims(icon_id, raw)
            used_n = usage.get(icon_id, 0)
            is_sel = icon_id == self._selected_icon_id

            card = tk.Frame(
                self._grid_host,
                bg=C_RADIO_SELECTED_BG if is_sel else C_BG_CARD,
                highlightbackground=C_ACCENT if is_sel else C_BORDER,
                highlightthickness=2 if is_sel else 1,
                width=156,
                height=124,
                padx=10,
                pady=10,
                cursor="hand2",
            )
            card.pack_propagate(False)
            r, c = divmod(idx, cols)
            card.grid(row=r, column=c, sticky="nw", padx=(0, 12), pady=(0, 12))

            lbl_img = tk.Label(
                card,
                image=photo if photo is not None else "",
                bg=card.cget("bg"),
                cursor="hand2",
            )
            lbl_img.pack(side="top", pady=(2, 6))

            display_id = f"{icon_id[:17]}…" if len(icon_id) > 18 else icon_id
            lbl_id = tk.Label(
                card,
                text=display_id,
                font=FONT_UI_BODY_BOLD,
                bg=card.cget("bg"),
                fg=C_TEXT_PRIMARY,
                cursor="hand2",
            )
            lbl_id.pack(side="top")

            meta_text = f"{dims}  ·  Used by {used_n}" if used_n else f"{dims}  ·  Unused"
            lbl_use = tk.Label(
                card,
                text=meta_text,
                font=FONT_UI_CAPTION,
                bg=card.cget("bg"),
                fg=C_ACCENT if used_n else C_TEXT_MUTED,
                cursor="hand2",
            )
            lbl_use.pack(side="top", pady=(2, 0))

            for w in (card, lbl_img, lbl_id, lbl_use):
                w.bind("<Button-1>", lambda _e, iid=icon_id: self._select_icon(iid))
                w.bind("<Double-Button-1>", lambda _e, iid=icon_id: (self._select_icon(iid), self._on_assign_selected()))
                w.bind("<MouseWheel>", self._on_mousewheel, add="+")

            self._cards[icon_id] = card

        self._update_action_states()

    def _make_thumb_and_dims(self, icon_id: str, raw: bytes) -> tuple[ImageTk.PhotoImage | None, str]:
        try:
            img = Image.open(io.BytesIO(raw)).convert("RGBA")
            dims = f"{img.width}×{img.height}"
            img.thumbnail((36, 36), Image.Resampling.LANCZOS)
            photo = ImageTk.PhotoImage(img, master=self)
            self._thumbs[icon_id] = photo
            return photo, dims
        except Exception:
            return None, "PNG"

    def _select_icon(self, icon_id: str) -> None:
        self._selected_icon_id = icon_id
        for iid, card in self._cards.items():
            sel = iid == icon_id
            bg = C_RADIO_SELECTED_BG if sel else C_BG_CARD
            card.configure(
                bg=bg,
                highlightbackground=C_ACCENT if sel else C_BORDER,
                highlightthickness=2 if sel else 1,
            )
            for child in card.winfo_children():
                child.configure(bg=bg)
        self._update_action_states()

    def _update_action_states(self) -> None:
        has_sel = self._selected_icon_id in self.studio.custom_icons
        node = getattr(self.studio, "selected_node", None)
        can_assign = has_sel and node is not None and node.node_type in _ICON_CAPABLE_TYPES
        self._btn_assign.config(state="normal" if can_assign else "disabled")
        self._btn_rename.config(state="normal" if has_sel else "disabled")
        self._btn_delete.config(state="normal" if has_sel else "disabled")

    def rename_icon(self, old_id: str, new_id: str) -> bool:
        """Rename `old_id` to `new_id` in `custom_icons` and update all Ribbon control references."""
        clean = (new_id or "").strip()
        if old_id not in self.studio.custom_icons or not clean or clean == old_id:
            return False
        if not RE_NODE_ID.match(clean):
            messagebox.showwarning(
                "Invalid Icon ID",
                "Icon ID must start with a letter or '_' and contain only letters, digits, and '_'.",
                parent=self,
            )
            return False
        if clean in self.studio.custom_icons:
            messagebox.showwarning(
                "Duplicate Icon ID",
                f"An icon with ID '{clean}' already exists.",
                parent=self,
            )
            return False
        if hasattr(self.studio, "_push_tree_undo"):
            self.studio._push_tree_undo(f"Rename Icon '{old_id}'")
        data = self.studio.custom_icons.pop(old_id)
        self.studio.custom_icons[clean] = data

        def _retarget(node: RibbonNode) -> None:
            if node.attributes.get("image") == old_id:
                node.attributes["image"] = clean
            for ch in node.children:
                _retarget(ch)

        _retarget(self.studio.ribbon_model)
        self._selected_icon_id = clean
        if hasattr(self.studio, "notify_model_changed"):
            self.studio.notify_model_changed()
        else:
            self.refresh()
        if hasattr(self.studio, "set_message"):
            self.studio.set_message(f"Renamed icon '{old_id}' → '{clean}'.", level="success")
        return True

    def _on_rename_selected(self) -> None:
        icon_id = self._selected_icon_id
        if not icon_id or icon_id not in self.studio.custom_icons:
            return
        new_id = prompt_text_dialog(self, "Rename Custom Icon ID", "New Icon ID:", initial_val=icon_id)
        if new_id and new_id != icon_id:
            self.rename_icon(icon_id, new_id)

    # ------------------------------------------------------------------ actions
    def _on_import_png(self) -> None:
        paths = filedialog.askopenfilenames(
            parent=self,
            title="Import Custom PNG Icons",
            filetypes=[("PNG Images (*.png)", "*.png")],
        )
        if not paths:
            return
        imported = 0
        last_id = None
        valid_items: list[tuple[str, bytes]] = []
        for path in paths:
            try:
                with open(path, "rb") as fh:
                    raw = fh.read()
                # Verify file is a genuine PNG image (Office rejects non-PNG bytes in customUI/images)
                with Image.open(io.BytesIO(raw)) as img:
                    fmt = img.format
                    img.verify()
                if fmt != "PNG":
                    raise ValueError(f"Expected PNG image, got {fmt or 'unknown'}.")
            except Exception as exc:
                messagebox.showerror(
                    "Invalid PNG",
                    f"Could not read '{os.path.basename(path)}' as a valid PNG image:\n{exc}",
                    parent=self,
                )
                continue
            valid_items.append((path, raw))

        if valid_items and hasattr(self.studio, "_push_tree_undo"):
            self.studio._push_tree_undo("Import Custom PNG Icon(s)")

        for path, raw in valid_items:
            stem = safe_xml_id(os.path.splitext(os.path.basename(path))[0], prefix="ico")
            icon_id = stem
            n = 2
            while icon_id in self.studio.custom_icons:
                icon_id = f"{stem}_{n}"
                n += 1
            if hasattr(self.studio, "register_custom_icon"):
                self.studio.register_custom_icon(icon_id, raw)
            else:
                self.studio.custom_icons[icon_id] = raw
            imported += 1
            last_id = icon_id

        if imported:
            self._selected_icon_id = last_id
            if hasattr(self.studio, "notify_model_changed"):
                self.studio.notify_model_changed()
            else:
                self.refresh()
            if hasattr(self.studio, "set_message"):
                self.studio.set_message(f"Imported {imported} custom PNG icon(s).", level="success")

    def _on_assign_selected(self) -> None:
        icon_id = self._selected_icon_id
        node = getattr(self.studio, "selected_node", None)
        if not icon_id or icon_id not in self.studio.custom_icons:
            return
        if node is None or node.node_type not in _ICON_CAPABLE_TYPES:
            messagebox.showinfo(
                "Select a Control",
                "Select a Button, ToggleButton, Menu, or SplitButton on the Ribbon or Structure tree first.",
                parent=self,
            )
            return
        self.studio.apply_node_custom_image(node, icon_id)
        self.refresh()

    def _on_delete_selected(self) -> None:
        icon_id = self._selected_icon_id
        if not icon_id or icon_id not in self.studio.custom_icons:
            return
        used = self.usage_count(icon_id)
        if used > 0:
            if not messagebox.askyesno(
                "Icon In Use",
                f"Icon '{icon_id}' is currently used by {used} Ribbon control(s).\n\n"
                "Delete this icon and clear its reference from those controls?",
                icon="warning",
                parent=self,
            ):
                return
            if hasattr(self.studio, "_push_tree_undo"):
                self.studio._push_tree_undo(f"Delete Icon '{icon_id}'")
            self._clear_icon_references(icon_id)
        elif hasattr(self.studio, "_push_tree_undo"):
            self.studio._push_tree_undo(f"Delete Icon '{icon_id}'")
        if hasattr(self.studio, "remove_custom_icon"):
            self.studio.remove_custom_icon(icon_id)
        else:
            self.studio.custom_icons.pop(icon_id, None)
        self._selected_icon_id = None
        if hasattr(self.studio, "notify_model_changed"):
            self.studio.notify_model_changed()
        else:
            self.refresh()
        if hasattr(self.studio, "set_message"):
            self.studio.set_message(f"Deleted custom icon '{icon_id}'.", level="idle")
