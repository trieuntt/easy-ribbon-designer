# Easy Ribbon Designer v4.0 (Pure-GUI Visual Studio) Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Remove the XML Editor UI and dual-engine synchronization layer completely, and rebuild the desktop GUI into a 100% Pure-GUI Visual Studio (Proposal A: Full-width Interactive Ribbon Canvas on top + Structure Explorer and Tabbed Workspace Inspector below), preserving XML strictly for Core OpenXML I/O and Import/Export XML.

**Architecture:** `self.ribbon_model` (`RibbonNode` tree) becomes the single source of truth for rendering, editing, undo/redo (`RibbonNode.clone()`), dirty checking, macro analysis, and OpenXML packaging. The monolithic 4,283-line `main_window.py` is decomposed into focused UI components (`preview_pane.py`, `explorer_pane.py`, `properties_inspector.py`, `macro_manager.py`, `icons_pane.py`, `workspace_tabs.py`, and a lean `main_window.py`), styled with the Slate & Sky Fluent 2 Light palette and UI/UX Pro Max interaction rules.

**Tech Stack:** Python 3.10+, Tkinter/ttk, Pillow (`UIIconVault`), pywin32 (Office COM), `unittest`.

**Spec:** [2026-12-05-pure-gui-visual-studio-design.md](file:///d:/Project/easy_ribbon_designer/docs/superpowers/specs/2026-12-05-pure-gui-visual-studio-design.md)

## Global Constraints

- Zero new runtime dependencies (Python stdlib + Pillow + pywin32 only).
- WCAG AA contrast (`>= 4.5:1`) preserved across all theme tokens (`test_wcag_contrast_ratios_hold`).
- Zero emoji icons in UI chrome; use `UIIconVault` pixel-snapped vector icons exclusively.
- `cursor="hand2"` on all clickable buttons, chips, tabs, and starter cards; zero layout shift on hover.
- English UI copy in constants/menus/status (no Vietnamese diacritics in `constants.py`, pinned by `test_constants_contain_no_vietnamese_diacritics`).
- Lossless round-trip of `preserved_blocks` (`commands`, `qat`, `contextualTabs`, `backstage`, comments, prefixed namespaces) on Open → Edit → Save and Undo/Redo.
- Hidden working copy (`.~erd_*`) and atomic ZIP save invariants untouched.
- Root-cause engineering: zero `try/except pass` hiding lifecycle bugs, explicit `after_cancel` cleanup on widget destroy.

## Review Focus

1. **Pending inline edits lost when switching Workspace tabs (`Properties` → `VBA Macros` / `Icons`) or clicking directly on the Top Ribbon Canvas:** must call `properties_inspector.flush_pending_edits()` before selection or tab switches so typed Labels/Macros are never dropped. (Pinned in Task 4 & Task 7.)
2. **Importing malformed or non-customUI XML via `File ▸ XML Exchange ▸ Import XML...`:** must reject gracefully with a clear error dialog without corrupting the current `ribbon_model` or Undo stack. (Pinned in Task 1 & Task 7.)
3. **Editing a document that contains `preserved_blocks` (`<backstage>`, `<qat>`, `<contextualTabs>`, `<commands>`) and then Undoing/Redoing or Saving:** `RibbonNode.clone()` must preserve all `preserved_blocks` and root attributes bit-for-bit, and the UI must display the read-only Preserved badge without crashing when clicked. (Pinned in Task 1 & Task 7.)
4. **Deleting a Custom PNG icon in the `Icons` tab while one or more Ribbon controls still reference `image="<id>"`:** must warn the user and either clear broken references or surface a pre-save missing-icon warning cleanly. (Pinned in Task 6 & Task 7.)
5. **Tkinter teardown & scheduled `after()` callbacks when closing the window or switching documents rapidly:** every pane (`LivePreviewPane`, `ExplorerPane`, `PropertiesInspector`, `WorkspaceTabsPane`) must cancel pending `after` jobs on `<Destroy>` so closing the app never emits `TclError: invalid command name`. (Pinned in Task 3, Task 4 & Task 7.)

---

### Task 1: Core Single-Model Cleanup & Pure-Model Validation

**Files:**
- Modify: `ribbon_studio/core/validator.py`
- Modify: `ribbon_studio/core/__init__.py`
- Modify: `ribbon_studio/config.py`
- Modify: `app.py`
- Test: `tests/test_core_engines.py`, `tests/test_config_models.py`

**Interfaces:**
- Produces:
  - `validate_ribbon_model(root_node: RibbonNode, custom_icons: dict[str, bytes] | None = None) -> list[str]` in `ribbon_studio/core/validator.py`
  - `validate_ribbon_xml(xml_content: str) -> list[str]` (kept for Import XML & pre-save guard)
  - Removes `find_validation_error_lines` from `validator.py` and `core/__init__.py`
  - Removes `C_XML_*` syntax tokens from `config.py` and `app.py` (replaces internal `C_VBA_STRING` / `C_VBA_COMMENT` / `C_VBA_NUMBER` with direct hex values so VBA syntax stays independent of XML tokens)

- [ ] **Step 1: Write failing tests for `validate_ribbon_model` and removed `find_validation_error_lines`**

Add tests in `tests/test_core_engines.py`:
- `test_validate_ribbon_model_catches_duplicates_invalid_macro_and_missing_icon`: builds a `RibbonNode` tree with duplicate `node_id`, invalid macro name (`"123 bad"`), `<menu>` with `onAction`, and `image="missing_png"` with `custom_icons={}`; asserts `validate_ribbon_model` returns `[Duplicate ID]`, `[Invalid Macro]`, `[Schema]`, and `[Missing Icon]` issues.
- `test_validate_ribbon_model_passes_valid_tree`: verifies a clean tree with matching `custom_icons` returns `[]`.
- `test_find_validation_error_lines_removed`: asserts `not hasattr(core, "find_validation_error_lines")`.

Update `tests/test_config_models.py`:
- Remove `C_XML_*` assertions in `test_wcag_contrast_ratios_hold` (keep all `C_VBA_*`, `C_ACCENT`, `C_SUCCESS`, `C_WARNING`, `C_DANGER`, `C_GUTTER_*`, `C_SEL_*` WCAG AA assertions).

- [ ] **Step 2: Run tests to verify they fail**

Run: `python -m unittest tests.test_core_engines tests.test_config_models -v`
Expected: FAIL (`ImportError: cannot import name 'validate_ribbon_model'` and `find_validation_error_lines` still present).

- [ ] **Step 3: Implement `validate_ribbon_model` and remove XML-editor-only core/config symbols**

- In `ribbon_studio/core/validator.py`: remove `find_validation_error_lines`; implement `validate_ribbon_model(root_node: RibbonNode, custom_icons: dict[str, bytes] | None = None) -> list[str]` checking duplicate custom IDs, `_NO_MACRO_TAGS`, `RE_MACRO_VALID` on `onAction`/`onChange`, and `image` refs missing from `custom_icons` (when `custom_icons is not None`).
- In `ribbon_studio/core/__init__.py`: export `validate_ribbon_model`, remove `find_validation_error_lines`.
- In `ribbon_studio/config.py`: remove `C_XML_TAG`, `C_XML_ATTR`, `C_XML_STRING`, `C_XML_COMMENT`, `C_XML_BRACKET`; define `C_VBA_STRING = "#166534"`, `C_VBA_COMMENT = "#475569"`, `C_VBA_NUMBER = "#92400e"`, `C_SUCCESS_TEXT = "#166534"`, `C_WARNING_TEXT = "#92400e"`. Update `__version__ = "4.0"` and `__description__ = "Visual Office Ribbon Designer & VBA Macro Studio"`.
- In `app.py`: remove `C_XML_*` imports/exports.

- [ ] **Step 4: Run test suite to verify pass**

Run: `python -m unittest discover -s tests -v`
Expected: PASS (all core/model/preview/vba_com tests pass).

- [ ] **Step 5: Commit**

```powershell
git add ribbon_studio/core/validator.py ribbon_studio/core/__init__.py ribbon_studio/config.py app.py tests/test_core_engines.py tests/test_config_models.py
git commit -m "refactor(core): add pure-model validator and remove XML editor tokens"
```

---

### Task 2: Strip `XmlEditorPane` — Pure VBA Code Surface (`code_panes.py`)

**Files:**
- Modify: `ribbon_studio/ui/code_panes.py`
- Modify: `ribbon_studio/ui/__init__.py`
- Test: `tests/test_studio_gui.py` (create)

**Interfaces:**
- Consumes: `C_VBA_*`, `C_GUTTER_*`, `C_EDITOR_BG`, `C_SEL_BG`, `C_CODE_FOCUS_BG` from `ribbon_studio.config`
- Produces:
  - `LineNumberGutter(tk.Canvas)` (read-only line numbers, clean `<Destroy>` teardown)
  - `SyntaxHighlighter(text_widget: tk.Text, font_family: str = "Consolas")` (VBA-only syntax highlighting; zero XML regexes or XML tags)
  - `build_code_editor_surface(parent, *, readonly: bool = True, font_family: str = "Consolas", wrap: str = "none") -> tuple[tk.Text, LineNumberGutter, SyntaxHighlighter]`
  - Removes `XmlEditorPane` completely from `code_panes.py` and `ui/__init__.py`

- [ ] **Step 1: Write failing test in `tests/test_studio_gui.py`**

Write `TestPureVbaCodeSurface`:
- `test_xml_editor_pane_removed`: asserts `not hasattr(ribbon_studio.ui, "XmlEditorPane")` and `not hasattr(code_panes, "XmlEditorPane")`.
- `test_vba_code_surface_highlights_and_destroys_cleanly`: creates a withdrawn `tk.Tk`, calls `build_code_editor_surface(root, readonly=True)`, inserts a VBA `Sub RunReport(control As IRibbonControl)`, calls `highlighter.highlight()`, verifies `"vba_kw"` and `"vba_proc"` tags exist, then destroys `root` with zero TclError.

- [ ] **Step 2: Run test to verify it fails**

Run: `python -m unittest tests.test_studio_gui -v`
Expected: FAIL (`XmlEditorPane` still exists).

- [ ] **Step 3: Refactor `ribbon_studio/ui/code_panes.py` to VBA-only surface**

- Remove `XmlEditorPane` (lines ~499–1200), XML regexes, XML tag configurations, and error-line gutter code used only by XML live linting.
- Keep `_OffsetIndexMapper`, `SyntaxHighlighter` (VBA-only), `LineNumberGutter` (with explicit `after_cancel` in `_on_destroy`), and `build_code_editor_surface` (accept optional `language: str = "vba"` for backwards signature compatibility with `dialogs.py` and `macro_manager.py`, ignoring non-VBA modes).
- Update `ribbon_studio/ui/__init__.py` to remove `XmlEditorPane` export.
- Update any `C_XML_STRING` / `C_XML_ATTR` imports in `macro_manager.py` and `main_window.py` (temporary compatibility until Task 5/7) so imports stay clean.

- [ ] **Step 4: Run tests to verify pass**

Run: `python -m unittest discover -s tests -v`
Expected: PASS.

- [ ] **Step 5: Commit**

```powershell
git add ribbon_studio/ui/code_panes.py ribbon_studio/ui/__init__.py ribbon_studio/ui/macro_manager.py tests/test_studio_gui.py
git commit -m "refactor(ui): remove XmlEditorPane and keep lean VBA-only code surface"
```

---

### Task 3: Interactive Full-Width Ribbon Canvas (`preview_pane.py`)

**Files:**
- Modify: `ribbon_studio/ui/preview_pane.py`
- Modify: `ribbon_studio/ui/__init__.py`
- Test: `tests/test_studio_gui.py`

**Interfaces:**
- Consumes: `PvRibbon`, `PvTab`, `PvGroup`, `PvControl` from `ribbon_studio.core.ribbon_preview`; `UIIconVault` from `ribbon_studio.ui.icons`; `create_studio_button`, `SmartHoverTooltip`, `attach_tooltip` from `ribbon_studio.ui.widgets`
- Produces:
  - `LivePreviewPane(tk.Frame)` with constructor:
    ```python
    def __init__(
        self,
        master,
        ui_icons: dict,
        on_select_key: Callable[[str, str], None],
        *,
        on_open_file: Callable[[], None] | None = None,
        on_open_recent: Callable[[str], None] | None = None,
        on_add_tab: Callable[[], None] | None = None,
        on_add_builtin_group: Callable[[], None] | None = None,
        on_add_group: Callable[[str], None] | None = None,
        on_add_control: Callable[[str], None] | None = None,
        on_apply_template: Callable[[str], None] | None = None,
    )
    ```
  - Methods:
    - `update_preview(ribbon: PvRibbon, custom_icons: dict[str, bytes], host_label: str = "Excel", *, has_document: bool = True, selected_key: str | None = None, preserved_tags: list[str] | None = None, recent_files: list[str] | None = None) -> None`
    - `set_selected_key(key: str | None) -> None` (highlights matching tab/group/control slot with `2px` `C_ACCENT` border & `C_RADIO_SELECTED_BG` fill without full rebuild)
    - Removes `LivePreviewDialog` completely.

- [ ] **Step 1: Write failing tests in `tests/test_studio_gui.py`**

Add `TestInteractiveRibbonCanvas`:
- `test_no_document_shows_hero_open_state`: calls `update_preview(PvRibbon(), {}, has_document=False, recent_files=["C:/a.xlsm"])`, verifies hero state frame is mapped and `on_open_file` callback fires when hero button invokes.
- `test_empty_document_shows_onboarding_cards`: calls `update_preview(PvRibbon(), {}, has_document=True)`, verifies 3 onboarding cards (`New Custom Tab`, `Add to Built-in Tab`, `Starter Template`) are visible and invoke their respective callbacks.
- `test_active_ribbon_selection_and_inline_ghost_actions`: renders a custom tab + group + button, asserts clicking the button invokes `on_select_key("button", "btn_Run")`, calling `set_selected_key("btn_Run")` applies active highlight (`C_ACCENT`), and clicking `+ Tab` / `+ Add Group` / `+ Control` invokes `on_add_tab` / `on_add_group` / `on_add_control`.
- `test_preserved_badge_shown_when_advanced_blocks_exist`: passes `preserved_tags=["<qat>", "<backstage>"]`, verifies read-only preserved badge text is rendered cleanly.
- `test_live_preview_dialog_removed`: asserts `not hasattr(preview_pane, "LivePreviewDialog")`.

- [ ] **Step 2: Run test to verify it fails**

Run: `python -m unittest tests.test_studio_gui.TestInteractiveRibbonCanvas -v`
Expected: FAIL.

- [ ] **Step 3: Rebuild `ribbon_studio/ui/preview_pane.py` for docked interactive Proposal A Canvas**

- Remove `LivePreviewDialog` and its export in `ui/__init__.py`.
- Upgrade `LivePreviewPane`:
  - Fixed comfortable height (~155–165px) with clean card border (`C_BORDER`), zero height jumping between empty/active states (UI/UX Pro Max: prevent content jumping).
  - Three clean views switched without destroying pools:
    1. `_hero_frame` (no document): clean single-row hero strip with `Open Office File...` primary button + recent file chips (`cursor="hand2"`).
    2. `_onboarding_frame` (document open, zero tabs/custom UI): 3 tactile Fluent starter cards (`New Custom Tab`, `Add to Built-in Tab`, `Apply Starter Template`) with vector icons and hover border feedback.
    3. `_ribbon_frame` (active ribbon): Tab strip with `+ Tab` ghost chip + right-aligned `Preserved` read-only badge + horizontal scrollable Ribbon band with `+ Add Group` ghost card on custom tabs and compact `+` add-control trigger on custom groups.
  - Maintain `self._slot_by_key: dict[str, dict]` so `set_selected_key(key)` updates active outline immediately (`C_ACCENT` border + `C_RADIO_SELECTED_BG` fill) and auto-switches to the tab containing the selected node.
  - All clickable controls use `cursor="hand2"`, crisp hover transitions, and explicit `<Destroy>` cleanup.

- [ ] **Step 4: Run tests to verify pass**

Run: `python -m unittest discover -s tests -v`
Expected: PASS.

- [ ] **Step 5: Commit**

```powershell
git add ribbon_studio/ui/preview_pane.py ribbon_studio/ui/__init__.py tests/test_studio_gui.py
git commit -m "feat(ui): rebuild LivePreviewPane as docked interactive top Ribbon Canvas"
```

---

### Task 4: Extracted Structure Explorer Pane (`explorer_pane.py`) & Upgraded Visual Properties Inspector (`properties_inspector.py`)

**Files:**
- Create: `ribbon_studio/ui/explorer_pane.py`
- Modify: `ribbon_studio/ui/properties_inspector.py`
- Modify: `ribbon_studio/ui/context_menu.py`
- Modify: `ribbon_studio/ui/__init__.py`
- Test: `tests/test_studio_gui.py`

**Interfaces:**
- Produces:
  - `ExplorerPane(tk.Frame)` in `ribbon_studio/ui/explorer_pane.py`:
    - Owns search filter entry (`set_filter(query: str)`, `clear_filter()`), `TreeGutter`, `ttk.Treeview`, hover action dots, tooltips, sibling drag-and-drop, and Quick Insert footer (`+ Tab`, `+ Group`, `+ Control ▾`).
    - Exposes `refresh(root_node, *, doc_name, xml_part_label, host_icon_key, selected_node)`, `select_node(node)`, `expand_all()`, `collapse_all()`, `update_empty_state(has_doc, recents)`.
    - Zero XML editor references; explicit `<Destroy>` cleanup cancelling tooltip/redraw timers.
  - `PropertiesInspector(tk.Frame)` in `ribbon_studio/ui/properties_inspector.py`:
    - Contextual Header with node icon + **Breadcrumb** (`Tab › Group › Control`) + quick action buttons (`Move Up`, `Move Down`, `Duplicate`, `Delete`).
    - Visual **Segmented Size Toggle** (`Large` | `Normal`) with `cursor="hand2"` and active Sky fill (`C_ACCENT`).
    - Visual **Icon Card** (`32×32` live preview of current `imageMso` hint or Custom PNG + `Built-in...`, `Custom PNG...`, `Clear` chips).
    - Inline **VBA Callback Status Pill** (`Linked • OK`, `Signature needs update`, `Missing in VBA`, `Not linked`) + quick `Manage in VBA Tab` & `Copy Stub` chips.
    - **Collapsible `▸ Advanced` Section** (collapsed by default; expands/remembers toggle state) containing technical fields: `Control ID`, `Position` (`insertAfterMso`/`insertBeforeMso`), `Dynamic Callbacks` (`getEnabled`, `getVisible`, `getLabel`, `getPressed`, `getImage`, `getSupertip`), `keytip`, `screentip`, `sizeString`, and at Document level: `CustomUI Version (2010+ / 2007)`, `startFromScratch`, `onLoad`.
    - Clean `flush_pending_edits()` and `<Destroy>` teardown.
  - `context_menu.py`: removes `"Jump to XML"` menu entry.

- [ ] **Step 1: Write failing tests in `tests/test_studio_gui.py`**

Add `TestExplorerAndVisualInspector`:
- `test_explorer_filter_narrows_tree_and_restores_on_clear`: populates `ExplorerPane` with 2 tabs and 3 buttons, calls `set_filter("Export")`, asserts only matching path rows remain visible, calls `clear_filter()`, asserts all rows return.
- `test_inspector_shows_breadcrumb_size_toggle_and_collapsible_advanced`: selects a `button` node in `PropertiesInspector`, asserts breadcrumb contains `Tab › Group`, segmented Size toggle switches `node.attributes["size"]` between `"large"` and `"normal"`, and `Advanced` section starts collapsed (`is_advanced_expanded() is False`) and expands cleanly when toggled (`set_advanced_expanded(True)`), showing `Control ID` and `Dynamic Callbacks`.
- `test_inspector_flush_pending_edits_commits_label`: edits Label entry without pressing Enter, calls `flush_pending_edits()`, asserts `studio.apply_node_label` (or rename handler) was invoked with new label.
- `test_context_menu_has_no_jump_to_xml`: inspects `ribbon_studio/ui/context_menu.py` behavior / source to assert zero `Jump to XML` commands remain.

- [ ] **Step 2: Run test to verify it fails**

Run: `python -m unittest tests.test_studio_gui.TestExplorerAndVisualInspector -v`
Expected: FAIL (`ModuleNotFoundError: No module named 'ribbon_studio.ui.explorer_pane'`).

- [ ] **Step 3: Implement `explorer_pane.py`, upgrade `properties_inspector.py`, clean `context_menu.py`**

- Create `ribbon_studio/ui/explorer_pane.py` extracting `TreeGutter` and tree rendering/filtering/drag-drop/hover/quick-insert footer cleanly from `main_window.py` (following single-responsibility & clean `<Destroy>` timer teardown).
- Upgrade `ribbon_studio/ui/properties_inspector.py` for the spacious 70% right pane:
  - Breadcrumb + quick structural buttons in header.
  - Segmented Size Toggle widget (`Large` / `Normal`), Visual Icon Card (`32×32` preview), inline VBA link status pill (`_vba_link_status(node)` reading `studio.vba_snapshot`).
  - Collapsible `Advanced` section toggle (collapsed by default) keeping the primary form ultra-clean for non-technical users while still exposing 100% of RibbonX properties (`id`, `Position`, `Dynamic Callbacks`, `keytip`, `screentip`, `sizeString`, `startFromScratch`, `onLoad`, `CustomUI Version`).
- Clean `ribbon_studio/ui/context_menu.py` to remove `"Jump to XML"` and `on_ctx_jump_to_xml`.
- Export `ExplorerPane` in `ribbon_studio/ui/__init__.py`.

- [ ] **Step 4: Run tests to verify pass**

Run: `python -m unittest discover -s tests -v`
Expected: PASS.

- [ ] **Step 5: Commit**

```powershell
git add ribbon_studio/ui/explorer_pane.py ribbon_studio/ui/properties_inspector.py ribbon_studio/ui/context_menu.py ribbon_studio/ui/__init__.py tests/test_studio_gui.py
git commit -m "feat(ui): add ExplorerPane with search/quick-insert and upgrade Visual PropertiesInspector"
```

---

### Task 5: Embeddable VBA Macros Pane (`macro_manager.py`)

**Files:**
- Modify: `ribbon_studio/ui/macro_manager.py`
- Modify: `ribbon_studio/ui/__init__.py`
- Test: `tests/test_studio_gui.py`

**Interfaces:**
- Consumes: `build_code_editor_surface` from `ribbon_studio.ui.code_panes`; `plan_vba_signature_update`, `update_vba_procedure_signature_com`, `analyze_callback_links` from `ribbon_studio.core.vba_com`
- Produces:
  - `MacroManagerPane(tk.Frame)` with:
    - `__init__(self, master, studio, *, update_sig_fn=None)`
    - `refresh(select: RibbonNode | None = None) -> None`
    - `is_writing_vba() -> bool`
    - `badge_summary() -> tuple[str, str]` returning e.g. `("3/4", "warning")` or `("4/4", "success")` or `("", "idle")` for the Workspace Tab badge
  - Keeps `MacroManagerDialog(tk.Toplevel)` as a thin 20-line wrapper hosting `MacroManagerPane` only if opened standalone (or delegates cleanly to switching to the embedded `VBA Macros` tab from `main_window`).

- [ ] **Step 1: Write failing test in `tests/test_studio_gui.py`**

Add `TestEmbeddedMacroManagerPane`:
- `test_macro_pane_embeds_in_frame_and_syncs_selected_node`: instantiates `MacroManagerPane` inside a `tk.Frame` with a mock studio holding a 2-button `ribbon_model` and `VbaProjectSnapshot`, calls `refresh(select=btn1)`, verifies selected control reflects `btn1`, `badge_summary()` reports `("1/2", "warning")`, and `destroy()` exits cleanly.

- [ ] **Step 2: Run test to verify it fails**

Run: `python -m unittest tests.test_studio_gui.TestEmbeddedMacroManagerPane -v`
Expected: FAIL (`ImportError: cannot import name 'MacroManagerPane'`).

- [ ] **Step 3: Refactor `ribbon_studio/ui/macro_manager.py` to expose `MacroManagerPane(tk.Frame)`**

- Move all UI & VBA COM assign/scan/diff/patch logic from `MacroManagerDialog` into `MacroManagerPane(tk.Frame)` (removing the window `Close` button when embedded).
- Add `badge_summary()` computing linked/total callback counts from `analyze_callback_links`.
- Keep `MacroManagerDialog` as a thin wrapper around `MacroManagerPane` for backwards export safety, and export `MacroManagerPane` from `ribbon_studio/ui/__init__.py`.

- [ ] **Step 4: Run tests to verify pass**

Run: `python -m unittest discover -s tests -v`
Expected: PASS.

- [ ] **Step 5: Commit**

```powershell
git add ribbon_studio/ui/macro_manager.py ribbon_studio/ui/__init__.py tests/test_studio_gui.py
git commit -m "refactor(ui): convert MacroManager into embeddable MacroManagerPane"
```

---

### Task 6: Embeddable Custom Icons Pane (`icons_pane.py`) & Tabbed Workspace Container (`workspace_tabs.py`)

**Files:**
- Create: `ribbon_studio/ui/icons_pane.py`
- Create: `ribbon_studio/ui/workspace_tabs.py`
- Modify: `ribbon_studio/ui/__init__.py`
- Test: `tests/test_studio_gui.py`

**Interfaces:**
- Produces:
  - `CustomIconsPane(tk.Frame)` in `ribbon_studio/ui/icons_pane.py`:
    - `__init__(self, master, studio)`
    - `refresh() -> None`
    - `icon_count() -> int`
    - Features: Responsive grid of custom PNG cards (`32×32` preview, ID label, usage count badge `"Used by 2"`), toolbar (`Import PNG...`, `Assign to Selected`, `Delete Selected`), empty state prompt when no custom PNGs loaded, usage check before deleting an icon referenced by controls (with option to clear references on those controls).
  - `WorkspaceTabsPane(tk.Frame)` in `ribbon_studio/ui/workspace_tabs.py`:
    - `__init__(self, master, *, on_before_switch: Callable[[], None] | None = None)`
    - `add_tab(key: str, title: str, widget: tk.Widget, *, icon=None) -> None`
    - `select_tab(key: str) -> None`
    - `active_tab() -> str`
    - `set_badge(key: str, text: str, level: str = "idle") -> None`
    - Fluent 2 segmented/underline tab header with `cursor="hand2"`, active `2px` `C_ACCENT` indicator, live badge pills, and automatic `on_before_switch` hook (calls `properties_inspector.flush_pending_edits()`).

- [ ] **Step 1: Write failing tests in `tests/test_studio_gui.py`**

Add `TestIconsPaneAndWorkspaceTabs`:
- `test_workspace_tabs_switches_and_calls_before_switch_hook`: registers 3 tabs (`properties`, `vba`, `icons`), switches to `vba`, asserts `on_before_switch` fired, `active_tab() == "vba"`, and `set_badge("vba", "3/4", "warning")` updates the tab badge text.
- `test_icons_pane_displays_custom_pngs_and_tracks_usage`: creates a 16x16 PNG in memory, puts it in `studio.custom_icons["logo"]`, references `image="logo"` on a button, calls `pane.refresh()`, verifies `pane.icon_count() == 1` and usage count equals 1.

- [ ] **Step 2: Run test to verify it fails**

Run: `python -m unittest tests.test_studio_gui.TestIconsPaneAndWorkspaceTabs -v`
Expected: FAIL (`ModuleNotFoundError`).

- [ ] **Step 3: Implement `icons_pane.py` and `workspace_tabs.py`**

- Create `ribbon_studio/ui/icons_pane.py` with PIL thumbnail rendering, PNG import validation, `Assign to Selected Control`, `Rename ID`, and safe delete checking references across `studio.ribbon_model`.
- Create `ribbon_studio/ui/workspace_tabs.py` with clean Fluent 2 Light tab header, active underline bar (`C_ACCENT`), semantic pill badges (`success`, `warning`, `error`, `idle`), and `on_before_switch` flush hook.
- Export `CustomIconsPane` and `WorkspaceTabsPane` from `ribbon_studio/ui/__init__.py`.

- [ ] **Step 4: Run tests to verify pass**

Run: `python -m unittest discover -s tests -v`
Expected: PASS.

- [ ] **Step 5: Commit**

```powershell
git add ribbon_studio/ui/icons_pane.py ribbon_studio/ui/workspace_tabs.py ribbon_studio/ui/__init__.py tests/test_studio_gui.py
git commit -m "feat(ui): add CustomIconsPane and WorkspaceTabsPane"
```

---

### Task 7: Rebuild `RibbonDesignerStudio` (`main_window.py`) — Pure-GUI Coordinator

**Files:**
- Modify: `ribbon_studio/ui/main_window.py`
- Test: `tests/test_studio_gui.py`

**Interfaces:**
- Consumes: `LivePreviewPane`, `ExplorerPane`, `PropertiesInspector`, `MacroManagerPane`, `CustomIconsPane`, `WorkspaceTabsPane`, `validate_ribbon_model`, `validate_ribbon_xml`, `model_to_xml`, `xml_to_model`, `read_office_package`, `inject_office_package`, `clean_office_package`
- Produces:
  - Lean `RibbonDesignerStudio(tk.Tk)` with:
    - **Zero XML editor state or menus** (`File`, `Edit`, `Insert`, `Tools` only; `File ▸ XML Exchange` submenu holds `Import XML...`, `Export XML...`, `Copy XML`).
    - **CommandBar:** `Open`, `Save`, `Undo`, `Redo`, `Test in Office (F9)`, right-aligned `Document Status Pill` (`filename • Host • Saved/Unsaved`).
    - **Top Docked `LivePreviewPane`** (full-width, always live, synced both ways with Explorer & Inspector).
    - **Bottom Horizontal `tk.PanedWindow`** (30% `ExplorerPane` | 70% `WorkspaceTabsPane` hosting `Properties`, `VBA Macros`, `Icons`).
    - **Pure-Model State Engine:**
      - `notify_model_changed(action_label: str | None = None)` refreshes Explorer, Top Ribbon Canvas, Properties Inspector, VBA Macros tab + badge, Icons tab + badge, and Document Status in one unified path.
      - Pure-model Undo/Redo using `self.ribbon_model.clone()` (preserving `preserved_blocks` & `_xml_namespace`) — zero XML string round-trip on undo/redo.
      - Dirty tracking comparing `_current_design_signature()` (serialized model tuple + `_xml_namespace` + `_icons_signature()` + `_vba_dirty`).
      - `on_save()` / `on_save_as()` validates `validate_ribbon_model(self.ribbon_model, self.custom_icons)`, serializes via `model_to_xml(self.ribbon_model, namespace=self._xml_namespace)` only when the model has content (tabs or preserved blocks), and writes via `inject_office_package` or `clean_office_package`.
      - `on_import_xml_file()` validates XML via `validate_ribbon_xml`, parses via `xml_to_model`, rejects malformed XML without touching current model/undo stack, and loads valid XML into `self.ribbon_model`.
      - `on_export_xml_file()` and `on_copy_xml()` serialize `self.ribbon_model` via `model_to_xml`.
    - Clean `destroy()` tearing down working copy & all scheduled callbacks cleanly.

- [ ] **Step 1: Write failing end-to-end GUI integration tests in `tests/test_studio_gui.py`**

Add `TestPureGuiStudioEndToEnd`:
- `test_studio_has_no_xml_editor_or_xml_menu`: instantiates `RibbonDesignerStudio()`, asserts `not hasattr(app, "xml_pane")`, `not hasattr(app, "txt_xml")`, `"XML" not in app._menus`, and `app.workspace_tabs.active_tab() == "properties"`.
- `test_open_edit_undo_redo_and_save_roundtrip_with_preserved_blocks`: creates a real temporary `.xlsm` containing `<qat>` + 1 custom tab + 1 button; calls `app.load_office_file(path)`; renames button via visual API, toggles size to `"normal"`, verifies `app.is_dirty()` is `True`, runs `app.on_tree_undo()` then `app.on_tree_redo()`, saves via `app.on_save()`, re-reads the saved `.xlsm` with `read_office_package`, and asserts both the new button label/size AND the `<qat>` block survived intact.
- `test_import_malformed_xml_preserves_existing_model`: loads a valid model, attempts to import broken XML (`"<customUI><broken"`), asserts import returns `False` and existing `ribbon_model` is completely unchanged.
- `test_export_and_copy_xml_generate_valid_customui`: builds a tab + button visually, asserts `_serialize_current_xml()` returns valid CustomUI XML containing the button's ID and label.
- `test_ribbon_canvas_selection_syncs_explorer_inspector_and_vba_tab`: clicks/selects a button via `app.select_node_by_key("button", btn_id)`, asserts `app.selected_node` matches, `app.explorer_pane` selected row matches, `app.properties_inspector._active_node` matches, and switching to `"vba"` tab flushes pending edits and focuses the same control.
- `test_clean_destroy_leaves_zero_work_copy_and_no_tcl_errors`: opens temp file, edits, calls `app.destroy()`, verifies hidden working copy was cleaned up.

- [ ] **Step 2: Run tests to verify they fail**

Run: `python -m unittest tests.test_studio_gui.TestPureGuiStudioEndToEnd -v`
Expected: FAIL (old `main_window.py` still has `xml_pane` and `"XML"` menu).

- [ ] **Step 3: Rebuild `ribbon_studio/ui/main_window.py` cleanly as Pure-GUI Proposal A Studio**

- Replace the monolithic 4,283-line `main_window.py` with a clean, modular ~1,200–1,500-line coordinator wiring:
  - `FlatMenuBar` (`File` including `XML Exchange ▸ Import / Export / Copy XML`, `Edit`, `Insert`, `Tools`).
  - `CommandBar` (`Open`, `Save`, `Undo`, `Redo`, `Test in Office`, Document status pill).
  - Top docked `LivePreviewPane` (full width, fixed vertical band, wired to `on_open_file`, `on_open_recent`, `on_add_tab`, `on_add_builtin_group`, `on_add_group`, `on_add_control`, `on_apply_template`, `select_node_by_key`).
  - Bottom `tk.PanedWindow` (`ExplorerPane` on left 30%, `WorkspaceTabsPane` on right 70% containing `PropertiesInspector`, `MacroManagerPane`, `CustomIconsPane`).
  - Single-source-of-truth `self.ribbon_model` + clone-based Undo/Redo + `notify_model_changed()` + safe OpenXML I/O + clean shutdown.

- [ ] **Step 4: Run the full test suite**

Run: `python -m unittest discover -s tests -v`
Expected: PASS (all unit + GUI integration tests pass with 0 errors and 0 stderr tracebacks).

- [ ] **Step 5: Commit**

```powershell
git add ribbon_studio/ui/main_window.py tests/test_studio_gui.py
git commit -m "feat(ui): rebuild RibbonDesignerStudio as Pure-GUI Visual Studio (Proposal A)"
```

---

### Task 8: Final Polish, Docs/README Update, Real-Runtime Visual Verification & Build Preflight

**Files:**
- Modify: `README.md`
- Modify: `build.py` (verify module list & app metadata match v4.0)
- Test: Full `unittest` suite + real `python app.py` launch & visual verification

**Interfaces:**
- Consumes: Complete v4.0 Pure-GUI codebase from Tasks 1–7

- [ ] **Step 1: Audit dead code & unused imports across `ribbon_studio/`**

Run a PowerShell scan checking that zero references to `XmlEditorPane`, `xml_pane`, `txt_xml`, `LivePreviewDialog`, `find_validation_error_lines`, `C_XML_` remain anywhere in `ribbon_studio/` or `app.py`.

- [ ] **Step 2: Update `README.md` and verify `build.py`**

- Update `README.md` to accurately reflect **Easy Ribbon Designer / Office Ribbon Studio v4.0 (Pure-GUI Visual Studio)**, the Top-First Interactive Ribbon Canvas, Structure Explorer, Tabbed Workspace (`Properties` | `VBA Macros` | `Icons`), and `File ▸ XML Exchange` (`Import / Export / Copy XML`).
- Verify `build.py` dry-check / imports succeed cleanly.

- [ ] **Step 3: Real-environment verification (Root-Cause Engineering Gate)**

- Run full test suite: `python -m unittest discover -s tests -v` -> confirm 100% pass, zero warnings/stderr.
- Launch real GUI window (`python -c "import app; ..."` with real deiconified frame render + `update()` + clean close) to verify real Windows DPI rendering, geometry, zero layout clipping, and zero Tcl/Tk teardown errors.

- [ ] **Step 4: Commit**

```powershell
git add README.md build.py
git commit -m "docs: update README and verify Pure-GUI v4.0 build preflight"
```
