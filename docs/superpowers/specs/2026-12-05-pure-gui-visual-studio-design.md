# Easy Ribbon Designer v4.0 — Pure-GUI Visual Studio Design Spec

**Date:** 2026-12-05  
**Status:** Proposed for execution  
**Scope:** Complete removal of the XML Editor UI & dual-engine synchronization layer; full rebuild of the desktop GUI into a 100% Visual-First Office Ribbon Studio (Proposal A), keeping XML strictly as a hidden Core I/O & Import/Export format.

---

## 1. Product Intent & Why

`easy_ribbon_designer` is meant to be the **easiest visual designer** for Microsoft Office Custom Ribbons (`.xlsm`, `.xlsx`, `.xlam`, `.docm`, `.docx`, `.pptm`, `.pptx`, ...). Previously, 75% of the main window was occupied by a raw XML code editor (`XmlEditorPane`), forcing a complex dual-engine sync layer (`RibbonNode` tree ↔ XML text) while hiding the actual Live Ribbon Preview in a popup window and cramping both the Explorer Tree and Properties Inspector into a narrow 25% left column.

By removing the XML UI layer completely:
- `self.ribbon_model` (`RibbonNode` tree) becomes the **Single Source of Truth**.
- All bidirectional sync conflicts, unsynced-edit prompts, regex XML linting, and raw XML jargon disappear from the UI.
- The freed screen real estate is re-architected around the **actual horizontal geometry of an Office Ribbon**: full-width Interactive Ribbon Canvas on top, full-height Structure Explorer on the bottom-left, and a spacious Tabbed Visual Workspace (`Properties` | `VBA Macros` | `Icons`) on the bottom-right.

---

## 2. Goals, Non-Goals & Constraints

### Goals
1. **100% Pure-GUI Workflow:** Users design Tabs, Groups, Controls, Icons, and VBA Macro bindings visually without ever reading or typing XML.
2. **Single Source of Truth:** `self.ribbon_model` drives Live Preview, Explorer Tree, Properties Inspector, Undo/Redo, Dirty Detection, Macro Link Analysis, and OpenXML Save.
3. **Top-First WYSIWYG Layout (Proposal A):**
   - Full-width Interactive Ribbon Canvas docked permanently at the top (~155px).
   - Direct click-to-select on Ribbon elements with visual active outline + inline ghost `+ Tab`, `+ Group`, `+ Control` actions + Smart Empty-State onboarding cards.
   - Resizable bottom workspace: Left `ExplorerPane` (30%, with live search filter & quick-insert footer) + Right `WorkspaceTabsPane` (70%: `Properties` | `VBA Macros` | `Icons`).
4. **XML Exchange Preserved at Core:** `File ▸ XML Exchange` provides `Import XML...`, `Export XML...`, and `Copy XML`, backed by `core/xml_engine.py` and `core/validator.py`. Lossless `preserved_blocks` (`<commands>`, `<qat>`, `<contextualTabs>`, `<backstage>`, comments, `idQ` namespaces) continue to round-trip safely.
5. **Modular, Lean UI Codebase:** Decompose the monolithic 4,283-line `main_window.py` into focused UI modules with explicit lifecycles and zero teardown errors.
6. **Root-Cause Engineering:** Every defect fixed at its invariant layer; zero `try/except pass` band-aids, zero timing hacks.

### Non-Goals
- No XML text editor, XML syntax highlighter, XML Find/Replace/Go-To-Line, or XML schema gutter anywhere in the UI.
- No visual editing of `<backstage>`, `<qat>`, `<contextualTabs>`, or `<commands>` (preserved losslessly and surfaced as a read-only info badge; advanced users can Export/Import XML).
- No Dark Mode or third-party GUI framework swap (remains native Python + Tkinter + Pillow + pywin32 with WCAG AA/AAA Slate & Sky Fluent 2 Light tokens).

### Global Constraints
- **Language / Runtime:** Python 3.10+, Tkinter/ttk, Pillow, pywin32 (Windows). Zero new pip dependencies.
- **Design System (UI/UX Pro Max + Slate & Sky Fluent 2 Light):**
  - Keep WCAG AA/AAA contrast ratios (`>= 4.5:1` for text & active controls, verified by `test_wcag_contrast_ratios_hold`).
  - Zero emoji icons in UI chrome — 100% pixel-snapped vector icons from `UIIconVault`.
  - `cursor="hand2"` on all clickable chips, tabs, cards, and buttons.
  - Tactile hover/focus feedback without layout shift; crisp `1px` `C_BORDER_FOCUS` on active inputs.
  - Clear visual hierarchy using `Segoe UI` integer sizes (`8, 9, 10, 11`) and `Consolas` strictly for read-only VBA code preview & stubs.
  - Concise, action-oriented English UI copy (matches existing tests: `test_constants_contain_no_vietnamese_diacritics`).
- **Safety Contract:** Hidden working copy (`.~erd_*`), atomic ZIP writes with double verification, Office lock detection, and deduplicated session backups remain intact.

---

## 3. UI Architecture & Screen Layout (Proposal A)

```text
+---------------------------------------------------------------------------------------+
| MenuBar: File  Edit  Insert  Tools                                                    |
+---------------------------------------------------------------------------------------+
| CommandBar: [Open] [Save] | [Undo] [Redo] | [Test in Office F9]    [Doc Pill] [Badge] |
+---------------------------------------------------------------------------------------+
| INTERACTIVE RIBBON CANVAS (Full-width, fixed ~155px, horizontal scroll when wide)     |
|  Tabs: [Home] [Insert] [*My Tools*] [+ Tab]                      [Preserved: QAT]     |
|  +-----------------------+  +-----------------------------+  +----------------------+ |
|  | [Icon]   [Icon] Opt 1 |  | [Icon]  [Icon] Export       |  |    + Add Group       | |
|  |  Run     [Icon] Opt 2 |  |  Sync   [Icon] Settings     |  |                      | |
|  |  Report  [v] Mode     |  |         [+ Control]         |  |                      | |
|  |      Main Actions     |  |           Tools             |  |                      | |
|  +-----------------------+  +-----------------------------+  +----------------------+ |
+-------------------------------+-------------------------------------------------------+
| STRUCTURE EXPLORER (~30%)     | WORKSPACE INSPECTOR (~70%)                            |
| [Search controls...       x]  | [ Properties ]  [ VBA Macros (3/4) ]  [ Icons (2) ]   |
|                               +-------------------------------------------------------+
| v Book1.xlsm                  |  Button: Run Report  (My Tools > Main Actions)        |
|   v Tab: My Tools             |  [Up] [Down] [Duplicate] [Delete]                     |
|     v Group: Main Actions     |                                                       |
|       > [btn] Run Report      |  APPEARANCE                                           |
|         [btn] Opt 1           |   Label:   [ Run Report                           ]   |
|         [dd]  Mode            |   Size:    [ Large (32px) | Normal (16px) ]           |
|     v Group: Tools            |   Icon:    [32px Preview] [Built-in...] [PNG...] [x]  |
|       ...                     |   Tooltip: [ Generate monthly sales summary...    ]   |
|                               |                                                       |
|                               |  ACTION & MACRO                                       |
|                               |   Macro:   [ modReport.RunMonthly v ] [VBA] [Stub]    |
|                               |   Status:  ● Linked in VBA (Signature OK)             |
|                               |                                                       |
|                               |  ▸ Advanced (ID, Position, Dynamic Callbacks, ...)    |
| [+ Tab] [+ Group] [+ Control] |                                                       |
+-------------------------------+-------------------------------------------------------+
| StatusBar: Ready                                Excel (.xlsm) • 1 Tab • 2 Groups      |
+---------------------------------------------------------------------------------------+
```

### Key State Views on the Top Ribbon Canvas
1. **No Document Open:** Centered clean hero strip with `Open Office File...` primary button + up to 4 recent files chips.
2. **Document Open, No Custom UI Yet (Smart Onboarding):** Three clickable starter cards directly inside the Ribbon band:
   - **New Custom Tab** (creates a custom tab & group immediately)
   - **Add to Built-in Tab** (adds a group into `Home` / host built-in tab)
   - **Starter Template** (applies a ready-to-use template)
3. **Active Ribbon Design:** Full Office-accurate horizontal Ribbon with:
   - Active selection highlight ring (`2px` `C_ACCENT` border + `C_RADIO_SELECTED_BG` tint) synced both ways with Explorer Tree.
   - Ghost `+ Tab` pill at the end of the tab strip.
   - Ghost `+ Add Group` card at the end of the active custom tab (or built-in tab).
   - Ghost `+ Control` action chip inside the active custom group.
   - Read-only `Preserved` pill on the tab bar right edge if `<commands>`, `<qat>`, `<contextualTabs>`, or `<backstage>` blocks exist.

---

## 4. Module Decomposition

| Module | Action | Responsibility |
|---|---|---|
| `ribbon_studio/ui/code_panes.py` | **Replace / Simplify** | Remove `XmlEditorPane` (~700 lines) and XML syntax highlighting. Keep lean VBA-only `LineNumberGutter`, `SyntaxHighlighter(language="vba")`, and `build_code_editor_surface(language="vba")` for VBA Macros & Stubs. |
| `ribbon_studio/core/validator.py` | **Simplify** | Remove `find_validation_error_lines` (XML editor gutter helper). Keep `validate_ribbon_xml` for Import XML and pre-save integrity verification. Add `validate_ribbon_model(root_node, custom_icons)` for pure-model checks. |
| `ribbon_studio/ui/preview_pane.py` | **Rebuild / Upgrade** | Docked full-width `LivePreviewPane` with active selection highlight, inline `+ Tab` / `+ Group` / `+ Control` callbacks, Smart Empty-State onboarding strip, and no-document hero state. Remove standalone `LivePreviewDialog`. |
| `ribbon_studio/ui/explorer_pane.py` | **Create** | Extracted `ExplorerPane(tk.Frame)` owning `TreeGutter`, `ttk.Treeview`, live search filter bar, drag-and-drop sibling reorder, row hover menu button, tooltips, and Quick Insert footer (`+ Tab`, `+ Group`, `+ Control ▾`). |
| `ribbon_studio/ui/properties_inspector.py` | **Upgrade** | Spacious visual inspector: contextual breadcrumb + action strip (`Up`, `Down`, `Duplicate`, `Delete`), Visual Icon Card (`32px` preview + `Pick Built-in` / `Custom PNG` / `Clear`), Segmented Size Toggle (`Large` / `Normal`), inline VBA link status pill + `Open in VBA Tab`, and collapsible `Advanced` section (`ID`, `Position`, `Dynamic Callbacks`, `keytip`, `screentip`, `sizeString`, `CustomUI Version`, `startFromScratch`). |
| `ribbon_studio/ui/macro_manager.py` | **Refactor** | Extract embeddable `MacroManagerPane(tk.Frame)` for Workspace Tab 2 (auto-syncs with selected control, live status badge `(linked/total)`). Remove modal-only assumptions while preserving full COM scan, diff preview, and 1-click signature patch. |
| `ribbon_studio/ui/icons_pane.py` | **Create** | Embeddable `CustomIconsPane(tk.Frame)` for Workspace Tab 3: visual icon gallery (`32px` cards), Import PNG, Rename ID, Assign to Selected Control, Delete with usage warning. |
| `ribbon_studio/ui/workspace_tabs.py` | **Create** | Clean Fluent 2 tabbed container hosting `Properties`, `VBA Macros`, and `Icons` panes with live badge counts and clean focus flush on tab switch. |
| `ribbon_studio/ui/main_window.py` | **Rebuild** | Lean coordinator (~1,300 lines, down from 4,283): single-source-of-truth `ribbon_model`, clone-based Undo/Redo, CommandBar + MenuBar (`File ▸ XML Exchange` for Import/Export/Copy XML), Top Ribbon Canvas + Bottom PanedWindow (`ExplorerPane` | `WorkspaceTabsPane`), StatusBar. |
| `ribbon_studio/ui/context_menu.py` | **Clean** | Remove `Jump to XML` action and any XML editor references; keep clean structural actions. |
| `ribbon_studio/config.py`, `app.py`, `ribbon_studio/ui/__init__.py`, `ribbon_studio/core/__init__.py` | **Clean** | Remove dead XML-editor exports (`XmlEditorPane`, `LivePreviewDialog`, `find_validation_error_lines`, `C_XML_*` if unused — keeping `C_VBA_*` and WCAG tests clean). |

---

## 5. Verification Strategy

1. **Core & Model Unit Tests (`tests/test_config_models.py`, `tests/test_core_engines.py`, `tests/test_ribbon_preview.py`, `tests/test_vba_com.py`):** Update removed XML-token/gutter assertions and add `validate_ribbon_model` + pure-model round-trip tests.
2. **Real GUI Integration Tests (`tests/test_studio_gui.py`):**
   - Launch `RibbonDesignerStudio` in real Tkinter, assert zero XML editor widgets/menus exist.
   - Test Empty State → Smart Onboarding (`New Custom Tab`, `Apply Starter Template`).
   - Test Ribbon Canvas click-to-select ↔ Explorer Tree ↔ Properties Inspector ↔ VBA Macros Tab sync.
   - Test Visual Properties edits (Label, Segmented Size Toggle, Icon, Collapsible Advanced section, `flush_pending_edits`).
   - Test Explorer live search filter, drag/move reorder, duplicate, copy/paste, and pure-model Undo/Redo (preserving `preserved_blocks`).
   - Test `Icons` tab (add PNG, assign to button, delete).
   - Test `File ▸ XML Exchange` (`Import XML`, `Export XML`, `Copy XML`) and full `.xlsm` Open → Edit → Save → Re-open lossless round-trip.
   - Verify clean `destroy()` with zero unhandled Tk callbacks or stderr tracebacks.
3. **Real Runtime Smoke Test:** Launch `python app.py` briefly and verify clean startup, layout geometry, and clean exit.
