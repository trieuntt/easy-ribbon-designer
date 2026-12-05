# Unified VBA Callback Workbench — Design Spec

**Date:** 2026-12-05
**Status:** Approved (Approach A — Unified Callback Workbench)

## Intent & Problem Statement
Previously, `MacroManagerPane` and `vba_com.py` only verified and updated VBA signatures for primary `onAction`/`onChange` callbacks, while `onLoad` and dynamic `get*` callbacks (`getEnabled`, `getVisible`, `getLabel`, `getPressed`, `getImage`, `getSupertip`, `getText`) were hidden in `Properties > Advanced`, excluded from VBA COM link analysis, and required manual copy-paste into Excel's VBA IDE (`Alt+F11`). Furthermore, the two-dropdown UI (`Control ID` + `Sub`) hid project-wide callback health and lacked direct VBA Sub creation or batch synchronization.

## Goals
1. **Universal RibbonX Callback Coverage:** Support inspection, signature verification, in-place signature updates, and direct Sub stub insertion via Office COM for ALL RibbonX callback types:
   - `onAction` (`button`, `checkBox`, `toggleButton`, `dropDown`, `gallery`)
   - `onChange` (`editBox`)
   - `onLoad` (`customUI`)
   - Dynamic callbacks: `getEnabled`, `getVisible`, `getLabel`, `getPressed`, `getImage`, `getSupertip`, `getText`
2. **Direct COM Write Operations (Working Copy Safe):**
   - **Update Signature** in place (single- or multi-line declarations, preserving comments/indentation, converting `Private` to `Public`).
   - **Insert New Sub** directly into a chosen Standard Module (auto-creating the module, e.g., `modRibbonCallbacks`, with `Option Explicit` when absent; including `Public gRibbon As IRibbonUI` + `InvalidateRibbon` for `onLoad`).
   - **Batch Sync All** (`Sync All`) executing all pending signature updates and missing Sub insertions in a **single** isolated hidden Office COM session.
   - All COM writes strictly target the studio working copy (`.~erd_<name>`), never the original Office document until explicit `Save`.
3. **Unified Callback Workbench UI (Approach A):**
   - Replace the old two-dropdown `MacroManagerPane` with a full Master-Detail Workbench:
     - Top Header: Document & COM status + `Scan VBA` / `Rescan VBA` + `Sync All (N)`.
     - Filter & Target Module bar: `All | Issues | Action | Dynamic` filter pills + editable `Target Module` selector (`modRibbonCallbacks` default).
     - Left Master List: Live status table (`Control`, `Event`, `Status`) showing every Ribbon callback with semantic status (`✓ OK`, `⚠ Sig`, `✕ Missing`, `○ None`, `⚡ Unscanned`) + `+ Add Callback ▾` popover menu.
     - Right Detail Pane: Editable VBA Sub assignment (`Link` / `Clear`), context-aware action bar (`Update Signature in VBA` with Before/After diff, `Insert Sub into VBA`, or `Copy Code`), and syntax-highlighted VBA code/diff viewer.

## Non-Goals
- Full free-form VBA IDE editing inside the app (code viewer remains read-only; edits happen via structured, previewed COM operations).
- Direct mutation of the original Office file on disk without Save.

## Architecture
- `ribbon_studio/core/vba_generator.py`: Add `CallbackBinding` dataclass, `getText` support in `DYNAMIC_CALLBACK_ATTRS`, `extract_all_callback_bindings(root_node, include_unassigned=True)`, and `generate_callback_stub_for_binding(binding)`.
- `ribbon_studio/core/vba_com.py`: Generalize signature matching & `plan_vba_signature_update(..., callback_attr=...)` to cover all callback attributes; add `CallbackStatusItem`, `analyze_all_callbacks()`, `VbaSyncOperation`, `VbaBatchSyncResult`, `sync_vba_callbacks_com()`, and `insert_vba_stub_com()`.
- `ribbon_studio/ui/macro_manager.py`: Rebuild `MacroManagerPane` from scratch as the Unified Callback Workbench with Master-Detail layout, `+ Add Callback ▾` menu, inline Before/After diff & Insert preview, and background-threaded single & batch COM sync.
- `ribbon_studio/ui/main_window.py`: Add helper `apply_callback_binding(node, attr_name, macro_name)` so `MacroManagerPane` can link/add/clear any callback (`onLoad`, `onAction`, `onChange`, `get*`) with full Undo/Redo support.
