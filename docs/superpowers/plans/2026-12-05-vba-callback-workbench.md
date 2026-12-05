# Unified VBA Callback Workbench Implementation Plan

> **For agentic workers:** Executing inline via `executing-plans` + TDD + `root-cause-engineering` + `verification-before-completion`.

**Goal:** Rebuild VBA macro management into a Unified Callback Workbench supporting direct COM signature updates, Sub insertion, and batch Sync All across all RibbonX callbacks (`onAction`, `onChange`, `onLoad`, `get*`).

**Architecture:** Extend `vba_generator.py` with a unified `CallbackBinding` model covering action + dynamic + `onLoad` callbacks; generalize `vba_com.py` signature rules and add single-session batch COM `sync_vba_callbacks_com()`; rebuild `MacroManagerPane` as a Master-Detail workbench synced with `RibbonDesignerStudio`.

**Tech Stack:** Python 3.14, Tkinter, pywin32 COM (`VBProject.VBComponents`), unittest.

**Spec:** `docs/superpowers/specs/2026-12-05-vba-callback-workbench-design.md`

## Global Constraints
- All COM writes MUST strictly enforce `is_work_copy_path(file_path)` (never mutate original Office file directly).
- Existing public APIs (`extract_ribbon_callbacks`, `analyze_callback_links`, `plan_vba_signature_update`, `update_vba_procedure_signature_com`) remain 100% backward-compatible.
- Zero `try/except pass` hiding logic bugs; background COM operations run off the Tk thread with `queue.Queue` polling and teardown cleanup.
- WCAG AA/AAA Slate & Sky light theme tokens; zero Vietnamese diacritics in `constants.py`.

## Review Focus
1. Updating `onLoad` / `getEnabled` / `getVisible` / `getLabel` / `getPressed` / `getImage` / `getSupertip` / `getText` signatures via COM (including `Private` -> `Public` and multiline declarations).
2. Inserting a brand-new Sub into a non-existent Standard Module (`modRibbonCallbacks`) creates the module with `Option Explicit` and avoids duplicate `Public gRibbon As IRibbonUI` or duplicate Sub insertion on repeat Sync.
3. Batch `sync_vba_callbacks_com()` executes mixed `update_signature` + `insert_sub` operations in ONE COM open/save/close cycle.
4. `MacroManagerPane` handles unscanned state, scanned state with mixed Ready/Mismatch/Missing/Unassigned rows, filter switching, `+ Add Callback ▾`, single Update/Insert, and Sync All cleanly without tearing down or leaking popups.
5. `apply_callback_binding()` records Undo snapshots cleanly for `onLoad`, `onAction`, `onChange`, and `get*` callbacks.

---

### Task 1: Universal Callback Model & Generator (`vba_generator.py`)
**Files:**
- Modify: `ribbon_studio/core/vba_generator.py`, `ribbon_studio/core/__init__.py`
- Test: `tests/test_core_engines.py`
- Implement `CallbackBinding`, add `"getText"` to `DYNAMIC_CALLBACK_ATTRS`, add `extract_all_callback_bindings(root_node, *, include_unassigned=True)` and `generate_binding_stub(binding)`.

### Task 2: Generalized Signature Engine & Batch COM Sync (`vba_com.py`)
**Files:**
- Modify: `ribbon_studio/core/vba_com.py`, `ribbon_studio/core/__init__.py`
- Test: `tests/test_vba_com.py`
- Generalize `_params_match_callback(params, control_type, callback_attr)` & `plan_vba_signature_update(..., callback_attr="onAction")` for `onLoad` + all `get*` + all `onAction`/`onChange`.
- Add `CallbackStatusItem`, `analyze_all_callbacks()`, `VbaSyncOperation`, `VbaBatchSyncResult`, `sync_vba_callbacks_com()`, `insert_vba_stub_com()`.

### Task 3: Rebuild `MacroManagerPane` as Unified Callback Workbench (`macro_manager.py` & `main_window.py`)
**Files:**
- Rewrite: `ribbon_studio/ui/macro_manager.py`
- Modify: `ribbon_studio/ui/main_window.py` (add `apply_callback_binding`, pass through to `macro_pane`)
- Test: `tests/test_studio_gui.py`
- Build Master-Detail workbench: header (`Scan VBA`, `Sync All`), filter pills (`All | Issues | Action | Dynamic`), editable `Target Module` selector, 3-column Callback List Treeview + `+ Add Callback ▾` non-activating menu, right inspector with Link/Clear + context-aware Diff/Insert/Code actions.

### Task 4: TDD Verification, Live Screenshot Audit & Clean Commit
- Run full `python -m unittest discover -s tests -v` (zero errors/failures).
- Capture live screenshot of the redesigned `VBA Macros` tab (unscanned + scanned with Ready/Mismatch/Missing + diff preview) and visually inspect via `read_file`.
- Commit cleanly on `master` (or feature branch per user preference — currently on `master`).
