# Office Ribbon Studio v4.0 — Pure-GUI Visual Studio

**Office Ribbon Studio v4.0** (`easy_ribbon_designer`) is a **100% Pure-GUI, Visual-First** desktop application for designing, previewing, binding VBA macros to, and packaging Custom UI Ribbons directly into Microsoft Office files (`.xlsm`, `.xlsx`, `.xlam`, `.docm`, `.docx`, `.dotm`, `.pptm`, `.pptx`, `.ppam`) — **with zero XML coding in the UI**.

XML (`customUI14.xml` / `customUI.xml`) is handled strictly behind the scenes as the OpenXML storage and `Import / Export XML` exchange format, while `RibbonNode` serves as the single source of truth.

---

## Key Features

### 1. Top-First WYSIWYG Interactive Ribbon Canvas
- **Full-Width Docked Live Ribbon**: Runs across 100% of the window width at Office proportions (Excel / Word / PowerPoint host themes, `size="large"`, 3-row stacked normal controls, built-in `idMso` tabs).
- **Direct Visual Interaction**: Click any custom Tab, Group, or Control on the Ribbon to select and edit it immediately; use inline `+ Tab`, `+ Add Group`, and `+` control triggers directly on the Ribbon.
- **Smart Onboarding & Hero States**: Clean quick-open hero when no document is loaded, and 3 starter cards (**New Custom Tab**, **Add to Built-in Tab**, **Starter Template**) when opening a document with no Custom Ribbon yet.
- **Lossless Advanced Block Preservation**: Existing `<commands>`, `<qat>`, `<contextualTabs>`, `<backstage>`, XML comments, and prefixed namespaces (`idQ`) are preserved automatically on Save and indicated via a read-only `Preserved` pill.

### 2. Full-Height Structure Explorer
- **Dedicated Left Pane (`30%`)**: Straight `+`/`-` `TreeGutter`, hover summaries, sibling drag-and-drop reordering, right-click structural menu, and keyboard shortcuts (`F2`, `Del`, `Ctrl+D/C/V`, `Alt+Up/Down`, `Ctrl+Z/Y`).
- **Live Search Filter**: Filter Tabs, Groups, Controls, and assigned Macro names instantaneously.
- **Quick Insert Footer**: `+ Tab`, `+ Group`, `+ Button`, and `+ More ▾` pinned at the bottom of the Explorer.

### 3. Spacious Tabbed Workspace Inspector (`70%`)
- **Properties Tab**: Contextual breadcrumb header (`Tab › Group › Control`) with quick structural actions (`Up`, `Down`, `Duplicate`, `Delete`), tactile **Large / Normal** size toggle, live `32×32` **Visual Icon Card**, inline **VBA Link Status Pill**, and a collapsible **`▸ Advanced`** section (collapsed by default) for technical IDs, anchoring (`insertAfterMso`/`insertBeforeMso`), display flags, `KeyTip`, `ScreenTip`, and dynamic callbacks.
- **VBA Macros Tab (Embedded)**: Scans standard VBA modules via Office COM (**Scan VBA**), displays live badge counts (`ready/total`), previews module code with syntax highlighting, and supports 1-click `IRibbonControl` signature updates with Before/After diff preview.
- **Icons Tab (Embedded)**: Visual `32×32` gallery of embedded custom PNG icons with live usage counts, direct `Assign to Selected`, and safe reference-checked deletion.

### 4. XML Exchange & Safe OpenXML Packaging
- **File ▸ XML Exchange**: `Import XML File...`, `Export XML File...`, and `Copy XML to Clipboard` for external sharing or advanced customization.
- **Native Office 2007 (`customUI.xml`) & Office 2010+ (`customUI14.xml`) Compatibility**: Preserves the document's original schema version automatically and supports explicit switching in Ribbon Design Settings.
- **Safe Editing Contract**: Operates exclusively on a hidden working copy (`.~erd_*`), checks for Office file locks before saving, creates deduplicated session backups, and writes atomically with ZIP CRC + XML verification.

---

## Project Structure

```text
easy_ribbon_designer/
├── app.py                              # Top-level launcher & public exports
├── build.py                            # Nuitka 5-stage EXE compiler with SHA-256 verification
├── build_exe.bat                       # Windows launcher for Nuitka EXE build
├── make_icon.py                        # Multi-resolution assets/app.ico generator
├── run.bat                             # Development launcher script
├── requirements.txt                    # Runtime dependencies (Pillow, pywin32)
├── assets/
│   └── app.ico                         # Multi-resolution application icon [256–16 px]
├── ribbon_studio/
│   ├── config.py                       # Slate & Sky Light WCAG palette, High-DPI, settings
│   ├── constants.py                    # CustomUI namespaces, templates, built-in tabs/icons
│   ├── models/                         # RibbonNode single-source-of-truth model
│   ├── core/                           # OpenXML I/O, XML engine, model/XML validator, preview, VBA COM
│   └── ui/
│       ├── main_window.py              # Pure-GUI Proposal A Studio coordinator
│       ├── preview_pane.py             # Docked full-width interactive Ribbon Canvas
│       ├── explorer_pane.py            # Structure Explorer + TreeGutter + filter + quick insert
│       ├── workspace_tabs.py           # Fluent 2 tabbed workspace container with badges
│       ├── properties_inspector.py     # Visual Properties Inspector with collapsible Advanced
│       ├── macro_manager.py            # Embeddable VBA Macros workspace pane
│       ├── icons_pane.py               # Embeddable Custom PNG Icons gallery pane
│       ├── code_panes.py               # Lean read-only VBA code surface & highlighter
│       ├── context_menu.py             # Minimal structural context menus
│       ├── dialogs.py                  # IconPicker, NewNode, DropdownItems, VBA Stub dialogs
│       ├── icons.py                    # 4x SSAA pixel-snapped vector UIIconVault
│       └── widgets.py                  # FlatMenuBar, StudioButton, FlatSelector, Tooltips
└── tests/                              # Unit & real Tkinter GUI integration suite
```

---

## Quick Start & Build

### 1. Run from Source
```bash
python app.py
```

### 2. Run Test Suite
```bash
python -m unittest discover -s tests -v
```

### 3. Build Standalone EXE (Nuitka)
```bash
python build.py
```
