# Office Ribbon Studio v5.0 — Lightweight Tree-First Edition

A compact, **zero-dependency** (100% Python Standard Library + native Tkinter/ttk) desktop editor for designing and packaging Custom UI Ribbons (`customUI14.xml` / `customUI.xml`) inside Microsoft Office files (`.xlsm`, `.xlsx`, `.xlam`, `.docm`, `.docx`, `.dotm`, `.pptm`, `.pptx`, `.ppam`).

## Design Highlights
- **Tree-First Compact Window (`900×560`)**: Single 2-pane window with a clean native `ttk.Treeview` (`Structure`) on the left and a data-driven property form on the right.
- **Zero External Runtime Dependencies**: Runs directly on stock Python 3.10+ with `tkinter`/`ttk` — no `Pillow`, no `pywin32`, no custom widget framework.
- **Safe OpenXML Packaging**: Checks file locks, creates a `.bak` backup before first overwrite, verifies ZIP CRC + XML validity, and commits atomically via temp file + `os.replace`.
- **Lossless XML Preservation**: Keeps existing `<commands>`, `<qat>`, `<contextualTabs>`, `<backstage>`, namespaces (`idQ`), and XML comments intact on Save.
- **Built-in Tools**: Live tree search filter, sibling drag-and-drop reorder, Undo/Redo, Copy/Paste/Duplicate, inline DropDown items editor, custom PNG icon attachment, XML viewer/import/export, and 1-click VBA callback stub generator.

## Project Structure

```text
easy_ribbon_designer/
├── app.py                              # Entry point launcher
├── build.py                            # Nuitka standalone EXE compiler
├── run.bat                             # Windows launcher
├── requirements.txt                    # Zero runtime dependencies (stdlib only)
├── ribbon_studio/
│   ├── config.py                       # App metadata, High-DPI, recent files
│   ├── constants.py                    # Namespaces, built-in tabs, imageMso list, templates
│   ├── models/
│   │   └── ribbon_node.py              # RibbonNode hierarchy & ID normalization
│   ├── core/
│   │   ├── office_package.py           # Safe OpenXML ZIP read/inject/clean/verify
│   │   ├── xml_engine.py               # Lossless RibbonNode <-> customUI XML engine
│   │   ├── validator.py                # Model & XML validation
│   │   └── vba_generator.py            # VBA IRibbonControl stub generator
│   └── ui/
│       ├── main_window.py              # Compact main window, menu, toolbar, tools dialogs
│       ├── tree_pane.py                # Native Structure Treeview, filter, drag-drop, context menu
│       └── prop_pane.py                # Data-driven native ttk property inspector
└── tests/                              # Unit & GUI integration tests
```

## Quick Start

```bash
# Run from source
python app.py

# Run test suite
python -m unittest discover -s tests -v

# Build standalone EXE (requires Nuitka + Zstandard)
python build.py
```
