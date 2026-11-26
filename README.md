# Office Ribbon Studio v3.0

**Office Ribbon Studio v3.0** is a modern **Dual-Engine (Visual Tree & XML Editor)** desktop application for designing, inspecting, and packaging Custom UI Ribbons directly into Microsoft Office files (`.xlsm`, `.xlsx`, `.xlam`, `.docm`, `.docx`, `.dotm`, `.pptm`, `.pptx`, `.ppam`).

Built around **in-place context menus (`Menu Action`)**, **real-time bidirectional sync**, **native Office 2007 (`customUI.xml`) & Office 2010+ (`customUI14.xml`) compatibility**, and **64-icon pixel-snapped vector graphics (`UIIconVault`)**.

---

## 🌟 Key Features

### 1. Clean 25 / 75 Dual-Pane Workspace & Visual Explorer
- **Clean Window Title & Headers**: Window title bar stays concise (`Office Ribbon Studio v3.0`), while the Explorer header displays the active document name + independent `Saved` / `Unsaved` status badge, and the XML header displays the active XML part (`No CustomUI XML`, `customUI.xml`, or `customUI14.xml`) with clickable version switcher and smart hover tooltip.
- **25 / 75 Default Split Ratio**: Tree Explorer takes 25% of the workspace width by default (`min 280px`), leaving 75% (`min 420px`) for comfortable XML editing; dragging the splitter persists the chosen ratio on window resize.
- **Dedicated Left `+` / `-` Gutter & Unified Menu Action Column**:
  - Expand/collapse indicators (`+` / `-`) sit cleanly in a single left gutter column (`TreeGutter`).
  - Each row features a unified 3-bar **Menu Action** vector icon before the node icon (and the document header has its own **Menu Action** button with `Open...`, `Save`, `Save As...`, `Test in Office`, `New Custom Tab...`, `New Group in Built-in Tab...`, **`Expand All`**, **`Collapse All`**, `Manage Icons...`, `Generate All VBA Callbacks...`, and `Remove Custom UI...`).
- **64 Vector Icons Across Standard Sizes (`16, 20, 24, 32, 48, 64` px)**: Powered by Pillow with 4× SSAA supersampling and mirror-safe pixel snapping (`UIIconVault`) — zero blurry OS fallback emojis.

### 2. Full Compatibility: Office 2007 (`customUI.xml`) & Office 2010+ (`customUI14.xml`)
- **Preserves Opened Version**: Opening or importing an Office 2007 file (`customUI/customUI.xml`, namespace `2006/01`) preserves `customUI.xml` end-to-end (Tree edits, XML validation, Export XML, custom PNG icon `.rels` at `customUI/_rels/customUI.xml.rels`, and root `_rels/.rels`).
- **Explicit Compatibility Switching**: Switch anytime between **Office 2010+ (`customUI14.xml`)** and **Office 2007 (`customUI.xml`)** via **XML ▸ CustomUI Version** or by clicking the XML filename header (`lbl_xml_name`).

### 3. Context Actions, Custom PNG Icons & Lossless Round-Trip
- **Full Ribbon Controls**: Tabs (`custom` and built-in `idMso`), Groups, `button`, `dropDown` (with `<item>` manager), `editBox`, `checkBox`, `toggleButton`, `menu`, `splitButton`, and `separator`.
- **Direct Row Actions**: `Rename Label... (F2)`, `Macro Callback` (assign from VBA / enter name / generate callback stub), `Dynamic Callbacks` (`getEnabled`, `getVisible`, `getLabel`, `getPressed`), `Icon Size`, `Display Options`, `Icon (imageMso)` (`200+` built-in `imageMso` picker + custom PNG icons), `Edit Supertip...`, `Position` (`insertAfterMso` / `insertBeforeMso`), `Move Up / Down (Alt+Up / Alt+Down)`, `Duplicate`, `Copy / Paste`, and `Delete (Del)`.
- **Lossless XML Preservation**: Advanced blocks (`commands`, `qat`, `contextualTabs`, `backstage`) are preserved cleanly during Visual Tree edits and highlighted in the XML Editor.

### 4. Macro Manager & Spacious VBA Callback Stub Popup
- **Tools ▸ Macro Manager...**: Scans standard modules and procedures via Office COM (**Scan VBA**), displays live link status badges (`Signature OK`, `Signature needs update`, missing Subs), and supports 1-step VBA Sub signature updates in the hidden working copy (with diff preview).
- **VBA Callback Stub Dialog (`760×520`, resizable)**: Shows ready-to-paste callback stubs for single controls, `onLoad` (`Tools ▸ Set Ribbon onLoad Callback...`), or the full Ribbon (`Generate All VBA Callbacks...`) with one-click **Copy to Clipboard**.

### 5. Live Ribbon Preview & Real-Time Code Sync
- **Tools ▸ Live Preview**: Renders the Ribbon live directly from the XML Editor (`idMso` built-in Excel/Word/PowerPoint tabs, `startFromScratch`, `size="large"`, stacked 16 px columns, `qat`, `contextualTabs`, `backstage`) with interactive element selection and XML line highlighting.
- **Instant XML Tooling**: Line-numbered gutter, syntax highlighting, `Find` / `Replace` / `Go to Line`, `Format XML (Ctrl+Shift+F)`, `Validate Schema (F7)`, and `Sync to Visual (F5)`.

---

## 📁 Project Structure

```text
easy_ribbon_designer/
├── app.py                        # Top-level launcher & public exports
├── build.py                      # Nuitka 5-stage EXE compiler with live progress & SHA-256
├── build_exe.bat                 # Windows launcher for Nuitka EXE build
├── make_icon.py                  # Multi-resolution assets/app.ico generator
├── run.bat                       # Development launcher script
├── requirements.txt              # Runtime dependencies (Pillow, pywin32)
├── requirements-build.txt        # Build tooling guidance (Nuitka, Zstandard, Pillow)
├── assets/
│   └── app.ico                   # Multi-resolution application icon [256–16 px]
├── ribbon_studio/
│   ├── __init__.py
│   ├── config.py                 # Theme tokens, High-DPI, settings & metadata
│   ├── constants.py              # CustomUI namespaces, paths, templates & built-in tabs/icons
│   ├── models/                   # RibbonNode tree model & ID normalization
│   ├── core/                     # OpenXML I/O, XML engine, validator, preview & VBA COM/generator
│   └── ui/                       # Main window, TreeGutter, code panes, context menus, dialogs & icons
├── tests/                        # Unit & end-to-end UI test suite (153 tests)
└── dist/
    └── OfficeRibbonStudio.exe    # Standalone Windows EXE output (created by build.py)
```

---

## 🛠 Quick Start & Build EXE

### 1. Run from Source
Double-click `run.bat` or run:
```bash
python app.py
```

### 2. Run Test Suite
```bash
python -m unittest discover -s tests -v
```

### 3. Build Standalone EXE (Nuitka)
Double-click `build_exe.bat` or run:
```bash
python build.py
```
`build.py` logs 5 tracked stages (`[1/5]` assets -> `[2/5]` dependencies -> `[3/5]` clean temp dirs -> `[4/5]` Nuitka C++/onefile milestones -> `[5/5]` copy `dist/OfficeRibbonStudio.exe` + SHA-256 + cleanup) to both console and `build.log`.

---

## 📋 Detail Tiến Độ (Development Progress — v3.0)

- [x] Modularized architecture under `ribbon_studio/` (`core/`, `models/`, `ui/`) with lossless OpenXML/XML round-trip & safe hidden working-copy editing (`.~erd_*`).
- [x] Full pixel-snapped vector icon system (`UIIconVault` — **64 icons** across `(16, 20, 24, 32, 48, 64)` px), including `action_menu`, `expand_all`, `collapse_all`, and tree hover Sky-glass feedback.
- [x] Explorer UX overhaul: single left `+`/`-` gutter column (`TreeGutter`), unified **Menu Action** button on every row & document header, **Expand All / Collapse All** in document Menu Action, **25 / 75** default workspace split, independent `Unsaved`/`Saved` header label, concise window title without filename.
- [x] Native dual-version CustomUI compatibility: preserves **Office 2007 (`customUI/customUI.xml`)** & **Office 2010+ (`customUI/customUI14.xml`)**, shows `No CustomUI XML` when empty, and supports instant version switching from the XML header or **XML ▸ CustomUI Version**.
- [x] Streamlined VBA tooling: **Scan VBA** via COM in Macro Manager, 1-step Sub signature updater, and enlarged resizable (`760×520`) **VBA Callback Stub** popup (`Copy to Clipboard` / `Close`, removed legacy `.bas` export and COM inject).
- [x] Updated **5-stage Nuitka EXE builder** ([build.py](build.py) / [build_exe.bat](build_exe.bat)) with live phase progress, timings, `pywin32`/`ribbon_studio` checks, SHA-256 verification, and automatic temp artifact cleanup.
- [x] Comprehensive automated test suite: **153/153 tests passing** (`python -m unittest discover -s tests -v`).
