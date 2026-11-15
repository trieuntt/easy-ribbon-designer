# Office Ribbon Studio v3.0

**Office Ribbon Studio v3.0** is an advanced, ultra-clean, and modern **Context-Driven Dual-Engine (Visual Tree & XML/VBA Studio)** desktop application for designing and injecting custom Ribbon UIs directly into Microsoft Office files (`.xlsm`, `.xlam`, `.pptm`, `.ppam`, `.docm`, `.dotm`).

Equipped with **in-place right-click context menus**, **real-time smart hover tooltip cards**, real-time two-way synchronization, and core powers inspired by **Office RibbonX Editor**.

---

## 🌟 Key Features & Innovations

### 1. In-Place Right-Click Context Menu & Unified 16x16 Vector Icon System
- **100% Vertical Space**: The Ribbon Treeview expands to the full height of the workspace, completely eliminating the cramped bottom property inspector and bottom toolbar clutter.
- **Explorer Actions**: every row has its own menu - right-click it, click its `⋯` button (shown on the hovered / selected row) or press `Shift+F10` / Menu key. The file row offers Open... / Save / Save As... / **New Custom Tab...** / **New Group in Built-in Tab...** / Manage Icons... / Remove Custom UI...; Tab, Group and control rows offer Rename Label... / Move Up / Move Down / Delete and their own actions (shortcuts: `F2`, `Alt+Up/Down`, `Del`). A native **menu bar** serves both panes: **File** (Open... `Ctrl+O`, Close `Ctrl+W` - asks to save unsaved changes, then returns to the empty workspace, Save `Ctrl+S`, Save As... `Ctrl+Shift+S`, Remove Custom UI..., Exit) · **Edit** (acts on the selected row: Rename Label... `F2`, Change XML ID..., Move Up / Down `Alt+Up/Down`, Delete `Del`) · **Insert** (New Custom Tab..., New Group in Built-in Tab..., Add Group inside Tab..., Insert Control ▸) · **XML** (Sync to Visual `F5`, Validate Schema `F7`, Format XML `Ctrl+Shift+F`, Copy XML) · **Tools** (Live Preview, Macro Manager..., Manage Icons...). The XML Editor also features its own native **right-click context menu** (Undo, Redo, Cut, Copy, Paste, Delete, Select All, Sync to Visual, Validate Schema, Format XML, Copy XML). Below it, one row on the window background: the **status line** (no card) reports actions, progress, results and errors in a single line - selecting a row or a preview element does not change it, and a message's detail (paths, error text) shows when hovering the line. The right pane is always the XML Editor. Every button shares one grey style: grey surface + dark text, a darker grey on hover, dimmed text when disabled. The app name and version live in the window title bar. Explorer and code panes split 40 / 60 by default; drag the gap between them to resize (the ratio is kept when the window is resized; Explorer ≥ 320 px, code ≥ 420 px).
- **Unified 16x16 Vector Icon System (Zero Blurry Emojis)**: 
  - Every icon in the application - context menus, Treeview nodes and Live Preview - is powered by `UIIconVault`. Action buttons (Assign / OK / Cancel...) are **text-only**, the text centred horizontally and vertically; all buttons share one height.
  - Generates 44 crisp, pixel-perfect 16x16 RGBA vector icons using Pillow with full alpha transparency.
  - The Explorer tree (node icons + expand arrows) uses the icons scaled with the display DPI (16 px at 100%, 24 px at 150%), never taller than the row, so rows keep their height. Context menus stay 16 px.
  - Eliminates all inconsistent, blurry OS fallback emojis (`✏️`, `⚡`, `📐`, `🗑`, `🏢`, `⭐`, `🛡️`).
  - Zero performance lag and zero bundle bloat (< 8 KB total in memory).
- **Direct Context Actions on Any Control**:
  - `Rename Label... (F2)` - changes the label only; the XML ID stays (the status line points it out when the ID was made from the old label)
  - `Macro: <name> ▸ Assign from VBA ▸ Module ▸ Sub | Generate Callback Stub... | Enter Macro Name... | Clear Macro` (Assign from VBA lists Subs by module with signature checks & 1-step auto-update prompt; Generate Callback Stub opens a popup with copy-ready VBA code)
  - `Icon Size ▸ Large (Big Icon) | Normal (Small Icon)`
  - `Display Options ▸ Show Label | Show Icon`
  - `Icon (imageMso) ▸ Quick Presets | Search 200+ Icons...`
  - `Edit Supertip (Tooltip)...`
  - `Change XML ID...` - refused when the ID is already used; asks first when the old ID appears in the file VBA (e.g. `If control.Id = "..."`)
  - `Insert Control ▸ Button... | DropDown... | EditBox... | Separator | Menu... | CheckBox... | ToggleButton...`
- **Adding asks for a name**: New Custom Tab, New Group in Built-in Tab, Add Group inside Tab and Insert Control open a *Label + XML ID* dialog (plus *Built-in tab* and *Position* where they apply). The ID is made from the label as you type - type prefix + PascalCase words without diacritics (`Xuất báo cáo` → `btn_XuatBaoCao`; prefixes `tab_ grp_ btn_ dd_ eb_ chk_ tgl_ mnu_`), `_2`, `_3`... when taken - and can be edited before OK (OK stays off while the label is empty or the ID is invalid or already used). Nothing else is added for you: no first Group, no sample items or sub-buttons, no placeholder macros (assign them via Macro Manager). A Separator needs no name. An empty Tab or Group shows a muted *Empty - right-click → ...* row, since Office does not show it until it has content.
  - `Move Up (Alt+Up) | Move Down (Alt+Down)`
  - `Delete (Del)`

### 2. Custom PNG Icon Manager & Embedding
- **Embed Custom PNGs into Office**: Dedicated icon manager (*Tools ▸ Manage Icons...*, or *Manage Icons...* in the file row menu) to import company logos and custom icons with alpha transparency.
- **Automatic Packaging**: Injects icons into `customUI/images/<icon_id>.png` and generates `customUI/_rels/customUI14.xml.rels` automatically.
- **Seamless Re-import**: Opening an existing Office file automatically extracts any embedded custom PNG images back into the Icon Manager.

### 3. Custom Tabs and Groups in Built-in Tabs (`idMso`, `insertAfterMso` / `insertBeforeMso`)
- **New Custom Tab...** (file row, or *New Custom Tab (after this one)...* on a tab): Label + XML ID + **Position** - end of the Ribbon, or after / before a built-in tab (`insertAfterMso` / `insertBeforeMso`). Change it later with the tab's **Position ▸ After ▸ / Before ▸ / End of the Ribbon** (*Other built-in ID...* for any idMso).
- **New Group in Built-in Tab...** (file row): **Built-in tab** (Home, Insert, Data...) + Label + XML ID + **Position** in that tab - end of the tab, or after / before one of its groups (e.g. after *Font* = `insertAfterMso="GroupFont"`). The design keeps one node per built-in tab (`Tab: Home [built-in]`): a second group for Home goes into the same node. *Add Group inside Tab* on that node asks the position too; a group in a built-in tab has **Position in Tab ▸**.
- A built-in tab node keeps Office's label and ID: no Rename / Change ID / Position; **Remove from Design** removes it with its custom groups. (The former *Tab Mode (Custom / Built-in)* switch is gone.)
- Built-in tab and group lists: Excel's main tabs and groups; for Word / PowerPoint documents the common tabs (Home, Insert, Review, View, Developer, Add-ins) with *End of the tab* or *Other built-in ID...* for group positions.

### 4. Interactive Data Controls: DropDown & EditBox
- **`dropDown` (Interactive List)**: Configure dropdown menus with customizable `<item>` options and automatic VBA selection callbacks `(control, id, index)`.
- **`editBox` (Text Input Field)**: Add text input fields directly to the Ribbon with `onChange` callbacks for search, filtering, and parameter inputs.

### 4b. Macro Manager (Control → VBA Sub)
A dedicated, non-modal window — opened via **Tools ▸ Macro Manager...** or from any control's context menu `Macro ▸ Assign from VBA...` (opens with that control preselected). It links Subs that exist in the file VBA; custom names can also be typed with `Macro ▸ Enter Macro Name...`.
- **Clean Single-Line Explorer Treeview**: Every row in the Treeview keeps a clean, standard 1-line display with 16x16 vector icons, maximizing readability and vertical space.
- **Cascading Context Menu**: Right-clicking a control row or clicking its `⋯` button provides direct access:
  - `Macro: <name> ▸ Assign from VBA...` (opens the Macro Manager)
  - `Macro: <name> ▸ Enter Macro Name...` (prompt for manual macro name)
  - `Macro: <name> ▸ Clear Macro` (unlinks the callback)
- **Macro Manager Architecture**:
  - **Header**: Displays the open document file name, live VBA COM scan status/progress, and the **Scan VBA Project** button.
  - **Block 1 - Assign Controls**: Row 1 has `[Control ID ▾]` > `[Sub · File VBA ▾]` > `[Assign]`; Row 2 shows the selected control's `ID`, `Label`, and current `Macro` status (with `UIIconVault` vector icon and semantic color) alongside `[Clear Macro]` (with confirmation dialog).
  - **Block 2 - VBA Code Preview**: Displays the source code of the selected procedure with syntax focus highlighting and signature verification badge (`Signature OK for <id>` / `Signature needs update` / `Also called by <id>`).
  - **1-Step Signature Updater**: Automatically updates procedure declarations via Office COM when assigning macros that need IRibbonControl parameters, with real-time before/after diff preview.
- **Native XML Editor Context Menu**:
  - Right-clicking (or pressing `Shift+F10` / `Menu`) inside the XML Editor opens a comprehensive context menu: Undo (`Ctrl+Z`), Redo (`Ctrl+Y`), Cut (`Ctrl+X`), Copy (`Ctrl+C`), Paste (`Ctrl+V`), Delete, Select All (`Ctrl+A`), Sync to Visual (`F5`), Validate Schema (`F7`), Format XML (`Ctrl+Shift+F`), Copy XML.

### 5. Interactive Two-Way Code Highlighting (Tree / Live Preview ⟷ XML Editor)
- **Automatic Soft-Focus Highlight**: Selecting any Tab, Group, Button, Dropdown, EditBox, or Preserved Block on the visual tree or in the Live Preview automatically locates, centers, and softly highlights (`#e0f2fe`) the corresponding XML element in the XML Editor.
- **Interactive Live Preview**: Clicking tabs or control buttons inside the Live Preview ribbon immediately selects that control in the tree and highlights its code in the XML Editor.
- **Instant XML Navigation**: Right-click any element and choose `📝 Jump to Line in XML Editor` to scroll the XML Editor to the tag and highlight it.
- **Preserved Block Navigation**: Clicking any preserved block status badge (`🛡️ Commands Interception`, `⭐ QAT`, `📑 Contextual Tabs`, `📂 Backstage`) highlights and scrolls directly to that XML compartment.

### 6. Powers from Office RibbonX Editor
- **Modern Office Default**: Fully standardized on **Office 2010 – 2024 / Microsoft 365 (`customUI14.xml`)**.
- **Real-Time XML Syntax Highlighting**: Distinguishes tags, attributes, string literals, brackets, and comments in distinct high-contrast colors.
- **XML Schema & Duplicate ID Validator**: Scans for malformed XML and duplicate control IDs (the #1 cause of hidden Ribbon errors in Excel/Word) and reports exact line numbers.

### 7. Dual-Engine Real-Time Synchronization & Backwards File Import
- **Two-Way Backwards Reading of Existing Files**: Fully opens existing Office documents (`.xlsm`, `.xlsx`, `.xlam`, `.docm`, `.docx`, `.pptm`, `.pptx`), detects and extracts existing `customUI/customUI14.xml` (Office 2010+) or `customUI/customUI.xml` (Office 2007), reconstructs the entire visual tree, populates the XML editor; the Macro Manager shows a ready-to-use callback stub for any macro not yet in the file VBA.
- **Visual to Code**: Modifying controls in the tree or context menu instantly regenerates formatted Ribbon XML (an open Macro Manager follows the change).
- **Code to Visual**: Editing or pasting custom XML and **XML ▸ Sync to Visual** (`F5`) instantly rebuilds the visual tree (the Live Preview already follows the XML).
- **Maximized Startup**: Starts automatically in maximized window state (`zoomed`) for an immediate expansive workspace.

### 8. Live Ribbon Preview & Full Slate Theme Consistency
- **Own window**: *Tools ▸ Live Preview* opens a non-modal window - a wide, short rectangle sized to the drawn Ribbon (at least 720 px, at most 85% of the screen; wider ribbons scroll sideways), centred over the studio. Choosing it again brings the same window to the front; `Esc` closes it. The XML Editor stays visible next to it.
- **Drawn from the XML Editor**: the preview parses the customUI XML itself (the content Save writes), so manual XML edits show up as you type (debounced; redrawn while the Live Preview window is open). Invalid XML keeps the last valid drawing under a red banner.
- **Office RibbonX layout rules**: `size="large"` controls (button, toggleButton, splitButton, menu, dynamicMenu, gallery) take a whole column with a 32 px icon; other controls stack 3 per column with 16 px icons; `separator` ends a column; `box` (horizontal row / vertical column), `buttonGroup` (joined, image-only unless `showLabel="true"`), `dialogBoxLauncher` (arrow on the group label); `visible`, `enabled`, `showLabel`, `showImage`, `sizeString`, `get*` callbacks (shown in italics); splitButton takes its inner button's label and image.
- **Built-in Ribbon (Excel)**: Excel's main tabs and groups are drawn as muted placeholders; `idMso` tabs/groups modify them (`visible="false"` hides), custom tabs/groups land where `insertAfterMso` / `insertBeforeMso` / `insertAfterQ` / `insertBeforeQ` say (else at the end; an unknown target is reported), `startFromScratch` hides built-in tabs. Word / PowerPoint documents show a single built-in placeholder per referenced tab.
- **QAT, contextual tabs, commands, backstage**: the `<qat>` strip, contextual tabs (colored, with their tabSet), and chips for repurposed `<command>`s, `<backstage>` and `startFromScratch`.
- **Icons**: custom PNGs (`image=`) are drawn; `imageMso` uses the studio's own vector icons at 16 / 32 px (closest match by name, else the control type) - Office's bitmaps cannot be read out-of-process (`CommandBars.GetImageMso` fails over COM). The imageMso name is in each control's tooltip.
- **Unified Modern Scrollbars**: Both vertical and horizontal scrollbars across Treeview, XML Editor, Macro Manager, and Live Preview share the identical high-contrast Slate & Sky flat styling.
- **Scrollable Preview Canvas**: Supports ribbons with numerous groups without clipping.

### 9. Refined Clean High-Contrast Slate & Sky Theme
- Modern WCAG AAA/AA compliant palette, 1px crisp borders, interactive row hover highlights (`#f0f6fa`) across the Visual Treeview, custom flat 9-slice comboboxes, and multi-resolution Windows 11 Fluent icons loaded via Win32 API.

---

## 📁 Project Structure

```text
easy_ribbon_designer/
├── assets/
│   └── app.ico             # High-DPI multi-resolution icon [256-16 px]
├── app.py                  # Main application source (Context-Driven Studio)
├── make_icon.py            # High-resolution vector icon generator
├── run.bat                 # One-click launcher script
├── build.py                # Nuitka C++ compilation driver
├── build_exe.bat           # Standalone single-file EXE compiler launcher
├── requirements.txt        # Runtime deps, exact pins (Pillow, pywin32) - install once
├── requirements-build.txt  # Build/icon tooling (Nuitka, zstandard, PyQt5) - pin before use
└── README.md               # Documentation
```

---

## 🛠 Quick Start Guide

### 1. Launching the Studio
Double-click `run.bat` or run via terminal:
```bash
python app.py
```

### 2. Context-Driven Workflow
1. Click **"Open..."** to choose your Office document `X`. The studio warns you if the file is currently open in another application (e.g., Excel/Word/PowerPoint), copies it into a hidden working copy (`.~erd_X` next to the original), and retains `X` directly as the active document.
2. If the file has no Custom UI the tree starts empty: open the file row's menu (right-click or `⋯`)
   → **New Custom Tab...** or **New Group in Built-in Tab...** (type its label; the XML ID is made from it),
   then add Groups and controls the same way -
   the XML is generated from the tree.
   Right-click any node in the left tree explorer to rename, assign macros, change icons, toggle sizes,
   add Groups (on a Tab) or insert child controls.
3. Hover over controls to review all assigned properties on the smart tooltip card.
4. Review generated XML in the **XML Editor** and test layout in **Live Preview**.
5. Click **"Validate Schema"** to verify XML integrity.
6. Optional: *Tools ▸ Macro Manager...* → pick Control ID and Sub → **Assign** (a Sub that needs a
   Ribbon-compatible declaration is previewed, then updated in the working copy's VBA).
7. Click **"Save" (Ctrl+S)** — writes the working copy (incl. VBA edits) + current Ribbon directly back into the opened file `X`.
   Click **"Save As..." (Ctrl+Shift+S)** — save to a new file and switch the active studio session to it.
   **Remove Custom UI...** (file row menu) clears the design; the next Save writes the document without any Custom UI.
8. The root of the Ribbon Explorer tree is the file you work on:
   `X.xlsm  Unsaved` → Tab → Group → Controls. After the file name an italic state
   shows *Unsaved* (orange) or *Saved* (green); nothing is shown before the first edit, and the
   root reads `No document loaded` until a file is open. Hover it for the full paths,
   right-click for Open / Save / Save As. Closing or opening another file asks to Save.

### How files are handled
| Layer | Where | Changed by |
|---|---|---|
| Original document `X` | your file | **Save (Ctrl+S)** commits directly into this file |
| New document | Save As (Ctrl+Shift+S) | Creates new file and switches active session |
| Working copy | hidden `.~erd_X` beside the original | VBA COM scan / signature updates |
| Ribbon design | memory (tree, XML editor, PNG icons) | all designer edits |

The working copy is deleted when you close the document; a leftover copy from a crash is offered for recovery next time.

### 3. Keyboard Shortcuts
- `Ctrl + S`: Save (directly into active file).
- `Ctrl + Shift + S`: Save As (choose a new file).
- `Shift + F10` / Menu key: open the selected row's action menu (same as right-click / `⋯`).
- `F2`: Rename Label (double-click no longer renames).
- `Delete`: Delete selected control.
- `Alt + Up`: Move control up.
- `Alt + Down`: Move control down.

---

## 📌 Version
- **Version**: v3.0 (Studio Edition)
