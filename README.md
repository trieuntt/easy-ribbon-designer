# Easy Ribbon Designer

Design custom Ribbons for Microsoft Office on Windows. Organize tabs, groups, and controls in a visual tree, preview PNG icons, edit Ribbon XML, and connect controls to VBA callbacks.

[Download EasyRibbonDesigner.exe](https://github.com/trieuntt/easy-ribbon-designer/releases/latest/download/EasyRibbonDesigner.exe) | [Release notes](https://github.com/trieuntt/easy-ribbon-designer/releases/latest)

Supported file types: .xlsm, .xlsx, .xlam, .docm, .docx, .dotm, .pptm, .pptx, .ppam.

## Design Highlights
- **Tree-First Compact Window (`900×560`)**: Single 2-pane window with a clean native `ttk.Treeview` (`Structure`) on the left and a data-driven property form on the right.
- **Lightweight Runtime**: The UI uses Python 3.10+ with `tkinter`/`ttk`. Office VBA integration uses `pywin32` on Windows.
- **Safe OpenXML Packaging**: Checks file locks, creates a `.bak` backup before first overwrite, verifies ZIP CRC + XML validity, and commits atomically via temp file + `os.replace`.
- **Lossless XML Preservation**: Keeps existing `<commands>`, `<qat>`, `<contextualTabs>`, `<backstage>`, namespaces (`idQ`), and XML comments intact on Save.
- **Built-in Tools**: Live tree search filter, sibling drag-and-drop reorder, Undo/Redo, Copy/Paste/Duplicate, inline DropDown items editor, custom PNG icon attachment, XML viewer/import/export, and 1-click VBA callback stub generator.

## Project Structure

```text
easy-ribbon-designer/
├── app.py                              # Entry point launcher
├── build.py                            # Nuitka standalone EXE compiler
├── run.bat                             # Windows launcher
├── requirements.txt                    # Application dependencies
├── easy_ribbon_designer/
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

### Cài trên máy Windows mới

Cài Python 3.10 trở lên từ python.org, chọn Tcl/Tk và Python Launcher. Nhấp đúp `run.bat` hoặc chạy `py -3 app.py`. Trên Windows, ứng dụng tự cài `pywin32` nếu thiếu rồi khởi động lại với cùng tham số. Nếu không tải được gói, bạn vẫn có thể chỉnh sửa Ribbon, nhưng các chức năng VBA qua COM cần `pywin32`.

Để cài thư viện riêng cho dự án, chạy trong PowerShell tại thư mục dự án

```powershell
py -3 -m venv .venv
.\run.bat
```

`run.bat` ưu tiên `.venv`, sau đó đến `venv`. Khi thiếu thư viện, các script dùng `ensurepip` nếu thiếu pip rồi tải gói qua pip. Bạn cũng có thể cài thủ công bằng `py -3 -m pip install -r requirements.txt` khi dùng Python hệ thống.

### Build và tạo icon

```powershell
.\.venv\Scripts\python.exe build.py
.\.venv\Scripts\python.exe make_icon.py
```

Build tự cài Nuitka và Zstandard nếu thiếu. Script tạo icon tự cài PyQt5 nếu thiếu. Các gói được cài vào Python đang chạy script. Lệnh `build.py --check` chỉ kiểm tra và không cài gói.

```bash
# Run from source
python app.py

# Run test suite
python -m unittest discover -s tests -v

# Build standalone EXE (requires Nuitka + Zstandard)
python build.py
```
