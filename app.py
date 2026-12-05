"""
Office Ribbon Studio v4.0
─────────────────────────
Entry point launcher and top-level public API exports.
"""

import os
import sys

from ribbon_studio.config import (
    C_ACCENT,
    C_ACCENT_HOVER,
    C_BG_CARD,
    C_BG_WINDOW,
    C_SEL_BG,
    C_SEL_FG,
    __app_name__,
    __description__,
    __publisher__,
    __version__,
    enable_high_dpi,
    resource_path,
)
from ribbon_studio.core import (
    VbaModuleInfo,
    VbaProcedureInfo,
    VbaProjectSnapshot,
    clean_office_package,
    generate_vba_code,
    inject_office_package,
    model_to_xml,
    parse_vba_procedures,
    read_office_package,
    read_vba_project_com,
    validate_ribbon_model,
    validate_ribbon_xml,
    xml_to_model,
)
from ribbon_studio.models import RibbonNode, safe_xml_id
from ribbon_studio.ui import RibbonDesignerStudio


def main(argv: list[str] | None = None) -> None:
    enable_high_dpi()
    args = sys.argv[1:] if argv is None else list(argv)
    initial_file = args[0] if args and os.path.isfile(args[0]) else None
    app = RibbonDesignerStudio(initial_file=initial_file)
    app.mainloop()


__all__ = [
    "__app_name__",
    "__description__",
    "__publisher__",
    "__version__",
    "C_ACCENT",
    "C_ACCENT_HOVER",
    "C_BG_CARD",
    "C_BG_WINDOW",
    "C_SEL_BG",
    "C_SEL_FG",
    "RibbonDesignerStudio",
    "RibbonNode",
    "VbaModuleInfo",
    "VbaProcedureInfo",
    "VbaProjectSnapshot",
    "clean_office_package",
    "enable_high_dpi",
    "generate_vba_code",
    "inject_office_package",
    "main",
    "model_to_xml",
    "parse_vba_procedures",
    "read_office_package",
    "read_vba_project_com",
    "resource_path",
    "safe_xml_id",
    "validate_ribbon_model",
    "validate_ribbon_xml",
    "xml_to_model",
]


if __name__ == "__main__":
    main()
