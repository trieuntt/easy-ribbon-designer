"""
Easy Ribbon Designer v5.1.0 — Lightweight Tree-First Edition
──────────────────────────────────────────────────────────
Entry point launcher and top-level public API exports.
"""

import os
import sys

from easy_ribbon_designer.config import (
    __app_name__,
    __description__,
    __version__,
    enable_high_dpi,
    resource_path,
)
from easy_ribbon_designer.core import (
    clean_office_package,
    generate_vba_code,
    inject_office_package,
    model_to_xml,
    read_office_package,
    validate_ribbon_model,
    validate_ribbon_xml,
    xml_to_model,
)
from easy_ribbon_designer.models import RibbonNode, safe_xml_id
from easy_ribbon_designer.ui import EasyRibbonDesigner


def main(argv: list[str] | None = None) -> None:
    enable_high_dpi()
    args = sys.argv[1:] if argv is None else list(argv)
    initial_file = args[0] if args and os.path.isfile(args[0]) else None
    app = EasyRibbonDesigner(initial_file=initial_file)
    app.mainloop()


__all__ = [
    "__app_name__",
    "__description__",
    "__version__",
    "EasyRibbonDesigner",
    "RibbonNode",
    "clean_office_package",
    "enable_high_dpi",
    "generate_vba_code",
    "inject_office_package",
    "main",
    "model_to_xml",
    "read_office_package",
    "resource_path",
    "safe_xml_id",
    "validate_ribbon_model",
    "validate_ribbon_xml",
    "xml_to_model",
]


if __name__ == "__main__":
    main()
