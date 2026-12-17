"""Pure-Python standard-library core engines (XML, Validation, VBA Stubs, OpenXML)."""

from .office_package import (
    OfficePackageData,
    check_file_open_by_other_app,
    clean_office_package,
    create_backup_file,
    detect_office_host,
    inject_office_package,
    inspect_office_package_host,
    read_office_package,
    verify_office_package,
)
from .validator import validate_ribbon_model, validate_ribbon_xml
from .vba_generator import (
    DYNAMIC_CALLBACK_ATTRS,
    extract_dynamic_callbacks,
    extract_ribbon_callbacks,
    generate_callback_stub,
    generate_dynamic_callback_stub,
    generate_vba_code,
    signature_group,
)
from .xml_engine import (
    format_xml_string,
    model_to_xml,
    strip_xml_namespace,
    xml_to_model,
)

__all__ = [
    "OfficePackageData",
    "check_file_open_by_other_app",
    "clean_office_package",
    "create_backup_file",
    "detect_office_host",
    "inject_office_package",
    "inspect_office_package_host",
    "read_office_package",
    "verify_office_package",
    "validate_ribbon_model",
    "validate_ribbon_xml",
    "DYNAMIC_CALLBACK_ATTRS",
    "extract_dynamic_callbacks",
    "extract_ribbon_callbacks",
    "generate_callback_stub",
    "generate_dynamic_callback_stub",
    "generate_vba_code",
    "signature_group",
    "format_xml_string",
    "model_to_xml",
    "strip_xml_namespace",
    "xml_to_model",
]
