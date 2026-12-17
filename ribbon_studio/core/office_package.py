"""
OpenXML (.xlsx, .xlsm, .xlam, .docx, .docm, .pptx, .pptm) ZIP container service
for reading, cleaning, and injecting customUI / customUI14 RibbonX definitions and icons.

Safety contract: the source document is read into memory before writing. Every new package
is built in memory, verified, written to a temp file next to the destination, re-verified
on disk, and atomically swapped into place with `os.replace`.
"""

from dataclasses import dataclass, field
import io
import os
from pathlib import Path, PurePosixPath
import posixpath
import shutil
import tempfile
import xml.etree.ElementTree as ET
import zipfile

from ..constants import (
    CUSTOM_UI_07_PATH,
    CUSTOM_UI_14_PATH,
    OFFICE_2007_EXTENSIBILITY_REL_TYPE,
    OFFICE_2007_NS,
    OFFICE_2010_NS,
    OFFICE_EXTENSIBILITY_REL_TYPE,
    OFFICE_IMAGE_REL_TYPE,
)
from ..models.ribbon_node import RE_NODE_ID

_RELS_HEADER = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
_RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
_CONTENT_TYPES_PATH = "[Content_Types].xml"
_ROOT_RELS_PATH = "_rels/.rels"


def _norm_zip_name(name: str) -> str:
    return name.replace("\\", "/").lower()


def _is_customui_entry(name: str) -> bool:
    return _norm_zip_name(name).startswith("customui/")


def _detect_image_format(data: bytes) -> tuple[str, str]:
    """Return `(extension, content_type)` sniffed from image magic bytes."""
    if data.startswith(b"\x89PNG\r\n\x1a\n"):
        return "png", "image/png"
    if data.startswith(b"\xff\xd8\xff"):
        return "jpg", "image/jpeg"
    if data.startswith((b"GIF87a", b"GIF89a")):
        return "gif", "image/gif"
    if data.startswith(b"BM"):
        return "bmp", "image/bmp"
    if data.startswith(b"\x00\x00\x01\x00"):
        return "ico", "image/x-icon"
    return "png", "image/png"


def _validate_image_id(img_id: str) -> str:
    if not img_id or not RE_NODE_ID.match(img_id):
        raise ValueError(
            f"Invalid custom icon ID '{img_id}'. "
            "Icon IDs must start with a letter or '_' and contain only letters, digits, and '_'."
        )
    return img_id


@dataclass
class OfficePackageData:
    """Result returned when inspecting an existing OpenXML Office file."""

    file_path: str
    xml_path: str | None = None
    xml_content: str = ""
    custom_images: dict[str, bytes] = field(default_factory=dict)
    host_app: str | None = None
    is_macro_enabled: bool | None = None


_HOST_BY_PREFIX = (
    ("word/", "word"),
    ("xl/", "excel"),
    ("ppt/", "powerpoint"),
)
_MAIN_PART_HOSTS = (
    ("word/document.xml", "word"),
    ("xl/workbook.xml", "excel"),
    ("ppt/presentation.xml", "powerpoint"),
)
_CONTENT_TYPE_HOSTS = (
    ("wordprocessingml.", "word"),
    ("spreadsheetml.", "excel"),
    ("presentationml.", "powerpoint"),
)
_MACRO_FREE_MAIN_TYPES = (
    "wordprocessingml.document.main",
    "wordprocessingml.template.main",
    "spreadsheetml.sheet.main",
    "spreadsheetml.template.main",
    "presentationml.presentation.main",
    "presentationml.template.main",
    "presentationml.slideshow.main",
)


def _host_from_target(target: str) -> str | None:
    norm = target.lstrip("/").replace("\\", "/").lower()
    for prefix, host in _HOST_BY_PREFIX:
        if norm.startswith(prefix):
            return host
    if norm.endswith("document.xml"):
        return "word"
    if norm.endswith("workbook.xml"):
        return "excel"
    if norm.endswith("presentation.xml"):
        return "powerpoint"
    return None


def _read_content_types(zf: zipfile.ZipFile, lower_names: dict[str, str]) -> list[str]:
    ct_entry = lower_names.get(_CONTENT_TYPES_PATH.lower())
    if not ct_entry:
        return []
    try:
        root = ET.fromstring(zf.read(ct_entry))
    except ET.ParseError:
        return []
    return [
        ct.lower()
        for elem in root
        if (ct := elem.attrib.get("ContentType"))
    ]


def _detect_host_from_zip(
    zf: zipfile.ZipFile,
    names: list[str],
    lower_names: dict[str, str] | None = None,
    content_types: list[str] | None = None,
) -> str | None:
    """Identify `'word'`, `'excel'`, or `'powerpoint'` from an OpenXML ZIP structure."""
    if lower_names is None:
        lower_names = {_norm_zip_name(n): n for n in names}

    rels_entry = lower_names.get("_rels/.rels")
    if rels_entry:
        try:
            rels_root = ET.fromstring(zf.read(rels_entry))
            for rel in rels_root:
                rel_type = (rel.attrib.get("Type") or "").lower()
                if rel_type.endswith("/officedocument"):
                    host = _host_from_target(rel.attrib.get("Target") or "")
                    if host:
                        return host
        except ET.ParseError:
            pass

    for part_path, host in _MAIN_PART_HOSTS:
        if part_path in lower_names:
            return host

    ct_list = _read_content_types(zf, lower_names) if content_types is None else content_types
    for ct in ct_list:
        for token, host in _CONTENT_TYPE_HOSTS:
            if token in ct:
                return host

    for entry in lower_names:
        for prefix, host in _HOST_BY_PREFIX:
            if entry.startswith(prefix):
                return host

    return None


def _detect_macro_enabled_from_zip(
    zf: zipfile.ZipFile,
    names: list[str],
    lower_names: dict[str, str] | None = None,
    content_types: list[str] | None = None,
) -> bool | None:
    """Return True if ZIP structure is macro-enabled, False if macro-free main part, else None."""
    if lower_names is None:
        lower_names = {_norm_zip_name(n): n for n in names}
    if any(name.endswith("vbaproject.bin") for name in lower_names):
        return True

    ct_list = _read_content_types(zf, lower_names) if content_types is None else content_types
    if any("macroenabled" in ct or "vbaproject" in ct for ct in ct_list):
        return True
    if any(token in ct for ct in ct_list for token in _MACRO_FREE_MAIN_TYPES):
        return False
    return None


def inspect_office_package_host(path: str) -> tuple[str | None, bool | None]:
    """
    Inspect `path`'s internal OpenXML ZIP structure and return `(host_app, is_macro_enabled)`.
    Returns `(None, None)` when `path` is missing or not a ZIP archive (e.g., binary .xls/.doc/.ppt).
    """
    if not path or not os.path.isfile(path):
        return None, None
    try:
        with zipfile.ZipFile(path, "r") as zf:
            names = zf.namelist()
            lower_names = {_norm_zip_name(n): n for n in names}
            ct_list = _read_content_types(zf, lower_names)
            return (
                _detect_host_from_zip(zf, names, lower_names, ct_list),
                _detect_macro_enabled_from_zip(zf, names, lower_names, ct_list),
            )
    except (zipfile.BadZipFile, OSError):
        return None, None


def detect_office_host(path: str) -> str | None:
    """Detect `'word'`, `'excel'`, or `'powerpoint'` from `path`'s OpenXML structure."""
    host_app, _macro = inspect_office_package_host(path)
    return host_app


def check_file_open_by_other_app(file_path: str) -> tuple[bool, str]:
    """
    Check if `file_path` is currently open in another application (Office, another process, etc.).
    Returns (is_open, details_str).
    """
    if not file_path or not os.path.exists(file_path):
        return False, ""

    abs_path = os.path.abspath(file_path)
    folder = os.path.dirname(abs_path)
    base_name = os.path.basename(abs_path)

    # 1. Office temporary lock / owner file (~$filename)
    office_lock = os.path.join(folder, f"~${base_name}")
    if os.path.exists(office_lock):
        return True, "Microsoft Office (lock file '~$' detected)"

    # 2. Check file system lock (sharing violation via rename)
    try:
        os.rename(abs_path, abs_path)
    except OSError:
        return True, "another application (file is currently in use / locked)"

    # 3. Check exclusive write open (only when writable; read-only files are rejected separately)
    if os.access(abs_path, os.W_OK):
        try:
            with open(abs_path, "r+b"):
                pass
        except OSError:
            return True, "another application (file write access denied)"

    return False, ""


def _check_destination_writable(dest_path: str) -> None:
    """Verify destination file is writable and not open/locked by Office or another process."""
    if os.path.exists(dest_path):
        if not os.access(dest_path, os.W_OK):
            raise PermissionError(
                f"The file '{os.path.basename(dest_path)}' is Read-Only and cannot be overwritten.\n"
                "Use Save As to choose a new file, or remove the Read-Only attribute."
            )
        is_open, app_hint = check_file_open_by_other_app(dest_path)
        if is_open:
            raise PermissionError(
                f"The file '{os.path.basename(dest_path)}' is currently open in {app_hint}.\n"
                "Please close it and try again!"
            )


def _verify_zip_stream(
    source: str | io.BytesIO,
    label: str,
    expected_xml_path: str | None = None,
    expect_no_customui: bool = False,
) -> None:
    """Verify OpenXML ZIP CRC/structure, core XML parts, and customUI parseability."""
    try:
        with zipfile.ZipFile(source, "r") as zf:
            bad_member = zf.testzip()
            if bad_member is not None:
                raise ValueError(f"Corrupt ZIP entry '{bad_member}' in {label}.")
            names = zf.namelist()
            lower_names = {_norm_zip_name(n): n for n in names}

            if expect_no_customui and any(_is_customui_entry(n) for n in names):
                raise ValueError(f"Unexpected customUI part remained in {label}.")
            if expected_xml_path is not None:
                matched_xml = lower_names.get(_norm_zip_name(expected_xml_path))
                if not matched_xml:
                    raise ValueError(f"Missing expected part '{expected_xml_path}' in {label}.")
                ET.fromstring(zf.read(matched_xml).decode("utf-8-sig"))

            for core_key in (_ROOT_RELS_PATH.lower(), _CONTENT_TYPES_PATH.lower()):
                entry = lower_names.get(core_key)
                if entry:
                    ET.fromstring(zf.read(entry))

            for low, actual in lower_names.items():
                if low.startswith("customui/_rels/") and low.endswith(".rels"):
                    ET.fromstring(zf.read(actual))
    except zipfile.BadZipFile as exc:
        raise ValueError(f"Invalid Office ZIP archive ({label}): {exc}") from exc
    except ET.ParseError as exc:
        raise ValueError(f"Corrupt XML part in {label}: {exc}") from exc


def verify_office_package(
    file_path: str,
    expected_xml_path: str | None = None,
    expect_no_customui: bool = False,
) -> None:
    """Verify an OpenXML file on disk has a valid ZIP archive and (optional) customUI part."""
    _verify_zip_stream(
        file_path,
        os.path.basename(file_path),
        expected_xml_path=expected_xml_path,
        expect_no_customui=expect_no_customui,
    )


def _ensure_not_source(src_path: str, dest_path: str) -> None:
    """Refuse any write that would land directly onto the active source package being read."""
    same = os.path.normcase(os.path.realpath(src_path)) == os.path.normcase(
        os.path.realpath(dest_path)
    )
    if not same and os.path.exists(dest_path):
        try:
            same = os.path.samefile(src_path, dest_path)
        except OSError:
            pass
    if same:
        raise ValueError(
            f"The destination '{os.path.basename(dest_path)}' is the active source file.\n"
            "Cannot write directly onto the source package while reading."
        )


def _read_source_bytes(src_path: str) -> io.BytesIO:
    """Load the whole source package into memory so it is never held open while writing."""
    return io.BytesIO(Path(src_path).read_bytes())


def _write_atomically(
    data: bytes,
    dest_path: str,
    expected_xml_path: str | None = None,
    expect_no_customui: bool = False,
) -> None:
    """Write & sync `data` to a temp file beside `dest_path`, verify CRC + XML on disk, then swap."""
    dest_dir = os.path.dirname(os.path.abspath(dest_path))
    os.makedirs(dest_dir, exist_ok=True)
    fd, tmp_path = tempfile.mkstemp(
        prefix=f".{os.path.basename(dest_path)}.", suffix=".tmp", dir=dest_dir
    )
    try:
        with os.fdopen(fd, "wb") as fh:
            fh.write(data)
            fh.flush()
            os.fsync(fh.fileno())
        verify_office_package(
            tmp_path,
            expected_xml_path=expected_xml_path,
            expect_no_customui=expect_no_customui,
        )
        if os.path.exists(dest_path):
            try:
                shutil.copymode(dest_path, tmp_path)
            except OSError:
                pass
        os.replace(tmp_path, dest_path)
    except BaseException:
        # The destination is untouched until os.replace succeeds, so only the temp is removed.
        try:
            os.remove(tmp_path)
        except OSError:
            pass
        raise


def _resolve_part_target(base_dir: str, target: str) -> str:
    """Resolve a relationship Target against its source part directory into a ZIP entry name."""
    norm = target.replace("\\", "/")
    if norm.startswith("/"):
        return norm.lstrip("/")
    return posixpath.normpath(posixpath.join(base_dir, norm))


def _read_customui_image_rels(
    zf: zipfile.ZipFile, lower_names: dict[str, str], xml_path: str
) -> dict[str, str]:
    """Map relationship Id -> image entry name from `customUI/_rels/<part>.rels`."""
    xml_name = PurePosixPath(xml_path.replace("\\", "/")).name.lower()
    rels_key = f"customui/_rels/{xml_name}.rels"
    rels_entry = lower_names.get(rels_key)
    if not rels_entry:
        return {}
    try:
        rels_root = ET.fromstring(zf.read(rels_entry))
    except ET.ParseError:
        return {}
    base_dir = posixpath.dirname(xml_path.replace("\\", "/")) or "customUI"
    mapping: dict[str, str] = {}
    for rel in rels_root:
        rel_id = rel.attrib.get("Id")
        target = rel.attrib.get("Target")
        if not rel_id or not target or rel.attrib.get("TargetMode") == "External":
            continue
        entry_key = _norm_zip_name(_resolve_part_target(base_dir, target))
        actual_entry = lower_names.get(entry_key)
        if actual_entry and not entry_key.endswith((".xml", ".rels")):
            mapping[rel_id] = actual_entry
    return mapping


def read_office_package(path: str) -> OfficePackageData:
    """Read customUI XML and customUI/images/* assets from an OpenXML document."""
    custom_images: dict[str, bytes] = {}
    found_xml_path: str | None = None
    xml_content = ""

    with zipfile.ZipFile(path, "r") as zf:
        names = zf.namelist()
        lower_names = {_norm_zip_name(n): n for n in names}
        ct_list = _read_content_types(zf, lower_names)
        host_app = _detect_host_from_zip(zf, names, lower_names, ct_list)
        is_macro_enabled = _detect_macro_enabled_from_zip(zf, names, lower_names, ct_list)

        actual_xml_entry: str | None = None
        if CUSTOM_UI_14_PATH.lower() in lower_names:
            found_xml_path = CUSTOM_UI_14_PATH
            actual_xml_entry = lower_names[CUSTOM_UI_14_PATH.lower()]
        elif CUSTOM_UI_07_PATH.lower() in lower_names:
            found_xml_path = CUSTOM_UI_07_PATH
            actual_xml_entry = lower_names[CUSTOM_UI_07_PATH.lower()]

        # Icons are keyed by the relationship Id that `image="..."` refers to in the XML.
        referenced: set[str] = set()
        if actual_xml_entry:
            for rel_id, entry in _read_customui_image_rels(zf, lower_names, actual_xml_entry).items():
                custom_images[rel_id] = zf.read(entry)
                referenced.add(_norm_zip_name(entry))

        for item in names:
            norm_item = _norm_zip_name(item)
            if norm_item.startswith("customui/images/") and not norm_item.endswith("/") and norm_item not in referenced:
                custom_images.setdefault(Path(item).stem, zf.read(item))

        if actual_xml_entry:
            raw_data = zf.read(actual_xml_entry)
            try:
                xml_content = raw_data.decode("utf-8-sig")
            except UnicodeDecodeError:
                xml_content = raw_data.decode("utf-8-sig", errors="replace")

    return OfficePackageData(
        file_path=path,
        xml_path=found_xml_path,
        xml_content=xml_content,
        custom_images=custom_images,
        host_app=host_app,
        is_macro_enabled=is_macro_enabled,
    )


def _parse_rels_root(rels_str: str) -> tuple[ET.Element, str]:
    """Parse a `.rels` XML string via ElementTree, returning `(root, namespace_uri)`."""
    if not rels_str or not rels_str.strip():
        return ET.Element(f"{{{_RELS_NS}}}Relationships"), _RELS_NS
    try:
        root = ET.fromstring(rels_str.strip())
    except ET.ParseError as exc:
        raise ValueError(f"Corrupt _rels/.rels XML in Office package: {exc}") from exc
    if root.tag.startswith("{") and "}" in root.tag:
        ns = root.tag[1:].split("}", 1)[0]
    else:
        ns = ""
    return root, ns


def _is_customui_relationship(rel: ET.Element) -> bool:
    rel_type = (rel.attrib.get("Type") or "").lower()
    target = _norm_zip_name((rel.attrib.get("Target") or "").lstrip("/"))
    return rel_type.endswith("/ui/extensibility") or target.startswith("customui/")


def _serialize_rels(root: ET.Element, ns: str) -> str:
    if ns:
        ET.register_namespace("", ns)
    ET.indent(root, space="  ")
    return f"{_RELS_HEADER}\n{ET.tostring(root, encoding='unicode')}"


def _strip_customui_rels(rels_str: str) -> str:
    """Remove every root relationship targeting customUI or ui/extensibility using XML parsing."""
    root, ns = _parse_rels_root(rels_str)
    for child in list(root):
        if _is_customui_relationship(child):
            root.remove(child)
    return _serialize_rels(root, ns)


def clean_office_package(
    src_path: str,
    dest_path: str,
    allow_overwrite: bool = False,
) -> None:
    """Remove all customUI parts and extensibility relationships from an OpenXML archive."""
    if not allow_overwrite:
        _ensure_not_source(src_path, dest_path)
    _check_destination_writable(dest_path)

    out_buf = io.BytesIO()
    with zipfile.ZipFile(_read_source_bytes(src_path), "r") as zin, zipfile.ZipFile(
        out_buf, "w", zipfile.ZIP_DEFLATED
    ) as zout:
        for item in zin.infolist():
            norm_name = _norm_zip_name(item.filename)
            if norm_name.startswith("customui/"):
                continue
            if norm_name == _ROOT_RELS_PATH.lower():
                xml_data = zin.read(item.filename).decode("utf-8-sig")
                zout.writestr(item.filename, _strip_customui_rels(xml_data))
            else:
                zout.writestr(item, zin.read(item.filename))

    _write_atomically(out_buf.getvalue(), dest_path, expect_no_customui=True)


def _wire_root_rels(rels_str: str, target_path: str = CUSTOM_UI_14_PATH) -> str:
    """Point `_rels/.rels` at the active customUI XML part only, preserving all other rels."""
    root, ns = _parse_rels_root(rels_str)
    for child in list(root):
        if _is_customui_relationship(child):
            root.remove(child)

    used_ids = {child.attrib.get("Id", "") for child in root}
    rel_id = "rIdRibbon"
    idx = 2
    while rel_id in used_ids:
        rel_id = f"rIdRibbon{idx}"
        idx += 1

    rel_type = (
        OFFICE_2007_EXTENSIBILITY_REL_TYPE
        if _norm_zip_name(target_path) == CUSTOM_UI_07_PATH.lower()
        else OFFICE_EXTENSIBILITY_REL_TYPE
    )
    rel_tag = f"{{{ns}}}Relationship" if ns else "Relationship"
    ET.SubElement(
        root,
        rel_tag,
        {"Id": rel_id, "Type": rel_type, "Target": target_path},
    )
    return _serialize_rels(root, ns)


def _ensure_image_content_types(types_str: str, ext_to_mime: dict[str, str]) -> str:
    """Declare `<Default Extension=... ContentType=.../>` entries in `[Content_Types].xml`."""
    if not ext_to_mime:
        return types_str
    try:
        root = ET.fromstring(types_str.strip())
    except ET.ParseError as exc:
        raise ValueError(f"Corrupt [Content_Types].xml in Office package: {exc}") from exc

    ns = root.tag[1:].split("}", 1)[0] if (root.tag.startswith("{") and "}" in root.tag) else ""
    existing_exts = {
        (child.attrib.get("Extension") or "").lower()
        for child in root
        if child.tag.split("}")[-1] == "Default"
    }
    changed = False
    default_tag = f"{{{ns}}}Default" if ns else "Default"
    for ext, mime in sorted(ext_to_mime.items()):
        if ext.lower() not in existing_exts:
            ET.SubElement(root, default_tag, {"Extension": ext.lower(), "ContentType": mime})
            existing_exts.add(ext.lower())
            changed = True

    if not changed:
        return types_str
    if ns:
        ET.register_namespace("", ns)
    ET.indent(root, space="  ")
    return f"{_RELS_HEADER}\n{ET.tostring(root, encoding='unicode')}"


def create_backup_file(file_path: str) -> str:
    """Create a `.bak` copy next to `file_path` if it does not already exist; return backup path."""
    backup_path = f"{file_path}.bak"
    if os.path.isfile(file_path) and not os.path.exists(backup_path):
        shutil.copy2(file_path, backup_path)
    return backup_path


def inject_office_package(
    src_path: str,
    dest_path: str,
    xml_code: str,
    custom_icons: dict[str, bytes] | None = None,
    xml_path: str | None = None,
    allow_overwrite: bool = False,
) -> None:
    """Inject customUI XML (2007 or 2010+), custom icon assets, and `.rels` links into an Office file."""
    if not xml_code or not xml_code.strip():
        raise ValueError("Ribbon XML code is empty. Cannot inject.")

    if not allow_overwrite:
        _ensure_not_source(src_path, dest_path)
    _check_destination_writable(dest_path)
    icons = custom_icons or {}

    icon_formats: dict[str, tuple[str, str]] = {}
    ext_to_mime: dict[str, str] = {}
    for img_id, img_bytes in icons.items():
        _validate_image_id(img_id)
        ext, mime = _detect_image_format(img_bytes)
        icon_formats[img_id] = (ext, mime)
        ext_to_mime[ext] = mime

    target_xml_path = xml_path or (
        CUSTOM_UI_07_PATH
        if (OFFICE_2007_NS in xml_code and OFFICE_2010_NS not in xml_code)
        else CUSTOM_UI_14_PATH
    )
    xml_filename = PurePosixPath(target_xml_path).name

    out_buf = io.BytesIO()
    with zipfile.ZipFile(_read_source_bytes(src_path), "r") as zin, zipfile.ZipFile(
        out_buf, "w", zipfile.ZIP_DEFLATED
    ) as zout:
        rels_found = False
        for item in zin.infolist():
            norm_name = _norm_zip_name(item.filename)
            if norm_name == _ROOT_RELS_PATH.lower():
                rels_found = True
                rels_str = zin.read(item.filename).decode("utf-8-sig")
                zout.writestr(item.filename, _wire_root_rels(rels_str, target_path=target_xml_path))
            elif norm_name == _CONTENT_TYPES_PATH.lower() and ext_to_mime:
                types_str = zin.read(item.filename).decode("utf-8-sig")
                zout.writestr(item.filename, _ensure_image_content_types(types_str, ext_to_mime))
            elif not norm_name.startswith("customui/"):
                zout.writestr(item, zin.read(item.filename))

        if not rels_found:
            zout.writestr(_ROOT_RELS_PATH, _wire_root_rels("", target_path=target_xml_path))

        # 1. Write the target customUI XML part verbatim (preserving 2007 or 2010+ schema)
        zout.writestr(target_xml_path, xml_code)

        # 2. Write custom images into customUI/images/ preserving detected format
        for img_id, img_bytes in icons.items():
            ext, _mime = icon_formats[img_id]
            zout.writestr(f"customUI/images/{img_id}.{ext}", img_bytes)

        # 3. Write XML-escaped relationship mapping for custom images
        if icons:
            ET.register_namespace("", _RELS_NS)
            img_rels_root = ET.Element(f"{{{_RELS_NS}}}Relationships")
            for img_id in sorted(icons.keys()):
                ext, _mime = icon_formats[img_id]
                ET.SubElement(
                    img_rels_root,
                    f"{{{_RELS_NS}}}Relationship",
                    {
                        "Id": img_id,
                        "Type": OFFICE_IMAGE_REL_TYPE,
                        "Target": f"images/{img_id}.{ext}",
                    },
                )
            zout.writestr(
                f"customUI/_rels/{xml_filename}.rels",
                _serialize_rels(img_rels_root, _RELS_NS),
            )

    _write_atomically(out_buf.getvalue(), dest_path, expected_xml_path=target_xml_path)
