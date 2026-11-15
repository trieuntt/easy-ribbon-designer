"""
OpenXML (.xlsx, .xlsm, .xlam, .docx, .docm, .pptx, .pptm) ZIP container service
for reading, cleaning, and injecting customUI14 RibbonX definitions and PNG icons.

Safety contract: the source document is only ever READ. Every new package is built
in memory and written to a temp file next to the destination, then atomically moved
into place with `os.replace`. Writing back onto the source file is refused.
"""

from dataclasses import dataclass, field
import io
import os
from pathlib import Path, PurePosixPath
import posixpath
import re
import tempfile
import xml.etree.ElementTree as ET
import zipfile

from ..constants import (
    CUSTOM_UI_07_PATH,
    CUSTOM_UI_14_PATH,
    OFFICE_EXTENSIBILITY_REL_TYPE,
    OFFICE_IMAGE_REL_TYPE,
)

_RE_CUSTOMUI_REL = re.compile(r'<Relationship\b[^>]*Target="/?customUI/[^"]*"[^>]*/>\s*')
_RE_PNG_DEFAULT = re.compile(r'<Default\b[^>]*Extension="png"', re.IGNORECASE)
_RELS_HEADER = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
_RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
_PNG_DEFAULT_ENTRY = '<Default Extension="png" ContentType="image/png"/>'
_CONTENT_TYPES_PATH = "[Content_Types].xml"


@dataclass
class OfficePackageData:
    """Result returned when inspecting an existing OpenXML Office file."""

    file_path: str
    xml_path: str | None = None
    xml_content: str = ""
    custom_images: dict[str, bytes] = field(default_factory=dict)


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

    # 2. Check running Office COM instance if pywin32 is installed and running on Windows
    try:
        from .vba_com import _resolve_office_host, _find_open_document
        host_app, prog_id = _resolve_office_host(abs_path)
        import pythoncom
        import win32com.client

        pythoncom.CoInitialize()
        try:
            _app, doc = _find_open_document(win32com.client, host_app, prog_id, abs_path)
            if doc is not None:
                return True, f"Microsoft {host_app.capitalize()} (active document)"
        finally:
            pythoncom.CoUninitialize()
    except Exception:
        pass

    # 3. Check file system lock (sharing violation via rename)
    try:
        os.rename(abs_path, abs_path)
    except OSError:
        return True, "another application (file is currently in use / locked)"

    # 4. Check exclusive write open
    try:
        with open(abs_path, "r+b"):
            pass
    except OSError:
        return True, "another application (file write access denied)"

    return False, ""


def _check_destination_writable(dest_path: str) -> None:
    """Verify destination file is not locked by Microsoft Office or another process."""
    if os.path.exists(dest_path):
        try:
            os.rename(dest_path, dest_path)
        except OSError as exc:
            raise PermissionError(
                f"The file '{os.path.basename(dest_path)}' is currently open in Office or another process.\n"
                "Please close it and try again!"
            ) from exc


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


def _write_atomically(data: bytes, dest_path: str) -> None:
    """Write `data` to a temp file beside `dest_path`, then atomically replace the destination."""
    dest_dir = os.path.dirname(os.path.abspath(dest_path))
    fd, tmp_path = tempfile.mkstemp(
        prefix=f".{os.path.basename(dest_path)}.", suffix=".tmp", dir=dest_dir
    )
    try:
        with os.fdopen(fd, "wb") as fh:
            fh.write(data)
            fh.flush()
            os.fsync(fh.fileno())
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
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(base_dir, target))


def _read_customui_image_rels(zf: zipfile.ZipFile, names: list[str], xml_path: str) -> dict[str, str]:
    """Map relationship Id -> image entry name from `customUI/_rels/<part>.rels`."""
    rels_path = f"customUI/_rels/{PurePosixPath(xml_path).name}.rels"
    if rels_path not in names:
        return {}
    try:
        rels_root = ET.fromstring(zf.read(rels_path))
    except ET.ParseError:
        # Unreadable rels: fall back to file-name based icon IDs below.
        return {}
    mapping: dict[str, str] = {}
    for rel in rels_root:
        rel_id = rel.attrib.get("Id")
        target = rel.attrib.get("Target")
        if not rel_id or not target or rel.attrib.get("TargetMode") == "External":
            continue
        entry = _resolve_part_target("customUI", target)
        if entry in names and not entry.endswith((".xml", ".rels")):
            mapping[rel_id] = entry
    return mapping


def read_office_package(path: str) -> OfficePackageData:
    """Read customUI XML and customUI/images/*.png assets from an OpenXML document."""
    custom_images: dict[str, bytes] = {}
    found_xml_path: str | None = None
    xml_content = ""

    with zipfile.ZipFile(path, "r") as zf:
        names = zf.namelist()

        if CUSTOM_UI_14_PATH in names:
            found_xml_path = CUSTOM_UI_14_PATH
        elif CUSTOM_UI_07_PATH in names:
            found_xml_path = CUSTOM_UI_07_PATH

        # Icons are keyed by the relationship Id that `image="..."` refers to in the XML.
        referenced: set[str] = set()
        if found_xml_path:
            for rel_id, entry in _read_customui_image_rels(zf, names, found_xml_path).items():
                custom_images[rel_id] = zf.read(entry)
                referenced.add(entry)

        for item in names:
            if item.startswith("customUI/images/") and not item.endswith("/") and item not in referenced:
                custom_images.setdefault(Path(item).stem, zf.read(item))

        if found_xml_path:
            raw_data = zf.read(found_xml_path)
            try:
                xml_content = raw_data.decode("utf-8")
            except UnicodeDecodeError:
                xml_content = raw_data.decode("utf-8-sig", errors="replace")

    return OfficePackageData(
        file_path=path,
        xml_path=found_xml_path,
        xml_content=xml_content,
        custom_images=custom_images,
    )


def _strip_customui_rels(rels_str: str) -> str:
    """Remove every root relationship that targets a part under `customUI/`."""
    return _RE_CUSTOMUI_REL.sub("", rels_str)


def _ensure_not_protected(src_path: str, dest_path: str, protect: tuple[str, ...]) -> None:
    """`dest_path` may be neither the source being read nor any extra protected file."""
    for path in (src_path, *protect):
        _ensure_not_source(path, dest_path)


def clean_office_package(src_path: str, dest_path: str, protect: tuple[str, ...] = ()) -> None:
    """Remove all customUI parts and extensibility relationships from an OpenXML archive."""
    _ensure_not_protected(src_path, dest_path, protect)
    _check_destination_writable(dest_path)

    out_buf = io.BytesIO()
    with zipfile.ZipFile(_read_source_bytes(src_path), "r") as zin, zipfile.ZipFile(
        out_buf, "w", zipfile.ZIP_DEFLATED
    ) as zout:
        for item in zin.infolist():
            if item.filename.startswith("customUI/"):
                continue
            if item.filename == "_rels/.rels":
                xml_data = zin.read(item.filename).decode("utf-8")
                zout.writestr(item, _strip_customui_rels(xml_data))
            else:
                zout.writestr(item, zin.read(item.filename))

    _write_atomically(out_buf.getvalue(), dest_path)


def _wire_root_rels(rels_str: str) -> str:
    """Point `_rels/.rels` at `customUI/customUI14.xml` only (drop stale customUI links)."""
    rels_str = _strip_customui_rels(rels_str)
    rel_entry = (
        f'<Relationship Id="rIdRibbon" Type="{OFFICE_EXTENSIBILITY_REL_TYPE}" '
        f'Target="{CUSTOM_UI_14_PATH}"/>'
    )
    if "</Relationships>" in rels_str:
        return rels_str.replace("</Relationships>", f"  {rel_entry}\n</Relationships>")
    if rels_str.strip().endswith("/>"):
        return rels_str.strip()[:-2] + f">\n  {rel_entry}\n</Relationships>"

    return (
        f"{_RELS_HEADER}\n"
        f'<Relationships xmlns="{_RELS_NS}">\n'
        f"  {rel_entry}\n"
        "</Relationships>"
    )


def _ensure_png_content_type(types_str: str) -> str:
    """Declare `<Default Extension="png">` in `[Content_Types].xml` when it is missing."""
    if _RE_PNG_DEFAULT.search(types_str):
        return types_str
    if "</Types>" in types_str:
        head, sep, tail = types_str.rpartition("</Types>")
        return f"{head}{_PNG_DEFAULT_ENTRY}{sep}{tail}"
    stripped = types_str.rstrip()
    if stripped.endswith("/>"):
        return stripped[:-2] + f">{_PNG_DEFAULT_ENTRY}</Types>"
    return types_str


def inject_office_package(
    src_path: str,
    dest_path: str,
    xml_code: str,
    custom_icons: dict[str, bytes] | None = None,
    protect: tuple[str, ...] = (),
) -> None:
    """Inject customUI14.xml, custom PNG assets, and `.rels` links into a NEW Office file."""
    if not xml_code or not xml_code.strip():
        raise ValueError("Ribbon XML code is empty. Cannot inject.")

    _ensure_not_protected(src_path, dest_path, protect)
    _check_destination_writable(dest_path)
    icons = custom_icons or {}

    out_buf = io.BytesIO()
    with zipfile.ZipFile(_read_source_bytes(src_path), "r") as zin, zipfile.ZipFile(
        out_buf, "w", zipfile.ZIP_DEFLATED
    ) as zout:
        rels_found = False
        for item in zin.infolist():
            if item.filename == "_rels/.rels":
                rels_found = True
                rels_str = zin.read(item.filename).decode("utf-8")
                zout.writestr(item.filename, _wire_root_rels(rels_str))
            elif item.filename == _CONTENT_TYPES_PATH and icons:
                types_str = zin.read(item.filename).decode("utf-8")
                zout.writestr(item, _ensure_png_content_type(types_str))
            elif not item.filename.startswith("customUI/"):
                zout.writestr(item, zin.read(item.filename))

        if not rels_found:
            zout.writestr("_rels/.rels", _wire_root_rels(""))

        # 1. Write the main customUI14.xml
        zout.writestr(CUSTOM_UI_14_PATH, xml_code)

        # 2. Write custom PNG images into customUI/images/
        for img_id, img_bytes in icons.items():
            zout.writestr(f"customUI/images/{img_id}.png", img_bytes)

        # 3. Write relationship mapping for custom images
        if icons:
            custom_rels = [
                _RELS_HEADER,
                f'<Relationships xmlns="{_RELS_NS}">',
            ]
            for img_id in sorted(icons.keys()):
                custom_rels.append(
                    f'  <Relationship Id="{img_id}" Type="{OFFICE_IMAGE_REL_TYPE}" '
                    f'Target="images/{img_id}.png"/>'
                )
            custom_rels.append("</Relationships>")
            zout.writestr("customUI/_rels/customUI14.xml.rels", "\n".join(custom_rels))

    _write_atomically(out_buf.getvalue(), dest_path)
