"""
Optional pywin32 & Microsoft Office COM integration engine for inspecting VBA modules,
verifying RibbonX callback signatures, updating signatures in place, and inserting
missing callback stubs directly into a macro-enabled Office file.

This module is intentionally self-contained and lazy-imports `pywin32` (`win32com`,
`pythoncom`) so the core Easy Ribbon Designer stays 100% stdlib and works cleanly if this
module or `pywin32` is absent.
"""

from __future__ import annotations

from dataclasses import dataclass, field
import os
import re

from ..constants import RE_MACRO_VALID
from ..models.ribbon_node import MACRO_CONTROL_TYPES, RibbonNode, macro_attr_key
from .office_package import inspect_office_package_host
from .vba_generator import (
    DYNAMIC_CALLBACK_ATTRS,
    generate_callback_stub,
    generate_dynamic_callback_stub,
)

DEFAULT_CALLBACK_MODULE = "modRibbonCallbacks"

VBA_MODULE_TYPE_NAMES = {
    1: "Standard Module",
    2: "Class Module",
    3: "UserForm",
    11: "ActiveX Designer",
    100: "Document",
}

_HOST_PROG_IDS = {
    "excel": "Excel.Application",
    "word": "Word.Application",
    "powerpoint": "PowerPoint.Application",
}

_OFFICE_HOST_BY_EXT = {
    ".xlsm": ("excel", "Excel.Application"),
    ".xlam": ("excel", "Excel.Application"),
    ".xlsb": ("excel", "Excel.Application"),
    ".xltm": ("excel", "Excel.Application"),
    ".xls": ("excel", "Excel.Application"),
    ".docm": ("word", "Word.Application"),
    ".dotm": ("word", "Word.Application"),
    ".doc": ("word", "Word.Application"),
    ".pptm": ("powerpoint", "PowerPoint.Application"),
    ".ppam": ("powerpoint", "PowerPoint.Application"),
    ".potm": ("powerpoint", "PowerPoint.Application"),
    ".ppsm": ("powerpoint", "PowerPoint.Application"),
    ".ppt": ("powerpoint", "PowerPoint.Application"),
}

_NON_MACRO_XML_EXTS = {".xlsx", ".xltx", ".docx", ".dotx", ".pptx", ".potx", ".ppsx"}

_ICON_TYPES = frozenset({"button", "toggleButton", "menu", "gallery", "dynamicMenu"})
_NO_DYNAMIC_BASE_TYPES = frozenset(
    {"root", "separator", "menuSeparator", "dialogBoxLauncher", "item", "box", "buttonGroup"}
)

_RE_PROC_DECL = re.compile(
    r"^\s*(?:(Public|Private|Friend)\s+)?(?:Static\s+)?(Sub|Function)\s+([A-Za-z_][A-Za-z0-9_]*)\s*\(",
    re.IGNORECASE,
)
_RE_DECLARE_API = re.compile(
    r"^\s*(?:(?:Public|Private|Friend)\s+)?Declare\s+(?:PtrSafe\s+)?(?:Sub|Function)\b",
    re.IGNORECASE,
)
_RE_PROC_END = re.compile(r"^\s*End\s+(Sub|Function)\b", re.IGNORECASE)


class VbaComError(Exception):
    """Base error raised when interacting with Office COM / VBProject."""


class UnsupportedOfficeFormatError(VbaComError):
    """Raised when the selected file format cannot contain a VBA Project."""


class VbaTrustAccessError(VbaComError):
    """Raised when 'Trust access to the VBA project object model' is disabled in Office."""


class VbaProtectedError(VbaComError):
    """Raised when the Office VBA Project is locked with a password."""


_CONTROL_PARAM_CLAUSES: dict[str, tuple[str, tuple[str, ...]]] = {
    "checkBox": ("control As IRibbonControl, pressed As Boolean", ("iribboncontrol", "boolean")),
    "toggleButton": ("control As IRibbonControl, pressed As Boolean", ("iribboncontrol", "boolean")),
    "editBox": ("control As IRibbonControl, text As String", ("iribboncontrol", "string")),
    "dropDown": (
        "control As IRibbonControl, id As String, index As Integer",
        ("iribboncontrol", "string", "integer|long"),
    ),
    "gallery": (
        "control As IRibbonControl, id As String, index As Integer",
        ("iribboncontrol", "string", "integer|long"),
    ),
}


@dataclass(frozen=True)
class CallbackBinding:
    """Single RibbonX callback binding (`onAction`, `onChange`, `onLoad`, or `get*`) on a node."""

    node: RibbonNode
    attr_name: str
    macro_name: str
    control_label: str
    control_type: str
    category: str  # "action" | "dynamic"


def allowed_dynamic_attrs_for_node(node: RibbonNode | None) -> tuple[str, ...]:
    """Return schema-valid dynamic callback attribute names (`onLoad` / `get*`) for `node`."""
    if node is None:
        return ()
    ntype = node.node_type
    if ntype == "root":
        return ("onLoad",)
    if ntype == "dynamicMenu":
        return ("getContent", "getEnabled", "getVisible", "getLabel", "getImage", "getSupertip")
    if ntype in _NO_DYNAMIC_BASE_TYPES:
        return ()
    allowed: list[str] = []
    for attr in DYNAMIC_CALLBACK_ATTRS:
        if attr == "getContent":
            continue
        if attr == "getEnabled" and ntype in ("tab", "group"):
            continue
        if attr == "getLabel" and ntype == "splitButton":
            continue
        if attr == "getSupertip" and ntype in ("tab", "group", "splitButton"):
            continue
        if attr == "getPressed" and ntype not in ("checkBox", "toggleButton"):
            continue
        if attr == "getText" and ntype not in ("editBox", "comboBox"):
            continue
        if attr == "getImage" and ntype not in _ICON_TYPES:
            continue
        allowed.append(attr)
    return tuple(allowed)


def allowed_events_for_node(node: RibbonNode | None) -> tuple[str, ...]:
    """Return all schema-valid callback events (`onAction`/`onChange`/`onLoad`/`get*`) for `node`."""
    if node is None:
        return ()
    events: list[str] = []
    if node.node_type in MACRO_CONTROL_TYPES:
        events.append(macro_attr_key(node.node_type))
    for attr in allowed_dynamic_attrs_for_node(node):
        if attr not in events:
            events.append(attr)
    return tuple(events)


def extract_all_callback_bindings(
    root_node: RibbonNode, *, include_unassigned: bool = True
) -> list[CallbackBinding]:
    """
    Return every RibbonX callback binding in tree order:
    - `onLoad` on `<customUI>` when configured
    - Primary action (`onAction` / `onChange`) on interactive controls (and `dynamicMenu.getContent`)
    - Configured dynamic callbacks (`getEnabled`, `getVisible`, `getLabel`, `getPressed`,
      `getImage`, `getSupertip`, `getText`)
    """
    bindings: list[CallbackBinding] = []
    on_load = (
        root_node.attributes.get("onLoad")
        or root_node.preserved_blocks.get("customui_attribs", {}).get("onLoad")
        or ""
    ).strip()
    if on_load:
        bindings.append(
            CallbackBinding(
                node=root_node,
                attr_name="onLoad",
                macro_name=on_load,
                control_label="Ribbon (customUI)",
                control_type="customUI",
                category="dynamic",
            )
        )

    def scan(node: RibbonNode) -> None:
        if node.node_type != "root":
            label = node.label or node.attributes.get("idMso") or node.node_id
            if node.node_type in MACRO_CONTROL_TYPES:
                primary_attr = macro_attr_key(node.node_type)
                val = (node.attributes.get(primary_attr) or "").strip()
                if val or include_unassigned:
                    bindings.append(
                        CallbackBinding(
                            node=node,
                            attr_name=primary_attr,
                            macro_name=val,
                            control_label=label,
                            control_type=node.node_type,
                            category="action",
                        )
                    )
            for attr in DYNAMIC_CALLBACK_ATTRS:
                val = (node.attributes.get(attr) or "").strip()
                if val or (include_unassigned and attr == "getContent" and node.node_type == "dynamicMenu"):
                    bindings.append(
                        CallbackBinding(
                            node=node,
                            attr_name=attr,
                            macro_name=val,
                            control_label=label,
                            control_type=node.node_type,
                            category="dynamic",
                        )
                    )
        for child in node.children:
            scan(child)

    scan(root_node)
    return bindings


def generate_callback_stub_for_binding(binding: CallbackBinding) -> str:
    """Generate an exact VBA callback stub for any `CallbackBinding`."""
    macro = binding.macro_name.strip()
    if not macro:
        return ""
    if binding.attr_name == "onLoad" or binding.attr_name in DYNAMIC_CALLBACK_ATTRS:
        return generate_dynamic_callback_stub(binding.attr_name, macro, binding.control_label)
    return generate_callback_stub(macro, binding.control_type, binding.control_label)


def _split_vba_params(params: str) -> list[str]:
    """Split VBA parameter declaration list on commas outside quotes/nested parentheses."""
    text = params.strip()
    if not text:
        return []
    parts: list[str] = []
    buf: list[str] = []
    depth = 0
    in_str = False
    for ch in text:
        if ch == '"':
            in_str = not in_str
        elif not in_str:
            if ch == "(":
                depth += 1
            elif ch == ")":
                depth = max(0, depth - 1)
            elif ch == "," and depth == 0:
                part = "".join(buf).strip()
                if part:
                    parts.append(part)
                buf.clear()
                continue
        buf.append(ch)
    tail = "".join(buf).strip()
    if tail:
        parts.append(tail)
    return parts


def _normalize_callback_attr(control_type: str, callback_attr: str) -> str:
    attr = (callback_attr or "onAction").strip()
    if attr == "onAction" and control_type in ("editBox", "comboBox"):
        return "onChange"
    return attr


def callback_signature_family(control_type: str, callback_attr: str = "onAction") -> str:
    """Return canonical RibbonX signature family for `(control_type, callback_attr)`."""
    attr = _normalize_callback_attr(control_type, callback_attr)
    if attr == "onLoad":
        return "onload"
    if attr in DYNAMIC_CALLBACK_ATTRS:
        return "dynamic"
    if attr == "onChange" or control_type in ("editBox", "comboBox"):
        return "text"
    if control_type in ("checkBox", "toggleButton"):
        return "pressed"
    if control_type in ("dropDown", "gallery"):
        return "selection"
    return "button"


def expected_param_clause(control_type: str, callback_attr: str = "onAction") -> str:
    """Human-readable RibbonX parameter clause expected for `(control_type, callback_attr)`."""
    family = callback_signature_family(control_type, callback_attr)
    if family == "onload":
        return "ribbon As IRibbonUI"
    if family == "dynamic":
        return "control As IRibbonControl, ByRef returnedVal"
    spec = _CONTROL_PARAM_CLAUSES.get(control_type)
    if spec is not None:
        return spec[0]
    if family == "text":
        return "control As IRibbonControl, text As String"
    return "control As IRibbonControl"


def _params_match_callback(params: str, control_type: str, callback_attr: str = "onAction") -> bool:
    """Return True when `params` matches the Office RibbonX signature for `(control_type, callback_attr)`."""
    parts = _split_vba_params(params)
    family = callback_signature_family(control_type, callback_attr)
    if family == "onload":
        return len(parts) == 1 and "iribbonui" in parts[0].lower()
    if family == "dynamic":
        if len(parts) != 2 or "iribboncontrol" not in parts[0].lower():
            return False
        second = parts[1].lower()
        if any(bad in second for bad in ("as boolean", "as string", "as integer", "as long")):
            return False
        return "byref" in second or "variant" in second or " as " not in second
    if family == "button":
        return len(parts) == 1 and "iribboncontrol" in parts[0].lower()

    spec = _CONTROL_PARAM_CLAUSES.get(control_type)
    if spec is None and family == "text":
        spec = _CONTROL_PARAM_CLAUSES["editBox"]
    if spec is None:
        return len(parts) == 1 and "iribboncontrol" in parts[0].lower()

    expected_types = spec[1]
    if len(parts) != len(expected_types):
        return False
    for part, type_spec in zip(parts, expected_types):
        low = part.lower()
        if not any(tok in low for tok in type_spec.split("|")):
            return False
    return True


def _extract_decl_trailing_comment(line: str) -> str:
    """Return trailing VBA comment after the closing parenthesis of a Sub declaration, if any."""
    in_str = False
    last_close = -1
    for i, ch in enumerate(line):
        if ch == '"':
            in_str = not in_str
        elif not in_str and ch == ")":
            last_close = i
        elif not in_str and ch == "'":
            if last_close >= 0 and i > last_close:
                return " " + line[i:].rstrip()
            return ""
    return ""


@dataclass
class VbaProcedureInfo:
    """Metadata and source preview of a parsed VBA Sub or Function."""

    name: str
    module_name: str
    module_type: int
    kind: str  # "Sub" | "Function"
    visibility: str  # "Public" | "Private" | "Friend"
    params: str
    start_line: int
    end_line: int
    code_snippet: str = ""
    decl_end_line: int = 0

    @property
    def is_standard_module(self) -> bool:
        return self.module_type == 1

    @property
    def is_ribbon_callback(self) -> bool:
        low = self.params.lower()
        return "iribboncontrol" in low or "iribbonui" in low

    @property
    def is_assignable(self) -> bool:
        """Can be a Ribbon callback: a Sub in a standard module (Private is made Public on update)."""
        return self.is_standard_module and self.kind.lower() == "sub"

    @property
    def signature(self) -> str:
        return f"{self.kind} {self.name}({self.params})"

    def assignment_name(
        self, duplicate_names: set[str] | None = None, force_module_prefix: bool = False
    ) -> str:
        """Return clean macro identifier (`SubName` or `ModuleName.SubName` if ambiguous)."""
        is_dup = duplicate_names is not None and self.name.lower() in duplicate_names
        if force_module_prefix or is_dup:
            return f"{self.module_name}.{self.name}"
        return self.name


@dataclass
class VbaModuleInfo:
    """Represents a VBComponent inside an Office document's VBProject."""

    name: str
    module_type: int
    source_code: str = ""
    procedures: list[VbaProcedureInfo] = field(default_factory=list)


@dataclass
class VbaProjectSnapshot:
    """Snapshot of all VBA modules and procedures extracted from an Office file."""

    file_path: str
    host_app: str
    modules: list[VbaModuleInfo] = field(default_factory=list)
    opened_from_active: bool = False

    @property
    def all_procedures(self) -> list[VbaProcedureInfo]:
        procs: list[VbaProcedureInfo] = []
        for mod in self.modules:
            procs.extend(mod.procedures)
        return procs

    @property
    def duplicate_procedure_names(self) -> set[str]:
        """Return lowercase procedure names appearing in multiple callable modules."""
        counts: dict[str, int] = {}
        for proc in self.all_procedures:
            if proc.is_standard_module and proc.visibility.lower() != "private":
                key = proc.name.lower()
                counts[key] = counts.get(key, 0) + 1
        return {k for k, cnt in counts.items() if cnt > 1}


def _strip_inline_comment(line: str) -> str:
    """Strip trailing VBA `'` comments outside string literals."""
    in_str = False
    i = 0
    while i < len(line):
        ch = line[i]
        if ch == '"':
            in_str = not in_str
        elif ch == "'" and not in_str:
            return line[:i]
        i += 1
    return line


def _collapse_logical_lines(raw_lines: list[str]) -> list[tuple[int, str]]:
    """Collapse VBA `_` line continuations, preserving original 1-based start line index."""
    logical: list[tuple[int, str]] = []
    idx = 0
    total = len(raw_lines)
    while idx < total:
        start_line = idx + 1
        buf = raw_lines[idx].rstrip()
        while buf.endswith(" _") and (idx + 1) < total:
            idx += 1
            buf = buf[:-1] + " " + raw_lines[idx].strip()
        logical.append((start_line, buf))
        idx += 1
    return logical


def _extract_paren_content(text: str, open_paren_pos: int) -> str:
    """Extract parameter string inside balanced parentheses starting at `open_paren_pos`."""
    depth = 0
    in_str = False
    chars: list[str] = []
    for pos in range(open_paren_pos, len(text)):
        ch = text[pos]
        if ch == '"':
            in_str = not in_str
        elif not in_str:
            if ch == "(":
                depth += 1
                if depth == 1:
                    continue
            elif ch == ")":
                depth -= 1
                if depth == 0:
                    return "".join(chars).strip()
        if depth >= 1:
            chars.append(ch)
    return "".join(chars).strip()


def parse_vba_procedures(
    source_code: str, module_name: str, module_type: int = 1
) -> list[VbaProcedureInfo]:
    """Parse Sub and Function declarations and code blocks from VBA source text."""
    if not source_code or not source_code.strip():
        return []

    raw_lines = source_code.splitlines()
    logical_lines = _collapse_logical_lines(raw_lines)
    procedures: list[VbaProcedureInfo] = []
    active_proc: dict | None = None

    for l_idx, (line_no, line_text) in enumerate(logical_lines):
        clean_line = _strip_inline_comment(line_text).strip()
        if not clean_line or clean_line.lower().startswith("rem "):
            continue

        if active_proc is None:
            if _RE_DECLARE_API.match(clean_line):
                continue
            match = _RE_PROC_DECL.match(clean_line)
            if match:
                visibility = (match.group(1) or "Public").capitalize()
                kind = "Sub" if match.group(2).lower() == "sub" else "Function"
                name = match.group(3)
                open_paren = clean_line.find("(", match.start(3))
                params = _extract_paren_content(clean_line, open_paren) if open_paren >= 0 else ""
                next_start = (
                    logical_lines[l_idx + 1][0] - 1
                    if (l_idx + 1) < len(logical_lines)
                    else len(raw_lines)
                )
                active_proc = {
                    "visibility": visibility,
                    "kind": kind,
                    "name": name,
                    "params": params,
                    "start_line": line_no,
                    "decl_end_line": next_start,
                }
        else:
            end_match = _RE_PROC_END.match(clean_line)
            if end_match and end_match.group(1).lower() == active_proc["kind"].lower():
                end_line = (
                    logical_lines[l_idx + 1][0] - 1
                    if (l_idx + 1) < len(logical_lines)
                    else len(raw_lines)
                )
                snippet = "\n".join(raw_lines[active_proc["start_line"] - 1 : end_line])
                procedures.append(
                    VbaProcedureInfo(
                        name=active_proc["name"],
                        module_name=module_name,
                        module_type=module_type,
                        kind=active_proc["kind"],
                        visibility=active_proc["visibility"],
                        params=active_proc["params"],
                        start_line=active_proc["start_line"],
                        end_line=end_line,
                        code_snippet=snippet,
                        decl_end_line=active_proc["decl_end_line"],
                    )
                )
                active_proc = None

    if active_proc is not None:
        end_line = len(raw_lines)
        snippet = "\n".join(raw_lines[active_proc["start_line"] - 1 : end_line])
        procedures.append(
            VbaProcedureInfo(
                name=active_proc["name"],
                module_name=module_name,
                module_type=module_type,
                kind=active_proc["kind"],
                visibility=active_proc["visibility"],
                params=active_proc["params"],
                start_line=active_proc["start_line"],
                end_line=end_line,
                code_snippet=snippet,
                decl_end_line=active_proc["decl_end_line"],
            )
        )

    return procedures


def _resolve_office_host(file_path: str) -> tuple[str, str]:
    """
    Resolve `(host_app, com_prog_id)` using internal OpenXML ZIP structure first,
    falling back to file extension for binary formats or non-ZIP stubs.
    """
    struct_host, is_macro_enabled = inspect_office_package_host(file_path)
    ext = os.path.splitext(file_path)[1].lower()

    if is_macro_enabled is False or (is_macro_enabled is None and ext in _NON_MACRO_XML_EXTS):
        raise UnsupportedOfficeFormatError(
            f"File format '{ext or 'OpenXML'}' is a macro-free XML document and cannot contain a VBA Project.\n"
            "Please use a macro-enabled Office file (.xlsm, .xlam, .docm, .pptm, ...)."
        )

    if struct_host in _HOST_PROG_IDS:
        return struct_host, _HOST_PROG_IDS[struct_host]

    host = _OFFICE_HOST_BY_EXT.get(ext)
    if not host:
        raise UnsupportedOfficeFormatError(
            f"Unsupported Office format '{ext}' for COM VBA inspection.\n"
            "Supported formats: .xlsm, .xlam, .xlsb, .xls, .docm, .dotm, .doc, .pptm, .ppam, .ppt"
        )
    return host


def _norm_path(path: str) -> str:
    return os.path.normcase(os.path.abspath(path))


def _import_win32com():
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise VbaComError(
            "Library 'pywin32' is not installed.\nInstall it with: pip install pywin32"
        ) from exc
    return pythoncom, win32com.client


def _find_open_document(win32_client, host_app: str, prog_id: str, abs_path: str):
    """Look for an already-open document in a running Office instance matching `abs_path`."""
    target_norm = _norm_path(abs_path)
    try:
        app = win32_client.GetActiveObject(prog_id)
    except Exception:
        return None, None

    try:
        if host_app == "excel":
            collection = app.Workbooks
        elif host_app == "word":
            collection = app.Documents
        else:
            collection = app.Presentations

        for doc in collection:
            try:
                doc_path = getattr(doc, "FullName", "")
                if doc_path and _norm_path(doc_path) == target_norm:
                    return app, doc
            except Exception:
                continue
    except Exception:
        return None, None
    return None, None


@dataclass
class VbaSignatureUpdatePlan:
    """Dry-run analysis & diff preview before modifying a VBA Sub signature via COM."""

    can_update: bool
    already_compatible: bool
    reason: str
    module_name: str
    procedure_name: str
    control_type: str
    start_line: int
    decl_end_line: int
    old_declaration: str
    new_declaration: str
    has_custom_params_warning: bool = False
    visibility_changed: bool = False
    callback_attr: str = "onAction"


@dataclass
class CallbackStatusItem:
    """Live evaluation of a single `CallbackBinding` against the scanned VBA snapshot."""

    binding: CallbackBinding
    status: str  # "unassigned" | "invalid" | "unscanned" | "missing" | "sig_mismatch" | "ready"
    matched_proc: VbaProcedureInfo | None = None
    update_plan: VbaSignatureUpdatePlan | None = None
    conflict_note: str = ""


def _find_matching_proc(
    macro_name: str,
    procs: list[VbaProcedureInfo],
    control_type: str,
    callback_attr: str,
) -> VbaProcedureInfo | None:
    clean = macro_name.strip()
    if not clean:
        return None
    if "." in clean:
        mod_name, proc_name = clean.rsplit(".", 1)
        candidates = [
            p
            for p in procs
            if p.module_name.lower() == mod_name.lower() and p.name.lower() == proc_name.lower()
        ]
    else:
        candidates = [p for p in procs if p.name.lower() == clean.lower()]
    if not candidates:
        return None
    candidates.sort(
        key=lambda p: (
            not p.is_standard_module,
            p.visibility.lower() == "private",
            p.kind.lower() != "sub",
            not _params_match_callback(p.params, control_type, callback_attr),
        )
    )
    return candidates[0]


def analyze_all_callbacks(
    bindings: list[CallbackBinding],
    snapshot: VbaProjectSnapshot | None,
) -> list[CallbackStatusItem]:
    """Evaluate every RibbonX callback binding (`onAction`, `onChange`, `onLoad`, `get*`) against VBA."""
    family_map: dict[str, set[str]] = {}
    for b in bindings:
        key = b.macro_name.strip().lower()
        if key and RE_MACRO_VALID.match(b.macro_name.strip()):
            family_map.setdefault(key, set()).add(
                callback_signature_family(b.control_type, b.attr_name)
            )

    procs = snapshot.all_procedures if snapshot is not None else []
    mod_src = (
        {m.name.lower(): m.source_code for m in snapshot.modules}
        if snapshot is not None
        else {}
    )
    items: list[CallbackStatusItem] = []

    for binding in bindings:
        macro = binding.macro_name.strip()
        if not macro:
            items.append(CallbackStatusItem(binding=binding, status="unassigned"))
            continue
        if not RE_MACRO_VALID.match(macro):
            items.append(CallbackStatusItem(binding=binding, status="invalid"))
            continue

        fams = family_map.get(macro.lower(), set())
        conflict_note = (
            f"Shared across incompatible callback signatures ({', '.join(sorted(fams))})."
            if len(fams) > 1
            else ""
        )

        if snapshot is None:
            items.append(
                CallbackStatusItem(
                    binding=binding, status="unscanned", conflict_note=conflict_note
                )
            )
            continue

        proc = _find_matching_proc(macro, procs, binding.control_type, binding.attr_name)
        if proc is None:
            items.append(
                CallbackStatusItem(
                    binding=binding, status="missing", conflict_note=conflict_note
                )
            )
            continue

        plan = plan_vba_signature_update(
            proc,
            control_type=binding.control_type,
            source_code=mod_src.get(proc.module_name.lower(), ""),
            callback_attr=binding.attr_name,
        )
        status = "ready" if (plan.already_compatible and not conflict_note) else "sig_mismatch"
        items.append(
            CallbackStatusItem(
                binding=binding,
                status=status,
                matched_proc=proc,
                update_plan=plan,
                conflict_note=conflict_note,
            )
        )

    return items


@dataclass
class VbaSignatureUpdateResult:
    """Outcome of a direct COM VBA Sub signature update saved into the Office file."""

    snapshot: VbaProjectSnapshot
    module_name: str
    procedure_name: str
    old_declaration: str
    new_declaration: str
    saved_to_disk: bool


@dataclass(frozen=True)
class VbaSyncOperation:
    """One atomic COM mutation to run inside `sync_vba_callbacks_com()`."""

    action: str  # "update_signature" | "insert_sub"
    module_name: str
    procedure_name: str
    callback_attr: str = "onAction"
    control_type: str = "button"
    control_label: str = ""
    stub_code: str = ""


@dataclass
class VbaBatchSyncResult:
    """Summary returned after a single-session COM batch sync saved directly into the file."""

    snapshot: VbaProjectSnapshot
    updated: tuple[str, ...] = ()
    inserted: tuple[str, ...] = ()
    created_modules: tuple[str, ...] = ()
    skipped: tuple[str, ...] = ()
    saved_to_disk: bool = False


def plan_vba_signature_update(
    proc: VbaProcedureInfo,
    control_type: str = "button",
    source_code: str = "",
    *,
    callback_attr: str = "onAction",
) -> VbaSignatureUpdatePlan:
    """
    Evaluate safety and compute the exact Before/After declaration diff to turn `proc`
    into a valid Office RibbonX callback for `(control_type, callback_attr)`.
    """
    eff_attr = _normalize_callback_attr(control_type, callback_attr)
    eff_start = max(1, proc.start_line)
    eff_end = proc.decl_end_line if proc.decl_end_line >= eff_start else eff_start

    raw_lines = source_code.splitlines() if source_code else proc.code_snippet.splitlines()
    if source_code and len(raw_lines) >= eff_end:
        decl_lines = raw_lines[eff_start - 1 : eff_end]
    elif raw_lines:
        span = max(1, eff_end - eff_start + 1)
        decl_lines = raw_lines[:span]
    else:
        decl_lines = [proc.signature]

    old_declaration = "\n".join(decl_lines)
    first_line = decl_lines[0] if decl_lines else ""
    indent = first_line[: len(first_line) - len(first_line.lstrip(" \t"))]
    trailing = _extract_decl_trailing_comment(decl_lines[-1] if decl_lines else "")

    if proc.kind.lower() != "sub":
        return VbaSignatureUpdatePlan(
            can_update=False,
            already_compatible=False,
            reason="Only VBA 'Sub' procedures can be updated into Ribbon callbacks (Functions cannot be used).",
            module_name=proc.module_name,
            procedure_name=proc.name,
            control_type=control_type,
            start_line=eff_start,
            decl_end_line=eff_end,
            old_declaration=old_declaration,
            new_declaration=old_declaration,
            callback_attr=eff_attr,
        )

    if not proc.is_standard_module:
        mod_kind = VBA_MODULE_TYPE_NAMES.get(proc.module_type, f"Type {proc.module_type}")
        return VbaSignatureUpdatePlan(
            can_update=False,
            already_compatible=False,
            reason=(
                f"Ribbon callbacks must live in a Standard Module.\n"
                f"'{proc.name}' is inside '{proc.module_name}' ({mod_kind})."
            ),
            module_name=proc.module_name,
            procedure_name=proc.name,
            control_type=control_type,
            start_line=eff_start,
            decl_end_line=eff_end,
            old_declaration=old_declaration,
            new_declaration=old_declaration,
            callback_attr=eff_attr,
        )

    visibility_changed = proc.visibility.lower() == "private"
    params_match = _params_match_callback(proc.params, control_type, eff_attr)
    family = callback_signature_family(control_type, eff_attr)

    if params_match and not visibility_changed:
        return VbaSignatureUpdatePlan(
            can_update=True,
            already_compatible=True,
            reason=f"'{proc.name}' already has a compatible Ribbon signature for {eff_attr} (<{control_type}>).",
            module_name=proc.module_name,
            procedure_name=proc.name,
            control_type=control_type,
            start_line=eff_start,
            decl_end_line=eff_end,
            old_declaration=old_declaration,
            new_declaration=old_declaration,
            callback_attr=eff_attr,
        )

    if params_match:
        param_clause = proc.params.strip()
        has_custom_warning = False
    else:
        if family == "button" and not proc.params.strip():
            param_clause = "Optional control As IRibbonControl"
        else:
            param_clause = expected_param_clause(control_type, eff_attr)
        has_custom_warning = bool(proc.params.strip()) and not proc.is_ribbon_callback

    new_declaration = f"{indent}Public Sub {proc.name}({param_clause}){trailing}"
    return VbaSignatureUpdatePlan(
        can_update=True,
        already_compatible=False,
        reason=f"Ready to update Sub declaration for {eff_attr} callback.",
        module_name=proc.module_name,
        procedure_name=proc.name,
        control_type=control_type,
        start_line=eff_start,
        decl_end_line=eff_end,
        old_declaration=old_declaration,
        new_declaration=new_declaration,
        has_custom_params_warning=has_custom_warning,
        visibility_changed=visibility_changed,
        callback_attr=eff_attr,
    )


def _open_hidden_document(
    win32_client, host_app: str, prog_id: str, abs_path: str, read_only: bool = True
):
    """Spawn an isolated hidden Office COM instance and open `abs_path` safely."""
    app = win32_client.DispatchEx(prog_id)
    try:
        app.AutomationSecurity = 3
    except Exception:
        pass

    if host_app == "excel":
        app.Visible = False
        app.DisplayAlerts = False
        app.EnableEvents = False
        doc = app.Workbooks.Open(abs_path, UpdateLinks=0, ReadOnly=read_only)
    elif host_app == "word":
        app.Visible = False
        try:
            app.DisplayAlerts = 0
        except Exception:
            pass
        doc = app.Documents.Open(FileName=abs_path, ReadOnly=read_only, Visible=False)
    else:
        try:
            app.DisplayAlerts = 1
        except Exception:
            pass
        doc = app.Presentations.Open(abs_path, ReadOnly=read_only, Untitled=False, WithWindow=False)

    return app, doc


def _translate_vbproject_error(exc: Exception) -> VbaComError:
    msg = str(exc)
    low = msg.lower()
    if (
        "not trusted" in low
        or "programmatic access" in low
        or "-2146827284" in msg
        or "-2146822220" in msg
    ):
        return VbaTrustAccessError(
            "Office blocked programmatic access to the VBA Project.\n\n"
            "To allow reading/updating VBA macros via COM:\n"
            "1. Open Excel / Word / PowerPoint\n"
            "2. Go to File -> Options -> Trust Center -> Trust Center Settings...\n"
            "3. Select 'Macro Settings'\n"
            "4. Check 'Trust access to the VBA project object model' -> OK."
        )
    if "password" in low or "locked" in low or "protected" in low:
        return VbaProtectedError(
            "The VBA Project in this document is protected with a password and cannot be read."
        )
    return VbaComError(f"Failed to access Office VBA Project:\n{msg}")


def _get_unlocked_vb_components(doc):
    try:
        vb_project = doc.VBProject
        if getattr(vb_project, "Protection", 0) == 1:
            raise VbaProtectedError(
                "The VBA Project in this document is password-protected (locked)."
            )
        return vb_project.VBComponents
    except VbaProtectedError:
        raise
    except Exception as exc:
        raise _translate_vbproject_error(exc) from exc


def _extract_snapshot_from_doc(
    doc, abs_path: str, host_app: str, opened_from_active: bool
) -> VbaProjectSnapshot:
    components = _get_unlocked_vb_components(doc)
    modules: list[VbaModuleInfo] = []
    count = int(components.Count)
    for idx in range(1, count + 1):
        comp = components.Item(idx)
        mod_name = str(comp.Name)
        mod_type = int(comp.Type)
        code_mod = comp.CodeModule
        line_count = int(code_mod.CountOfLines)
        src = str(code_mod.Lines(1, line_count)) if line_count > 0 else ""
        procs = parse_vba_procedures(src, module_name=mod_name, module_type=mod_type)
        modules.append(
            VbaModuleInfo(
                name=mod_name,
                module_type=mod_type,
                source_code=src,
                procedures=procs,
            )
        )

    return VbaProjectSnapshot(
        file_path=abs_path,
        host_app=host_app,
        modules=modules,
        opened_from_active=opened_from_active,
    )


def _close_office_doc_safely(app, doc, host_app: str) -> None:
    if doc is not None:
        try:
            if host_app == "excel":
                doc.Close(SaveChanges=False)
            elif host_app == "word":
                doc.Close(SaveChanges=0)
            else:
                doc.Close()
        except Exception:
            pass
    if app is not None:
        try:
            app.Quit()
        except Exception:
            pass


def read_vba_project_com(file_path: str) -> VbaProjectSnapshot:
    """
    Connect to Microsoft Office via pywin32 COM, inspect `VBProject.VBComponents`,
    and extract all VBA modules and parsed procedures from `file_path`.
    """
    if not file_path or not os.path.exists(file_path):
        raise FileNotFoundError(f"Office file not found:\n{file_path}")

    abs_path = os.path.abspath(file_path)
    host_app, prog_id = _resolve_office_host(abs_path)
    pythoncom, win32_client = _import_win32com()

    pythoncom.CoInitialize()
    app = None
    doc = None
    opened_by_us = False

    try:
        app, doc = _find_open_document(win32_client, host_app, prog_id, abs_path)
        if doc is None:
            app, doc = _open_hidden_document(
                win32_client, host_app, prog_id, abs_path, read_only=True
            )
            opened_by_us = True

        return _extract_snapshot_from_doc(
            doc, abs_path, host_app, opened_from_active=not opened_by_us
        )
    except VbaComError:
        raise
    except Exception as exc:
        raise VbaComError(f"COM error reading Office document:\n{str(exc)}") from exc
    finally:
        if opened_by_us:
            _close_office_doc_safely(app, doc, host_app)
        doc = None
        app = None
        pythoncom.CoUninitialize()


def office_doc_has_unsaved_changes(file_path: str) -> bool:
    """
    Return True when `file_path` is open in a running Office instance with unsaved changes.
    """
    try:
        host_app, prog_id = _resolve_office_host(file_path)
        pythoncom, win32_client = _import_win32com()
    except VbaComError:
        return False

    pythoncom.CoInitialize()
    try:
        _app, doc = _find_open_document(
            win32_client, host_app, prog_id, os.path.abspath(file_path)
        )
        return doc is not None and not getattr(doc, "Saved", True)
    except Exception:
        return False
    finally:
        pythoncom.CoUninitialize()


def _ensure_not_open_for_direct_write(win32_client, host_app: str, prog_id: str, abs_path: str) -> None:
    _app, open_doc = _find_open_document(win32_client, host_app, prog_id, abs_path)
    if open_doc is not None:
        raise VbaComError(
            f"'{os.path.basename(abs_path)}' is currently open in Microsoft Office.\n"
            "Please close the file in Office before modifying its VBA code directly."
        )


def _find_vb_component(components, module_name: str):
    target_lower = module_name.lower()
    count = int(components.Count)
    for idx in range(1, count + 1):
        c = components.Item(idx)
        if str(c.Name).lower() == target_lower:
            return c
    return None


def _build_operation_stub(op: VbaSyncOperation, existing_src: str) -> str:
    if op.stub_code.strip():
        stub = op.stub_code.strip()
    elif op.callback_attr == "onLoad" or op.callback_attr in DYNAMIC_CALLBACK_ATTRS:
        stub = generate_dynamic_callback_stub(
            op.callback_attr, op.procedure_name, op.control_label or op.procedure_name
        )
    else:
        stub = generate_callback_stub(
            op.procedure_name, op.control_type, op.control_label or op.procedure_name
        )

    if op.callback_attr == "onLoad" and re.search(
        r"^\s*(?:Public|Dim|Private)\s+gRibbon\b", existing_src, re.IGNORECASE | re.MULTILINE
    ):
        lines = stub.splitlines()
        if lines and lines[0].strip().lower().startswith("public gribbon"):
            lines = lines[1:]
            while lines and not lines[0].strip():
                lines.pop(0)
            stub = "\n".join(lines)
    return stub


def update_vba_procedure_signature_com(
    file_path: str,
    module_name: str,
    procedure_name: str,
    control_type: str = "button",
    *,
    callback_attr: str = "onAction",
) -> VbaSignatureUpdateResult:
    """
    Update a VBA Sub's declaration IN PLACE directly inside `file_path` via Office COM
    so its signature satisfies RibbonX callbacks (`onAction`, `onChange`, `onLoad`, `get*`).
    """
    if not file_path or not os.path.exists(file_path):
        raise FileNotFoundError(f"Office file not found:\n{file_path}")

    abs_path = os.path.abspath(file_path)
    host_app, prog_id = _resolve_office_host(abs_path)
    pythoncom, win32_client = _import_win32com()

    pythoncom.CoInitialize()
    app = None
    doc = None
    try:
        _ensure_not_open_for_direct_write(win32_client, host_app, prog_id, abs_path)
        app, doc = _open_hidden_document(
            win32_client, host_app, prog_id, abs_path, read_only=False
        )

        if getattr(doc, "ReadOnly", False):
            raise VbaComError(
                f"Cannot update VBA code because '{os.path.basename(abs_path)}' opened Read-Only."
            )

        components = _get_unlocked_vb_components(doc)
        comp = _find_vb_component(components, module_name)
        if comp is None:
            raise VbaComError(f"VBA module '{module_name}' was not found in the document.")

        code_mod = comp.CodeModule
        line_count = int(code_mod.CountOfLines)
        live_src = str(code_mod.Lines(1, line_count)) if line_count > 0 else ""
        live_procs = parse_vba_procedures(
            live_src, module_name=str(comp.Name), module_type=int(comp.Type)
        )
        live_proc = next((p for p in live_procs if p.name.lower() == procedure_name.lower()), None)
        if live_proc is None:
            raise VbaComError(
                f"Procedure '{procedure_name}' was not found in module '{comp.Name}'."
            )

        plan = plan_vba_signature_update(
            live_proc,
            control_type=control_type,
            source_code=live_src,
            callback_attr=callback_attr,
        )
        if not plan.can_update:
            raise VbaComError(plan.reason)

        saved = False
        if not plan.already_compatible:
            line_span = max(1, plan.decl_end_line - plan.start_line + 1)
            if line_span == 1:
                code_mod.ReplaceLine(plan.start_line, plan.new_declaration)
            else:
                code_mod.DeleteLines(plan.start_line, line_span)
                code_mod.InsertLines(plan.start_line, plan.new_declaration)
            doc.Save()
            saved = True

        snapshot = _extract_snapshot_from_doc(doc, abs_path, host_app, opened_from_active=False)
        return VbaSignatureUpdateResult(
            snapshot=snapshot,
            module_name=plan.module_name,
            procedure_name=plan.procedure_name,
            old_declaration=plan.old_declaration,
            new_declaration=plan.new_declaration,
            saved_to_disk=saved,
        )
    except VbaComError:
        raise
    except Exception as exc:
        raise VbaComError(f"COM error updating VBA signature:\n{str(exc)}") from exc
    finally:
        _close_office_doc_safely(app, doc, host_app)
        doc = None
        app = None
        pythoncom.CoUninitialize()


def sync_vba_callbacks_com(
    file_path: str,
    operations: list[VbaSyncOperation],
) -> VbaBatchSyncResult:
    """
    Execute signature updates and missing Sub insertions directly in `file_path`
    inside a single hidden Office COM session.
    """
    if not file_path or not os.path.exists(file_path):
        raise FileNotFoundError(f"Office file not found:\n{file_path}")
    if not operations:
        return VbaBatchSyncResult(snapshot=read_vba_project_com(file_path), saved_to_disk=False)

    abs_path = os.path.abspath(file_path)
    host_app, prog_id = _resolve_office_host(abs_path)
    pythoncom, win32_client = _import_win32com()

    pythoncom.CoInitialize()
    app = None
    doc = None
    try:
        _ensure_not_open_for_direct_write(win32_client, host_app, prog_id, abs_path)
        app, doc = _open_hidden_document(
            win32_client, host_app, prog_id, abs_path, read_only=False
        )
        if getattr(doc, "ReadOnly", False):
            raise VbaComError(
                f"Cannot sync VBA code because '{os.path.basename(abs_path)}' opened Read-Only."
            )

        components = _get_unlocked_vb_components(doc)
        updated: list[str] = []
        inserted: list[str] = []
        created_modules: list[str] = []
        skipped: list[str] = []
        changed = False

        for op in operations:
            mod_name = (op.module_name or DEFAULT_CALLBACK_MODULE).strip()
            proc_name = op.procedure_name.strip()
            if "." in proc_name:
                hint_mod, proc_name = proc_name.rsplit(".", 1)
                if hint_mod and op.action == "insert_sub":
                    mod_name = hint_mod

            if op.action == "update_signature":
                comp = _find_vb_component(components, mod_name)
                if comp is None:
                    skipped.append(f"{mod_name}.{proc_name} (module missing)")
                    continue
                code_mod = comp.CodeModule
                line_count = int(code_mod.CountOfLines)
                live_src = str(code_mod.Lines(1, line_count)) if line_count > 0 else ""
                live_procs = parse_vba_procedures(
                    live_src, module_name=str(comp.Name), module_type=int(comp.Type)
                )
                live_proc = next((p for p in live_procs if p.name.lower() == proc_name.lower()), None)
                if live_proc is None:
                    skipped.append(f"{comp.Name}.{proc_name} (Sub missing)")
                    continue
                plan = plan_vba_signature_update(
                    live_proc,
                    control_type=op.control_type,
                    source_code=live_src,
                    callback_attr=op.callback_attr,
                )
                if not plan.can_update or plan.already_compatible:
                    skipped.append(f"{comp.Name}.{proc_name}")
                    continue
                line_span = max(1, plan.decl_end_line - plan.start_line + 1)
                if line_span == 1:
                    code_mod.ReplaceLine(plan.start_line, plan.new_declaration)
                else:
                    code_mod.DeleteLines(plan.start_line, line_span)
                    code_mod.InsertLines(plan.start_line, plan.new_declaration)
                updated.append(f"{comp.Name}.{proc_name}")
                changed = True

            elif op.action == "insert_sub":
                comp = _find_vb_component(components, mod_name)
                is_new_mod = False
                if comp is None:
                    comp = components.Add(1)  # vbext_ct_StdModule = 1
                    comp.Name = mod_name
                    created_modules.append(mod_name)
                    is_new_mod = True
                elif int(comp.Type) != 1:
                    raise VbaComError(
                        f"Module '{comp.Name}' is not a Standard Module; choose a Standard Module for Ribbon callbacks."
                    )

                code_mod = comp.CodeModule
                line_count = int(code_mod.CountOfLines)
                live_src = str(code_mod.Lines(1, line_count)) if line_count > 0 else ""
                live_procs = parse_vba_procedures(
                    live_src, module_name=str(comp.Name), module_type=int(comp.Type)
                )
                if any(p.name.lower() == proc_name.lower() for p in live_procs):
                    skipped.append(f"{comp.Name}.{proc_name} (already exists)")
                    continue

                stub = _build_operation_stub(op, live_src)
                crlf_stub = stub.replace("\r\n", "\n").replace("\n", "\r\n")
                if is_new_mod and not live_src.strip():
                    payload = f"Option Explicit\r\n\r\n{crlf_stub}\r\n"
                else:
                    prefix = "\r\n\r\n" if live_src.strip() else ""
                    payload = f"{prefix}{crlf_stub}\r\n"
                code_mod.AddFromString(payload)
                inserted.append(f"{comp.Name}.{proc_name}")
                changed = True

        if changed:
            doc.Save()

        snapshot = _extract_snapshot_from_doc(doc, abs_path, host_app, opened_from_active=False)
        return VbaBatchSyncResult(
            snapshot=snapshot,
            updated=tuple(updated),
            inserted=tuple(inserted),
            created_modules=tuple(created_modules),
            skipped=tuple(skipped),
            saved_to_disk=changed,
        )
    except VbaComError:
        raise
    except Exception as exc:
        raise VbaComError(f"COM error syncing Office VBA callbacks:\n{str(exc)}") from exc
    finally:
        _close_office_doc_safely(app, doc, host_app)
        doc = None
        app = None
        pythoncom.CoUninitialize()


def insert_vba_stub_com(
    file_path: str,
    module_name: str,
    procedure_name: str,
    *,
    callback_attr: str = "onAction",
    control_type: str = "button",
    control_label: str = "",
    stub_code: str = "",
) -> VbaBatchSyncResult:
    """Insert a single new RibbonX callback Sub directly into `module_name` via COM."""
    return sync_vba_callbacks_com(
        file_path,
        [
            VbaSyncOperation(
                action="insert_sub",
                module_name=module_name or DEFAULT_CALLBACK_MODULE,
                procedure_name=procedure_name,
                callback_attr=callback_attr,
                control_type=control_type,
                control_label=control_label,
                stub_code=stub_code,
            )
        ],
    )
