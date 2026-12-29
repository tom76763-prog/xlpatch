"""Zero-dependency surgical XML cell patcher for .xlsx and .xlsm workbooks."""

from __future__ import annotations

import argparse
import datetime as dt
import hashlib
import json
import math
import os
import posixpath
import re
import tempfile
import zipfile
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape as xml_escape

# Attribute scanner that never crosses '>' or an unquoted self-closing '/'
_ATTR_CHARS = r'(?:[^>"\'/]|"[^"]*"|\'[^\']*\')*'
_CELL_REF_RE = re.compile(r"^([A-Za-z]{1,3})([1-9][0-9]*)$")
_RANGE_REF_RE = re.compile(r"^([A-Za-z]{1,3})([1-9][0-9]*)(?::([A-Za-z]{1,3})([1-9][0-9]*))?$")
_STRIP_ON_REPLACE_ATTRS_RE = re.compile(r'\s+(?:t|cm|vm)=(?:"[^"]*"|\'[^\']*\')')
_INVALID_XML10_CHARS_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")

# Excel hard limits (OOXML worksheet specification)
_MAX_EXCEL_COL = 16_384         # Column XFD
_MAX_EXCEL_ROW = 1_048_576      # Row 1,048,576
_MAX_EXCEL_STR_LEN = 32_767     # Max characters per Excel cell
_MAX_EXCEL_FORMULA_LEN = 8_192  # Max characters per Excel formula

# Built-in number formats that display as dates/times; 14 = short date (locale-aware)
_BUILTIN_DATE_NUMFMT_IDS = set(range(14, 23)) | {45, 46, 47}
_DEFAULT_DATE_NUMFMT_ID = 14
_HEX_RGB_RE = re.compile(r"^#?([0-9A-Fa-f]{6})$")
_UPDATE_DICT_KEYS = {"value", "date", "formula", "fill", "style_from"}


# ------------------------------------------------------------------------------
# Low-level coordinate, ZIP & XML helpers
# ------------------------------------------------------------------------------

def _col_to_index(col: str) -> int:
    idx = 0
    for ch in col.upper():
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx


def _index_to_col(idx: int) -> str:
    chars: list[str] = []
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        chars.append(chr(ord("A") + rem))
    return "".join(reversed(chars))


def _parse_cell_ref(ref: str) -> tuple[str, int, str]:
    match = _CELL_REF_RE.match(ref.strip())
    if not match:
        raise ValueError(f"Invalid Excel cell reference: {ref!r}")
    col = match.group(1).upper()
    row = int(match.group(2))
    col_idx = _col_to_index(col)
    if col_idx > _MAX_EXCEL_COL or row > _MAX_EXCEL_ROW:
        raise ValueError(
            f"Excel cell reference out of bounds: {ref!r} "
            f"(max column XFD / {_MAX_EXCEL_COL}, max row {_MAX_EXCEL_ROW})."
        )
    return col, row, f"{col}{row}"


def _parse_range_bounds(rng: str) -> tuple[int, int, int, int] | None:
    """Return (min_col, min_row, max_col, max_row) for 'A1' or 'A1:C5'."""
    m = _RANGE_REF_RE.match(rng.strip().replace("$", ""))
    if not m:
        return None
    c1, r1 = _col_to_index(m.group(1)), int(m.group(2))
    c2 = _col_to_index(m.group(3)) if m.group(3) else c1
    r2 = int(m.group(4)) if m.group(4) else r1
    return min(c1, c2), min(r1, r2), max(c1, c2), max(r1, r2)


def _cell_in_bounds(col_idx: int, row_num: int, bounds: tuple[int, int, int, int]) -> bool:
    c1, r1, c2, r2 = bounds
    return c1 <= col_idx <= c2 and r1 <= row_num <= r2


def _decode_xml(raw: bytes) -> str:
    """Decode XML bytes cleanly, tolerating UTF-8 BOMs from third-party exporters."""
    return raw.decode("utf-8-sig")


def _clean_zipinfo(info: zipfile.ZipInfo) -> zipfile.ZipInfo:
    """Create a fresh ZipInfo without inheriting stale streaming flag bits (0x08)."""
    dt_tuple = info.date_time
    if not dt_tuple or dt_tuple[0] < 1980:
        dt_tuple = (1980, 1, 1, 0, 0, 0)
    new_info = zipfile.ZipInfo(filename=info.filename, date_time=dt_tuple)
    new_info.compress_type = info.compress_type
    new_info.create_system = info.create_system
    new_info.external_attr = info.external_attr
    return new_info


def _resolve_zip_entry(zf: zipfile.ZipFile, target_path: str) -> str | None:
    """Exact ZIP entry lookup with case-insensitive fallback."""
    names = zf.namelist()
    if target_path in names:
        return target_path
    lower_map = {n.lower(): n for n in names}
    return lower_map.get(target_path.lower())


def _validate_workbook_path(path: Path) -> None:
    if path.name.startswith("~$"):
        raise ValueError(f"Refusing to process Excel temporary lock file: {path.name!r}")
    ext = path.suffix.lower()
    if ext == ".xlsb":
        raise ValueError(
            f"Binary workbook {path.name!r} (.xlsb) is not XML-based and cannot be surgically patched."
        )
    if ext == ".xls":
        raise ValueError(
            f"Legacy binary workbook {path.name!r} (.xls) is not OOXML and cannot be surgically patched."
        )
    if not path.exists():
        raise FileNotFoundError(f"Input file not found: {path}")
    if not zipfile.is_zipfile(path):
        raise ValueError(f"File is not a valid OOXML (.xlsx/.xlsm) ZIP archive: {path}")


def _detect_tag_prefix(xml_text: str, local_name: str) -> str:
    m = re.search(rf"<(?P<pfx>[A-Za-z_][\w.-]*:)?{re.escape(local_name)}\b", xml_text)
    return (m.group("pfx") or "") if m else ""


def _extract_xmlns_decls(xml_text: str, local_name: str) -> str:
    m = re.search(
        rf"<(?:[A-Za-z_][\w.-]*:)?{re.escape(local_name)}\b(?P<attrs>{_ATTR_CHARS})/?>",
        xml_text,
    )
    if not m:
        return ""
    decls = re.findall(
        r'\bxmlns(?::[A-Za-z_][\w.-]*)?\s*=\s*(?:"[^"]*"|\'[^\']*\')',
        m.group("attrs"),
    )
    return " ".join(decls)


def _date_to_excel_serial(value: dt.date | dt.datetime, use_1904: bool = False) -> int | float:
    if isinstance(value, dt.datetime):
        d = value.date()
        frac = (
            value.hour * 3600
            + value.minute * 60
            + value.second
            + value.microsecond / 1_000_000.0
        ) / 86400.0
    else:
        d = value
        frac = 0.0

    min_date = dt.date(1904, 1, 1) if use_1904 else dt.date(1900, 1, 1)
    if d < min_date:
        raise ValueError(
            f"Date {d.isoformat()!r} is before Excel's minimum representable date "
            f"({min_date.isoformat()}) for this workbook's date system."
        )

    if use_1904:
        days = (d - dt.date(1904, 1, 1)).days
    else:
        # Account for Excel's 1900 leap-year bug (1900-02-29 is serial 60)
        if d >= dt.date(1900, 3, 1):
            days = (d - dt.date(1899, 12, 30)).days
        else:
            days = (d - dt.date(1899, 12, 31)).days

    return days + frac if frac else days


def _parse_update_value(raw_value: Any, use_1904: bool) -> tuple[str, Any]:
    """Classify an update value into (kind, normalised_value)."""
    if raw_value is None or raw_value == "":
        return "clear", None

    if isinstance(raw_value, dict) and "formula" in raw_value:
        formula = str(raw_value["formula"]).strip()
        if formula.startswith("="):
            formula = formula[1:]
        if not formula:
            raise ValueError("Empty formula.")
        if len(formula) > _MAX_EXCEL_FORMULA_LEN:
            raise ValueError(
                f"Formula length {len(formula)} exceeds Excel's {_MAX_EXCEL_FORMULA_LEN}-character limit."
            )
        if _INVALID_XML10_CHARS_RE.search(formula):
            raise ValueError(f"Formula contains illegal XML 1.0 control characters: {formula!r}")
        return "formula", formula

    if isinstance(raw_value, dict) and "date" in raw_value:
        date_str = str(raw_value["date"]).strip()
        try:
            parsed: dt.date | dt.datetime = dt.date.fromisoformat(date_str)
        except ValueError:
            parsed = dt.datetime.fromisoformat(date_str)
        return "date", _date_to_excel_serial(parsed, use_1904=use_1904)

    if isinstance(raw_value, (dt.datetime, dt.date)):
        return "date", _date_to_excel_serial(raw_value, use_1904=use_1904)

    if isinstance(raw_value, bool):
        return "bool", 1 if raw_value else 0

    if isinstance(raw_value, (int, float)):
        if isinstance(raw_value, float) and not math.isfinite(raw_value):
            raise ValueError(f"Non-finite float is not valid in Excel XML: {raw_value!r}")
        return "number", raw_value

    if isinstance(raw_value, str):
        if len(raw_value) > _MAX_EXCEL_STR_LEN:
            raise ValueError(
                f"String length {len(raw_value):,} exceeds Excel's {_MAX_EXCEL_STR_LEN:,}-character cell limit."
            )
        if _INVALID_XML10_CHARS_RE.search(raw_value):
            raise ValueError(
                f"String contains illegal XML 1.0 control characters: {raw_value!r}"
            )
        return "string", raw_value

    raise TypeError(
        f"Unsupported value type {type(raw_value).__name__!r}. "
        "Use int, float, str, bool, date/datetime, {'date': 'YYYY-MM-DD'}, "
        "{'formula': '=...'}, or None."
    )


_INVALID_SHEET_NAME_RE = re.compile(r"[\[\]:*?/\\]")
_FORMULA_TAG_RE = re.compile(
    r"(<(?P<tag>(?:[A-Za-z_][\w.-]*:)?(?:f|formula|formula1|formula2))\b[^>]*>)(?P<body>.*?)(</(?P=tag)>)",
    re.DOTALL,
)


def _sheet_ref_needs_quotes(name: str) -> bool:
    return not re.fullmatch(r"[A-Za-z_][A-Za-z0-9_.]*", name) or bool(
        re.fullmatch(r"[A-Za-z]{1,3}\d+|[Rr]\d*[Cc]\d*", name)
    )


def _sheet_ref_token(name: str) -> str:
    return "'" + name.replace("'", "''") + "'" if _sheet_ref_needs_quotes(name) else name


def _rename_refs_in_formula(text: str, old: str, new: str) -> str:
    """Replace Old!, 'Old'! (XML-escaped or not) and 'Old:Other'! style refs inside formula text."""
    new_tok = xml_escape(_sheet_ref_token(new)).replace("'", "&apos;") if "&apos;" in text else xml_escape(_sheet_ref_token(new))
    old_q = re.escape(xml_escape(old.replace("'", "''")))
    quote = r"(?:'|&apos;)"
    out = re.sub(rf"{quote}{old_q}{quote}!", lambda m: new_tok + "!", text)
    if not _sheet_ref_needs_quotes(old):
        out = re.sub(rf"(?<![\w.'\]\[!]){re.escape(old)}!", lambda m: new_tok + "!", out)
    return out


def _rename_refs_in_xml(xml: str, old: str, new: str) -> str:
    def fix(m: re.Match[str]) -> str:
        return m.group(1) + _rename_refs_in_formula(m.group("body"), old, new) + m.group(4)
    return _FORMULA_TAG_RE.sub(fix, xml)


def _split_update(raw_value: Any) -> tuple[Any, dict[str, Any], bool]:
    """
    Split an update into (value_part, style_spec, value_given).
    Plain values and {'date': ...} / {'formula': ...} pass straight through.
    Dicts with 'fill' or 'style_from' carry styling; omitting 'value'/'date'/'formula'
    gives a style-only change that leaves the cell content untouched.
    """
    if not isinstance(raw_value, dict):
        return raw_value, {}, True
    unknown = set(raw_value) - _UPDATE_DICT_KEYS
    if unknown:
        raise ValueError(f"Unknown update keys {sorted(unknown)}; allowed: {sorted(_UPDATE_DICT_KEYS)}.")
    value_keys = [k for k in ("value", "date", "formula") if k in raw_value]
    if len(value_keys) > 1:
        raise ValueError(f"Use only one of 'value', 'date' or 'formula' per cell (got {value_keys}).")
    style: dict[str, Any] = {}
    if "fill" in raw_value:
        fill = raw_value["fill"]
        if fill is None or str(fill).strip().lower() == "none":
            style["fill"] = "none"
        else:
            m = _HEX_RGB_RE.match(str(fill).strip())
            if not m:
                raise ValueError(f"'fill' must be a 6-digit hex colour like '00B050' or 'none', got {fill!r}.")
            style["fill"] = m.group(1).upper()
    if "style_from" in raw_value:
        style["style_from"] = str(raw_value["style_from"]).strip()
    if not value_keys:
        if not style:
            raise ValueError("Update dict has no value and no styling.")
        return None, style, False
    key = value_keys[0]
    value_part = raw_value["value"] if key == "value" else {key: raw_value[key]}
    return value_part, style, True


def _get_style_attr(attrs: str | None) -> str | None:
    if not attrs:
        return None
    m = re.search(r'(?<=\s)s=(?:"([^"]*)"|\'([^\']*)\')', attrs)
    if not m:
        return None
    return m.group(1) if m.group(1) is not None else m.group(2)


def _set_style_attr(attrs: str, s_value: str) -> str:
    if re.search(r'(?<=\s)s=(?:"[^"]*"|\'[^\']*\')', attrs):
        return re.sub(r'(?<=\s)s=(?:"[^"]*"|\'[^\']*\')', f's="{s_value}"', attrs, count=1)
    return attrs.rstrip() + f' s="{s_value}"'


def _set_xml_attr(tag: str, name: str, value: str) -> str:
    """Set/replace an attribute on a start tag string such as '<xf a="1"/>' or '<fills count="2">'."""
    pat = rf'(?<=\s){re.escape(name)}=(?:"[^"]*"|\'[^\']*\')'
    if re.search(pat, tag):
        return re.sub(pat, f'{name}="{value}"', tag, count=1)
    if tag.endswith("/>"):
        return tag[:-2].rstrip() + f' {name}="{value}"/>'
    return tag[:-1].rstrip() + f' {name}="{value}">'


class _StylePatcher:
    """Append-only editor for xl/styles.xml (never alters existing fills or cell formats)."""

    def __init__(self, zf: zipfile.ZipFile, meta: dict[str, Any]):
        rels_root = ET.fromstring(zf.read(meta["rels_entry"]))
        entry = None
        for rel in rels_root:
            if rel.tag.split("}")[-1] == "Relationship" and rel.attrib.get("Type", "").endswith("/styles"):
                target = rel.attrib.get("Target", "")
                norm = target.lstrip("/") if target.startswith("/") else posixpath.normpath(
                    posixpath.join(meta["wb_dir"], target)
                )
                entry = _resolve_zip_entry(zf, norm)
                break
        if not entry:
            raise ValueError("Workbook has no styles part; cannot apply fills or date formats.")
        self.entry = entry
        self.xml = _decode_xml(zf.read(entry))
        self.pfx = _detect_tag_prefix(self.xml, "styleSheet")
        self.changed = False
        self._fill_cache: dict[str, int] = {}
        self._xf_cache: dict[tuple[int, str | None, bool], int] = {}
        self._custom_numfmts = {
            int(m.group(1) or m.group(2)): (m.group(3) if m.group(3) is not None else m.group(4))
            for m in re.finditer(
                r'<(?:[A-Za-z_][\w.-]*:)?numFmt\b[^>]*?numFmtId=(?:"(\d+)"|\'(\d+)\')[^>]*?'
                r'formatCode=(?:"([^"]*)"|\'([^\']*)\')',
                self.xml,
            )
        }

    def _block(self, name: str) -> re.Match[str]:
        epfx = re.escape(self.pfx)
        m = re.search(rf"(?P<open><{epfx}{name}\b{_ATTR_CHARS}>)(?P<body>.*?)(?P<close></{epfx}{name}>)", self.xml, re.DOTALL)
        if not m:
            raise ValueError(f"styles.xml has no <{name}> block; cannot add styles safely.")
        return m

    def _xf_tags(self) -> tuple[re.Match[str], list[str]]:
        m = self._block("cellXfs")
        epfx = re.escape(self.pfx)
        xfs = re.findall(rf"<{epfx}xf\b{_ATTR_CHARS}(?:/>|>.*?</{epfx}xf>)", m.group("body"), re.DOTALL)
        return m, xfs

    def xf_count(self) -> int:
        return len(self._xf_tags()[1])

    def is_date_format(self, s_index: int) -> bool:
        _, xfs = self._xf_tags()
        if s_index >= len(xfs):
            return False
        nm = re.search(r'(?<=\s)numFmtId=(?:"(\d+)"|\'(\d+)\')', xfs[s_index])
        fmt_id = int((nm.group(1) or nm.group(2))) if nm else 0
        if fmt_id in _BUILTIN_DATE_NUMFMT_IDS:
            return True
        code = self._custom_numfmts.get(fmt_id)
        if not code:
            return False
        stripped = re.sub(r'"[^"]*"|\[[^\]]*\]|\\.', "", code).lower()
        return bool(re.search(r"[dy]|m{3,}", stripped)) or ("m" in stripped and ("d" in stripped or "y" in stripped))

    def _fill_id(self, rgb: str) -> int:
        if rgb == "none":
            return 0
        if rgb in self._fill_cache:
            return self._fill_cache[rgb]
        m = self._block("fills")
        epfx = re.escape(self.pfx)
        count = len(re.findall(rf"<{epfx}fill\b{_ATTR_CHARS}(?:/>|>)", m.group("body")))
        p = self.pfx
        new_fill = (
            f'<{p}fill><{p}patternFill patternType="solid"><{p}fgColor rgb="FF{rgb}"/>'
            f'<{p}bgColor indexed="64"/></{p}patternFill></{p}fill>'
        )
        new_open = _set_xml_attr(m.group("open"), "count", str(count + 1))
        self.xml = self.xml[: m.start()] + new_open + m.group("body") + new_fill + m.group("close") + self.xml[m.end():]
        self._fill_cache[rgb] = count
        self.changed = True
        return count

    def derive(self, base_s: int, fill: str | None, date_format: bool) -> int:
        key = (base_s, fill, date_format)
        if key in self._xf_cache:
            return self._xf_cache[key]
        fill_id = self._fill_id(fill) if fill is not None else None
        m, xfs = self._xf_tags()
        if base_s >= len(xfs):
            raise ValueError(f"Style index {base_s} not found in styles.xml ({len(xfs)} cell formats).")
        src = xfs[base_s]
        epfx = re.escape(self.pfx)
        open_m = re.match(rf"<{epfx}xf\b{_ATTR_CHARS}/?>", src)
        tag = open_m.group(0)
        new_tag = tag
        if fill_id is not None:
            new_tag = _set_xml_attr(_set_xml_attr(new_tag, "fillId", str(fill_id)), "applyFill", "1")
        if date_format:
            new_tag = _set_xml_attr(
                _set_xml_attr(new_tag, "numFmtId", str(_DEFAULT_DATE_NUMFMT_ID)), "applyNumberFormat", "1"
            )
        clone = new_tag + src[len(tag):]
        new_index = len(xfs)
        new_open = _set_xml_attr(m.group("open"), "count", str(new_index + 1))
        self.xml = self.xml[: m.start()] + new_open + m.group("body") + clone + m.group("close") + self.xml[m.end():]
        self._xf_cache[key] = new_index
        self.changed = True
        return new_index

    def output_bytes(self) -> bytes:
        data = self.xml.encode("utf-8")
        ET.fromstring(data)
        return data


def _extract_text_without_phonetics(container: ET.Element) -> str:
    """Read <t> and <r><t> text inside <si> or <is> while ignoring <rPh> phonetic runs."""
    parts: list[str] = []
    for child in container:
        local = child.tag.split("}")[-1]
        if local == "t":
            parts.append(child.text or "")
        elif local == "r":
            for rchild in child:
                if rchild.tag.split("}")[-1] == "t":
                    parts.append(rchild.text or "")
    return "".join(parts)


# ------------------------------------------------------------------------------
# Workbook & worksheet metadata readers (strictly read-only)
# ------------------------------------------------------------------------------

def _discover_workbook_paths(zf: zipfile.ZipFile) -> tuple[str, str, str]:
    """Discover (wb_entry, wb_dir, wb_rels_entry) from _rels/.rels with fallback to xl/workbook.xml."""
    wb_candidate = "xl/workbook.xml"
    root_rels_entry = _resolve_zip_entry(zf, "_rels/.rels")
    if root_rels_entry:
        root_rels = ET.fromstring(zf.read(root_rels_entry))
        for rel in root_rels:
            if rel.tag.split("}")[-1] != "Relationship":
                continue
            if rel.attrib.get("Type", "").endswith("/officeDocument"):
                target = rel.attrib.get("Target", "")
                if target:
                    wb_candidate = target.lstrip("/")
                    break

    wb_entry = _resolve_zip_entry(zf, wb_candidate)
    if not wb_entry:
        raise ValueError(f"Archive is missing main workbook part ({wb_candidate!r}).")

    wb_dir, wb_file = posixpath.split(wb_entry)
    rels_candidate = posixpath.join(wb_dir, "_rels", f"{wb_file}.rels")
    rels_entry = _resolve_zip_entry(zf, rels_candidate)
    if not rels_entry:
        raise ValueError(f"Archive is missing workbook relationships part ({rels_candidate!r}).")

    return wb_entry, wb_dir, rels_entry


def _read_workbook_metadata(zf: zipfile.ZipFile) -> dict[str, Any]:
    """Read sheets, sheetIds, visibility, 1904 date flag, and workbook defined names."""
    wb_entry, wb_dir, rels_entry = _discover_workbook_paths(zf)

    wb_root = ET.fromstring(zf.read(wb_entry))
    rels_root = ET.fromstring(zf.read(rels_entry))

    use_1904 = False
    for elem in wb_root.iter():
        if elem.tag.endswith("}workbookPr") or elem.tag == "workbookPr":
            use_1904 = elem.attrib.get("date1904") in ("1", "true", "True")
            break

    rid_to_target: dict[str, str] = {}
    for rel in rels_root.iter():
        if rel.tag.endswith("}Relationship") or rel.tag == "Relationship":
            rid = rel.attrib.get("Id")
            target = rel.attrib.get("Target")
            if rid and target and rel.attrib.get("TargetMode") != "External":
                norm = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(wb_dir, target))
                resolved = _resolve_zip_entry(zf, norm) or norm
                rid_to_target[rid] = resolved

    sheets: dict[str, dict[str, Any]] = {}
    for elem in wb_root.iter():
        if elem.tag.endswith("}sheet") or elem.tag == "sheet":
            name = elem.attrib.get("name")
            sheet_id = elem.attrib.get("sheetId", "")
            state = elem.attrib.get("state", "visible")
            rid = next(
                (v for k, v in elem.attrib.items() if k.endswith("}id") or k == "r:id"),
                None,
            )
            if name and rid and rid in rid_to_target:
                sheets[name] = {
                    "path": rid_to_target[rid],
                    "sheet_id": sheet_id,
                    "state": state,
                }

    # Parse workbook-level single-cell defined names (e.g. 'Control_Panel'!$B$5)
    defined_names: dict[str, dict[str, str]] = {}
    dn_cell_re = re.compile(r"^(?:'((?:[^']|'')+)'|([^'!]+))!\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)$")
    for elem in wb_root.iter():
        if elem.tag.endswith("}definedName") or elem.tag == "definedName":
            name = elem.attrib.get("name")
            if not name or name.startswith("_xlnm.") or "localSheetId" in elem.attrib:
                continue
            text = (elem.text or "").strip()
            m = dn_cell_re.match(text)
            if m:
                raw_sheet = m.group(1).replace("''", "'") if m.group(1) is not None else m.group(2)
                try:
                    _, _, ref = _parse_cell_ref(f"{m.group(3)}{m.group(4)}")
                except ValueError:
                    continue
                if raw_sheet in sheets:
                    defined_names[name] = {"sheet": raw_sheet, "cell": ref, "formula": text}

    return {
        "wb_entry": wb_entry,
        "wb_dir": wb_dir,
        "rels_entry": rels_entry,
        "sheets": sheets,
        "use_1904": use_1904,
        "defined_names": defined_names,
    }


def _read_shared_strings(zf: zipfile.ZipFile, wb_dir: str = "xl") -> list[str]:
    """Read sharedStrings.xml in read-only mode, ignoring <rPh> phonetic runs."""
    ss_entry = _resolve_zip_entry(zf, posixpath.join(wb_dir, "sharedStrings.xml")) or _resolve_zip_entry(
        zf, "xl/sharedStrings.xml"
    )
    if not ss_entry:
        return []
    root = ET.fromstring(zf.read(ss_entry))
    strings: list[str] = []
    for si in root:
        if si.tag.endswith("}si") or si.tag == "si":
            strings.append(_extract_text_without_phonetics(si))
    return strings


def _read_sheet_guardrails(zf: zipfile.ZipFile, sheet_entry: str, sheet_xml: str) -> dict[str, Any]:
    """
    Read merged ranges, sheet protection, simple list data validations,
    Excel Table header ranges, and PivotTable output ranges for a worksheet.
    """
    root = ET.fromstring(sheet_xml.encode("utf-8"))

    merged_ranges: list[dict[str, Any]] = []
    for elem in root.iter():
        if elem.tag.split("}")[-1] == "mergeCell":
            ref = elem.attrib.get("ref", "")
            bounds = _parse_range_bounds(ref)
            if bounds:
                anchor = f"{_index_to_col(bounds[0])}{bounds[1]}"
                merged_ranges.append({"ref": ref, "bounds": bounds, "anchor": anchor})

    is_protected = any(elem.tag.split("}")[-1] == "sheetProtection" for elem in root.iter())

    list_validations: list[dict[str, Any]] = []
    for elem in root.iter():
        if elem.tag.split("}")[-1] == "dataValidation" and elem.attrib.get("type") == "list":
            sqref = elem.attrib.get("sqref", "")
            f1 = next((c.text for c in elem if c.tag.split("}")[-1] == "formula1"), None)
            if f1 and f1.startswith('"') and f1.endswith('"'):
                allowed = [item.strip() for item in f1[1:-1].split(",")]
                bounds_list = [b for tok in sqref.split() if (b := _parse_range_bounds(tok))]
                list_validations.append({"sqref": sqref, "bounds_list": bounds_list, "allowed": allowed})

    table_headers: list[dict[str, Any]] = []
    pivot_ranges: list[dict[str, Any]] = []

    sheet_dir, sheet_file = posixpath.split(sheet_entry)
    rels_candidate = posixpath.join(sheet_dir, "_rels", f"{sheet_file}.rels")
    rels_entry = _resolve_zip_entry(zf, rels_candidate)
    if rels_entry:
        rels_root = ET.fromstring(zf.read(rels_entry))
        for rel in rels_root:
            if rel.tag.split("}")[-1] != "Relationship":
                continue
            rtype = rel.attrib.get("Type", "")
            target = rel.attrib.get("Target", "")
            if not target or rel.attrib.get("TargetMode") == "External":
                continue
            resolved = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(sheet_dir, target))
            resolved_entry = _resolve_zip_entry(zf, resolved)
            if not resolved_entry:
                continue

            if rtype.endswith("/table"):
                troot = ET.fromstring(zf.read(resolved_entry))
                tname = troot.attrib.get("displayName") or troot.attrib.get("name") or resolved_entry
                tref = troot.attrib.get("ref", "")
                hdr_rows = int(troot.attrib.get("headerRowCount", "1"))
                bounds = _parse_range_bounds(tref)
                if bounds and hdr_rows > 0:
                    hdr_bounds = (bounds[0], bounds[1], bounds[2], bounds[1] + hdr_rows - 1)
                    hdr_ref = f"{_index_to_col(hdr_bounds[0])}{hdr_bounds[1]}:{_index_to_col(hdr_bounds[2])}{hdr_bounds[3]}"
                    table_headers.append({"name": tname, "table_ref": tref, "header_ref": hdr_ref,
                                          "bounds": hdr_bounds, "entry": resolved_entry})

            elif rtype.endswith("/pivotTable"):
                proot = ET.fromstring(zf.read(resolved_entry))
                pname = proot.attrib.get("name") or resolved_entry
                loc = next((c for c in proot if c.tag.split("}")[-1] == "location"), None)
                if loc is not None and loc.attrib.get("ref"):
                    pref = loc.attrib["ref"]
                    bounds = _parse_range_bounds(pref)
                    if bounds:
                        pivot_ranges.append({"name": pname, "ref": pref, "bounds": bounds})

    return {
        "merged_ranges": merged_ranges,
        "is_protected": is_protected,
        "list_validations": list_validations,
        "table_headers": table_headers,
        "pivot_ranges": pivot_ranges,
    }


def _extract_display_value(
    cell_xml: str,
    shared_strings: list[str],
    xmlns_decls: str,
) -> Any:
    """Decode an existing <c> snippet safely even with Excel 365 namespace prefixes."""
    try:
        wrapper = ET.fromstring(f"<_w {xmlns_decls}>{cell_xml}</_w>")
        elem = wrapper[0]
    except (ET.ParseError, IndexError):
        return None

    cell_type = elem.attrib.get("t")
    if cell_type == "s":
        v = next((c for c in elem if c.tag.endswith("}v") or c.tag == "v"), None)
        if v is not None and v.text is not None and v.text.isdigit():
            idx = int(v.text)
            return shared_strings[idx] if 0 <= idx < len(shared_strings) else f"[shared:{idx}]"
        return None

    if cell_type == "inlineStr":
        is_elem = next((c for c in elem if c.tag.split("}")[-1] == "is"), None)
        return _extract_text_without_phonetics(is_elem) if is_elem is not None else ""

    if cell_type == "b":
        v = next((c for c in elem if c.tag.endswith("}v") or c.tag == "v"), None)
        if v is not None and v.text is not None:
            return v.text == "1"
        return None

    v = next((c for c in elem if c.tag.endswith("}v") or c.tag == "v"), None)
    return v.text if v is not None else None


# ------------------------------------------------------------------------------
# Surgical XML patching primitives (row-scoped for high speed on large sheets)
# ------------------------------------------------------------------------------

def _build_cell_xml(
    ref: str,
    kind: str,
    norm_value: Any,
    existing_attrs: str | None,
    pfx: str,
    style_override: str | None = None,
) -> str:
    """
    Construct replacement <c> XML while preserving existing style (s="...") and
    Excel 365 attributes (xr:uid, etc.), but stripping stale t / cm / vm attrs.
    """
    if existing_attrs is None:
        base_attrs = f' r="{ref}"'
    else:
        base_attrs = _STRIP_ON_REPLACE_ATTRS_RE.sub("", existing_attrs).rstrip()
    if style_override is not None:
        base_attrs = _set_style_attr(base_attrs, style_override)

    if kind == "clear":
        return f"<{pfx}c{base_attrs}/>"

    if kind in ("number", "date"):
        return f"<{pfx}c{base_attrs}><{pfx}v>{norm_value}</{pfx}v></{pfx}c>"

    if kind == "formula":
        return f"<{pfx}c{base_attrs}><{pfx}f>{xml_escape(str(norm_value))}</{pfx}f></{pfx}c>"

    if kind == "bool":
        return f'<{pfx}c{base_attrs} t="b"><{pfx}v>{norm_value}</{pfx}v></{pfx}c>'

    if kind == "string":
        text = str(norm_value)
        escaped = xml_escape(text)
        needs_preserve = (
            text != text.strip()
            or "\n" in text
            or "\r" in text
            or "\t" in text
        )
        space_attr = ' xml:space="preserve"' if needs_preserve else ""
        return (
            f'<{pfx}c{base_attrs} t="inlineStr">'
            f"<{pfx}is><{pfx}t{space_attr}>{escaped}</{pfx}t></{pfx}is>"
            f"</{pfx}c>"
        )

    raise ValueError(f"Unhandled cell kind: {kind}")


def _find_cell_pattern(ref: str, pfx: str) -> re.Pattern[str]:
    epfx = re.escape(pfx)
    ref_ci = "".join(f"[{ch.upper()}{ch.lower()}]" if ch.isalpha() else ch for ch in ref)
    return re.compile(
        rf'<{epfx}c\b(?P<attrs>{_ATTR_CHARS}(?<=\s)r=(?:"{ref_ci}"|\'{ref_ci}\'){_ATTR_CHARS})'
        rf"(?:(?P<self>/)>|>(?P<body>.*?)</{epfx}c>)",
        re.DOTALL,
    )


def _find_cell_in_sheet_data(
    sdbody: str,
    ref: str,
    row_num: int,
    pfx: str,
) -> tuple[int, int, str, str, str] | None:
    """
    Fast row-scoped lookup for <c r="{ref}"> inside <sheetData>.
    Returns (start_offset, end_offset, full_cell_xml, attrs, body) or None.
    Falls back to a full scan only if the sheet contains <row> tags without r="...".
    """
    epfx = re.escape(pfx)
    row_re = re.compile(
        rf'<{epfx}row\b{_ATTR_CHARS}(?<=\s)r=(?:"{row_num}"|\'{row_num}\'){_ATTR_CHARS}'
        rf"(?:(?P<self>/)>|>(?P<rbody>.*?)</{epfx}row>)",
        re.DOTALL,
    )
    rm = row_re.search(sdbody)
    if rm:
        if rm.group("self"):
            return None
        rbody_start = rm.start("rbody")
        cm = _find_cell_pattern(ref, pfx).search(rm.group("rbody"))
        if not cm:
            return None
        return (
            rbody_start + cm.start(),
            rbody_start + cm.end(),
            cm.group(0),
            cm.group("attrs"),
            cm.group("body") or "",
        )

    # Row with explicit r="row_num" not found. Only scan entire sdbody if some <row> omits r=
    if re.search(rf"<{epfx}row(?:\s*>|\s+(?![^>]*\br=))", sdbody):
        cm = _find_cell_pattern(ref, pfx).search(sdbody)
        if cm:
            return cm.start(), cm.end(), cm.group(0), cm.group("attrs"), cm.group("body") or ""
    return None


def _locate_sheet_data(sheet_xml: str, pfx: str) -> re.Match[str]:
    epfx = re.escape(pfx)
    match = re.search(
        rf"<{epfx}sheetData\b(?P<sdattrs>{_ATTR_CHARS})"
        rf"(?:(?P<self>/)>|>(?P<sdbody>.*?)</{epfx}sheetData>)",
        sheet_xml,
        re.DOTALL,
    )
    if not match:
        raise RuntimeError("Could not locate <sheetData> inside target worksheet XML.")
    return match


def _classify_formula_master(body: str, pfx: str) -> str | None:
    """
    Return 'shared' if cell is a shared-formula master (<f t="shared" ref="...">),
    'multi_array' if cell is a multi-cell CSE array master (<f t="array" ref="A1:B5">),
    otherwise None.
    """
    epfx = re.escape(pfx)
    m = re.search(rf"<{epfx}f\b(?P<fattrs>{_ATTR_CHARS})(?:/>|>)", body)
    if not m:
        return None
    fattrs = m.group("fattrs")
    t_m = re.search(r'(?<=\s)t=(?:"([^"]*)"|\'([^\']*)\')', fattrs)
    ref_m = re.search(r'(?<=\s)ref=(?:"([^"]*)"|\'([^\']*)\')', fattrs)
    if not t_m or not ref_m:
        return None
    ftype = t_m.group(1) if t_m.group(1) is not None else t_m.group(2)
    fref = ref_m.group(1) if ref_m.group(1) is not None else ref_m.group(2)
    if ftype == "shared" and fref:
        return "shared"
    if ftype == "array" and ":" in fref:
        return "multi_array"
    return None


def _insert_missing_cell(
    sdbody: str,
    col_idx: int,
    row_num: int,
    new_cell_xml: str,
    pfx: str,
) -> str:
    """Insert a brand-new <c> into an existing <row> (in column order) or create the <row>."""
    epfx = re.escape(pfx)
    row_pattern = re.compile(
        rf'<{epfx}row\b(?P<rattrs>{_ATTR_CHARS}(?<=\s)r=(?:"{row_num}"|\'{row_num}\'){_ATTR_CHARS})'
        rf"(?:(?P<self>/)>|>(?P<rbody>.*?)</{epfx}row>)",
        re.DOTALL,
    )
    row_match = row_pattern.search(sdbody)

    if row_match:
        rattrs = re.sub(r'\s+spans=(?:"[^"]*"|\'[^\']*\')', "", row_match.group("rattrs")).rstrip()
        if row_match.group("self"):
            replacement = f"<{pfx}row{rattrs}>{new_cell_xml}</{pfx}row>"
            return sdbody[: row_match.start()] + replacement + sdbody[row_match.end() :]

        rbody = row_match.group("rbody")
        insert_pos = len(rbody)
        cell_ref_scan = re.compile(
            rf'<{epfx}c\b{_ATTR_CHARS}(?<=\s)r=(?:"([A-Za-z]+)\d+"|\'([A-Za-z]+)\d+\')'
        )
        for cm in cell_ref_scan.finditer(rbody):
            existing_col = cm.group(1) or cm.group(2)
            if _col_to_index(existing_col) > col_idx:
                insert_pos = cm.start()
                break

        new_rbody = rbody[:insert_pos] + new_cell_xml + rbody[insert_pos:]
        replacement = f"<{pfx}row{rattrs}>{new_rbody}</{pfx}row>"
        return sdbody[: row_match.start()] + replacement + sdbody[row_match.end() :]

    new_row_xml = f'<{pfx}row r="{row_num}">{new_cell_xml}</{pfx}row>'
    insert_pos = len(sdbody)
    row_num_scan = re.compile(rf'<{epfx}row\b{_ATTR_CHARS}(?<=\s)r=(?:"(\d+)"|\'(\d+)\')')
    for rm in row_num_scan.finditer(sdbody):
        existing_row_num = int(rm.group(1) or rm.group(2))
        if existing_row_num > row_num:
            insert_pos = rm.start()
            break

    return sdbody[:insert_pos] + new_row_xml + sdbody[insert_pos:]


def _expand_dimension_if_needed(
    sheet_xml: str,
    inserted_coords: list[tuple[int, int]],
    pfx: str,
) -> str:
    """Surgically expand <dimension ref="..."/> if newly inserted cells fall outside it."""
    if not inserted_coords:
        return sheet_xml
    epfx = re.escape(pfx)
    dim_re = re.compile(rf"<{epfx}dimension\b(?P<attrs>{_ATTR_CHARS})(?P<end>/>|>\s*</{epfx}dimension>)")
    m = dim_re.search(sheet_xml)
    if not m:
        return sheet_xml
    ref_m = re.search(r'(?<=\s)ref=(?:"([^"]*)"|\'([^\']*)\')', m.group("attrs"))
    if not ref_m:
        return sheet_xml
    cur_ref = ref_m.group(1) or ref_m.group(2)
    bounds = _parse_range_bounds(cur_ref)
    if not bounds:
        return sheet_xml

    c1, r1, c2, r2 = bounds
    for ci, ri in inserted_coords:
        c1, r1 = min(c1, ci), min(r1, ri)
        c2, r2 = max(c2, ci), max(r2, ri)

    if (c1, r1, c2, r2) == bounds:
        return sheet_xml

    new_ref = (
        f"{_index_to_col(c1)}{r1}"
        if (c1 == c2 and r1 == r2)
        else f"{_index_to_col(c1)}{r1}:{_index_to_col(c2)}{r2}"
    )
    new_attrs = re.sub(
        r'(?<=\s)ref=(?:"[^"]*"|\'[^\']*\')',
        f'ref="{new_ref}"',
        m.group("attrs"),
        count=1,
    )
    return sheet_xml[: m.start()] + f"<{pfx}dimension{new_attrs}{m.group('end')}" + sheet_xml[m.end() :]


def _prune_calc_chain(
    calc_chain_xml: str,
    removed_formulas: set[tuple[str, str]],
) -> tuple[str | None, int]:
    """
    Surgically remove overwritten formula cells from xl/calcChain.xml.
    Handles both <c .../> and <c ...></c> entries, and propagates inherited
    `i="sheetId"` to the following kept <c> entry when a removed entry carried `i`.
    """
    if not removed_formulas:
        return calc_chain_xml, 0

    pfx = _detect_tag_prefix(calc_chain_xml, "calcChain")
    epfx = re.escape(pfx)
    c_re = re.compile(rf"<{epfx}c\b(?P<attrs>{_ATTR_CHARS})(?P<end>/>|>\s*</{epfx}c>)")
    r_re = re.compile(r'(?<=\s)r=(?:"([^"]*)"|\'([^\']*)\')')
    i_re = re.compile(r'(?<=\s)i=(?:"([^"]*)"|\'([^\']*)\')')

    matches = list(c_re.finditer(calc_chain_xml))
    if not matches:
        return calc_chain_xml, 0

    current_i: str | None = None
    kept_segments: list[str] = []
    last_pos = 0
    pending_i_to_propagate: str | None = None
    removed_count = 0
    remaining_count = 0

    for m in matches:
        attrs = m.group("attrs")
        rm = r_re.search(attrs)
        im = i_re.search(attrs)
        ref = (rm.group(1) or rm.group(2)).upper() if rm else ""
        explicit_i = (im.group(1) or im.group(2)) if im else None
        if explicit_i is not None:
            current_i = explicit_i

        if current_i is not None and (current_i, ref) in removed_formulas:
            kept_segments.append(calc_chain_xml[last_pos : m.start()])
            last_pos = m.end()
            removed_count += 1
            if explicit_i is not None:
                pending_i_to_propagate = explicit_i
        else:
            remaining_count += 1
            if pending_i_to_propagate is not None:
                if explicit_i is None:
                    kept_segments.append(calc_chain_xml[last_pos : m.start()])
                    new_tag = f'<{pfx}c{attrs.rstrip()} i="{pending_i_to_propagate}"{m.group("end")}'
                    kept_segments.append(new_tag)
                    last_pos = m.end()
                pending_i_to_propagate = None

    if removed_count == 0:
        return calc_chain_xml, 0

    kept_segments.append(calc_chain_xml[last_pos:])
    if remaining_count == 0:
        return None, removed_count

    return "".join(kept_segments), removed_count


def _set_full_calc_on_load(wb_xml: str) -> str:
    """Add/replace fullCalcOnLoad="1" on <calcPr>, creating <calcPr> if absent."""
    pfx = _detect_tag_prefix(wb_xml, "workbook")
    m = re.search(rf"<(?:[A-Za-z_][\w.-]*:)?calcPr\b{_ATTR_CHARS}/?>", wb_xml)
    if m:
        return wb_xml[: m.start()] + _set_xml_attr(m.group(0), "fullCalcOnLoad", "1") + wb_xml[m.end():]
    tag = f'<{pfx}calcPr fullCalcOnLoad="1"/>'
    # calcPr must follow definedNames / sheets and precede oleSize, customWorkbookViews, pivotCaches, ...
    for after in ("definedNames", "externalReferences", "functionGroups", "sheets"):
        end = re.search(rf"</{re.escape(pfx)}{after}>", wb_xml)
        if end:
            return wb_xml[: end.end()] + tag + wb_xml[end.end():]
    raise RuntimeError("Could not find a place to insert <calcPr> in workbook.xml.")


def _rename_table_column(table_xml: str, col_offset: int, new_name: str) -> tuple[str, str]:
    """Rename the col_offset-th <tableColumn> (0-based). Returns (new_xml, old_name)."""
    cols = list(re.finditer(r"<(?:[A-Za-z_][\w.-]*:)?tableColumn\b" + _ATTR_CHARS + r"/?>", table_xml))
    if col_offset >= len(cols):
        raise ValueError("Table header cell does not map to a <tableColumn> entry.")
    tag = cols[col_offset].group(0)
    nm = re.search(r'(?<=\s)name=(?:"([^"]*)"|\'([^\']*)\')', tag)
    old = (nm.group(1) if nm.group(1) is not None else nm.group(2)) if nm else ""
    new_tag = _set_xml_attr(tag, "name", xml_escape(new_name, {'"': "&quot;"}))
    m = cols[col_offset]
    return table_xml[: m.start()] + new_tag + table_xml[m.end():], old


def _remove_calc_chain_refs(
    content_types_xml: str,
    wb_rels_xml: str,
    calc_chain_entry: str = "xl/calcChain.xml",
) -> tuple[str, str]:
    """If calcChain.xml becomes completely empty, cleanly remove its Override and Relationship."""
    part_path = "/" + calc_chain_entry.lstrip("/")
    epart = re.escape(part_path)
    ct_out = re.sub(
        rf'<Override\b{_ATTR_CHARS}PartName=(?:"{epart}"|\'{epart}\'){_ATTR_CHARS}(?:/>|>\s*</Override>)',
        "",
        content_types_xml,
        flags=re.IGNORECASE,
    )
    rels_out = re.sub(
        rf'<Relationship\b{_ATTR_CHARS}Type=(?:"[^"]*/calcChain"|\'[^\']*/calcChain\'){_ATTR_CHARS}(?:/>|>\s*</Relationship>)',
        "",
        wb_rels_xml,
    )
    return ct_out, rels_out


# ------------------------------------------------------------------------------
# Public API: inspect_xlsx, patch_xlsx_multi, patch_xlsx
# ------------------------------------------------------------------------------

def inspect_xlsx(
    input_path: str | Path,
    sheet_name: str | None = None,
    cells: list[str] | None = None,
) -> dict[str, Any]:
    """
    Inspect workbook structure, sensitive OOXML parts (external links/PivotTables/
    Dynamic Arrays/Threaded Comments/VBA), Named Ranges, and optional cell values
    without modifying the file.
    """
    path = Path(input_path)
    _validate_workbook_path(path)

    with zipfile.ZipFile(path, "r") as zf:
        names = zf.namelist()
        meta = _read_workbook_metadata(zf)
        sheets = meta["sheets"]
        shared_strings = _read_shared_strings(zf, meta["wb_dir"])

        sensitive_parts = [
            n
            for n in names
            if n.startswith("xl/externalLinks/")
            or n.startswith("customXml/")
            or n.startswith("xl/connections")
            or n.startswith("xl/queryTables/")
            or n.startswith("xl/pivotTables/")
            or n.startswith("xl/slicers/")
            or n.startswith("xl/timelines/")
            or n.startswith("xl/threadedComments/")
            or n.startswith("xl/model/")
            or n == "xl/metadata.xml"
            or n.endswith("vbaProject.bin")
        ]

        result: dict[str, Any] = {
            "file": str(path),
            "sheets": [
                {"name": name, "sheet_id": info["sheet_id"], "state": info["state"]}
                for name, info in sheets.items()
            ],
            "date_system_1904": meta["use_1904"],
            "full_calc_on_load": bool(
                re.search(
                    r'<(?:[A-Za-z_][\w.-]*:)?calcPr\b[^>]*\sfullCalcOnLoad=(?:"(?:1|true)"|\'(?:1|true)\')',
                    _decode_xml(zf.read(meta["wb_entry"])),
                )
            ),
            "defined_names": meta["defined_names"],
            "use_surgical_patcher_recommended": bool(sensitive_parts),
            "sensitive_parts": sorted(sensitive_parts),
        }

        if sheet_name:
            if sheet_name not in sheets:
                raise KeyError(f"Sheet {sheet_name!r} not found. Available: {list(sheets.keys())}")
            sheet_entry = sheets[sheet_name]["path"]
            sheet_xml = _decode_xml(zf.read(sheet_entry))
            guardrails = _read_sheet_guardrails(zf, sheet_entry, sheet_xml)
            result["sheet_inspection"] = {
                "sheet": sheet_name,
                "is_protected": guardrails["is_protected"],
                "merged_ranges": [m["ref"] for m in guardrails["merged_ranges"]],
                "table_headers": [
                    {"name": t["name"], "header_ref": t["header_ref"]}
                    for t in guardrails["table_headers"]
                ],
                "pivot_ranges": [
                    {"name": p["name"], "ref": p["ref"]}
                    for p in guardrails["pivot_ranges"]
                ],
            }

            if cells:
                pfx = _detect_tag_prefix(sheet_xml, "worksheet")
                xmlns_decls = _extract_xmlns_decls(sheet_xml, "worksheet")
                sd_match = _locate_sheet_data(sheet_xml, pfx)
                sdbody = "" if sd_match.group("self") else sd_match.group("sdbody")
                formula_re = re.compile(rf"<{re.escape(pfx)}f(?:\s|>|/)")

                cell_values: dict[str, Any] = {}
                for raw_ref in cells:
                    if raw_ref in meta["defined_names"]:
                        dn = meta["defined_names"][raw_ref]
                        if dn["sheet"] != sheet_name:
                            raise ValueError(
                                f"Named range {raw_ref!r} points to sheet {dn['sheet']!r}, not {sheet_name!r}."
                            )
                        _, row_num, ref = _parse_cell_ref(dn["cell"])
                    else:
                        _, row_num, ref = _parse_cell_ref(raw_ref)

                    found = _find_cell_in_sheet_data(sdbody, ref, row_num, pfx)
                    if not found:
                        cell_values[raw_ref] = {"cell": ref, "exists": False, "value": None, "has_formula": False}
                    else:
                        _, _, full_xml, _, body = found
                        master_kind = _classify_formula_master(body, pfx)
                        cell_values[raw_ref] = {
                            "cell": ref,
                            "exists": True,
                            "value": _extract_display_value(full_xml, shared_strings, xmlns_decls),
                            "has_formula": bool(formula_re.search(body)),
                            "is_shared_formula_master": master_kind == "shared",
                            "is_multi_cell_array_master": master_kind == "multi_array",
                        }
                result["cells"] = cell_values

    return result


def patch_xlsx_multi(
    input_path: str | Path,
    output_path: str | Path | None,
    sheet_updates: dict[str, dict[str, Any]],
    *,
    expected_labels: dict[str, dict[str, str]] | None = None,
    allow_formula_overwrite: bool = True,
    blocked_sheet_patterns: list[str] | None = None,
    dry_run: bool = False,
    rename_sheets: dict[str, str] | None = None,
    full_calc_on_load: bool = True,
) -> dict[str, Any]:
    """
    Surgically patch cells across one or more worksheets in a single atomic pass.

    Args:
        input_path: Source .xlsx / .xlsm path (never modified).
        output_path: Destination path (must differ from input_path; optional when dry_run=True).
        sheet_updates: Mapping of {sheet_name: {cell_ref_or_named_range: new_value}}.
        expected_labels: Optional {sheet_name: {cell_ref_or_named_range: expected_substring}}.
        allow_formula_overwrite: Default True. Overwritten formula cells are pruned from
            xl/calcChain.xml; shared-formula masters and multi-cell CSE array masters are
            still refused. Set False to skip formula cells instead.
        blocked_sheet_patterns: Optional case-insensitive substrings blocking matching
            sheets from being edited (default: None / nothing blocked).
        full_calc_on_load: Default True. Sets fullCalcOnLoad on <calcPr> so formulas
            recalculate on open. Does not touch connections, so external data is not refreshed.
        dry_run: If True, executes all guardrails, XML validation, and diff calculations
            without writing any output file to disk.
    """
    src = Path(input_path).resolve()
    dst: Path | None = None
    if not dry_run:
        if output_path is None:
            raise ValueError("output_path is required unless dry_run=True.")
        dst = Path(output_path).resolve()
        if src == dst:
            raise ValueError("output_path must differ from input_path to protect the source file.")
    elif output_path is not None:
        dst = Path(output_path).resolve()

    _validate_workbook_path(src)
    non_empty_updates = {k: v for k, v in (sheet_updates or {}).items() if v}
    rename_sheets = {k: v for k, v in (rename_sheets or {}).items() if k != v}
    if not non_empty_updates and not rename_sheets and not full_calc_on_load:
        raise ValueError("Provide at least one cell update, sheet rename or full_calc_on_load.")

    patterns = [p.lower() for p in (blocked_sheet_patterns or []) if p]

    with zipfile.ZipFile(src, "r") as zin:
        meta = _read_workbook_metadata(zin)
        sheets = meta["sheets"]
        use_1904 = meta["use_1904"]
        defined_names = meta["defined_names"]
        shared_strings = _read_shared_strings(zin, meta["wb_dir"])

        if rename_sheets:
            final_names = set(sheets)
            for old, new in rename_sheets.items():
                if old not in sheets:
                    raise KeyError(f"Cannot rename {old!r}: sheet not found. Available: {list(sheets.keys())}")
                if not new or len(new) > 31 or _INVALID_SHEET_NAME_RE.search(new) or new.startswith("'") or new.endswith("'"):
                    raise ValueError(f"Invalid new sheet name {new!r} (max 31 chars, no []:*?/\\, no leading/trailing ').")
                for pat in patterns:
                    if pat in old.lower():
                        raise PermissionError(f"Refusing to rename protected sheet {old!r} (matched blocked pattern {pat!r}).")
                final_names.discard(old)
            for new in rename_sheets.values():
                if new.lower() in {n.lower() for n in final_names}:
                    raise ValueError(f"Cannot rename to {new!r}: a sheet with that name already exists.")
                final_names.add(new)

        for sname in non_empty_updates:
            if sname not in sheets:
                raise KeyError(f"Sheet {sname!r} not found. Available: {list(sheets.keys())}")
            for pat in patterns:
                if pat in sname.lower():
                    raise PermissionError(
                        f"Refusing to patch protected sheet {sname!r} (matched blocked pattern {pat!r})."
                    )

        modified_entries: dict[str, bytes] = {}
        removed_entries: set[str] = set()
        removed_formulas_for_calc_chain: set[tuple[str, str]] = set()
        all_changes: dict[str, list[dict[str, Any]]] = {}
        all_skipped_formulas: dict[str, list[str]] = {}
        warnings: list[str] = []
        style_patcher: _StylePatcher | None = None
        formula_cells_written: list[str] = []

        for sname, updates in non_empty_updates.items():
            sinfo = sheets[sname]
            target_sheet_entry = sinfo["path"]
            sheet_id = sinfo["sheet_id"]
            sheet_xml = _decode_xml(zin.read(target_sheet_entry))

            guardrails = _read_sheet_guardrails(zin, target_sheet_entry, sheet_xml)
            if guardrails["is_protected"]:
                warnings.append(f"Sheet {sname!r} has worksheet protection enabled.")

            pfx = _detect_tag_prefix(sheet_xml, "worksheet")
            xmlns_decls = _extract_xmlns_decls(sheet_xml, "worksheet")
            sd_match = _locate_sheet_data(sheet_xml, pfx)
            sdattrs = sd_match.group("sdattrs").rstrip()
            sdbody = "" if sd_match.group("self") else sd_match.group("sdbody")
            formula_re = re.compile(rf"<{re.escape(pfx)}f(?:\s|>|/)")

            # Anchor label verification (supports both A1 refs and Named Ranges)
            sheet_expected = (expected_labels or {}).get(sname)
            if sheet_expected:
                for raw_ref, expected_text in sheet_expected.items():
                    if raw_ref in defined_names:
                        dn = defined_names[raw_ref]
                        if dn["sheet"] != sname:
                            raise ValueError(
                                f"Expected-label named range {raw_ref!r} points to {dn['sheet']!r}, not {sname!r}."
                            )
                        _, row_num, ref = _parse_cell_ref(dn["cell"])
                    else:
                        _, row_num, ref = _parse_cell_ref(raw_ref)
                    found_lbl = _find_cell_in_sheet_data(sdbody, ref, row_num, pfx)
                    actual = (
                        _extract_display_value(found_lbl[2], shared_strings, xmlns_decls)
                        if found_lbl
                        else None
                    )
                    actual_str = "" if actual is None else str(actual)
                    if actual is None or expected_text.lower() not in actual_str.lower():
                        raise ValueError(
                            f"Layout safety check failed at {sname}!{ref}: "
                            f"expected label containing {expected_text!r}, found {actual!r}."
                        )

            # Pre-resolve targets and block duplicate cell collisions
            resolved_ops: list[tuple[str, str | None, str, int, str, Any]] = []
            seen_targets: dict[str, str] = {}
            for raw_key, raw_val in updates.items():
                named_range_used: str | None = None
                if raw_key in defined_names:
                    dn = defined_names[raw_key]
                    if dn["sheet"] != sname:
                        raise ValueError(
                            f"Named range {raw_key!r} points to {dn['sheet']!r}!{dn['cell']}, not sheet {sname!r}."
                        )
                    col, row_num, ref = _parse_cell_ref(dn["cell"])
                    named_range_used = raw_key
                else:
                    col, row_num, ref = _parse_cell_ref(raw_key)

                if ref in seen_targets:
                    raise ValueError(
                        f"Conflicting duplicate target cell {sname}!{ref} in updates "
                        f"(specified by both {seen_targets[ref]!r} and {raw_key!r})."
                    )
                seen_targets[ref] = raw_key
                resolved_ops.append((raw_key, named_range_used, col, row_num, ref, raw_val))

            sheet_changes: list[dict[str, Any]] = []
            sheet_skipped: list[str] = []
            inserted_coords: list[tuple[int, int]] = []

            for raw_key, named_range_used, col, row_num, ref, raw_val in resolved_ops:
                col_idx = _col_to_index(col)
                value_part, style_spec, value_given = _split_update(raw_val)

                # Guardrail 1: Merged cell non-anchor check
                for mr in guardrails["merged_ranges"]:
                    if _cell_in_bounds(col_idx, row_num, mr["bounds"]) and ref != mr["anchor"]:
                        raise ValueError(
                            f"Refusing to patch non-anchor cell {sname}!{ref} inside merged range "
                            f"{mr['ref']}. Target top-left cell {mr['anchor']!r} instead."
                        )

                # Excel Table header: allowed, but the table definition is renamed in step
                for th in guardrails["table_headers"]:
                    if value_given and _cell_in_bounds(col_idx, row_num, th["bounds"]):
                        if isinstance(value_part, dict) or value_part is None or value_part == "":
                            raise ValueError(
                                f"Table header {sname}!{ref} (Table {th['name']!r}) must be given plain text, "
                                f"not a formula, date or blank."
                            )
                        value_part = str(value_part)
                        if row_num == th["bounds"][1]:
                            t_entry = th["entry"]
                            t_xml = modified_entries[t_entry].decode("utf-8") if t_entry in modified_entries else _decode_xml(zin.read(t_entry))
                            t_new, old_hdr = _rename_table_column(t_xml, col_idx - th["bounds"][0], value_part)
                            ET.fromstring(t_new.encode("utf-8"))
                            modified_entries[t_entry] = t_new.encode("utf-8")
                            warnings.append(
                                f"Table {th['name']!r} column renamed {old_hdr!r} -> {value_part!r} ({sname}!{ref}). "
                                f"Any structured references using the old column name (e.g. {th['name']}[{old_hdr}]) "
                                f"are not rewritten."
                            )
                # PivotTable output range: allowed, warn only
                for pr in guardrails["pivot_ranges"]:
                    if _cell_in_bounds(col_idx, row_num, pr["bounds"]):
                        warnings.append(
                            f"{sname}!{ref} is inside PivotTable {pr['name']!r} ({pr['ref']}); "
                            f"refreshing the pivot will overwrite it."
                        )

                if value_given:
                    kind, norm_val = _parse_update_value(value_part, use_1904=use_1904)
                else:
                    kind, norm_val = "style_only", None

                def _resolve_style(existing_s: str | None) -> str | None:
                    """Return the s index to write, or None to keep the existing one."""
                    nonlocal style_patcher
                    base = existing_s
                    explicit = False
                    if "style_from" in style_spec:
                        base = _style_from_lookup(style_spec["style_from"])
                        explicit = True
                    fill = style_spec.get("fill")
                    needs_date = False
                    if kind == "date":
                        if style_patcher is None:
                            style_patcher = _StylePatcher(zin, meta)
                        needs_date = not style_patcher.is_date_format(int(base or 0))
                    if fill is None and not needs_date:
                        return (base or "0") if explicit else None
                    if style_patcher is None:
                        style_patcher = _StylePatcher(zin, meta)
                    return str(style_patcher.derive(int(base or 0), fill, needs_date))

                def _style_from_lookup(spec: str) -> str | None:
                    if "!" in spec:
                        src_sheet, src_ref = spec.rsplit("!", 1)
                        src_sheet = src_sheet.strip()
                        if src_sheet.startswith("'") and src_sheet.endswith("'"):
                            src_sheet = src_sheet[1:-1].replace("''", "'")
                    else:
                        src_sheet, src_ref = sname, spec
                    if src_sheet not in sheets:
                        raise KeyError(f"style_from sheet {src_sheet!r} not found.")
                    _, src_row, src_ref = _parse_cell_ref(src_ref.replace("$", ""))
                    if src_sheet == sname:
                        src_body, src_pfx = sdbody, pfx
                    else:
                        src_xml = _decode_xml(zin.read(sheets[src_sheet]["path"]))
                        src_pfx = _detect_tag_prefix(src_xml, "worksheet")
                        src_sd = _locate_sheet_data(src_xml, src_pfx)
                        src_body = "" if src_sd.group("self") else src_sd.group("sdbody")
                    hit = _find_cell_in_sheet_data(src_body, src_ref, src_row, src_pfx)
                    if not hit:
                        raise ValueError(f"style_from cell {src_sheet}!{src_ref} does not exist (nothing to copy).")
                    return _get_style_attr(hit[3])

                # Non-blocking Data Validation hint for direct list dropdowns
                if kind == "string":
                    for dv in guardrails["list_validations"]:
                        if any(_cell_in_bounds(col_idx, row_num, b) for b in dv["bounds_list"]):
                            if norm_val not in dv["allowed"]:
                                warnings.append(
                                    f"Value {norm_val!r} written to {sname}!{ref} is not in "
                                    f"Data Validation list {dv['allowed']}."
                                )

                found = _find_cell_in_sheet_data(sdbody, ref, row_num, pfx)

                if found:
                    c_start, c_end, full_xml, attrs, body = found
                    has_formula = bool(formula_re.search(body))
                    if kind == "style_only":
                        new_s = _resolve_style(_get_style_attr(attrs))
                        if new_s is None:
                            continue
                        open_tag = f"<{pfx}c{attrs}"
                        if not full_xml.startswith(open_tag):
                            raise RuntimeError(f"Unexpected cell markup at {sname}!{ref}; refusing to restyle.")
                        new_cell_xml = f"<{pfx}c{_set_style_attr(attrs, new_s)}" + full_xml[len(open_tag):]
                        sdbody = sdbody[:c_start] + new_cell_xml + sdbody[c_end:]
                        entry_sty: dict[str, Any] = {"cell": ref, "status": "restyled", "style": style_spec}
                        if named_range_used:
                            entry_sty["named_range"] = named_range_used
                        sheet_changes.append(entry_sty)
                        continue
                    if has_formula:
                        master_kind = _classify_formula_master(body, pfx)
                        if master_kind == "shared":
                            raise ValueError(
                                f"Refusing to overwrite shared-formula master cell {sname}!{ref}. "
                                f"Overwriting a shared master corrupts all dependent slave cells."
                            )
                        if master_kind == "multi_array":
                            raise ValueError(
                                f"Refusing to overwrite multi-cell CSE array master cell {sname}!{ref}."
                            )
                        if not allow_formula_overwrite:
                            sheet_skipped.append(ref)
                            entry_skip: dict[str, Any] = {
                                "cell": ref,
                                "status": "skipped_formula",
                                "old_value": _extract_display_value(full_xml, shared_strings, xmlns_decls),
                                "new_value": raw_val,
                            }
                            if named_range_used:
                                entry_skip["named_range"] = named_range_used
                            sheet_changes.append(entry_skip)
                            continue
                        if sheet_id:
                            removed_formulas_for_calc_chain.add((sheet_id, ref))

                    old_val = _extract_display_value(full_xml, shared_strings, xmlns_decls)
                    new_s = _resolve_style(_get_style_attr(attrs))
                    new_cell_xml = _build_cell_xml(ref, kind, norm_val, attrs, pfx, style_override=new_s)
                    if kind == "formula":
                        formula_cells_written.append(f"{sname}!{ref}")
                    sdbody = sdbody[:c_start] + new_cell_xml + sdbody[c_end:]
                    entry_upd: dict[str, Any] = {
                        "cell": ref,
                        "status": "updated",
                        "kind": kind,
                        "old_value": old_val,
                        "new_value": norm_val,
                        "overwrote_formula": has_formula,
                    }
                    if style_spec:
                        entry_upd["style"] = style_spec
                    if named_range_used:
                        entry_upd["named_range"] = named_range_used
                    sheet_changes.append(entry_upd)
                else:
                    if kind in ("clear", "style_only") and not style_spec:
                        entry_blank: dict[str, Any] = {
                            "cell": ref,
                            "status": "already_blank",
                            "old_value": None,
                            "new_value": None,
                        }
                        if named_range_used:
                            entry_blank["named_range"] = named_range_used
                        sheet_changes.append(entry_blank)
                        continue

                    new_s = _resolve_style(None)
                    build_kind = "clear" if kind == "style_only" else kind
                    new_cell_xml = _build_cell_xml(
                        ref, build_kind, norm_val, existing_attrs=None, pfx=pfx, style_override=new_s
                    )
                    if kind == "formula":
                        formula_cells_written.append(f"{sname}!{ref}")
                    sdbody = _insert_missing_cell(sdbody, col_idx, row_num, new_cell_xml, pfx)
                    inserted_coords.append((col_idx, row_num))
                    entry_ins: dict[str, Any] = {
                        "cell": ref,
                        "status": "inserted",
                        "kind": kind,
                        "old_value": None,
                        "new_value": norm_val,
                    }
                    if style_spec:
                        entry_ins["style"] = style_spec
                    if named_range_used:
                        entry_ins["named_range"] = named_range_used
                    sheet_changes.append(entry_ins)

            # Splice <sheetData> back in and expand <dimension> if needed
            new_sd = f"<{pfx}sheetData{sdattrs}>{sdbody}</{pfx}sheetData>" if sdbody else f"<{pfx}sheetData{sdattrs}/>"
            patched_sheet_xml = sheet_xml[: sd_match.start()] + new_sd + sheet_xml[sd_match.end() :]
            patched_sheet_xml = _expand_dimension_if_needed(patched_sheet_xml, inserted_coords, pfx)

            patched_sheet_bytes = patched_sheet_xml.encode("utf-8")
            ET.fromstring(patched_sheet_bytes)
            modified_entries[target_sheet_entry] = patched_sheet_bytes
            all_changes[sname] = sheet_changes
            if sheet_skipped:
                all_skipped_formulas[sname] = sheet_skipped

        renamed_parts: list[str] = []
        if rename_sheets:
            def _current(entry: str) -> str:
                return modified_entries[entry].decode("utf-8") if entry in modified_entries else _decode_xml(zin.read(entry))

            def _store(entry: str, before: str, after: str) -> None:
                if after != before:
                    data = after.encode("utf-8")
                    ET.fromstring(data)
                    modified_entries[entry] = data
                    if entry not in renamed_parts:
                        renamed_parts.append(entry)

            # 1) workbook.xml: <sheet name="..."> and defined names
            wb_entry = meta["wb_entry"]
            before = _current(wb_entry)
            after = before
            for old, new in rename_sheets.items():
                old_attr = re.escape(xml_escape(old, {'"': "&quot;"}))
                new_attr = xml_escape(new, {'"': "&quot;"})
                pat = re.compile(rf'(<(?:[A-Za-z_][\w.-]*:)?sheet\b[^>]*?\sname=)(["\']){old_attr}\2')
                after, n = pat.subn(lambda m, na=new_attr: m.group(1) + m.group(2) + na + m.group(2), after)
                if n != 1:
                    raise RuntimeError(f"Expected exactly one <sheet name={old!r}> in workbook.xml, found {n}.")
                after = re.sub(
                    r"(<(?:[A-Za-z_][\w.-]*:)?definedName\b[^>]*>)(.*?)(</(?:[A-Za-z_][\w.-]*:)?definedName>)",
                    lambda m, o=old, nw=new: m.group(1) + _rename_refs_in_formula(m.group(2), o, nw) + m.group(3),
                    after,
                    flags=re.DOTALL,
                )
            _store(wb_entry, before, after)

            # 2) formulas in every worksheet, chart and pivot cache definition
            formula_parts = [info["path"] for info in sheets.values()] + [
                n for n in zin.namelist()
                if (n.startswith("xl/charts/chart") or n.startswith("xl/pivotCache/pivotCacheDefinition"))
                and n.endswith(".xml")
            ]
            for entry in formula_parts:
                before = _current(entry)
                after = before
                for old, new in rename_sheets.items():
                    after = _rename_refs_in_xml(after, old, new)
                    if entry.startswith("xl/pivotCache/"):
                        old_attr = re.escape(xml_escape(old, {'"': "&quot;"}))
                        new_attr = xml_escape(new, {'"': "&quot;"})
                        after = re.sub(
                            rf'(<(?:[A-Za-z_][\w.-]*:)?worksheetSource\b[^>]*?\ssheet=)(["\']){old_attr}\2',
                            lambda m, na=new_attr: m.group(1) + m.group(2) + na + m.group(2),
                            after,
                        )
                _store(entry, before, after)

            # 3) docProps/app.xml titles of parts (cosmetic, kept consistent with Excel)
            app_entry = _resolve_zip_entry(zin, "docProps/app.xml")
            if app_entry:
                before = _current(app_entry)
                after = before
                for old, new in rename_sheets.items():
                    after = re.sub(
                        r"(<vt:lpstr>)(.*?)(</vt:lpstr>)",
                        lambda m, o=old, nw=new: m.group(1)
                        + (xml_escape(nw) if m.group(2) == xml_escape(o) else _rename_refs_in_formula(m.group(2), o, nw))
                        + m.group(3),
                        after,
                    )
                _store(app_entry, before, after)

        full_calc_set = False
        if full_calc_on_load:
            wb_entry_fc = meta["wb_entry"]
            wb_before = modified_entries[wb_entry_fc].decode("utf-8") if wb_entry_fc in modified_entries else _decode_xml(zin.read(wb_entry_fc))
            wb_after = _set_full_calc_on_load(wb_before)
            if wb_after != wb_before:
                ET.fromstring(wb_after.encode("utf-8"))
                modified_entries[wb_entry_fc] = wb_after.encode("utf-8")
            full_calc_set = True

        if style_patcher is not None and style_patcher.changed:
            modified_entries[style_patcher.entry] = style_patcher.output_bytes()

        if formula_cells_written:
            warnings.append(
                "Formulas were written without a cached result ("
                + ", ".join(formula_cells_written[:20])
                + (" ..." if len(formula_cells_written) > 20 else "")
                + ")."
                + ("" if full_calc_on_load else " If any show 0 or blank after opening, press Ctrl+Alt+F9 once in Excel.")
            )

        calc_chain_pruned = 0
        if removed_formulas_for_calc_chain:
            cc_entry = _resolve_zip_entry(zin, posixpath.join(meta["wb_dir"], "calcChain.xml")) or _resolve_zip_entry(
                zin, "xl/calcChain.xml"
            )
            if cc_entry:
                cc_xml = _decode_xml(zin.read(cc_entry))
                patched_cc, calc_chain_pruned = _prune_calc_chain(cc_xml, removed_formulas_for_calc_chain)
                if calc_chain_pruned > 0:
                    if patched_cc is None:
                        removed_entries.add(cc_entry)
                        ct_entry = _resolve_zip_entry(zin, "[Content_Types].xml")
                        rels_entry = meta["rels_entry"]
                        if ct_entry and rels_entry:
                            ct_new, rels_new = _remove_calc_chain_refs(
                                _decode_xml(zin.read(ct_entry)),
                                _decode_xml(zin.read(rels_entry)),
                                calc_chain_entry=cc_entry,
                            )
                            ET.fromstring(ct_new.encode("utf-8"))
                            ET.fromstring(rels_new.encode("utf-8"))
                            modified_entries[ct_entry] = ct_new.encode("utf-8")
                            modified_entries[rels_entry] = rels_new.encode("utf-8")
                    else:
                        patched_cc_bytes = patched_cc.encode("utf-8")
                        ET.fromstring(patched_cc_bytes)
                        modified_entries[cc_entry] = patched_cc_bytes

        if dry_run:
            untouched_count = sum(
                1 for info in zin.infolist()
                if info.filename not in modified_entries and info.filename not in removed_entries
            )
            return {
                "dry_run": True,
                "input": str(src),
                "output": str(dst) if dst else None,
                "sheets_patched": list(non_empty_updates.keys()),
                "modified_entries": sorted(modified_entries.keys()),
                "removed_entries": sorted(removed_entries),
                "calc_chain_entries_pruned": calc_chain_pruned,
                "untouched_entries_count": untouched_count,
                "untouched_entries_verified": False,
                "renamed_sheets": rename_sheets,
                "rename_touched_parts": renamed_parts,
                "full_calc_on_load": full_calc_set,
                "skipped_formulas": all_skipped_formulas,
                "warnings": warnings,
                "changes": all_changes,
            }

        assert dst is not None
        dst.parent.mkdir(parents=True, exist_ok=True)
        expected_hashes: dict[str, str] = {}
        tmp_fd, tmp_name = tempfile.mkstemp(prefix=".xlsx_patch_", suffix=".tmp", dir=str(dst.parent))
        os.close(tmp_fd)
        tmp_path = Path(tmp_name)

        try:
            with zipfile.ZipFile(tmp_path, "w") as zout:
                for info in zin.infolist():
                    if info.filename in removed_entries:
                        continue
                    clean_info = _clean_zipinfo(info)
                    if info.filename in modified_entries:
                        zout.writestr(clean_info, modified_entries[info.filename])
                    else:
                        raw_bytes = zin.read(info.filename)
                        expected_hashes[info.filename] = hashlib.sha256(raw_bytes).hexdigest()
                        zout.writestr(clean_info, raw_bytes)

            mismatched: list[str] = []
            with zipfile.ZipFile(tmp_path, "r") as zverify:
                for fname, old_hash in expected_hashes.items():
                    if hashlib.sha256(zverify.read(fname)).hexdigest() != old_hash:
                        mismatched.append(fname)

            if mismatched:
                raise RuntimeError(f"Integrity verification failed on untouched parts: {mismatched}")

            os.replace(tmp_path, dst)
        except Exception:
            if tmp_path.exists():
                tmp_path.unlink(missing_ok=True)
            raise

    return {
        "dry_run": False,
        "input": str(src),
        "output": str(dst),
        "sheets_patched": list(non_empty_updates.keys()),
        "modified_entries": sorted(modified_entries.keys()),
        "removed_entries": sorted(removed_entries),
        "calc_chain_entries_pruned": calc_chain_pruned,
        "untouched_entries_count": len(expected_hashes),
        "untouched_entries_verified": True,
        "renamed_sheets": rename_sheets,
        "rename_touched_parts": renamed_parts,
        "full_calc_on_load": full_calc_set,
        "skipped_formulas": all_skipped_formulas,
        "warnings": warnings,
        "changes": all_changes,
    }


def patch_xlsx(
    input_path: str | Path,
    output_path: str | Path | None,
    sheet_name: str,
    updates: dict[str, Any],
    *,
    expected_labels: dict[str, str] | None = None,
    allow_formula_overwrite: bool = True,
    blocked_sheet_patterns: list[str] | None = None,
    dry_run: bool = False,
    full_calc_on_load: bool = True,
) -> dict[str, Any]:
    """Single-sheet convenience wrapper around patch_xlsx_multi()."""
    summary = patch_xlsx_multi(
        input_path=input_path,
        output_path=output_path,
        sheet_updates={sheet_name: updates},
        expected_labels={sheet_name: expected_labels} if expected_labels else None,
        allow_formula_overwrite=allow_formula_overwrite,
        blocked_sheet_patterns=blocked_sheet_patterns,
        dry_run=dry_run,
        full_calc_on_load=full_calc_on_load,
    )
    return {
        "dry_run": summary["dry_run"],
        "input": summary["input"],
        "output": summary["output"],
        "sheet": sheet_name,
        "modified_entries": summary["modified_entries"],
        "removed_entries": summary["removed_entries"],
        "calc_chain_entries_pruned": summary["calc_chain_entries_pruned"],
        "untouched_entries_count": summary["untouched_entries_count"],
        "untouched_entries_verified": summary["untouched_entries_verified"],
        "skipped_formulas": summary["skipped_formulas"].get(sheet_name, []),
        "warnings": summary["warnings"],
        "changes": summary["changes"].get(sheet_name, []),
    }


def _cli() -> None:
    parser = argparse.ArgumentParser(
        description="Surgical .xlsx / .xlsm cell patcher (external-link / PivotTable / Excel 365 safe)."
    )
    parser.add_argument("--input", required=True, help="Source .xlsx / .xlsm file")
    parser.add_argument("--output", help="Output file (required unless --inspect or --dry-run)")
    parser.add_argument("--sheet", help="Worksheet tab name (single-sheet mode)")
    parser.add_argument(
        "--updates",
        help=(
            'JSON object of cell updates, e.g. \'{"B5": 1, "B7": {"date": "2027-01-31"}, "B13": null, '
            '"C5": {"value": "Cleared", "fill": "00B050"}, "D5": {"formula": "=SUM(D1:D4)"}, '
            '"E5": {"fill": "none"}, "F5": {"value": 21, "style_from": "F4"}}\''
        ),
    )
    parser.add_argument(
        "--multi-updates",
        help='JSON object of {sheet_name: {cell: val}} for atomic multi-sheet patching',
    )
    parser.add_argument(
        "--expected-labels",
        help='Optional JSON object of anchor label checks, e.g. \'{"A5": "Period"}\'',
    )
    parser.add_argument(
        "--block-sheets",
        nargs="*",
        help="Optional case-insensitive tab name patterns to block from editing (none blocked by default).",
    )
    parser.add_argument(
        "--protect-formulas",
        action="store_true",
        help="Skip cells that contain formulas instead of overwriting them",
    )
    parser.add_argument(
        "--no-full-calc",
        action="store_true",
        help="Do not set recalculate-on-open (fullCalcOnLoad)",
    )
    parser.add_argument(
        "--rename-sheets",
        help='JSON object of {old_name: new_name}, e.g. \'{"NOV 2026": "DEC 2026"}\'. '
        "Cell updates use the old (current) names.",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Validate all guardrails, XML output, and preview cell diffs without writing to disk",
    )
    parser.add_argument("--inspect", action="store_true", help="Inspect workbook structure/links/cells only")
    parser.add_argument("--cells", nargs="*", help="Cell refs or Named Ranges to read with --inspect")
    args = parser.parse_args()

    if args.inspect:
        res = inspect_xlsx(args.input, sheet_name=args.sheet, cells=args.cells)
    elif args.multi_updates or args.rename_sheets:
        if not args.output and not args.dry_run:
            parser.error("--output is required with --multi-updates/--rename-sheets unless --dry-run is set.")
        res = patch_xlsx_multi(
            input_path=args.input,
            output_path=args.output,
            sheet_updates=json.loads(args.multi_updates) if args.multi_updates else {},
            expected_labels=json.loads(args.expected_labels) if args.expected_labels else None,
            allow_formula_overwrite=not args.protect_formulas,
            blocked_sheet_patterns=args.block_sheets,
            dry_run=args.dry_run,
            full_calc_on_load=not args.no_full_calc,
            rename_sheets=json.loads(args.rename_sheets) if args.rename_sheets else None,
        )
    else:
        if (not args.output and not args.dry_run) or not args.sheet or not args.updates:
            parser.error("--output (or --dry-run), --sheet, and --updates are required unless --inspect or --multi-updates is set.")
        res = patch_xlsx(
            input_path=args.input,
            output_path=args.output,
            sheet_name=args.sheet,
            updates=json.loads(args.updates),
            expected_labels=json.loads(args.expected_labels) if args.expected_labels else None,
            allow_formula_overwrite=not args.protect_formulas,
            blocked_sheet_patterns=args.block_sheets,
            dry_run=args.dry_run,
            full_calc_on_load=not args.no_full_calc,
        )

    print(json.dumps(res, indent=2))


if __name__ == "__main__":
    _cli()
