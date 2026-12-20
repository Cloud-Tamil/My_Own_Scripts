#!/usr/bin/env python3
"""
Zero-dependency Excel (.xlsx/.xlsm) extractor and validator for
ManageEngine ServiceDesk Plus ticket workbooks.

Reads locked or open workbooks safely via a temporary snapshot copy,
decodes shared strings, inline strings, formulas, and Excel serial dates/times
using xl/styles.xml, and extracts all 29 columns from MyTickets.xlsx.
"""

from __future__ import annotations

import csv
import datetime
import json
import os
import re
import shutil
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS = {"s": MAIN_NS, "r": REL_NS}

# Built-in Excel date/time number format IDs
BUILTIN_DATE_FORMAT_IDS = {14, 15, 16, 17, 22}
BUILTIN_TIME_FORMAT_IDS = {18, 19, 20, 21, 45, 46, 47}
EXCEL_EPOCH = datetime.datetime(1899, 12, 30)


@dataclass
class WorkbookAudit:
    broken_data_validations: List[Dict[str, str]] = field(default_factory=list)
    formula_issues: List[Dict[str, Any]] = field(default_factory=list)


@dataclass
class ExtractedWorkbook:
    workbook_path: str
    worksheet_name: str
    title_banner: str
    header_row_number: int
    headers: List[str]
    records: List[Dict[str, Any]]
    raw_rows: List[Dict[str, Any]]
    audit: WorkbookAudit


def _col_letters_to_index(col_letters: str) -> int:
    idx = 0
    for ch in col_letters.upper():
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx


def _split_cell_ref(ref: str) -> Tuple[str, int]:
    m = re.match(r"^([A-Za-z]+)(\d+)$", ref)
    if not m:
        return "", 0
    return m.group(1).upper(), int(m.group(2))


def _is_date_format_code(fmt_code: str) -> bool:
    cleaned = re.sub(r'"[^"]*"', "", fmt_code)
    cleaned = re.sub(r"\[[^\]]*\]", "", cleaned).lower()
    return any(tok in cleaned for tok in ("yy", "dd", "mmm"))


def _is_time_format_code(fmt_code: str) -> bool:
    cleaned = re.sub(r'"[^"]*"', "", fmt_code)
    cleaned = re.sub(r"\[[^\]]*\]", "", cleaned).lower()
    return ("hh" in cleaned or "h:" in cleaned or ":mm" in cleaned or "ss" in cleaned) and not _is_date_format_code(fmt_code)


def _excel_serial_to_datetime(serial: float) -> datetime.datetime:
    total_seconds = round(serial * 86400)
    return EXCEL_EPOCH + datetime.timedelta(seconds=total_seconds)


def _excel_serial_to_time_str(serial: float) -> str:
    total_minutes = round((serial % 1.0) * 24 * 60) if serial < 1.0 else round(serial * 24 * 60)
    hours, minutes = divmod(total_minutes, 60)
    return f"{hours}:{minutes:02d}"


def _parse_styles(zf: zipfile.ZipFile) -> Tuple[Dict[int, int], Dict[int, str]]:
    """Returns (style_index -> numFmtId, numFmtId -> formatCode)."""
    style_to_numfmt: Dict[int, int] = {}
    custom_formats: Dict[int, str] = {}
    if "xl/styles.xml" not in zf.namelist():
        return style_to_numfmt, custom_formats

    root = ET.fromstring(zf.read("xl/styles.xml"))
    for nf in root.findall(".//s:numFmts/s:numFmt", NS):
        try:
            nf_id = int(nf.attrib["numFmtId"])
            custom_formats[nf_id] = nf.attrib.get("formatCode", "")
        except (KeyError, ValueError):
            continue

    xfs = root.findall(".//s:cellXfs/s:xf", NS)
    for idx, xf in enumerate(xfs):
        try:
            style_to_numfmt[idx] = int(xf.attrib.get("numFmtId", "0"))
        except ValueError:
            style_to_numfmt[idx] = 0
    return style_to_numfmt, custom_formats


def _parse_shared_strings(zf: zipfile.ZipFile) -> List[str]:
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
    return ["".join(si.itertext()) for si in root.findall("s:si", NS)]


def _get_sheet_targets(zf: zipfile.ZipFile) -> List[Tuple[str, str]]:
    wb = ET.fromstring(zf.read("xl/workbook.xml"))
    rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    rel_map = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels}
    sheets: List[Tuple[str, str]] = []
    for sheet in wb.findall(".//s:sheet", NS):
        name = sheet.attrib["name"]
        rid = sheet.attrib[f"{{{REL_NS}}}id"]
        target = rel_map[rid].lstrip("/")
        if not target.startswith("xl/"):
            target = "xl/" + target
        sheets.append((name, target))
    return sheets


def _decode_cell(
    cell_el: ET.Element,
    shared_strings: List[str],
    style_to_numfmt: Dict[int, int],
    custom_formats: Dict[int, str],
) -> Tuple[str, Optional[str]]:
    """Returns (decoded_string_value, formula_text_or_none)."""
    t = cell_el.attrib.get("t", "")
    style_attr = cell_el.attrib.get("s")
    f_el = cell_el.find("s:f", NS)
    v_el = cell_el.find("s:v", NS)
    is_el = cell_el.find("s:is", NS)
    formula = f_el.text if f_el is not None else None

    if t == "s" and v_el is not None and v_el.text is not None:
        idx = int(v_el.text)
        return (shared_strings[idx] if 0 <= idx < len(shared_strings) else ""), formula
    if t == "inlineStr" and is_el is not None:
        return "".join(is_el.itertext()), formula
    if t == "b" and v_el is not None:
        return ("TRUE" if v_el.text == "1" else "FALSE"), formula
    if t in ("str", "e"):
        return (v_el.text or "") if v_el is not None else "", formula

    if v_el is None or v_el.text is None:
        return "", formula

    raw_val = v_el.text.strip()
    if not raw_val:
        return "", formula

    # Numeric value — check if style indicates date or time
    if style_attr is not None:
        try:
            style_idx = int(style_attr)
            numfmt_id = style_to_numfmt.get(style_idx, 0)
            fmt_code = custom_formats.get(numfmt_id, "")
            if numfmt_id in BUILTIN_DATE_FORMAT_IDS or _is_date_format_code(fmt_code):
                dt = _excel_serial_to_datetime(float(raw_val))
                return dt.strftime("%Y-%m-%d %H:%M:%S"), formula
            if numfmt_id in BUILTIN_TIME_FORMAT_IDS or _is_time_format_code(fmt_code):
                return _excel_serial_to_time_str(float(raw_val)), formula
        except ValueError:
            pass

    # Keep integer numbers clean ("1" instead of "1.0")
    try:
        num = float(raw_val)
        if num.is_integer():
            return str(int(num)), formula
    except ValueError:
        pass
    return raw_val, formula


def parse_worklog_duration(duration_text: str) -> Dict[str, Any]:
    """Parses HH:mm, H:mm, HH:mm:ss, integer minutes, or Excel fractional day."""
    if not duration_text or not str(duration_text).strip():
        return {"is_valid": True, "has_value": False, "hours": 0, "minutes": 0, "error": ""}

    trimmed = str(duration_text).strip()

    # Handle HH:mm or HH:mm:ss (including accidental AM/PM from Excel time cells)
    cleaned = re.sub(r"\s*(AM|PM)$", "", trimmed, flags=re.IGNORECASE)
    m = re.match(r"^(\d{1,3}):([0-5]\d)(?::([0-5]\d))?$", cleaned)
    if m:
        h = int(m.group(1))
        mins = int(m.group(2))
        secs = int(m.group(3)) if m.group(3) else 0
        if secs >= 30:
            mins += 1
            if mins >= 60:
                h += 1
                mins -= 60
        if h == 0 and mins == 0:
            return {"is_valid": False, "has_value": False, "hours": 0, "minutes": 0, "error": "Worklog_Time must be greater than 0."}
        return {"is_valid": True, "has_value": True, "hours": h, "minutes": mins, "error": ""}

    # Plain integer minutes
    if re.match(r"^\d+$", trimmed):
        total_mins = int(trimmed)
        if total_mins <= 0:
            return {"is_valid": False, "has_value": False, "hours": 0, "minutes": 0, "error": "Worklog_Time minutes must be > 0."}
        return {"is_valid": True, "has_value": True, "hours": total_mins // 60, "minutes": total_mins % 60, "error": ""}

    # Excel decimal fraction of a day (e.g. 0.0416666667 = 1 hour)
    if re.match(r"^0?\.\d+$", trimmed):
        total_mins = round(float(trimmed) * 24 * 60)
        if total_mins <= 0:
            return {"is_valid": False, "has_value": False, "hours": 0, "minutes": 0, "error": "Worklog_Time fraction must be > 0."}
        return {"is_valid": True, "has_value": True, "hours": total_mins // 60, "minutes": total_mins % 60, "error": ""}

    return {
        "is_valid": False,
        "has_value": False,
        "hours": 0,
        "minutes": 0,
        "error": f"Invalid Worklog_Time '{trimmed}'. Use 'HH:mm', 'HH:mm:ss', or total minutes.",
    }


def _parse_local_datetime(dt_text: str, fallback_date: Optional[datetime.datetime] = None) -> Optional[datetime.datetime]:
    """Parses Excel worklog date/time strings into local-timezone-aware datetime."""
    if not dt_text or not str(dt_text).strip():
        return None

    cleaned = re.sub(r"\s+", " ", str(dt_text).strip())

    # Fix mixed 24-hour clock + AM/PM typos (e.g. "06/12/2026 19:00 PM" -> "06/12/2026 19:00")
    def _strip_redundant_ampm(match: re.Match) -> str:
        hr = int(match.group(1))
        sec_part = f":{match.group(3)}" if match.group(3) else ""
        if hr >= 13 or hr == 0:
            return f"{match.group(1)}:{match.group(2)}{sec_part}"
        return f"{match.group(1)}:{match.group(2)}{sec_part} {match.group(4).upper()}"

    cleaned = re.sub(
        r"\b(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)\b",
        _strip_redundant_ampm,
        cleaned,
        flags=re.IGNORECASE,
    )

    if fallback_date is not None and re.match(r"^\d{1,2}:\d{2}(?::\d{2})?(?:\s*(?:AM|PM))?$", cleaned, re.IGNORECASE):
        cleaned = f"{fallback_date.strftime('%Y-%m-%d')} {cleaned}"

    formats = (
        # ISO
        "%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M",
        "%Y-%m-%dT%H:%M:%S", "%Y-%m-%dT%H:%M",
        "%Y-%m-%d %I:%M:%S %p", "%Y-%m-%d %I:%M %p",
        "%Y/%m/%d %H:%M:%S", "%Y/%m/%d %H:%M",
        # Named month
        "%d-%b-%Y %H:%M:%S", "%d-%b-%Y %H:%M",
        "%d-%b-%Y %I:%M:%S %p", "%d-%b-%Y %I:%M %p",
        "%d/%b/%Y %H:%M:%S", "%d/%b/%Y %H:%M",
        "%d/%b/%Y %I:%M:%S %p", "%d/%b/%Y %I:%M %p",
        "%d %b %Y %H:%M:%S", "%d %b %Y %H:%M",
        "%d %b %Y %I:%M:%S %p", "%d %b %Y %I:%M %p",
        # DD-MM-YYYY and DD/MM/YYYY (preferred for India/IST sheets like 06-12-2026 = 06 Dec 2026)
        "%d-%m-%Y %H:%M:%S", "%d-%m-%Y %H:%M",
        "%d-%m-%Y %I:%M:%S %p", "%d-%m-%Y %I:%M %p",
        "%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M",
        "%d/%m/%Y %I:%M:%S %p", "%d/%m/%Y %I:%M %p",
        # Fallback MM/DD/YYYY and MM-DD-YYYY only when DD/MM fails
        "%m/%d/%Y %H:%M:%S", "%m/%d/%Y %H:%M",
        "%m/%d/%Y %I:%M:%S %p", "%m/%d/%Y %I:%M %p",
        "%m-%d-%Y %H:%M:%S", "%m-%d-%Y %H:%M",
        "%m-%d-%Y %I:%M:%S %p", "%m-%d-%Y %I:%M %p",
    )

    for fmt in formats:
        try:
            naive = datetime.datetime.strptime(cleaned, fmt)
            return naive.astimezone()
        except ValueError:
            continue
    return None


def parse_worklog_time_range(
    start_end_text: str = "",
    start_text: str = "",
    end_text: str = "",
    duration_hours: int = 0,
    duration_minutes: int = 0,
) -> Dict[str, Any]:
    """Parses combined 'Worklog_Start and End Time' or separate start/end cells into SDP epoch ms."""
    raw_start = str(start_text or "").strip()
    raw_end = str(end_text or "").strip()
    raw_range = str(start_end_text or "").strip()

    empty_ok = {
        "is_valid": True,
        "has_range": False,
        "start_local": None,
        "end_local": None,
        "start_epoch_ms": "",
        "end_epoch_ms": "",
        "duration_hours": 0,
        "duration_minutes": 0,
        "error": "",
    }
    if not raw_start and not raw_end and not raw_range:
        return empty_ok

    def _err(msg: str) -> Dict[str, Any]:
        return {
            "is_valid": False,
            "has_range": False,
            "start_local": None,
            "end_local": None,
            "start_epoch_ms": "",
            "end_epoch_ms": "",
            "duration_hours": 0,
            "duration_minutes": 0,
            "error": msg,
        }

    if not raw_start and not raw_end and raw_range:
        parts = [p.strip() for p in re.split(r"(?:\s+(?:/|\||to|-|–|—)\s+|\r?\n+)", raw_range, flags=re.IGNORECASE) if p.strip()]
        if len(parts) != 2:
            parts = [
                p.strip()
                for p in re.split(r"(?<=(?:\d{2}:\d{2}(?::\d{2})?|(?:AM|PM)))\s*[/|\-–—]\s*", raw_range, flags=re.IGNORECASE)
                if p.strip()
            ]
        if len(parts) != 2:
            return _err(f"Invalid Worklog_Start and End Time '{raw_range}'. Use 'DD-MM-YYYY HH:mm:ss / DD-MM-YYYY HH:mm:ss'.")
        raw_start, raw_end = parts[0], parts[1]

    start_dt = _parse_local_datetime(raw_start) if raw_start else None
    if raw_start and start_dt is None:
        return _err(f"Could not parse Worklog Start Time '{raw_start}'. Use 'DD-MM-YYYY HH:mm:ss' (e.g. 06-12-2026 17:00:00).")

    end_dt = _parse_local_datetime(raw_end, fallback_date=start_dt) if raw_end else None
    if raw_end and end_dt is None:
        return _err(f"Could not parse Worklog End Time '{raw_end}'. Use 'DD-MM-YYYY HH:mm:ss' (e.g. 06-12-2026 19:00:00).")

    dur_total_mins = (int(duration_hours) * 60) + int(duration_minutes)
    if start_dt is not None and end_dt is None and dur_total_mins > 0:
        end_dt = start_dt + datetime.timedelta(minutes=dur_total_mins)
    elif start_dt is None and end_dt is not None and dur_total_mins > 0:
        start_dt = end_dt - datetime.timedelta(minutes=dur_total_mins)

    if start_dt is None or end_dt is None:
        return _err("Both Worklog Start Time and End Time are required (or provide one together with Worklog_Time).")

    if end_dt <= start_dt:
        return _err(
            f"Worklog End Time ({end_dt.strftime('%Y-%m-%d %H:%M:%S')}) must be later than Start Time ({start_dt.strftime('%Y-%m-%d %H:%M:%S')})."
        )

    total_mins = max(1, round((end_dt - start_dt).total_seconds() / 60.0))
    return {
        "is_valid": True,
        "has_range": True,
        "start_local": start_dt,
        "end_local": end_dt,
        "start_epoch_ms": str(int(start_dt.timestamp() * 1000)),
        "end_epoch_ms": str(int(end_dt.timestamp() * 1000)),
        "duration_hours": total_mins // 60,
        "duration_minutes": total_mins % 60,
        "error": "",
    }


def _copy_to_temp_snapshot(source_path: Path) -> Path:
    if not source_path.is_file():
        raise FileNotFoundError(f"Excel workbook not found: {source_path}")
    suffix = source_path.suffix.lower()
    if suffix not in (".xlsx", ".xlsm"):
        raise ValueError(f"Only .xlsx and .xlsm workbooks are supported (got '{suffix}').")
    fd, tmp_name = tempfile.mkstemp(prefix="sdp-excel-snapshot-", suffix=suffix)
    os.close(fd)
    shutil.copyfile(source_path, tmp_name)
    return Path(tmp_name)


def extract_workbook(
    excel_path: str | Path,
    column_map: Dict[str, str],
    worksheet_name: str = "",
) -> ExtractedWorkbook:
    src = Path(excel_path).expanduser().resolve()
    snapshot = _copy_to_temp_snapshot(src)
    anchor_header = column_map.get("operation", "Operation").strip()

    try:
        with zipfile.ZipFile(snapshot, "r") as zf:
            shared_strings = _parse_shared_strings(zf)
            style_to_numfmt, custom_formats = _parse_styles(zf)
            sheets = _get_sheet_targets(zf)
            if not sheets:
                raise ValueError(f"No worksheets found in '{src}'.")

            chosen_name = ""
            chosen_root: Optional[ET.Element] = None
            header_row_num = 1
            title_banner = ""

            def find_anchor(sheet_root: ET.Element) -> Tuple[Optional[int], str]:
                banner = ""
                for row in sheet_root.findall(".//s:sheetData/s:row", NS):
                    rnum = int(row.attrib.get("r", "0"))
                    if rnum > 10:
                        break
                    row_vals: List[str] = []
                    for c in row.findall("s:c", NS):
                        val, _ = _decode_cell(c, shared_strings, style_to_numfmt, custom_formats)
                        val = val.strip()
                        if val:
                            row_vals.append(val)
                        if val.lower() == anchor_header.lower():
                            return rnum, banner
                    if rnum == 1 and len(row_vals) == 1:
                        banner = row_vals[0]
                return None, banner

            if worksheet_name:
                for name, target in sheets:
                    if name.lower() == worksheet_name.lower():
                        chosen_name = name
                        chosen_root = ET.fromstring(zf.read(target))
                        found, banner = find_anchor(chosen_root)
                        header_row_num = found if found is not None else 1
                        title_banner = banner
                        break
                if chosen_root is None:
                    raise ValueError(f"Worksheet '{worksheet_name}' not found in '{src}'.")
            else:
                for name, target in sheets:
                    sroot = ET.fromstring(zf.read(target))
                    found, banner = find_anchor(sroot)
                    if found is not None:
                        chosen_name = name
                        chosen_root = sroot
                        header_row_num = found
                        title_banner = banner
                        break
                if chosen_root is None:
                    chosen_name, target = sheets[0]
                    chosen_root = ET.fromstring(zf.read(target))
                    header_row_num = 1

            # Audit workbook data validations and formulas
            audit = WorkbookAudit()
            for dv in chosen_root.findall(".//s:dataValidation", NS):
                sqref = dv.attrib.get("sqref", "")
                formulas = [el.text or "" for el in dv if el.tag.endswith("formula1") or el.tag.endswith("formula2")]
                if any("#REF!" in f for f in formulas):
                    audit.broken_data_validations.append({
                        "sqref": sqref,
                        "type": dv.attrib.get("type", ""),
                        "formula": ", ".join(formulas),
                        "issue": "Data validation references #REF! (deleted reference sheet/range).",
                    })

            # Parse headers and rows
            col_to_header: Dict[int, str] = {}
            header_to_col_ci: Dict[str, int] = {}
            headers: List[str] = []
            records: List[Dict[str, Any]] = []
            raw_rows: List[Dict[str, Any]] = []
            seen_bad_sno_formula = False

            # Normalized column map lookup
            for row in chosen_root.findall(".//s:sheetData/s:row", NS):
                rnum = int(row.attrib.get("r", "0"))
                if rnum == header_row_num:
                    for c in row.findall("s:c", NS):
                        col_letters, _ = _split_cell_ref(c.attrib.get("r", ""))
                        if not col_letters:
                            continue
                        col_idx = _col_letters_to_index(col_letters)
                        val, _ = _decode_cell(c, shared_strings, style_to_numfmt, custom_formats)
                        val = val.strip()
                        if val:
                            col_to_header[col_idx] = val
                            norm = re.sub(r"\s+", " ", val).lower()
                            if norm not in header_to_col_ci:
                                header_to_col_ci[norm] = col_idx
                            headers.append(val)
                    continue

                if rnum <= header_row_num:
                    continue

                row_values_by_col: Dict[int, str] = {}
                for c in row.findall("s:c", NS):
                    ref = c.attrib.get("r", "")
                    col_letters, _ = _split_cell_ref(ref)
                    if not col_letters:
                        continue
                    col_idx = _col_letters_to_index(col_letters)
                    val, formula = _decode_cell(c, shared_strings, style_to_numfmt, custom_formats)

                    # Detect broken S.No offset formula like IF(B4="","",ROW()-4) when header is Row 2
                    if formula and not seen_bad_sno_formula and col_letters == "A":
                        m_off = re.search(r"ROW\(\)\s*-\s*(\d+)", formula, re.IGNORECASE)
                        if m_off and int(m_off.group(1)) != header_row_num:
                            seen_bad_sno_formula = True
                            audit.formula_issues.append({
                                "cell": ref,
                                "formula": formula,
                                "issue": f"S.No formula subtracts {m_off.group(1)} instead of header row {header_row_num}; row {rnum} would compute {rnum - int(m_off.group(1))} instead of {rnum - header_row_num}.",
                            })

                    if val.strip() != "":
                        row_values_by_col[col_idx] = val.strip()

                # Build logical record
                logical: Dict[str, Any] = {"row_number": rnum}
                has_operational_data = False
                for logical_key, excel_header in column_map.items():
                    candidates = excel_header if isinstance(excel_header, list) else [excel_header]
                    val = ""
                    for cand in candidates:
                        norm_h = re.sub(r"\s+", " ", str(cand)).strip().lower()
                        col_idx = header_to_col_ci.get(norm_h)
                        if col_idx is not None and row_values_by_col.get(col_idx, ""):
                            val = row_values_by_col[col_idx]
                            break
                    if logical_key == "operation":
                        val = val.upper()
                    logical[logical_key] = val
                    if val and logical_key not in ("serial_no", "row_check"):
                        has_operational_data = True

                if has_operational_data:
                    records.append(logical)
                    raw_row = {"row_number": rnum}
                    for col_idx in sorted(col_to_header):
                        raw_row[col_to_header[col_idx]] = row_values_by_col.get(col_idx, "")
                    raw_rows.append(raw_row)

            return ExtractedWorkbook(
                workbook_path=str(src),
                worksheet_name=chosen_name,
                title_banner=title_banner,
                header_row_number=header_row_num,
                headers=headers,
                records=records,
                raw_rows=raw_rows,
                audit=audit,
            )
    finally:
        if snapshot.exists():
            snapshot.unlink(missing_ok=True)


def export_extracted_data(
    extracted: ExtractedWorkbook,
    json_output_path: Optional[str | Path] = None,
    csv_output_path: Optional[str | Path] = None,
) -> Dict[str, str]:
    written: Dict[str, str] = {}

    if json_output_path:
        jp = Path(json_output_path)
        jp.parent.mkdir(parents=True, exist_ok=True)
        payload = {
            "source_workbook": extracted.workbook_path,
            "worksheet_name": extracted.worksheet_name,
            "title_banner": extracted.title_banner,
            "header_row_number": extracted.header_row_number,
            "total_records": len(extracted.records),
            "headers": extracted.headers,
            "workbook_audit": asdict(extracted.audit),
            "records": extracted.records,
            "raw_excel_rows": extracted.raw_rows,
        }
        jp.write_text(json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")
        written["json"] = str(jp)

    if csv_output_path:
        cp = Path(csv_output_path)
        cp.parent.mkdir(parents=True, exist_ok=True)
        fieldnames = ["row_number"] + extracted.headers
        with cp.open("w", newline="", encoding="utf-8-sig") as f:
            writer = csv.DictWriter(f, fieldnames=fieldnames)
            writer.writeheader()
            for row in extracted.raw_rows:
                writer.writerow(row)
        written["csv"] = str(cp)

    return written


def _index_to_col_letters(col_idx: int) -> str:
    letters = []
    while col_idx > 0:
        col_idx, rem = divmod(col_idx - 1, 26)
        letters.append(chr(ord("A") + rem))
    return "".join(reversed(letters))


def _xml_escape(text: str) -> str:
    return (
        text.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def _try_parse_datetime_to_serial(value: str) -> Optional[float]:
    cleaned = value.strip()
    if not cleaned:
        return None
    for fmt in (
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%d %H:%M",
        "%Y-%m-%dT%H:%M:%S",
        "%Y-%m-%dT%H:%M",
        "%d/%b/%Y %H:%M",
        "%d-%m-%Y %H:%M",
        "%Y-%m-%d",
    ):
        try:
            dt = datetime.datetime.strptime(cleaned, fmt)
            delta = dt - EXCEL_EPOCH
            return delta.total_seconds() / 86400.0
        except ValueError:
            continue
    return None


def append_ticket_row(
    excel_path: str | Path,
    row_data: Dict[str, Any],
    column_map: Dict[str, str],
    worksheet_name: str = "",
) -> Dict[str, Any]:
    """
    Appends a new ticket row into the next available empty row of the workbook,
    preserving all existing rows, styles, formulas, and dropdown data validations.
    """
    src = Path(excel_path).expanduser().resolve()
    extracted = extract_workbook(src, column_map, worksheet_name=worksheet_name)

    # Determine next empty row (right after the last populated operational row)
    if extracted.records:
        next_row = max(r["row_number"] for r in extracted.records) + 1
    else:
        next_row = extracted.header_row_number + 1

    with zipfile.ZipFile(src, "r") as zin:
        sheets = _get_sheet_targets(zin)
        target_sheet = None
        for name, target in sheets:
            if name == extracted.worksheet_name:
                target_sheet = target
                break
        if target_sheet is None:
            raise ValueError(f"Worksheet '{extracted.worksheet_name}' not found in '{src}'.")

        shared_strings = _parse_shared_strings(zin)
        style_to_numfmt, custom_formats = _parse_styles(zin)
        sheet_xml = zin.read(target_sheet).decode("utf-8")

    # Map normalized headers -> column index & column letters from header row
    sroot = ET.fromstring(sheet_xml)
    header_to_col: Dict[str, Tuple[int, str]] = {}
    for row in sroot.findall(".//s:sheetData/s:row", NS):
        if int(row.attrib.get("r", "0")) == extracted.header_row_number:
            for c in row.findall("s:c", NS):
                col_letters, _ = _split_cell_ref(c.attrib.get("r", ""))
                if not col_letters:
                    continue
                val, _ = _decode_cell(c, shared_strings, style_to_numfmt, custom_formats)
                norm = re.sub(r"\s+", " ", val).strip().lower()
                if norm:
                    header_to_col[norm] = (_col_letters_to_index(col_letters), col_letters)
            break

    # Resolve row_data keys (accepts logical keys like 'account' OR Excel headers like 'Account')
    cells_to_write: Dict[str, Tuple[str, str]] = {}  # col_letters -> (logical_key, string_value)
    date_keys = {"created_datetime", "resolved_datetime", "closed_datetime"}

    for key, val in row_data.items():
        if val is None or str(val).strip() == "":
            continue
        str_val = str(val).strip()
        logical_key = key
        excel_header = column_map.get(key, key)
        norm_h = re.sub(r"\s+", " ", str(excel_header)).strip().lower()
        if norm_h not in header_to_col:
            # Try matching key directly as normalized header
            norm_k = re.sub(r"\s+", " ", str(key)).strip().lower()
            if norm_k in header_to_col:
                norm_h = norm_k
            else:
                continue
        _, col_letters = header_to_col[norm_h]
        if logical_key == "operation" or norm_h == "operation":
            str_val = str_val.upper()
        cells_to_write[col_letters] = (logical_key, str_val)

    if not cells_to_write:
        raise ValueError("No valid column values provided to append.")

    # Find a date style index in xl/styles.xml (e.g. style 8 = dd/mmm/yyyy hh:mm in MyTickets.xlsx)
    default_date_style = ""
    for s_idx, nf_id in style_to_numfmt.items():
        fmt_code = custom_formats.get(nf_id, "")
        if nf_id in BUILTIN_DATE_FORMAT_IDS or _is_date_format_code(fmt_code):
            default_date_style = str(s_idx)
            break

    def _style_is_date(style_str: str) -> bool:
        if not style_str:
            return False
        try:
            nf_id = style_to_numfmt.get(int(style_str), 0)
            return nf_id in BUILTIN_DATE_FORMAT_IDS or _is_date_format_code(custom_formats.get(nf_id, ""))
        except ValueError:
            return False

    def build_cell_xml(col_letters: str, row_num: int, style_attr: str, logical_key: str, value: str) -> str:
        ref = f"{col_letters}{row_num}"
        effective_style = style_attr
        if logical_key in date_keys:
            serial = _try_parse_datetime_to_serial(value)
            if serial is not None:
                if not _style_is_date(effective_style) and default_date_style:
                    effective_style = default_date_style
                s_part = f' s="{effective_style}"' if effective_style else ""
                return f'<c r="{ref}"{s_part}><v>{serial:.10f}</v></c>'
        s_part = f' s="{effective_style}"' if effective_style else ""
        return f'<c r="{ref}"{s_part} t="inlineStr"><is><t>{_xml_escape(value)}</t></is></c>'

    # Update existing <row r="next_row"> if present (e.g. rows 4..202), else append new <row> before </sheetData>
    row_pattern = re.compile(rf'(<row\b[^>]*\br="{next_row}"[^>]*>)(.*?)(</row>)', re.DOTALL)
    m_row = row_pattern.search(sheet_xml)

    if m_row:
        row_open, row_inner, row_close = m_row.group(1), m_row.group(2), m_row.group(3)
        for col_letters, (logical_key, value) in cells_to_write.items():
            ref = f"{col_letters}{next_row}"
            cell_re = re.compile(rf'<c\b[^>]*\br="{ref}"[^>]*(?:/>|>.*?</c>)', re.DOTALL)
            m_cell = cell_re.search(row_inner)
            style_attr = ""
            if m_cell:
                m_s = re.search(r'\bs="(\d+)"', m_cell.group(0))
                if m_s:
                    style_attr = m_s.group(1)
                new_cell = build_cell_xml(col_letters, next_row, style_attr, logical_key, value)
                row_inner = row_inner[:m_cell.start()] + new_cell + row_inner[m_cell.end():]
            else:
                new_cell = build_cell_xml(col_letters, next_row, style_attr, logical_key, value)
                row_inner += new_cell
        # Also update S.No cell A{next_row} cached value if it has a formula
        a_ref = f"A{next_row}"
        a_re = re.compile(rf'(<c\b[^>]*\br="{a_ref}"[^>]*>(?:<f[^>]*/>|<f[^>]*>.*?</f>))(?:<v>.*?</v>)?(</c>)', re.DOTALL)
        sno_val = next_row - extracted.header_row_number
        row_inner = a_re.sub(rf'\g<1><v>{sno_val}</v>\g<2>', row_inner, count=1)

        sheet_xml = sheet_xml[:m_row.start()] + row_open + row_inner + row_close + sheet_xml[m_row.end():]
    else:
        # Beyond row 202: append a brand-new row right before </sheetData>
        sno_val = next_row - extracted.header_row_number
        cell_parts = [f'<c r="A{next_row}" s="4"><f>IF(B{next_row}="","",ROW()-{extracted.header_row_number})</f><v>{sno_val}</v></c>']
        for col_idx, col_letters in sorted((_col_letters_to_index(c), c) for c in cells_to_write):
            logical_key, value = cells_to_write[col_letters]
            style_attr = default_date_style if logical_key in date_keys else ""
            cell_parts.append(build_cell_xml(col_letters, next_row, style_attr, logical_key, value))
        new_row_xml = f'<row r="{next_row}">{"".join(cell_parts)}</row>'
        sheet_xml = sheet_xml.replace("</sheetData>", new_row_xml + "</sheetData>", 1)

        # Extend <dimension ref="A1:AC..."/>
        sheet_xml = re.sub(
            r'(<dimension\s+ref="A1:[A-Z]+)(\d+)(")',
            lambda m: f"{m.group(1)}{max(int(m.group(2)), next_row)}{m.group(3)}",
            sheet_xml,
            count=1,
        )

    fd, tmp_path = tempfile.mkstemp(suffix=src.suffix)
    os.close(fd)
    try:
        with zipfile.ZipFile(src, "r") as zin, zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename == target_sheet:
                    zout.writestr(item, sheet_xml.encode("utf-8"))
                else:
                    zout.writestr(item, zin.read(item.filename))
        shutil.move(tmp_path, src)
    finally:
        if os.path.exists(tmp_path):
            os.unlink(tmp_path)

    return {
        "workbook_path": str(src),
        "worksheet_name": extracted.worksheet_name,
        "row_number": next_row,
        "written_columns": {col: val for col, (_, val) in cells_to_write.items()},
    }

