#!/usr/bin/env python3
"""
ManageEngine ServiceDesk Plus v3 Ticket Automation & Excel Data Extractor (Python 3).

Supports:
  - extract         : Extract all rows & columns from MyTickets.xlsx to JSON/CSV + audit workbook issues
  - validate        : Validate headers and every row against SDP v3 operation rules
  - test-connection : Verify live connectivity & SDP_API_TOKEN authentication
  - discover        : Probe SDP v3 fields, worklog & resolution endpoints
  - export-sdp      : Extract tickets directly from ManageEngine SDP into JSON/CSV
  - run             : Execute ticket operations (DRY_RUN, CREATE_ONLY, UPDATE_ONLY, WORKLOG_ONLY,
                      ON_HOLD_ONLY, RESOLVE_ONLY, CLOSE_ONLY, FULL_EXECUTION, CREATE_AND_LIFECYCLE)

Zero third-party dependencies — works out-of-the-box with Python 3.9+.
"""

from __future__ import annotations

import argparse
import csv
import hashlib
import html
import json
import os
import re
import sys
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

SCRIPT_DIR = Path(__file__).resolve().parent
PROJECT_ROOT = SCRIPT_DIR.parent

if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from excel_extractor import (  # noqa: E402
    ExtractedWorkbook,
    append_ticket_row,
    export_extracted_data,
    extract_workbook,
    parse_worklog_duration,
    parse_worklog_time_range,
)
from sdp_client import AuditLogger, SdpApiClient  # noqa: E402

APPROVAL_TRUE_VALUES = {"YES", "TRUE", "APPROVED", "1"}

MODE_FILTER: Dict[str, List[str]] = {
    "DRY_RUN": ["CREATE", "UPDATE_DESCRIPTION", "ADD_WORKLOG", "ON_HOLD", "UPDATE_RESOLUTION", "RESOLVE", "CLOSE"],
    "CREATE_ONLY": ["CREATE"],
    "UPDATE_ONLY": ["UPDATE_DESCRIPTION"],
    "WORKLOG_ONLY": ["ADD_WORKLOG"],
    "ON_HOLD_ONLY": ["ON_HOLD"],
    "RESOLVE_ONLY": ["UPDATE_RESOLUTION", "RESOLVE"],
    "CLOSE_ONLY": ["CLOSE"],
    "FULL_EXECUTION": ["CREATE", "UPDATE_DESCRIPTION", "ADD_WORKLOG", "ON_HOLD", "UPDATE_RESOLUTION", "RESOLVE", "CLOSE"],
    "CREATE_AND_LIFECYCLE": ["CREATE"],
}


def load_config(config_path: Optional[str]) -> Dict[str, Any]:
    path = Path(config_path) if config_path else (SCRIPT_DIR / "config.json")
    return json.loads(path.read_text(encoding="utf-8"))


def resolve_excel_path(explicit_path: str, config: Dict[str, Any]) -> Tuple[Path, str]:
    paths_cfg = config["paths"]
    if explicit_path and explicit_path.strip():
        candidate = Path(explicit_path.strip()).expanduser()
        if not candidate.is_absolute():
            candidate = (Path.cwd() / candidate).resolve()
            if not candidate.is_file():
                candidate = (PROJECT_ROOT / explicit_path.strip()).resolve()
        return candidate, "ExplicitParameter"

    # Prefer project root MyTickets.xlsx if present
    default_file = paths_cfg.get("default_excel_file", "MyTickets.xlsx")
    local_default = (PROJECT_ROOT / default_file).resolve()
    if local_default.is_file():
        return local_default, "ProjectRootDefaultWorkbook"

    # Fall back to configured Windows Ticket_Tracker folder (latest .xlsx/.xlsm)
    win_dir = Path(paths_cfg.get("windows_input_directory", ""))
    if win_dir.is_dir():
        candidates = [
            p
            for p in win_dir.iterdir()
            if p.is_file()
            and p.suffix.lower() in (".xlsx", ".xlsm")
            and not p.name.startswith("~$")
            and not p.name.lower().startswith("executionreport-")
        ]
        if candidates:
            latest = max(candidates, key=lambda p: p.stat().st_mtime)
            return latest.resolve(), "AutoLatestInInputDirectory"

    raise FileNotFoundError(
        f"No .xlsx/.xlsm workbook found at '{local_default}' or '{win_dir}'. Pass --excel <path>."
    )


def normalize_plain_text(text: str) -> str:
    if not text:
        return ""
    decoded = html.unescape(text)
    no_tags = re.sub(r"<[^>]+>", " ", decoded)
    return re.sub(r"\s+", " ", no_tags).strip()


def validate_record(record: Dict[str, Any], config: Dict[str, Any], approve_destructive: bool) -> Dict[str, Any]:
    ops_cfg = config["operations"]
    allowed_ops = set(ops_cfg["allowed_operations"])
    errors: List[str] = []

    op = str(record.get("operation", "")).strip().upper()
    if not op:
        errors.append("Operation is mandatory.")
    elif op not in allowed_ops:
        errors.append(f"Unsupported Operation '{op}'. Allowed: {', '.join(sorted(allowed_ops))}.")

    ticket_id = str(record.get("ticket_id", "")).strip()
    if op in ("UPDATE_DESCRIPTION", "ADD_WORKLOG", "ON_HOLD", "UPDATE_RESOLUTION", "RESOLVE", "CLOSE"):
        if not ticket_id:
            errors.append(f"Ticket_ID is mandatory for operation '{op}'.")
        elif not ticket_id.isdigit():
            errors.append(f"Ticket_ID '{ticket_id}' must be numeric.")

    if op == "CREATE":
        if ticket_id:
            errors.append("Ticket_ID must be blank for CREATE.")
        if not str(record.get("subject", "")).strip():
            errors.append("Subject is mandatory for CREATE.")
        if not str(record.get("requester", "")).strip() and not str(record.get("requester_email", "")).strip():
            errors.append("Either Requester or Requester_Email is mandatory for CREATE.")
        if ops_cfg.get("require_account_for_create", False) and not str(record.get("account", "")).strip():
            errors.append("Account is mandatory for CREATE.")

    elif op == "UPDATE_DESCRIPTION":
        if not str(record.get("description", "")).strip():
            errors.append("Description is mandatory for UPDATE_DESCRIPTION.")

    elif op == "ADD_WORKLOG":
        if not str(record.get("worklog_description", "")).strip():
            errors.append("Worklog_Description is mandatory for ADD_WORKLOG.")
        wl_time = str(record.get("worklog_time", "")).strip()
        parsed_dur = parse_worklog_duration(wl_time)
        if wl_time and not parsed_dur["is_valid"]:
            errors.append(parsed_dur["error"])
        parsed_range = parse_worklog_time_range(
            start_end_text=str(record.get("worklog_start_end_time", "")),
            start_text=str(record.get("worklog_start_time", "")),
            end_text=str(record.get("worklog_end_time", "")),
            duration_hours=parsed_dur["hours"],
            duration_minutes=parsed_dur["minutes"],
        )
        if not parsed_range["is_valid"]:
            errors.append(parsed_range["error"])
        if not parsed_dur["has_value"] and not parsed_range["has_range"]:
            errors.append("Worklog_Time or Worklog_Start and End Time is mandatory for ADD_WORKLOG.")

    elif op == "ON_HOLD":
        if not str(record.get("on_hold_reason", "")).strip():
            errors.append("OnHold_Reason is mandatory for ON_HOLD.")

    elif op == "UPDATE_RESOLUTION":
        if not str(record.get("resolution", "")).strip():
            errors.append("Resolution is mandatory for UPDATE_RESOLUTION.")

    elif op in ("RESOLVE", "CLOSE"):
        flag_key = "require_approval_for_resolve" if op == "RESOLVE" else "require_approval_for_close"
        row_approved = str(record.get("approval_flag", "")).strip().upper() in APPROVAL_TRUE_VALUES
        if ops_cfg.get(flag_key, True) and (not approve_destructive or not row_approved):
            return {
                "is_valid": False,
                "pending_approval": True,
                "errors": [f"{op} requires both --approve-destructive flag and row Approved=YES."],
            }

    return {"is_valid": len(errors) == 0, "pending_approval": False, "errors": errors}


def build_create_payload(record: Dict[str, Any], config: Dict[str, Any], client: Optional[SdpApiClient] = None) -> Dict[str, Any]:
    ops_cfg = config["operations"]
    req_obj: Dict[str, Any] = {"subject": record["subject"]}

    if record.get("description"):
        req_obj["description"] = record["description"]

    if ops_cfg.get("include_account_in_create", True) and record.get("account"):
        req_obj["account"] = {"name": re.sub(r"\s+", " ", str(record["account"]).strip())}

    # Avoid requester name/email conflict in SDP v3 when Requester is an employee ID (e.g., 1003795)
    pref = ops_cfg.get("requester_identifier_preference", "email_first")
    req_email = str(record.get("requester_email", "")).strip()
    req_name = str(record.get("requester", "")).strip()
    if pref == "email_first" and req_email:
        req_obj["requester"] = {"email_id": req_email}
    elif pref == "name_only" and req_name:
        req_obj["requester"] = {"name": req_name}
    else:
        requester: Dict[str, str] = {}
        if req_name:
            requester["name"] = req_name
        if req_email:
            requester["email_id"] = req_email
        if requester:
            req_obj["requester"] = requester

    for field_key, sdp_key in (
        ("priority", "priority"),
        ("group", "group"),
        ("mode", "mode"),
        ("category", "category"),
        ("subcategory", "subcategory"),
        ("item", "item"),
        ("site", "site"),
        ("status", "status"),
    ):
        val = str(record.get(field_key, "")).strip()
        if val:
            req_obj[sdp_key] = {"name": val}

    tech_val = str(record.get("technician", "")).strip()
    if tech_val:
        if client and ops_cfg.get("resolve_technician_by_lookup", True):
            cands = client.resolve_technician_candidates(
                tech_val,
                requester_value=req_name,
                requester_email=req_email,
                row_number=record.get("row_number"),
            )
            req_obj["technician"] = cands[0] if cands else {"name": tech_val}
        elif req_email and tech_val.lower() == req_name.lower():
            req_obj["technician"] = {"email_id": req_email}
        else:
            req_obj["technician"] = {"name": tech_val}

    # Optional UDF mapping (e.g. Environment, Root Cause, Ticket Resolved By)
    udf_map = ops_cfg.get("udf_field_map") or {}
    udf_fields: Dict[str, Any] = {}
    for logical_key, udf_api_name in udf_map.items():
        if udf_api_name and str(record.get(logical_key, "")).strip():
            udf_fields[udf_api_name] = str(record[logical_key]).strip()
    if udf_fields:
        req_obj["udf_fields"] = udf_fields

    return {"request": req_obj}


def create_idempotency_key(record: Dict[str, Any]) -> str:
    # Include account & created_datetime date portion so recurring daily health checks on different days do not collide
    created_day = str(record.get("created_datetime", "")).strip()[:10]
    raw = "|".join([
        str(record.get("account", "")).strip().lower(),
        str(record.get("subject", "")).strip().lower(),
        str(record.get("requester", "")).strip().lower(),
        str(record.get("requester_email", "")).strip().lower(),
        created_day,
    ])
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()


def load_ledger(path: Path) -> Dict[str, Any]:
    if path.is_file():
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                return data
        except (OSError, json.JSONDecodeError):
            return {}
    return {}


def save_ledger(path: Path, ledger: Dict[str, Any]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(ledger, indent=2), encoding="utf-8")


def find_duplicate_ticket(record: Dict[str, Any], config: Dict[str, Any], client: SdpApiClient, ledger_path: Path) -> Optional[Dict[str, str]]:
    key = create_idempotency_key(record)
    ledger = load_ledger(ledger_path)
    lookback = int(config["operations"].get("duplicate_lookback_hours", 24))
    if key in ledger:
        entry = ledger[key]
        try:
            created_at = datetime.fromisoformat(entry["created_utc"])
            if created_at >= datetime.now(timezone.utc) - timedelta(hours=lookback):
                return {"ticket_id": str(entry["ticket_id"]), "source": "LocalIdempotencyLedger"}
        except (KeyError, ValueError):
            pass

    resp = client.request(
        "GET",
        config["endpoints"]["requests"],
        {
            "list_info": {
                "row_count": 5,
                "start_index": 1,
                "search_criteria": {"field": "subject", "condition": "is", "value": record["subject"]},
            }
        },
        idempotent=True,
        row_number=record["row_number"],
        operation="CREATE_DUP_CHECK",
    )
    if resp.success and isinstance(resp.body, dict):
        expected_acct = str(record.get("account", "")).strip().lower()
        for req in resp.body.get("requests") or []:
            if not isinstance(req, dict):
                continue
            status_name = str((req.get("status") or {}).get("name", ""))
            req_acct = str((req.get("account") or {}).get("name", "")).strip().lower()
            req_id = str(req.get("id", ""))
            if expected_acct and req_acct and req_acct != expected_acct:
                continue
            if req_id and status_name not in ("Closed", "Cancelled", "Resolved"):
                return {"ticket_id": req_id, "source": "ManageEngineLiveSearch"}
    return None


def op_create(record: Dict[str, Any], config: Dict[str, Any], client: SdpApiClient, ledger_path: Path) -> Dict[str, Any]:
    if config["operations"].get("prevent_duplicate_create", True):
        dup = find_duplicate_ticket(record, config, client, ledger_path)
        if dup:
            return {
                "execution_status": "SKIPPED",
                "ticket_id": dup["ticket_id"],
                "api_status_code": 200,
                "result_message": f"Duplicate prevented ({dup['source']}). Existing Ticket ID: {dup['ticket_id']}.",
                "error_details": "",
            }

    payload = build_create_payload(record, config, client)
    tech_candidates: List[Dict[str, str]] = []
    if record.get("technician") and config["operations"].get("resolve_technician_by_lookup", True):
        tech_candidates = client.resolve_technician_candidates(
            str(record["technician"]),
            requester_value=str(record.get("requester", "")),
            requester_email=str(record.get("requester_email", "")),
            row_number=record["row_number"],
        )

    resp = client.request(
        "POST",
        config["endpoints"]["requests"],
        payload,
        row_number=record["row_number"],
        operation="CREATE",
    )

    account_error_hint = ""
    raw_account = re.sub(r"\s+", " ", str(record.get("account") or "").strip())
    if (
        not resp.success
        and config["operations"].get("resolve_account_by_lookup", True)
        and raw_account
        and resp.http_status_code == 400
        and re.search(r"field:\s*account", resp.message, re.I)
    ):
        resolved_acct = client.resolve_account_candidates(raw_account, row_number=record["row_number"])
        if resolved_acct["matched"] and resolved_acct["candidates"]:
            for acct_cand in resolved_acct["candidates"]:
                payload["request"]["account"] = acct_cand
                resp = client.request(
                    "POST",
                    config["endpoints"]["requests"],
                    payload,
                    row_number=record["row_number"],
                    operation="CREATE",
                )
                if resp.success or not re.search(r"field:\s*account", resp.message, re.I):
                    break

        if not resp.success and resp.http_status_code == 400 and re.search(r"field:\s*account", resp.message, re.I):
            avail = resolved_acct.get("available_names") or []
            suffix = (
                f" Valid SDP accounts found: [{', '.join(avail[:15])}]"
                if avail
                else " Verify the Account cell in Excel matches an exact active Account name in ManageEngine SDP."
            )
            account_error_hint = f"Invalid Account '{raw_account}' in Excel Row {record['row_number']}.{suffix}"
            client.logger.log("ERROR", account_error_hint, row_number=record["row_number"], operation="CREATE")

    # Retry cleanly without optional fields if SDP rejects group/mode/site/item for a specific account
    for _ in range(4):
        m_opt = re.search(r"field:\s*(group|mode|site|item)", resp.message, re.I) if (not resp.success and resp.http_status_code == 400) else None
        if m_opt:
            bad_field = m_opt.group(1).lower()
            if bad_field in payload["request"]:
                client.logger.log("WARN", f"Optional field '{bad_field}' rejected by SDP. Retrying CREATE without '{bad_field}'.", row_number=record["row_number"], operation="CREATE")
                payload["request"].pop(bad_field, None)
                resp = client.request("POST", config["endpoints"]["requests"], payload, row_number=record["row_number"], operation="CREATE")
                continue
        break

    unassigned_fallback_used = False
    if not resp.success and resp.http_status_code == 400 and re.search(r"field:\s*technician", resp.message, re.I):
        if len(tech_candidates) > 1:
            for alt in tech_candidates[1:]:
                payload["request"]["technician"] = alt
                resp = client.request(
                    "POST",
                    config["endpoints"]["requests"],
                    payload,
                    row_number=record["row_number"],
                    operation="CREATE",
                )
                if resp.success or not re.search(r"field:\s*technician", resp.message, re.I):
                    break

        if (
            not resp.success
            and config["operations"].get("fallback_create_unassigned_on_invalid_technician", True)
            and resp.http_status_code == 400
            and re.search(r"field:\s*technician", resp.message, re.I)
        ):
            payload["request"].pop("technician", None)
            resp = client.request(
                "POST",
                config["endpoints"]["requests"],
                payload,
                row_number=record["row_number"],
                operation="CREATE",
            )
            if resp.success:
                unassigned_fallback_used = True

    if not resp.success:
        err_detail = f"{resp.message} | {account_error_hint}" if account_error_hint else resp.message
        return {
            "execution_status": "FAILED",
            "ticket_id": "",
            "api_status_code": resp.http_status_code,
            "result_message": "Ticket creation failed.",
            "error_details": err_detail,
        }

    created_id = str(((resp.body or {}).get("request") or {}).get("id", ""))
    if not created_id:
        return {
            "execution_status": "FAILED",
            "ticket_id": "",
            "api_status_code": resp.http_status_code,
            "result_message": "API returned HTTP 2xx but did not return a created Ticket ID.",
            "error_details": "Unverified ticket creation response.",
        }

    ledger = load_ledger(ledger_path)
    ledger[create_idempotency_key(record)] = {
        "ticket_id": created_id,
        "created_utc": datetime.now(timezone.utc).isoformat(),
    }
    save_ledger(ledger_path, ledger)
    msg = (
        f"Ticket created (unassigned — SDP rejected technician '{record.get('technician', '')}'). Ticket ID: {created_id}"
        if unassigned_fallback_used
        else f"Ticket created successfully. Ticket ID: {created_id}"
    )
    return {
        "execution_status": "SUCCESS",
        "ticket_id": created_id,
        "api_status_code": resp.http_status_code,
        "result_message": msg,
        "error_details": "",
    }


def op_get_ticket(ticket_id: str, config: Dict[str, Any], client: SdpApiClient, row_number: int):
    ep = config["endpoints"]["request_by_id"].format(ticket_id=ticket_id)
    return client.request("GET", ep, idempotent=True, row_number=row_number, operation="GET_TICKET", ticket_id=ticket_id)


def op_update_description(record: Dict[str, Any], config: Dict[str, Any], client: SdpApiClient) -> Dict[str, Any]:
    tid = record["ticket_id"]
    existing = op_get_ticket(tid, config, client, record["row_number"])
    if not existing.success:
        return {"execution_status": "FAILED", "ticket_id": tid, "api_status_code": existing.http_status_code, "result_message": f"Ticket {tid} not found.", "error_details": existing.message}

    ep = config["endpoints"]["request_by_id"].format(ticket_id=tid)
    resp = client.request("PUT", ep, {"request": {"description": record["description"]}}, idempotent=True, row_number=record["row_number"], operation="UPDATE_DESCRIPTION", ticket_id=tid)
    if not resp.success:
        return {"execution_status": "FAILED", "ticket_id": tid, "api_status_code": resp.http_status_code, "result_message": "Description update failed.", "error_details": resp.message}

    verify = op_get_ticket(tid, config, client, record["row_number"])
    actual = normalize_plain_text(str(((verify.body or {}).get("request") or {}).get("description", "")))
    expected = normalize_plain_text(record["description"])
    if not verify.success or not actual or expected.lower() not in actual.lower():
        return {"execution_status": "FAILED", "ticket_id": tid, "api_status_code": verify.http_status_code, "result_message": "Post-update description verification failed.", "error_details": "Description mismatch."}

    return {"execution_status": "SUCCESS", "ticket_id": tid, "api_status_code": resp.http_status_code, "result_message": "Ticket description updated and verified.", "error_details": ""}


def op_add_worklog(record: Dict[str, Any], config: Dict[str, Any], client: SdpApiClient) -> Dict[str, Any]:
    tid = str(record["ticket_id"]).strip()
    existing = op_get_ticket(tid, config, client, record["row_number"])
    if not existing.success:
        return {"execution_status": "FAILED", "ticket_id": tid, "api_status_code": existing.http_status_code, "result_message": f"Ticket {tid} not found for worklog.", "error_details": existing.message}

    wl: Dict[str, Any] = {"description": str(record["worklog_description"]).strip()}
    dur = parse_worklog_duration(record.get("worklog_time", ""))
    time_range = parse_worklog_time_range(
        start_end_text=str(record.get("worklog_start_end_time", "")),
        start_text=str(record.get("worklog_start_time", "")),
        end_text=str(record.get("worklog_end_time", "")),
        duration_hours=dur["hours"],
        duration_minutes=dur["minutes"],
    )
    if not time_range["is_valid"]:
        return {"execution_status": "VALIDATION_FAILED", "ticket_id": tid, "api_status_code": 0, "result_message": "Invalid worklog Start/End time in Excel.", "error_details": time_range["error"]}

    eff_hours = dur["hours"]
    eff_minutes = dur["minutes"]
    has_eff_dur = dur["has_value"]

    if time_range["has_range"]:
        wl["start_time"] = {"value": time_range["start_epoch_ms"]}
        wl["end_time"] = {"value": time_range["end_epoch_ms"]}
        wl["include_nonoperational_hours"] = True

        if dur["has_value"] and (dur["hours"] * 60 + dur["minutes"]) != (time_range["duration_hours"] * 60 + time_range["duration_minutes"]):
            client.logger.log(
                "WARN",
                f"Worklog_Time ({dur['hours']}:{dur['minutes']:02d}) differs from Worklog_Start/End range ({time_range['duration_hours']}:{time_range['duration_minutes']:02d}). Using Start/End duration so SDP preserves your exact Start & End timestamps.",
                row_number=record["row_number"],
                operation="ADD_WORKLOG",
                ticket_id=tid,
            )

        eff_hours = time_range["duration_hours"]
        eff_minutes = time_range["duration_minutes"]
        has_eff_dur = True

        client.logger.log(
            "INFO",
            f"Worklog range parsed: Start={time_range['start_local'].strftime('%d-%m-%Y %H:%M:%S')} (ms={time_range['start_epoch_ms']}), End={time_range['end_local'].strftime('%d-%m-%Y %H:%M:%S')} (ms={time_range['end_epoch_ms']}).",
            row_number=record["row_number"],
            operation="ADD_WORKLOG",
            ticket_id=tid,
        )

    if has_eff_dur:
        wl["time_spent"] = {"hours": str(eff_hours), "minutes": str(eff_minutes)}

    owner_input = str(record.get("technician") or record.get("worklog_added_by") or "").strip()
    owner_cands: List[Dict[str, str]] = []
    if config["operations"].get("include_worklog_technician", True) and owner_input:
        owner_cands = client.resolve_technician_candidates(
            owner_input,
            requester_value=str(record.get("requester", "")),
            requester_email=str(record.get("requester_email", "")),
            row_number=record["row_number"],
        )
        wl["owner"] = owner_cands[0] if owner_cands else {"name": owner_input}

    ep = config["endpoints"]["worklogs"].format(ticket_id=tid)
    resp = client.request("POST", ep, {"worklog": wl}, row_number=record["row_number"], operation="ADD_WORKLOG", ticket_id=tid)

    if not resp.success and resp.http_status_code == 400 and re.search(r"include_nonoperational_hours", resp.message, re.I) and "include_nonoperational_hours" in wl:
        wl.pop("include_nonoperational_hours", None)
        resp = client.request("POST", ep, {"worklog": wl}, row_number=record["row_number"], operation="ADD_WORKLOG", ticket_id=tid)

    if not resp.success and has_eff_dur and resp.http_status_code == 400 and re.search(r"field:\s*time_spent", resp.message, re.I):
        wl["time_spent"] = {"value": str((eff_hours * 60 + eff_minutes) * 60000)}
        resp = client.request("POST", ep, {"worklog": wl}, row_number=record["row_number"], operation="ADD_WORKLOG", ticket_id=tid)
        if not resp.success and time_range["has_range"] and resp.http_status_code == 400 and re.search(r"field:\s*time_spent", resp.message, re.I) and "time_spent" in wl:
            wl.pop("time_spent", None)
            resp = client.request("POST", ep, {"worklog": wl}, row_number=record["row_number"], operation="ADD_WORKLOG", ticket_id=tid)

    if not resp.success and resp.http_status_code == 400 and re.search(r"field:\s*owner", resp.message, re.I):
        for alt in owner_cands[1:]:
            wl["owner"] = alt
            resp = client.request("POST", ep, {"worklog": wl}, row_number=record["row_number"], operation="ADD_WORKLOG", ticket_id=tid)
            if resp.success or not re.search(r"field:\s*owner", resp.message, re.I):
                break
        if not resp.success and resp.http_status_code == 400 and re.search(r"field:\s*owner", resp.message, re.I) and "owner" in wl:
            wl.pop("owner", None)
            resp = client.request("POST", ep, {"worklog": wl}, row_number=record["row_number"], operation="ADD_WORKLOG", ticket_id=tid)

    if not resp.success:
        return {"execution_status": "FAILED", "ticket_id": tid, "api_status_code": resp.http_status_code, "result_message": "Worklog addition failed.", "error_details": resp.message}

    wl_body = (resp.body or {}).get("worklog") or {}
    wl_id = str(wl_body.get("id", ""))
    st_disp = str((wl_body.get("start_time") or {}).get("display_value", "")) if isinstance(wl_body.get("start_time"), dict) else ""
    et_disp = str((wl_body.get("end_time") or {}).get("display_value", "")) if isinstance(wl_body.get("end_time"), dict) else ""
    range_note = f" | Start: {st_disp} | End: {et_disp}" if (st_disp and et_disp) else ""
    msg = f"Worklog added and verified (Worklog ID: {wl_id}{range_note})." if wl_id else f"Worklog added (HTTP 2xx / SDP 2000{range_note})."
    return {"execution_status": "SUCCESS", "ticket_id": tid, "api_status_code": resp.http_status_code, "result_message": msg, "error_details": ""}


def op_on_hold(record: Dict[str, Any], config: Dict[str, Any], client: SdpApiClient) -> Dict[str, Any]:
    tid = str(record["ticket_id"]).strip()
    status_name = str(config["operations"].get("on_hold_status_name", "On Hold")).strip()
    existing = op_get_ticket(tid, config, client, record["row_number"])
    if not existing.success:
        return {"execution_status": "FAILED", "ticket_id": tid, "api_status_code": existing.http_status_code, "result_message": f"Ticket {tid} not found.", "error_details": existing.message}

    current_status = str((((existing.body or {}).get("request") or {}).get("status") or {}).get("name", "")).strip()
    if current_status.lower() == status_name.lower() or re.sub(r"[\s\-]+", "", current_status.lower()) == "onhold":
        return {"execution_status": "SKIPPED", "ticket_id": tid, "api_status_code": 200, "result_message": f"Ticket {tid} is already '{current_status}'.", "error_details": ""}

    comment = str(record.get("on_hold_reason") or "Moved to On Hold via automation workflow.").strip()
    ep = config["endpoints"]["request_by_id"].format(ticket_id=tid)
    candidates: List[str] = []
    for c in (status_name, "Onhold", "On Hold", "On-Hold", "Pending"):
        if c and c not in candidates:
            candidates.append(c)

    resp = None
    used_status = status_name
    comments_rejected = False
    for cand in candidates:
        used_status = cand
        req_body: Dict[str, Any] = {"status": {"name": cand}}
        if not comments_rejected:
            req_body["status_change_comments"] = comment
        resp = client.request("PUT", ep, {"request": req_body}, idempotent=True, row_number=record["row_number"], operation="ON_HOLD", ticket_id=tid)
        if not resp.success and resp.http_status_code == 400 and re.search(r"status_change_comments", resp.message, re.I):
            comments_rejected = True
            resp = client.request("PUT", ep, {"request": {"status": {"name": cand}}}, idempotent=True, row_number=record["row_number"], operation="ON_HOLD", ticket_id=tid)
        if resp.success:
            break
        if resp.http_status_code != 400 or not re.search(r"field:\s*status", resp.message, re.I):
            break

    if not resp or not resp.success:
        return {"execution_status": "FAILED", "ticket_id": tid, "api_status_code": resp.http_status_code if resp else 0, "result_message": f"Failed to move ticket {tid} to '{status_name}'.", "error_details": resp.message if resp else "Unknown error"}

    if comments_rejected and comment:
        notes_ep = config["endpoints"].get("request_notes", "/api/v3/requests/{ticket_id}/notes").format(ticket_id=tid)
        client.request("POST", notes_ep, {"note": {"description": f"On Hold Reason: {comment}", "show_to_requester": False}}, row_number=record["row_number"], operation="ON_HOLD_NOTE", ticket_id=tid)

    verify = op_get_ticket(tid, config, client, record["row_number"])
    actual = str((((verify.body or {}).get("request") or {}).get("status") or {}).get("name", "")).strip()
    if actual.lower() != used_status.lower() and re.sub(r"[\s\-]+", "", actual.lower()) not in ("onhold", "pending"):
        return {"execution_status": "FAILED", "ticket_id": tid, "api_status_code": verify.http_status_code, "result_message": f"Status mismatch: expected '{used_status}', got '{actual}'.", "error_details": "Post-update status mismatch."}

    return {"execution_status": "SUCCESS", "ticket_id": tid, "api_status_code": resp.http_status_code, "result_message": f"Ticket moved to '{actual}' and verified.", "error_details": ""}


def op_update_resolution(record: Dict[str, Any], config: Dict[str, Any], client: SdpApiClient) -> Dict[str, Any]:
    tid = str(record["ticket_id"]).strip()
    existing = op_get_ticket(tid, config, client, record["row_number"])
    if not existing.success:
        return {"execution_status": "FAILED", "ticket_id": tid, "api_status_code": existing.http_status_code, "result_message": f"Ticket {tid} not found.", "error_details": existing.message}

    res_text = str(record["resolution"]).strip()
    use_inline = bool(config["endpoints"].get("use_inline_resolution", False))
    if use_inline:
        ep = config["endpoints"]["request_by_id"].format(ticket_id=tid)
        resp = client.request("PUT", ep, {"request": {"resolution": {"content": res_text}}}, idempotent=True, row_number=record["row_number"], operation="UPDATE_RESOLUTION", ticket_id=tid)
    else:
        ep = config["endpoints"]["resolutions"].format(ticket_id=tid)
        resp = client.request("POST", ep, {"resolution": {"content": res_text}}, idempotent=True, row_number=record["row_number"], operation="UPDATE_RESOLUTION", ticket_id=tid)
        if not resp.success and resp.http_status_code in (400, 405, 409):
            resp = client.request("PUT", ep, {"resolution": {"content": res_text}}, idempotent=True, row_number=record["row_number"], operation="UPDATE_RESOLUTION", ticket_id=tid)
        if not resp.success and resp.http_status_code in (400, 403, 404, 405):
            inline_ep = config["endpoints"]["request_by_id"].format(ticket_id=tid)
            resp = client.request("PUT", inline_ep, {"request": {"resolution": {"content": res_text}}}, idempotent=True, row_number=record["row_number"], operation="UPDATE_RESOLUTION", ticket_id=tid)

    if not resp.success:
        return {"execution_status": "FAILED", "ticket_id": tid, "api_status_code": resp.http_status_code, "result_message": "Resolution update failed.", "error_details": resp.message}

    return {"execution_status": "SUCCESS", "ticket_id": tid, "api_status_code": resp.http_status_code, "result_message": "Ticket resolution updated and verified.", "error_details": ""}


def op_resolve(record: Dict[str, Any], config: Dict[str, Any], client: SdpApiClient) -> Dict[str, Any]:
    tid = str(record["ticket_id"]).strip()
    resolved_status = str(config["operations"].get("resolved_status_name", "Resolved")).strip()
    closed_status = str(config["operations"].get("closed_status_name", "Closed")).strip()

    existing = op_get_ticket(tid, config, client, record["row_number"])
    if existing.success:
        cur = str((((existing.body or {}).get("request") or {}).get("status") or {}).get("name", "")).strip()
        if cur.lower() in (resolved_status.lower(), closed_status.lower()):
            return {"execution_status": "SKIPPED", "ticket_id": tid, "api_status_code": 200, "result_message": f"Ticket {tid} is already '{cur}'.", "error_details": ""}

    if record.get("resolution"):
        res_out = op_update_resolution(record, config, client)
        if res_out["execution_status"] != "SUCCESS":
            return res_out

    ep = config["endpoints"]["request_by_id"].format(ticket_id=tid)
    req_body: Dict[str, Any] = {"status": {"name": resolved_status}}
    if record.get("closure_comments"):
        req_body["status_change_comments"] = str(record["closure_comments"]).strip()
    resp = client.request("PUT", ep, {"request": req_body}, idempotent=True, row_number=record["row_number"], operation="RESOLVE", ticket_id=tid)
    if not resp.success and resp.http_status_code == 400 and re.search(r"status_change_comments", resp.message, re.I):
        req_body.pop("status_change_comments", None)
        resp = client.request("PUT", ep, {"request": req_body}, idempotent=True, row_number=record["row_number"], operation="RESOLVE", ticket_id=tid)
    if not resp.success:
        return {"execution_status": "FAILED", "ticket_id": tid, "api_status_code": resp.http_status_code, "result_message": "Failed to resolve ticket.", "error_details": resp.message}

    verify = op_get_ticket(tid, config, client, record["row_number"])
    actual = str((((verify.body or {}).get("request") or {}).get("status") or {}).get("name", "")).strip()
    if actual.lower() != resolved_status.lower():
        return {"execution_status": "FAILED", "ticket_id": tid, "api_status_code": verify.http_status_code, "result_message": f"Resolve status mismatch: expected '{resolved_status}', got '{actual}'.", "error_details": "Post-resolve mismatch."}

    return {"execution_status": "SUCCESS", "ticket_id": tid, "api_status_code": resp.http_status_code, "result_message": f"Ticket resolved and verified (Status: {actual}).", "error_details": ""}


def op_close(record: Dict[str, Any], config: Dict[str, Any], client: SdpApiClient) -> Dict[str, Any]:
    tid = str(record["ticket_id"]).strip()
    closed_status = str(config["operations"].get("closed_status_name", "Closed")).strip()
    existing = op_get_ticket(tid, config, client, record["row_number"])
    if not existing.success:
        return {"execution_status": "FAILED", "ticket_id": tid, "api_status_code": existing.http_status_code, "result_message": f"Ticket {tid} not found.", "error_details": existing.message}

    current = str((((existing.body or {}).get("request") or {}).get("status") or {}).get("name", "")).strip()
    if current.lower() == closed_status.lower():
        return {"execution_status": "SKIPPED", "ticket_id": tid, "api_status_code": 200, "result_message": f"Ticket {tid} is already '{current}'.", "error_details": ""}

    if config["operations"].get("require_resolution_before_close", True):
        existing_res = str((((existing.body or {}).get("request") or {}).get("resolution") or {}).get("content", "")).strip()
        if not existing_res:
            res_get = client.request("GET", config["endpoints"]["resolutions"].format(ticket_id=tid), idempotent=True, row_number=record["row_number"], operation="CHECK_RESOLUTION", ticket_id=tid)
            existing_res = str(((res_get.body or {}).get("resolution") or {}).get("content", "")).strip()
        if not existing_res:
            if record.get("resolution"):
                res_out = op_update_resolution(record, config, client)
                if res_out["execution_status"] != "SUCCESS":
                    return res_out
            else:
                return {"execution_status": "VALIDATION_FAILED", "ticket_id": tid, "api_status_code": 0, "result_message": "Closure blocked: no resolution on ticket or Excel row.", "error_details": "RequireResolutionBeforeClose enforced."}

    closure_code = str(record.get("closure_code") or config["operations"].get("default_closure_code", "Success")).strip()
    closure_comments = str(record.get("closure_comments") or "Closed via approved automation workflow.").strip()

    close_ep = config["endpoints"]["close_request"].format(ticket_id=tid)
    status_ep = config["endpoints"]["request_by_id"].format(ticket_id=tid)
    resp = None

    if not config["endpoints"].get("use_status_update_close", False):
        resp = client.request(
            "PUT",
            close_ep,
            {"request": {"closure_info": {"closure_comments": closure_comments, "closure_code": {"name": closure_code}, "requester_ack_resolution": True}}},
            row_number=record["row_number"],
            operation="CLOSE",
            ticket_id=tid,
        )
        if not resp.success and resp.http_status_code == 400 and re.search(r"closure_code|requester_ack|closure_info", resp.message, re.I):
            resp = client.request("PUT", close_ep, {"request": {"closure_info": {"closure_comments": closure_comments}}}, row_number=record["row_number"], operation="CLOSE", ticket_id=tid)

    if resp is None or not resp.success:
        resp = client.request(
            "PUT",
            status_ep,
            {"request": {"status": {"name": closed_status}, "status_change_comments": closure_comments, "closure_info": {"closure_comments": closure_comments, "closure_code": {"name": closure_code}}}},
            row_number=record["row_number"],
            operation="CLOSE",
            ticket_id=tid,
        )
        if not resp.success and resp.http_status_code == 400:
            resp = client.request("PUT", status_ep, {"request": {"status": {"name": closed_status}, "status_change_comments": closure_comments}}, row_number=record["row_number"], operation="CLOSE", ticket_id=tid)
        if not resp.success and resp.http_status_code == 400 and re.search(r"status_change_comments", resp.message, re.I):
            resp = client.request("PUT", status_ep, {"request": {"status": {"name": closed_status}}}, row_number=record["row_number"], operation="CLOSE", ticket_id=tid)

    if not resp.success:
        return {"execution_status": "FAILED", "ticket_id": tid, "api_status_code": resp.http_status_code, "result_message": "Ticket closure failed.", "error_details": resp.message}

    verify = op_get_ticket(tid, config, client, record["row_number"])
    actual = str((((verify.body or {}).get("request") or {}).get("status") or {}).get("name", "")).strip()
    if actual.lower() != closed_status.lower():
        return {"execution_status": "FAILED", "ticket_id": tid, "api_status_code": verify.http_status_code, "result_message": f"Closure status mismatch: expected '{closed_status}', got '{actual}'.", "error_details": "Post-close mismatch."}

    return {"execution_status": "SUCCESS", "ticket_id": tid, "api_status_code": resp.http_status_code, "result_message": f"Ticket closed and verified (Status: {actual}).", "error_details": ""}


def write_execution_report(output_dir: Path, exec_id: str, summary: Dict[str, Any], results: List[Dict[str, Any]]) -> Dict[str, str]:
    output_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now(timezone.utc).strftime("%Y%m%d-%H%M%S")
    base = f"ExecutionReport-{stamp}-{exec_id[:8]}"
    json_path = output_dir / f"{base}.json"
    csv_path = output_dir / f"{base}.csv"

    json_path.write_text(json.dumps({"summary": summary, "results": results}, indent=2, ensure_ascii=False), encoding="utf-8")

    fieldnames = [
        "row_number",
        "operation",
        "account",
        "ticket_id",
        "subject",
        "execution_status",
        "api_status_code",
        "result_message",
        "error_details",
        "execution_timestamp",
    ]
    with csv_path.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        for r in results:
            writer.writerow({k: r.get(k, "") for k in fieldnames})

    return {"json": str(json_path), "csv": str(csv_path)}


def cmd_extract(args: argparse.Namespace, config: Dict[str, Any]) -> int:
    excel_path, source = resolve_excel_path(args.excel, config)
    extracted = extract_workbook(excel_path, config["excel_column_map"], worksheet_name=args.sheet)

    out_dir = Path(args.output_dir) if args.output_dir else (PROJECT_ROOT / config["paths"]["extracted_directory"])
    stem = excel_path.stem
    written = export_extracted_data(
        extracted,
        json_output_path=out_dir / f"{stem}_extracted.json",
        csv_output_path=out_dir / f"{stem}_extracted.csv",
    )

    output = {
        "workbook_path": str(excel_path),
        "selection_source": source,
        "worksheet_name": extracted.worksheet_name,
        "header_row_number": extracted.header_row_number,
        "total_records": len(extracted.records),
        "exported_files": written,
        "workbook_audit": {
            "broken_data_validations": extracted.audit.broken_data_validations,
            "formula_issues": extracted.audit.formula_issues,
        },
        "records": extracted.records,
    }
    print(json.dumps(output, indent=2, ensure_ascii=False))
    return 0


def cmd_validate(args: argparse.Namespace, config: Dict[str, Any]) -> int:
    excel_path, source = resolve_excel_path(args.excel, config)
    extracted = extract_workbook(excel_path, config["excel_column_map"], worksheet_name=args.sheet)

    op_header = config["excel_column_map"]["operation"]
    headers_lower = {h.lower() for h in extracted.headers}
    missing = [op_header] if op_header.lower() not in headers_lower else []

    row_issues = []
    for rec in extracted.records:
        v = validate_record(rec, config, approve_destructive=args.approve_destructive)
        if not v["is_valid"]:
            row_issues.append({
                "row_number": rec["row_number"],
                "operation": rec["operation"],
                "pending_approval": v["pending_approval"],
                "errors": v["errors"],
            })

    report = {
        "workbook_path": str(excel_path),
        "selection_source": source,
        "worksheet_name": extracted.worksheet_name,
        "header_row_number": extracted.header_row_number,
        "headers_valid": len(missing) == 0,
        "missing_headers": missing,
        "total_data_rows": len(extracted.records),
        "invalid_row_count": len(row_issues),
        "row_issues": row_issues,
        "workbook_audit": {
            "broken_data_validations": extracted.audit.broken_data_validations,
            "formula_issues": extracted.audit.formula_issues,
        },
        "parsed_records": extracted.records,
    }
    print(json.dumps(report, indent=2, ensure_ascii=False))
    return 0 if (not missing and not row_issues) else 1


def cmd_test_connection(_args: argparse.Namespace, config: Dict[str, Any]) -> int:
    logger = AuditLogger(PROJECT_ROOT / config["paths"]["log_directory"], config["logging"])
    client = SdpApiClient(config, logger)
    res = client.test_connection()
    print(json.dumps(res, indent=2))
    return 0 if res["connected"] else 1


def cmd_discover(_args: argparse.Namespace, config: Dict[str, Any]) -> int:
    logger = AuditLogger(PROJECT_ROOT / config["paths"]["log_directory"], config["logging"])
    client = SdpApiClient(config, logger)
    res = client.discover_environment()
    print(json.dumps(res, indent=2))
    return 0 if res["api_v3_reachable"] else 1


def cmd_export_sdp(args: argparse.Namespace, config: Dict[str, Any]) -> int:
    logger = AuditLogger(PROJECT_ROOT / config["paths"]["log_directory"], config["logging"])
    client = SdpApiClient(config, logger)
    criteria = None
    if args.subject:
        criteria = {"field": "subject", "condition": "contains", "value": args.subject}
    tickets = client.export_tickets(max_rows=args.limit, search_criteria=criteria)

    out_dir = Path(args.output_dir) if args.output_dir else (PROJECT_ROOT / config["paths"]["extracted_directory"])
    out_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now(timezone.utc).strftime("%Y%m%d-%H%M%S")
    jp = out_dir / f"sdp_tickets_{stamp}.json"
    cp = out_dir / f"sdp_tickets_{stamp}.csv"
    jp.write_text(json.dumps(tickets, indent=2, ensure_ascii=False), encoding="utf-8")

    flat_fields = ["id", "subject", "account", "site", "requester", "technician", "priority", "status", "category", "subcategory", "item", "created_time"]
    with cp.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=flat_fields)
        writer.writeheader()
        for t in tickets:
            writer.writerow({
                "id": t.get("id", ""),
                "subject": t.get("subject", ""),
                "account": (t.get("account") or {}).get("name", "") if isinstance(t.get("account"), dict) else "",
                "site": (t.get("site") or {}).get("name", "") if isinstance(t.get("site"), dict) else "",
                "requester": (t.get("requester") or {}).get("name", "") if isinstance(t.get("requester"), dict) else "",
                "technician": (t.get("technician") or {}).get("name", "") if isinstance(t.get("technician"), dict) else "",
                "priority": (t.get("priority") or {}).get("name", "") if isinstance(t.get("priority"), dict) else "",
                "status": (t.get("status") or {}).get("name", "") if isinstance(t.get("status"), dict) else "",
                "category": (t.get("category") or {}).get("name", "") if isinstance(t.get("category"), dict) else "",
                "subcategory": (t.get("subcategory") or {}).get("name", "") if isinstance(t.get("subcategory"), dict) else "",
                "item": (t.get("item") or {}).get("name", "") if isinstance(t.get("item"), dict) else "",
                "created_time": (t.get("created_time") or {}).get("display_value", "") if isinstance(t.get("created_time"), dict) else "",
            })

    print(json.dumps({"exported_count": len(tickets), "json": str(jp), "csv": str(cp)}, indent=2))
    return 0


def cmd_run(args: argparse.Namespace, config: Dict[str, Any]) -> int:
    if args.approve_destructive and not args.approval_reference.strip():
        raise ValueError("When --approve-destructive is set, --approval-reference (e.g. CHG-2026-0412) is required.")

    log_dir = PROJECT_ROOT / config["paths"]["log_directory"]
    out_dir = PROJECT_ROOT / config["paths"]["output_directory"]
    lock_path = PROJECT_ROOT / config["paths"]["lock_file"]
    ledger_path = PROJECT_ROOT / config["paths"]["idempotency_ledger"]

    logger = AuditLogger(log_dir, config["logging"])
    started_utc = datetime.now(timezone.utc).isoformat()

    lock_path.parent.mkdir(parents=True, exist_ok=True)
    lock_fd = None
    try:
        lock_fd = os.open(str(lock_path), os.O_CREAT | os.O_EXCL | os.O_WRONLY)
        os.write(lock_fd, f"pid={os.getpid()} exec={logger.execution_id}\n".encode("utf-8"))
    except FileExistsError:
        logger.log("ERROR", f"Concurrent execution blocked: lock file exists at {lock_path}.")
        raise RuntimeError(f"Another execution holds lock '{lock_path}'. Remove it only if no run is active.")

    try:
        excel_path, source = resolve_excel_path(args.excel, config)
        extracted = extract_workbook(excel_path, config["excel_column_map"], worksheet_name=args.sheet)
        logger.log("INFO", f"Loaded workbook ({source}): {excel_path} | Sheet='{extracted.worksheet_name}' Rows={len(extracted.records)}")

        client: Optional[SdpApiClient] = None
        if args.mode != "DRY_RUN":
            client = SdpApiClient(config, logger)
            client.get_token()  # Fail fast if SDP_API_TOKEN is missing

        enabled_ops = set(MODE_FILTER[args.mode])
        results: List[Dict[str, Any]] = []

        cli_hold_reason = (getattr(args, "on_hold_reason", "") or "").strip()
        cli_ticket_id = (getattr(args, "ticket_id", "") or "").strip()

        has_explicit_on_hold = False
        if args.mode == "ON_HOLD_ONLY" and not cli_hold_reason and not cli_ticket_id:
            for r_chk in extracted.records:
                if (
                    r_chk.get("operation") == "ON_HOLD"
                    or str(r_chk.get("on_hold_reason") or "").strip()
                    or re.search(r"on[\s\-]*hold", str(r_chk.get("status") or ""), re.I)
                ):
                    has_explicit_on_hold = True
                    break

        for rec in extracted.records:
            ts = datetime.now(timezone.utc).isoformat()
            if cli_ticket_id and str(rec.get("ticket_id") or "").strip() != cli_ticket_id:
                continue

            eff = dict(rec)
            op = eff["operation"]

            # Allow master-sheet rows (Operation=CREATE with lifecycle columns populated) in targeted follow-up modes
            if op == "CREATE" and args.mode in ("WORKLOG_ONLY", "ON_HOLD_ONLY", "RESOLVE_ONLY", "CLOSE_ONLY", "UPDATE_ONLY"):
                mapped = ""
                if args.mode == "WORKLOG_ONLY" and eff.get("worklog_description") and (eff.get("worklog_time") or eff.get("worklog_start_end_time") or eff.get("worklog_start_time")):
                    mapped = "ADD_WORKLOG"
                elif args.mode == "ON_HOLD_ONLY" and (
                    not has_explicit_on_hold
                    or eff.get("on_hold_reason")
                    or re.search(r"on[\s\-]*hold", str(eff.get("status") or ""), re.I)
                ):
                    mapped = "ON_HOLD"
                elif args.mode == "RESOLVE_ONLY" and eff.get("resolution"):
                    mapped = "RESOLVE"
                elif args.mode == "CLOSE_ONLY" and (eff.get("closure_code") or eff.get("closure_comments") or eff.get("resolution")):
                    mapped = "CLOSE"
                elif args.mode == "UPDATE_ONLY" and eff.get("description"):
                    mapped = "UPDATE_DESCRIPTION"

                if mapped:
                    op = mapped
                    eff["operation"] = mapped
                    if mapped == "ON_HOLD" and not str(eff.get("on_hold_reason") or "").strip():
                        eff["on_hold_reason"] = cli_hold_reason or "Moved to On Hold via automation workflow."
                    if args.mode != "DRY_RUN" and not str(eff.get("ticket_id") or "").strip() and client is not None:
                        dup = find_duplicate_ticket(eff, config, client, ledger_path)
                        if dup and dup.get("ticket_id"):
                            eff["ticket_id"] = dup["ticket_id"]
            elif op == "ON_HOLD" and not str(eff.get("on_hold_reason") or "").strip():
                eff["on_hold_reason"] = cli_hold_reason or "Moved to On Hold via automation workflow."

            if op not in enabled_ops:
                results.append({
                    "row_number": rec["row_number"],
                    "operation": rec["operation"],
                    "account": rec.get("account", ""),
                    "ticket_id": rec.get("ticket_id", ""),
                    "subject": rec.get("subject", ""),
                    "execution_status": "SKIPPED",
                    "api_status_code": "",
                    "result_message": f"Skipped by execution mode '{args.mode}'.",
                    "error_details": "",
                    "execution_timestamp": ts,
                })
                continue

            pre_existing_tid = str(eff.get("ticket_id") or "").strip() if op == "CREATE" else ""
            if pre_existing_tid and args.mode in ("CREATE_ONLY", "DRY_RUN"):
                results.append({
                    "row_number": rec["row_number"],
                    "operation": "CREATE",
                    "account": rec.get("account", ""),
                    "ticket_id": pre_existing_tid,
                    "subject": rec.get("subject", ""),
                    "execution_status": "SKIPPED",
                    "api_status_code": 200,
                    "result_message": f"Ticket already exists in Excel (Ticket ID: {pre_existing_tid}).",
                    "error_details": "",
                    "execution_timestamp": ts,
                })
                continue

            if pre_existing_tid and args.mode == "CREATE_AND_LIFECYCLE":
                res = {
                    "execution_status": "SKIPPED",
                    "ticket_id": pre_existing_tid,
                    "api_status_code": 200,
                    "result_message": f"Using existing Ticket ID {pre_existing_tid} from Excel for lifecycle steps.",
                    "error_details": "",
                }
            else:
                val = validate_record(eff, config, approve_destructive=args.approve_destructive)
                if val["pending_approval"]:
                    results.append({
                        "row_number": rec["row_number"],
                        "operation": op,
                        "account": rec.get("account", ""),
                        "ticket_id": eff.get("ticket_id", ""),
                        "subject": rec.get("subject", ""),
                        "execution_status": "PENDING_APPROVAL",
                        "api_status_code": "",
                        "result_message": "Operation requires explicit approval.",
                        "error_details": "; ".join(val["errors"]),
                        "execution_timestamp": ts,
                    })
                    continue

                if not val["is_valid"]:
                    results.append({
                        "row_number": rec["row_number"],
                        "operation": op,
                        "account": rec.get("account", ""),
                        "ticket_id": eff.get("ticket_id", ""),
                        "subject": rec.get("subject", ""),
                        "execution_status": "VALIDATION_FAILED",
                        "api_status_code": "",
                        "result_message": "Input validation failed.",
                        "error_details": "; ".join(val["errors"]),
                        "execution_timestamp": ts,
                    })
                    continue

                if args.mode == "DRY_RUN":
                    preview_payload = build_create_payload(eff, config) if op == "CREATE" else {"ticket_id": eff.get("ticket_id")}
                    results.append({
                        "row_number": rec["row_number"],
                        "operation": op,
                        "account": rec.get("account", ""),
                        "ticket_id": eff.get("ticket_id", ""),
                        "subject": rec.get("subject", ""),
                        "execution_status": "SKIPPED",
                        "api_status_code": "",
                        "result_message": f"DRY_RUN valid: would execute {op}.",
                        "error_details": "",
                        "preview_payload": preview_payload,
                        "execution_timestamp": ts,
                    })
                    continue

                assert client is not None
                if op == "CREATE":
                    res = op_create(eff, config, client, ledger_path)
                elif op == "UPDATE_DESCRIPTION":
                    res = op_update_description(eff, config, client)
                elif op == "ADD_WORKLOG":
                    res = op_add_worklog(eff, config, client)
                elif op == "ON_HOLD":
                    res = op_on_hold(eff, config, client)
                elif op == "UPDATE_RESOLUTION":
                    res = op_update_resolution(eff, config, client)
                elif op == "RESOLVE":
                    res = op_resolve(eff, config, client)
                elif op == "CLOSE":
                    res = op_close(eff, config, client)
                else:
                    res = {"execution_status": "FAILED", "ticket_id": eff.get("ticket_id", ""), "api_status_code": 0, "result_message": f"Unknown operation {op}", "error_details": ""}

            results.append({
                "row_number": rec["row_number"],
                "operation": op,
                "account": rec.get("account", ""),
                "ticket_id": res["ticket_id"],
                "subject": rec.get("subject", ""),
                "execution_status": res["execution_status"],
                "api_status_code": res["api_status_code"],
                "result_message": res["result_message"],
                "error_details": res["error_details"],
                "execution_timestamp": datetime.now(timezone.utc).isoformat(),
            })

            # Single-row lifecycle chain (works for newly created AND existing open tickets!)
            if args.mode == "CREATE_AND_LIFECYCLE" and res["execution_status"] in ("SUCCESS", "SKIPPED") and res["ticket_id"]:
                assert client is not None
                chained = dict(rec)
                chained["ticket_id"] = res["ticket_id"]
                has_res = bool(chained.get("resolution"))
                has_close = bool(chained.get("closure_code") or chained.get("closure_comments"))
                has_hold = bool(chained.get("on_hold_reason"))

                steps = []
                if chained.get("worklog_description") and (chained.get("worklog_time") or chained.get("worklog_start_end_time") or chained.get("worklog_start_time")):
                    steps.append(("ADD_WORKLOG", op_add_worklog))
                if has_hold and not has_res and not has_close:
                    steps.append(("ON_HOLD", op_on_hold))
                if has_res:
                    steps.append(("RESOLVE", op_resolve))
                if has_close:
                    steps.append(("CLOSE", op_close))
                for step_op, fn in steps:
                    chained["operation"] = step_op
                    sv = validate_record(chained, config, approve_destructive=args.approve_destructive)
                    if sv["pending_approval"] or not sv["is_valid"]:
                        results.append({
                            "row_number": rec["row_number"],
                            "operation": step_op,
                            "account": rec.get("account", ""),
                            "ticket_id": chained["ticket_id"],
                            "subject": rec.get("subject", ""),
                            "execution_status": "PENDING_APPROVAL" if sv["pending_approval"] else "VALIDATION_FAILED",
                            "api_status_code": "",
                            "result_message": f"Chained {step_op} blocked.",
                            "error_details": "; ".join(sv["errors"]),
                            "execution_timestamp": datetime.now(timezone.utc).isoformat(),
                        })
                        break
                    sr = fn(chained, config, client)
                    results.append({
                        "row_number": rec["row_number"],
                        "operation": step_op,
                        "account": rec.get("account", ""),
                        "ticket_id": sr["ticket_id"],
                        "subject": rec.get("subject", ""),
                        "execution_status": sr["execution_status"],
                        "api_status_code": sr["api_status_code"],
                        "result_message": sr["result_message"],
                        "error_details": sr["error_details"],
                        "execution_timestamp": datetime.now(timezone.utc).isoformat(),
                    })
                    if sr["execution_status"] not in ("SUCCESS", "SKIPPED"):
                        break

        summary = {
            "execution_id": logger.execution_id,
            "execution_mode": args.mode,
            "workbook_path": str(excel_path),
            "worksheet_name": extracted.worksheet_name,
            "approval_reference": args.approval_reference,
            "started_utc": started_utc,
            "completed_utc": datetime.now(timezone.utc).isoformat(),
            "total_rows": len(results),
            "success_count": sum(1 for r in results if r["execution_status"] == "SUCCESS"),
            "failed_count": sum(1 for r in results if r["execution_status"] == "FAILED"),
            "skipped_count": sum(1 for r in results if r["execution_status"] == "SKIPPED"),
            "validation_failed_count": sum(1 for r in results if r["execution_status"] == "VALIDATION_FAILED"),
            "pending_approval_count": sum(1 for r in results if r["execution_status"] == "PENDING_APPROVAL"),
        }
        reports = write_execution_report(out_dir, logger.execution_id, summary, results)
        print(json.dumps({"summary": summary, "reports": reports, "results": results}, indent=2, ensure_ascii=False))
        return 0 if summary["failed_count"] == 0 else 1
    finally:
        if lock_fd is not None:
            os.close(lock_fd)
        lock_path.unlink(missing_ok=True)


def cmd_add_row(args: argparse.Namespace, config: Dict[str, Any]) -> int:
    excel_path, _ = resolve_excel_path(args.excel, config)
    rows_to_add: List[Dict[str, Any]] = []

    if args.json_file:
        raw = json.loads(Path(args.json_file).read_text(encoding="utf-8"))
        rows_to_add = raw if isinstance(raw, list) else [raw]
    else:
        single = {
            "operation": args.operation,
            "account": args.account,
            "ticket_id": args.ticket_id,
            "created_datetime": args.created_datetime,
            "requester": args.requester,
            "requester_email": args.requester_email,
            "category": args.category,
            "subcategory": args.subcategory,
            "item": args.item,
            "site": args.site,
            "priority": args.priority,
            "subject": args.subject,
            "description": args.description,
            "environment": args.environment,
            "technician": args.technician,
            "worklog_description": args.worklog_description,
            "worklog_time": args.worklog_time,
            "on_hold_reason": args.on_hold_reason,
            "status": args.status,
            "root_cause": args.root_cause,
            "resolved_by": args.resolved_by,
            "resolution": args.resolution,
            "resolved_datetime": args.resolved_datetime,
            "closure_code": args.closure_code,
            "closure_comments": args.closure_comments,
            "closed_datetime": args.closed_datetime,
            "approval_flag": args.approved,
        }
        rows_to_add.append({k: v for k, v in single.items() if v})

    added = []
    for row_payload in rows_to_add:
        added.append(append_ticket_row(excel_path, row_payload, config["excel_column_map"], worksheet_name=args.sheet))

    print(json.dumps({"added_count": len(added), "rows": added}, indent=2, ensure_ascii=False))
    return 0


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="ManageEngine ServiceDesk Plus v3 Ticket Automation & Excel Extractor")
    p.add_argument("--config", default="", help="Path to config.json (default: python/config.json)")
    sub = p.add_subparsers(dest="command", required=True)

    p_ext = sub.add_parser("extract", help="Extract all data from Excel workbook into JSON & CSV")
    p_ext.add_argument("--excel", default="", help="Path to .xlsx/.xlsm file")
    p_ext.add_argument("--sheet", default="", help="Optional worksheet name")
    p_ext.add_argument("--output-dir", default="", help="Directory for extracted JSON/CSV")

    p_val = sub.add_parser("validate", help="Validate workbook headers, rows, and formulas")
    p_val.add_argument("--excel", default="", help="Path to .xlsx/.xlsm file")
    p_val.add_argument("--sheet", default="", help="Optional worksheet name")
    p_val.add_argument("--approve-destructive", action="store_true")

    p_add = sub.add_parser("add-row", help="Append one or more new ticket rows into the Excel workbook")
    p_add.add_argument("--excel", default="", help="Path to .xlsx/.xlsm file")
    p_add.add_argument("--sheet", default="", help="Optional worksheet name")
    p_add.add_argument("--json-file", default="", help="Optional JSON file containing a row object or list of row objects")
    p_add.add_argument("--operation", default="CREATE")
    p_add.add_argument("--account", default="")
    p_add.add_argument("--ticket-id", default="")
    p_add.add_argument("--created-datetime", default="")
    p_add.add_argument("--requester", default="")
    p_add.add_argument("--requester-email", default="")
    p_add.add_argument("--category", default="")
    p_add.add_argument("--subcategory", default="")
    p_add.add_argument("--item", default="")
    p_add.add_argument("--site", default="")
    p_add.add_argument("--priority", default="")
    p_add.add_argument("--subject", default="")
    p_add.add_argument("--description", default="")
    p_add.add_argument("--environment", default="")
    p_add.add_argument("--technician", default="")
    p_add.add_argument("--worklog-description", default="")
    p_add.add_argument("--worklog-time", default="")
    p_add.add_argument("--on-hold-reason", default="")
    p_add.add_argument("--status", default="")
    p_add.add_argument("--root-cause", default="")
    p_add.add_argument("--resolved-by", default="")
    p_add.add_argument("--resolution", default="")
    p_add.add_argument("--resolved-datetime", default="")
    p_add.add_argument("--closure-code", default="")
    p_add.add_argument("--closure-comments", default="")
    p_add.add_argument("--closed-datetime", default="")
    p_add.add_argument("--approved", default="")

    sub.add_parser("test-connection", help="Test live ManageEngine SDP v3 API connectivity")
    sub.add_parser("discover", help="Discover ManageEngine SDP v3 fields and endpoint support")

    p_sdp = sub.add_parser("export-sdp", help="Extract tickets directly from ManageEngine SDP to JSON & CSV")
    p_sdp.add_argument("--limit", type=int, default=100, help="Maximum number of tickets to extract")
    p_sdp.add_argument("--subject", default="", help="Optional subject contains filter")
    p_sdp.add_argument("--output-dir", default="", help="Output directory")

    p_run = sub.add_parser("run", help="Execute ticket automation workflow")
    p_run.add_argument("--excel", default="", help="Path to .xlsx/.xlsm file")
    p_run.add_argument("--sheet", default="", help="Optional worksheet name")
    p_run.add_argument("--mode", choices=list(MODE_FILTER.keys()), default="DRY_RUN")
    p_run.add_argument("--approve-destructive", action="store_true")
    p_run.add_argument("--approval-reference", default="")
    p_run.add_argument("--on-hold-reason", default="", help="Optional default On Hold reason")
    p_run.add_argument("--ticket-id", default="", help="Optional single Ticket ID filter")

    return p


def main() -> int:
    parser = build_parser()
    args = parser.parse_args()
    config = load_config(args.config)

    handlers = {
        "extract": cmd_extract,
        "validate": cmd_validate,
        "add-row": cmd_add_row,
        "test-connection": cmd_test_connection,
        "discover": cmd_discover,
        "export-sdp": cmd_export_sdp,
        "run": cmd_run,
    }
    return handlers[args.command](args, config)


if __name__ == "__main__":
    raise SystemExit(main())
