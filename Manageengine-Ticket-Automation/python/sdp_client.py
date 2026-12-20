#!/usr/bin/env python3
"""
Zero-dependency ManageEngine ServiceDesk Plus REST API v3 client.

- Uses Python standard library only (urllib, ssl, json, logging).
- Never hardcodes API tokens; reads SDP_API_TOKEN from environment.
- Redacts sensitive secrets from all logs.
- Properly handles SDP v3 status codes 2000 and 2001 (partial warning success).
- Retries only safe/idempotent requests on transient HTTP/network errors.
"""

from __future__ import annotations

import json
import os
import re
import ssl
import time
import urllib.error
import urllib.parse
import urllib.request
import uuid
from dataclasses import dataclass
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional


@dataclass
class ApiResponse:
    success: bool
    http_status_code: int
    sdp_status_code: Optional[int]
    message: str
    warnings: List[str]
    body: Optional[Dict[str, Any]]
    raw_content: str
    endpoint: str
    method: str
    duration_ms: int


class AuditLogger:
    LEVELS = {"DEBUG": 10, "INFO": 20, "WARN": 30, "ERROR": 40}

    def __init__(self, log_dir: str | Path, config: Dict[str, Any]) -> None:
        self.execution_id = str(uuid.uuid4())
        self.log_dir = Path(log_dir)
        self.log_dir.mkdir(parents=True, exist_ok=True)
        date_stamp = datetime.now(timezone.utc).strftime("%Y%m%d")
        self.log_file = self.log_dir / f"sdp-automation-{date_stamp}.jsonl"
        self.min_level = str(config.get("minimum_level", "INFO")).upper()
        self.write_console = bool(config.get("write_to_console", True))
        self.write_jsonl = bool(config.get("write_to_jsonl", True))
        self.retention_days = int(config.get("retention_days", 30))
        self.redact_fields = list(config.get("redact_fields", ["authtoken", "Authorization", "SDP_API_TOKEN", "Password", "Secret"]))
        self._cached_secrets: List[str] = []
        self._refresh_secrets()
        self._cleanup_old_logs()

    def _refresh_secrets(self) -> None:
        secrets = set()
        for name in ("SDP_API_TOKEN", "SDP_IIS_TRIGGER_KEY"):
            val = os.environ.get(name, "").strip()
            if len(val) >= 8:
                secrets.add(val)
        self._cached_secrets = list(secrets)

    def _cleanup_old_logs(self) -> None:
        if self.retention_days <= 0:
            return
        cutoff = datetime.now(timezone.utc) - timedelta(days=self.retention_days)
        for p in self.log_dir.glob("sdp-automation-*.jsonl"):
            try:
                mtime = datetime.fromtimestamp(p.stat().st_mtime, tz=timezone.utc)
                if mtime < cutoff:
                    p.unlink(missing_ok=True)
            except OSError:
                pass

    def sanitize(self, text: str) -> str:
        if not text:
            return text
        out = text
        for field_name in self.redact_fields:
            if not field_name:
                continue
            escaped = re.escape(field_name)
            out = re.sub(
                rf'(?i)({escaped}\s*[:=]\s*["\']?)([^"\'\s,&}}]+)',
                r"\1[REDACTED]",
                out,
            )
        for secret in self._cached_secrets:
            out = out.replace(secret, "[REDACTED_SECRET]")
        return out

    def log(
        self,
        level: str,
        message: str,
        *,
        row_number: Optional[int] = None,
        operation: str = "",
        ticket_id: str = "",
        api_endpoint: str = "",
        http_method: str = "",
        http_status_code: Optional[int] = None,
        execution_result: str = "",
        error_message: str = "",
        duration_ms: Optional[int] = None,
    ) -> None:
        lvl = level.upper()
        if self.LEVELS.get(lvl, 20) < self.LEVELS.get(self.min_level, 20):
            return

        entry = {
            "execution_id": self.execution_id,
            "timestamp_utc": datetime.now(timezone.utc).isoformat(),
            "level": lvl,
            "row_number": row_number,
            "operation": operation,
            "ticket_id": ticket_id,
            "api_endpoint": self.sanitize(api_endpoint),
            "http_method": http_method,
            "http_status_code": http_status_code,
            "execution_result": execution_result,
            "message": self.sanitize(message),
            "error_message": self.sanitize(error_message),
            "duration_ms": duration_ms,
        }

        if self.write_jsonl:
            with self.log_file.open("a", encoding="utf-8") as f:
                f.write(json.dumps(entry, ensure_ascii=False) + "\n")

        if self.write_console:
            short_id = self.execution_id[:8]
            line = f"[{entry['timestamp_utc']}] [{lvl}] [Exec:{short_id}] {entry['message']}"
            if error_message:
                line += f" | Error: {entry['error_message']}"
            print(line)


def evaluate_sdp_response(body: Optional[Dict[str, Any]], http_status: int) -> Dict[str, Any]:
    """Evaluates HTTP status and ManageEngine SDP v3 response_status block."""
    if http_status < 200 or http_status >= 300:
        detail = f"HTTP status {http_status} indicates failure."
        if isinstance(body, dict) and "response_status" in body:
            rs = body["response_status"]
            statuses = rs if isinstance(rs, list) else [rs]
            msgs = []
            for st in statuses:
                if not isinstance(st, dict):
                    continue
                for m in st.get("messages") or []:
                    if not isinstance(m, dict):
                        continue
                    code = m.get("status_code", "")
                    text = m.get("message", "")
                    fld = m.get("field", "")
                    if text:
                        suffix = f" (field: {fld})" if fld else ""
                        msgs.append(f"{code}: {text}{suffix}")
            if msgs:
                detail = f"HTTP {http_status} - {'; '.join(msgs)}"
        return {"is_success": False, "sdp_status_code": None, "message": detail, "warnings": []}

    if body is None:
        return {"is_success": False, "sdp_status_code": None, "message": "API returned an empty or non-JSON body.", "warnings": []}

    rs = body.get("response_status")
    if rs is None:
        return {"is_success": True, "sdp_status_code": 2000, "message": "HTTP 2xx without response_status wrapper.", "warnings": []}

    statuses = rs if isinstance(rs, list) else [rs]
    warnings: List[str] = []
    final_code = 2000

    for st in statuses:
        if not isinstance(st, dict):
            continue
        raw_code = st.get("status_code")
        try:
            code = int(raw_code) if raw_code is not None else 0
        except (ValueError, TypeError):
            code = 0
        status_word = str(st.get("status", "")).strip().lower()

        # ManageEngine SDP v3: 2000 = success, 2001 = success with partial warnings
        is_code_ok = code in (2000, 2001)
        is_word_ok = (not status_word) or (status_word == "success")

        msgs = []
        for m in st.get("messages") or []:
            if not isinstance(m, dict):
                continue
            m_code = m.get("status_code", "")
            m_text = m.get("message", "")
            m_field = m.get("field", "")
            suffix = f" (field: {m_field})" if m_field else ""
            if m_text:
                msgs.append(f"{m_code}: {m_text}{suffix}")

        if not (is_code_ok and is_word_ok):
            return {
                "is_success": False,
                "sdp_status_code": code,
                "message": "; ".join(msgs) if msgs else f"SDP API failed with status_code={code} status={status_word}",
                "warnings": warnings,
            }

        if code == 2001:
            final_code = 2001
            warnings.extend(msgs)

    return {
        "is_success": True,
        "sdp_status_code": final_code,
        "message": "Success (with SDP warnings)" if warnings else "Success",
        "warnings": warnings,
    }


class SdpApiClient:
    def __init__(self, config: Dict[str, Any], logger: AuditLogger, token: Optional[str] = None) -> None:
        self.config = config
        self.logger = logger
        self.env = config["environment"]
        self.http = config["http"]
        self.endpoints = config["endpoints"]
        self.base_url = self.env["instance_url"].rstrip("/")
        self._token = token

    def get_token(self) -> str:
        if self._token:
            return self._token
        env_var = self.env.get("auth_token_env_var", "SDP_API_TOKEN")
        val = os.environ.get(env_var, "").strip()
        if not val:
            raise RuntimeError(
                f"ManageEngine API token not found. Set environment variable '{env_var}' before running live operations."
            )
        self._token = val
        return val

    def _ssl_context(self) -> ssl.SSLContext:
        if self.env.get("allow_untrusted_ssl", False):
            ctx = ssl.create_default_context()
            ctx.check_hostname = False
            ctx.verify_mode = ssl.CERT_NONE
            return ctx
        return ssl.create_default_context()

    def request(
        self,
        method: str,
        endpoint_path: str,
        input_data: Optional[Dict[str, Any]] = None,
        *,
        idempotent: bool = False,
        row_number: Optional[int] = None,
        operation: str = "",
        ticket_id: str = "",
    ) -> ApiResponse:
        method = method.upper()
        url = f"{self.base_url}{endpoint_path}"
        headers = {
            "authtoken": self.get_token(),
            "Accept": self.env.get("accept_header", "application/vnd.manageengine.sdp.v3+json"),
        }

        body_bytes: Optional[bytes] = None
        if input_data is not None:
            json_payload = json.dumps(input_data, separators=(",", ":"), ensure_ascii=False)
            if method == "GET":
                sep = "&" if "?" in url else "?"
                url = f"{url}{sep}input_data={urllib.parse.quote(json_payload, safe='')}"
            else:
                headers["Content-Type"] = "application/x-www-form-urlencoded; charset=utf-8"
                body_bytes = f"input_data={urllib.parse.quote(json_payload, safe='')}".encode("utf-8")

        timeout_sec = int(self.http.get("timeout_seconds", 30))
        max_retries = int(self.http.get("max_retries", 3))
        base_delay = int(self.http.get("initial_retry_delay_sec", 2))
        retry_codes = set(self.http.get("retryable_status_codes", [429, 502, 503, 504]))

        can_retry = (method == "GET") or idempotent or bool(self.http.get("retry_non_idempotent", False))
        attempts_allowed = (max_retries + 1) if can_retry else 1

        start = time.monotonic()
        ssl_ctx = self._ssl_context()

        for attempt in range(1, attempts_allowed + 1):
            req = urllib.request.Request(url=url, data=body_bytes, headers=headers, method=method)
            try:
                with urllib.request.urlopen(req, timeout=timeout_sec, context=ssl_ctx) as resp:
                    status_code = resp.status
                    raw_content = resp.read().decode("utf-8", errors="replace")
                    resp_headers = dict(resp.headers.items())
            except urllib.error.HTTPError as exc:
                status_code = exc.code
                raw_content = exc.read().decode("utf-8", errors="replace") if exc.fp else ""
                resp_headers = dict(exc.headers.items()) if exc.headers else {}
            except (urllib.error.URLError, TimeoutError, OSError) as exc:
                err_msg = str(exc)
                if attempt < attempts_allowed:
                    delay = base_delay * (2 ** (attempt - 1))
                    self.logger.log(
                        "WARN",
                        f"Network error on {method} {endpoint_path}. Retrying in {delay}s (attempt {attempt}/{attempts_allowed}).",
                        row_number=row_number,
                        operation=operation,
                        ticket_id=ticket_id,
                        api_endpoint=endpoint_path,
                        http_method=method,
                        error_message=err_msg,
                    )
                    time.sleep(delay)
                    continue
                dur_ms = int((time.monotonic() - start) * 1000)
                self.logger.log(
                    "ERROR",
                    f"API transport failure on {method} {endpoint_path}.",
                    row_number=row_number,
                    operation=operation,
                    ticket_id=ticket_id,
                    api_endpoint=endpoint_path,
                    http_method=method,
                    http_status_code=0,
                    execution_result="FAILED",
                    error_message=err_msg,
                    duration_ms=dur_ms,
                )
                return ApiResponse(False, 0, None, err_msg, [], None, "", endpoint_path, method, dur_ms)

            if status_code in retry_codes and attempt < attempts_allowed:
                retry_after = 0
                for k, v in resp_headers.items():
                    if k.lower() == "retry-after":
                        try:
                            retry_after = int(v.strip())
                        except ValueError:
                            retry_after = 0
                        break
                delay = retry_after if retry_after > 0 else base_delay * (2 ** (attempt - 1))
                self.logger.log(
                    "WARN",
                    f"Transient HTTP {status_code} on {method} {endpoint_path}. Retrying in {delay}s (attempt {attempt}/{attempts_allowed}).",
                    row_number=row_number,
                    operation=operation,
                    ticket_id=ticket_id,
                    api_endpoint=endpoint_path,
                    http_method=method,
                    http_status_code=status_code,
                )
                time.sleep(delay)
                continue

            parsed_body = None
            if raw_content.strip():
                try:
                    parsed_body = json.loads(raw_content)
                except json.JSONDecodeError:
                    parsed_body = None

            dur_ms = int((time.monotonic() - start) * 1000)
            ev = evaluate_sdp_response(parsed_body, status_code)
            api_resp = ApiResponse(
                success=ev["is_success"],
                http_status_code=status_code,
                sdp_status_code=ev["sdp_status_code"],
                message=ev["message"],
                warnings=ev["warnings"],
                body=parsed_body,
                raw_content=raw_content,
                endpoint=endpoint_path,
                method=method,
                duration_ms=dur_ms,
            )

            log_level = "INFO" if api_resp.success else "ERROR"
            if api_resp.warnings:
                self.logger.log(
                    "WARN",
                    f"SDP returned status 2001 warnings on {method} {endpoint_path}: {'; '.join(api_resp.warnings)}",
                    row_number=row_number,
                    operation=operation,
                    ticket_id=ticket_id,
                    api_endpoint=endpoint_path,
                    http_method=method,
                    http_status_code=status_code,
                )
            self.logger.log(
                log_level,
                f"API {method} {endpoint_path} completed (HTTP {status_code}).",
                row_number=row_number,
                operation=operation,
                ticket_id=ticket_id,
                api_endpoint=endpoint_path,
                http_method=method,
                http_status_code=status_code,
                execution_result="SUCCESS" if api_resp.success else "FAILED",
                error_message="" if api_resp.success else api_resp.message,
                duration_ms=dur_ms,
            )
            return api_resp

        dur_ms = int((time.monotonic() - start) * 1000)
        return ApiResponse(False, 0, None, "Exhausted retries.", [], None, "", endpoint_path, method, dur_ms)

    def test_connection(self) -> Dict[str, Any]:
        resp = self.request(
            "GET",
            self.endpoints["requests"],
            {"list_info": {"row_count": 1, "start_index": 1}},
            idempotent=True,
            operation="TEST_CONNECTION",
        )
        return {
            "connected": resp.success,
            "instance_url": self.base_url,
            "http_status_code": resp.http_status_code,
            "sdp_status_code": resp.sdp_status_code,
            "duration_ms": resp.duration_ms,
            "message": resp.message,
        }

    def discover_environment(self) -> Dict[str, Any]:
        probe = self.request(
            "GET",
            self.endpoints["requests"],
            {"list_info": {"row_count": 1, "start_index": 1}},
            idempotent=True,
            operation="DISCOVERY",
        )
        sample_id = None
        sample_fields: List[str] = []
        if probe.success and isinstance(probe.body, dict):
            reqs = probe.body.get("requests") or []
            if reqs and isinstance(reqs[0], dict):
                sample_id = str(reqs[0].get("id", "")) or None
                sample_fields = sorted(reqs[0].keys())

        wl_status = "UNVERIFIED"
        res_status = "UNVERIFIED"
        if sample_id:
            wl = self.request("GET", self.endpoints["worklogs"].format(ticket_id=sample_id), idempotent=True, operation="DISCOVERY")
            wl_status = "SUPPORTED" if wl.http_status_code in (200, 204) else f"HTTP_{wl.http_status_code}"
            res = self.request("GET", self.endpoints["resolutions"].format(ticket_id=sample_id), idempotent=True, operation="DISCOVERY")
            res_status = "SUPPORTED" if res.http_status_code in (200, 204) else f"HTTP_{res.http_status_code}"

        return {
            "instance_url": self.base_url,
            "api_v3_reachable": probe.success,
            "api_v3_http_status": probe.http_status_code,
            "api_v3_sdp_status": probe.sdp_status_code,
            "sample_ticket_id": sample_id,
            "discovered_request_fields": sample_fields,
            "worklog_endpoint_status": wl_status,
            "resolution_endpoint_status": res_status,
            "pagination_supported": isinstance(probe.body, dict) and "list_info" in probe.body,
            "diagnostic_message": probe.message,
        }

    def resolve_technician_candidates(
        self,
        identifier: str,
        *,
        requester_value: str = "",
        requester_email: str = "",
        row_number: Optional[int] = None,
    ) -> List[Dict[str, str]]:
        """Resolves an employee ID / login / email / name into ordered SDP technician dicts."""
        trimmed = (identifier or "").strip()
        if not trimmed:
            return []

        if not hasattr(self, "_tech_cache"):
            self._tech_cache: Dict[str, List[Dict[str, str]]] = {}

        fallback_email = ""
        if re.match(r"^[^@\s]+@[^@\s]+\.[^@\s]+$", trimmed):
            fallback_email = trimmed
        elif requester_email and trimmed.lower() == (requester_value or "").strip().lower():
            fallback_email = requester_email.strip()

        cache_key = f"{trimmed.lower()}|{fallback_email.lower()}"
        if cache_key in self._tech_cache:
            return self._tech_cache[cache_key]

        def is_match(obj: Dict[str, Any]) -> bool:
            target = trimmed.lower()
            email_t = fallback_email.lower()
            for k in ("id", "name", "email_id", "employee_id", "login_name", "first_name", "last_name"):
                v = str(obj.get(k) or "").strip().lower()
                if v and (v == target or (email_t and k == "email_id" and v == email_t)):
                    return True
            return False

        matched: Optional[Dict[str, Any]] = None
        tech_ep = self.endpoints.get("technicians", "/api/v3/technicians")
        users_ep = self.endpoints.get("users", "/api/v3/users")

        # 1. Check /api/v3/users FIRST (avoids HTTP 403 when /api/v3/technicians requires admin permission)
        u_criteria = (
            {"field": "email_id", "condition": "is", "value": fallback_email}
            if fallback_email
            else {"field": "name", "condition": "contains", "value": trimmed}
        )
        u_resp = self.request(
            "GET",
            users_ep,
            {"list_info": {"row_count": 20, "start_index": 1, "search_criteria": u_criteria}},
            idempotent=True,
            row_number=row_number,
            operation="LOOKUP_USER_TECH",
        )
        if u_resp.success and isinstance(u_resp.body, dict):
            for u in u_resp.body.get("users") or []:
                if isinstance(u, dict) and is_match(u):
                    matched = u
                    break

        # 2. Targeted searches on /api/v3/technicians if /api/v3/users did not match
        tech_blocked = False
        if not matched:
            searches: List[Dict[str, str]] = []
            if fallback_email:
                searches.append({"field": "email_id", "condition": "is", "value": fallback_email})
            searches.extend([
                {"field": "employee_id", "condition": "is", "value": trimmed},
                {"field": "login_name", "condition": "is", "value": trimmed},
                {"field": "name", "condition": "is", "value": trimmed},
            ])

            for criteria in searches:
                resp = self.request(
                    "GET",
                    tech_ep,
                    {"list_info": {"row_count": 10, "start_index": 1, "search_criteria": criteria}},
                    idempotent=True,
                    row_number=row_number,
                    operation="LOOKUP_TECHNICIAN",
                )
                if resp.http_status_code in (401, 403, 404):
                    tech_blocked = True
                    break
                if resp.success and isinstance(resp.body, dict):
                    for t in resp.body.get("technicians") or []:
                        if isinstance(t, dict) and is_match(t):
                            matched = t
                            break
                if matched:
                    break

        # 3. Broad scan of first 100 technicians if endpoint is accessible
        if not matched and not tech_blocked:
            resp = self.request(
                "GET",
                tech_ep,
                {"list_info": {"row_count": 100, "start_index": 1}},
                idempotent=True,
                row_number=row_number,
                operation="LOOKUP_TECHNICIAN_LIST",
            )
            if resp.success and isinstance(resp.body, dict):
                for t in resp.body.get("technicians") or []:
                    if isinstance(t, dict) and is_match(t):
                        matched = t
                        break

        # 4. Fallback: inspect technician objects on recent /api/v3/requests
        if not matched:
            r_resp = self.request(
                "GET",
                self.endpoints["requests"],
                {"list_info": {"row_count": 50, "start_index": 1}},
                idempotent=True,
                row_number=row_number,
                operation="LOOKUP_TECH_FROM_REQUESTS",
            )
            if r_resp.success and isinstance(r_resp.body, dict):
                for rq in r_resp.body.get("requests") or []:
                    if isinstance(rq, dict) and isinstance(rq.get("technician"), dict) and is_match(rq["technician"]):
                        matched = rq["technician"]
                        break

        candidates: List[Dict[str, str]] = []
        if matched:
            m_id = str(matched.get("id") or "").strip()
            m_name = str(matched.get("name") or "").strip()
            m_email = str(matched.get("email_id") or "").strip()
            if m_id:
                candidates.append({"id": m_id})
            if m_name:
                candidates.append({"name": m_name})
            if m_email:
                candidates.append({"email_id": m_email})
        else:
            if fallback_email:
                candidates.append({"email_id": fallback_email})
            if not re.match(r"^[^@\s]+@[^@\s]+\.[^@\s]+$", trimmed):
                candidates.append({"name": trimmed})

        self._tech_cache[cache_key] = candidates or [{"name": trimmed}]
        return self._tech_cache[cache_key]

    @staticmethod
    def _compact_account_key(value: str) -> str:
        norm = re.sub(r"\band\b", "&", (value or "").strip(), flags=re.I)
        return re.sub(r"[^a-z0-9]+", "", norm.lower())

    def _get_account_directory(self, row_number: Optional[int] = None) -> List[Dict[str, str]]:
        if hasattr(self, "_account_directory"):
            return self._account_directory

        seen: set = set()
        accounts: List[Dict[str, str]] = []

        def add_acct(obj: Any) -> None:
            if not isinstance(obj, dict):
                return
            a_id = str(obj.get("id") or "").strip()
            a_name = str(obj.get("name") or "").strip()
            if not a_id and not a_name:
                return
            key = f"id:{a_id}" if a_id else f"name:{a_name.lower()}"
            if key not in seen:
                seen.add(key)
                accounts.append({"id": a_id, "name": a_name})

        acct_ep = self.endpoints.get("accounts", "/api/v3/accounts")
        resp = self.request(
            "GET",
            acct_ep,
            {"list_info": {"row_count": 100, "start_index": 1}},
            idempotent=True,
            row_number=row_number,
            operation="LOOKUP_ACCOUNTS",
        )
        if resp.success and isinstance(resp.body, dict):
            for a in resp.body.get("accounts") or []:
                add_acct(a)

        if not accounts:
            r_resp = self.request(
                "GET",
                self.endpoints["requests"],
                {"list_info": {"row_count": 100, "start_index": 1}},
                idempotent=True,
                row_number=row_number,
                operation="LOOKUP_ACCOUNTS_FROM_REQUESTS",
            )
            if r_resp.success and isinstance(r_resp.body, dict):
                for rq in r_resp.body.get("requests") or []:
                    if isinstance(rq, dict):
                        add_acct(rq.get("account"))

        self._account_directory = accounts
        return accounts

    def resolve_account_candidates(
        self,
        account_value: str,
        *,
        row_number: Optional[int] = None,
    ) -> Dict[str, Any]:
        """Resolves an Excel Account string against SDP accounts (exact, punctuation-insensitive, or unambiguous prefix)."""
        trimmed = re.sub(r"\s+", " ", (account_value or "").strip())
        if not hasattr(self, "_account_lookup_cache"):
            self._account_lookup_cache: Dict[str, Dict[str, Any]] = {}
        cache_key = trimmed.lower()
        if cache_key in self._account_lookup_cache:
            return self._account_lookup_cache[cache_key]

        directory = self._get_account_directory(row_number=row_number)
        available_names = sorted({a["name"] for a in directory if a.get("name")})

        matched: Optional[Dict[str, str]] = None
        target_lower = trimmed.lower()
        target_compact = self._compact_account_key(trimmed)

        for entry in directory:
            if (entry["id"] and entry["id"].lower() == target_lower) or (
                entry["name"] and entry["name"].lower() == target_lower
            ):
                matched = entry
                break

        if not matched and target_compact:
            hits = [a for a in directory if self._compact_account_key(a["name"]) == target_compact]
            if len(hits) == 1:
                matched = hits[0]

        if not matched and len(target_compact) >= 3:
            hits = []
            for a in directory:
                ck = self._compact_account_key(a["name"])
                if ck and (
                    ck.startswith(target_compact)
                    or target_compact.startswith(ck)
                    or target_compact in ck
                    or (len(ck) >= 3 and ck in target_compact)
                ):
                    hits.append(a)
            if len(hits) == 1:
                matched = hits[0]

        if not matched:
            acct_ep = self.endpoints.get("accounts", "/api/v3/accounts")
            terms: List[str] = []

            def add_term(t: str) -> None:
                clean = re.sub(r"\s+", " ", (t or "").strip())
                if len(clean) >= 2 and clean not in terms:
                    terms.append(clean)

            add_term(trimmed)
            for part in re.split(r"[\(\)\[\]\/]+", trimmed):
                add_term(part)
            for tok in re.split(r"[\s\(\)\[\]\/,-]+", trimmed):
                if len(tok) >= 3:
                    add_term(tok)

            for term in terms:
                s_resp = self.request(
                    "GET",
                    acct_ep,
                    {
                        "list_info": {
                            "row_count": 25,
                            "start_index": 1,
                            "search_criteria": {"field": "name", "condition": "contains", "value": term},
                        }
                    },
                    idempotent=True,
                    row_number=row_number,
                    operation="SEARCH_ACCOUNT",
                )
                if s_resp.http_status_code in (401, 403, 404):
                    break
                if s_resp.success and isinstance(s_resp.body, dict):
                    found = [
                        {"id": str(a.get("id") or "").strip(), "name": str(a.get("name") or "").strip()}
                        for a in (s_resp.body.get("accounts") or [])
                        if isinstance(a, dict) and (a.get("id") or a.get("name"))
                    ]
                    if len(found) == 1:
                        matched = found[0]
                        break
                    if len(found) > 1:
                        exact = [
                            a
                            for a in found
                            if self._compact_account_key(a["name"]) == target_compact
                            or (len(self._compact_account_key(a["name"])) >= 3 and self._compact_account_key(a["name"]) in target_compact)
                        ]
                        if len(exact) == 1:
                            matched = exact[0]
                            break
                        available_names = sorted(set(available_names) | {a["name"] for a in found if a["name"]})

        candidates: List[Dict[str, str]] = []
        matched_id = ""
        matched_name = ""
        if matched:
            matched_id = matched["id"]
            matched_name = matched["name"]
            if matched_id:
                candidates.append({"id": matched_id})
            if matched_name:
                candidates.append({"name": matched_name})
            self.logger.log(
                "INFO",
                f"Resolved Account '{trimmed}' -> id='{matched_id}' name='{matched_name}'",
                row_number=row_number,
                operation="LOOKUP_ACCOUNT",
            )

        res = {
            "matched": matched is not None,
            "matched_id": matched_id,
            "matched_name": matched_name,
            "candidates": candidates,
            "available_names": available_names,
        }
        self._account_lookup_cache[cache_key] = res
        return res


    def export_tickets(self, max_rows: int = 100, page_size: int = 50, search_criteria: Optional[Dict[str, Any]] = None) -> List[Dict[str, Any]]:
        """Extracts tickets from ManageEngine SDP v3 with pagination."""
        collected: List[Dict[str, Any]] = []
        start_index = 1
        while len(collected) < max_rows:
            batch_size = min(page_size, max_rows - len(collected))
            list_info: Dict[str, Any] = {"row_count": batch_size, "start_index": start_index}
            if search_criteria:
                list_info["search_criteria"] = search_criteria
            resp = self.request(
                "GET",
                self.endpoints["requests"],
                {"list_info": list_info},
                idempotent=True,
                operation="EXPORT_SDP_TICKETS",
            )
            if not resp.success or not isinstance(resp.body, dict):
                raise RuntimeError(f"Failed to export tickets from ManageEngine SDP: {resp.message}")
            batch = resp.body.get("requests") or []
            if not batch:
                break
            collected.extend(batch)
            has_more = bool((resp.body.get("list_info") or {}).get("has_more_rows", False))
            if not has_more:
                break
            start_index += len(batch)
        return collected
