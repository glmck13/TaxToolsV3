#!/usr/bin/env python3
"""
Power Automate SharePoint File Upload Webhook Endpoint.
Method:   GET (firewalled / unauthenticated, fail-fast, NPH-style headers)

Requires REQUEST_METHOD == "GET" and both `sp_folder` and 4-digit `year` in
QUERY_STRING, requires an existing SQLite DB file, resolves `sp_folder` via
qbosp.csv, verifies a signed engagement, and sets `pa_event_pending = 1` in
`client_workflow` unless locked in `Filed_Archived`. Emits raw HTTP/1.1 headers
with Content-Length.
"""

import json
import os
import sys
from typing import Any, Dict

from uber_core import (
    connect_db,
    get_cgi_query_params,
    get_db_path,
    get_engaged_client,
    resolve_qbo_id_by_sp_folder,
    utc_now_iso,
)

_STATUS_TEXT = {
    200: "200 OK",
    202: "202 Accepted",
    400: "400 Bad Request",
    404: "404 Not Found",
    405: "405 Method Not Allowed",
    500: "500 Internal Server Error",
}


def _send_json(payload: Dict[str, Any], status_code: int = 200) -> None:
    status_line = _STATUS_TEXT.get(status_code, f"{status_code} OK")
    body = json.dumps(payload, ensure_ascii=False)
    byte_length = len(body.encode("utf-8"))

    sys.stdout.write(f"HTTP/1.1 {status_line}\r\n")
    sys.stdout.write("Content-Type: application/json; charset=utf-8\r\n")
    sys.stdout.write(f"Content-Length: {byte_length}\r\n")
    sys.stdout.write("Cache-Control: no-store\r\n")
    sys.stdout.write("\r\n")
    sys.stdout.write(body)
    sys.stdout.flush()


def _send_error(message: str, status_code: int = 400) -> None:
    _send_json({"ok": False, "error": message}, status_code=status_code)


def _send_ignored(qbo_id: str, tax_year: str, reason: str) -> None:
    _send_json(
        {
            "ok": True,
            "qbo_id": qbo_id,
            "tax_year": tax_year,
            "pa_event_pending": False,
            "ignored_reason": reason,
        },
        status_code=200,
    )


def main() -> None:
    method = os.environ["REQUEST_METHOD"].strip().upper()
    if method != "GET":
        _send_error(f"Method '{method}' not allowed. Expected GET.", status_code=405)
        return

    params = get_cgi_query_params()
    if "sp_folder" not in params:
        _send_error("Missing required 'sp_folder' query parameter.", status_code=400)
        return

    raw_folder = params["sp_folder"].strip()
    if not raw_folder:
        _send_error("Empty 'sp_folder' query parameter.", status_code=400)
        return

    if "year" not in params:
        _send_error("Missing required 'year' query parameter.", status_code=400)
        return

    tax_year = params["year"].strip()
    if not tax_year.isdigit() or len(tax_year) != 4:
        _send_error("Invalid 'year' query parameter. Expected a 4-digit year.", status_code=400)
        return

    db_path = get_db_path()
    if not db_path.is_file():
        _send_error(f"Database file not found at '{db_path}'.", status_code=500)
        return

    map_entry = resolve_qbo_id_by_sp_folder(raw_folder)
    if not map_entry:
        _send_error(
            f"No QBO customer mapping found in qbosp.csv for SharePoint folder '{raw_folder}'.",
            status_code=404,
        )
        return

    qbo_id = map_entry["qbo_id"]
    now_iso = utc_now_iso()

    conn = connect_db(db_path)
    try:
        with conn:
            engaged = get_engaged_client(conn, qbo_id, tax_year)
            if not engaged:
                _send_ignored(
                    qbo_id,
                    tax_year,
                    "Client does not have an imported signed engagement for this tax year.",
                )
                return

            row = conn.execute(
                "SELECT lifecycle_stage FROM client_workflow WHERE qbo_id = ? AND tax_year = ?",
                (qbo_id, tax_year),
            ).fetchone()
            if not row:
                raise RuntimeError(
                    f"Data integrity violation: engaged_client ({qbo_id}, {tax_year}) is missing its client_workflow row."
                )

            if row["lifecycle_stage"] == "Filed_Archived":
                _send_ignored(
                    qbo_id,
                    tax_year,
                    "Client return is locked in Filed_Archived state.",
                )
                return

            conn.execute(
                """
                UPDATE client_workflow
                SET pa_event_pending = 1,
                    pa_last_event_at = ?,
                    updated_at = ?
                WHERE qbo_id = ? AND tax_year = ?
                """,
                (now_iso, now_iso, qbo_id, tax_year),
            )
    finally:
        conn.close()

    _send_json(
        {
            "ok": True,
            "qbo_id": qbo_id,
            "client_name": engaged["client_name"],
            "tax_year": tax_year,
            "pa_event_pending": True,
        },
        status_code=202,
    )


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        _send_error(f"Unhandled server error: {exc}", status_code=500)
