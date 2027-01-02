#!/usr/bin/env python3
"""Hourly cron snapshotter: Forms API -> Playwright PDF -> SharePoint via m365."""

from __future__ import annotations

import argparse
import csv
import html
import json
import logging
import os
import shutil
import subprocess
import sys
import tempfile
import stat
from datetime import datetime
from pathlib import Path
from typing import Any

import requests
from playwright.sync_api import sync_playwright

# QBO ID codec constants
SECRET_MASK = 42719
WEIGHTED_MULTIPLIER = 7
WEIGHTED_OFFSET = 3
WEIGHTED_MODULO = 99

FORMS_2026 = {
    "key": "2026",
    "form_id": "3ldY-25hvUW4QYupAGZf1U5xmw6h3vpJrX1t2OAg0wFUOFg3Wk9MSVFINzhaQ1EzNVY5OE1PTkNOSi4u",
    "label": "2026 Tax Return",
    "tax_year": "2026",
    "prior_year": "2025",
    "next_year": "2027",
    "as_of_date": "12/31/26",
    "has_2025_fields": False,
    "has_ev_charger": True,
}

QUESTION_ID_MAP = {
    "rddfc13984b6b482fb9fa313f904d1580": "client_name",
    "r5632cb4474d54645b24bbb16a5dd73f2": "email",
    "r04c447fc0835485dae516a72f209dc48": "married",
    "rabe9bc0b74f7451ba2a4de88c849ddd7": "spouse_name",
    "rf09f192772094799bca6780cde3a983f": "signed_agreement",
    "r55c3206d22d44e468d1a44ede301b9b8": "signed_agreement",
    "rad9fc99e98b64fa09be04245093c7ca4": "taxpayer_terms",
    "rc8d77f0c3c0646ed9ffb4c90134da067": "taxpayer_terms",
    "r30a8a5ec2f964d98a74436ba11fda85e": "spouse_terms",
    "r76e60e1195344d3083aaa0f530a7cf75": "use_bank_dd",
    "r59b1bc0e12c445c9bedc615e69de59b4": "bank_changed",
    "r5130abc8b55c4597b7bfb888d02302e2": "bank_name",
    "rf5c3c1005f4548768e830b67f4965cf6": "account_type",
    "rc96869b1ad1448bbbcbffa858e307f89": "routing_num",
    "r5c6236889714497eaf24a86ab30b57d7": "account_num",
    "rbef376c9536e47398431453c6ef435ad": "contact_same",
    "r47441d423219405bb9541c46a446bcf0": "updated_contact_info",
    "rc8756d6eef3b43f49c468f6946769b9f": "first_year_client",
    "r95a813691ad14e489598cac8659770b1": "birthdates",
    "r13fe7d5700c2447cb2b9254858ea96ce": "dep_changes",
    "r9cda4d39c47843c380f0725c9cae9899": "updated_dep_info",
    "r01eece54e02e477d9a0d448541ca8ba4": "kiddie_tax",
    "r2dca12a392294063961022b27dec4839": "form_1095a",
    "rbf3d7159b890406487121d4b006691ad": "high_deductible",
    "r43ae78ed26664cc687d177cef3623374": "sit_diff_flag",
    "r6deec1dd55814665a154692ab769ecee": "updated_sit_diff_info",
    "rcd1283bc3375488ab47e6fea7f84e1e9": "new_car_flag",
    "r4c8ed305b64a4dbd8ddf38724bbed42d": "vin_number",
    "r14f33bcdd6734cd0be7fd918102f14f2": "home_buy_sell_refi",
    "rfd799499353745029d29bead49cf5f4b": "energy_improvements",
    "r41f40c25b65b4fe68ff39893437c1e8d": "ev_charger_2026",
    "r375a4e164d8843a7ba00b91a39ebf078": "rental_business_home",
    "r0a718356baa840898f933b40c4afeeaa": "non_employer_ira",
    "r01f2bb1c27234dfdb6e828d5b41ac925": "retirement_rollover",
    "r621c6ee68a414e5193786d758dfae24f": "roth_conversion",
    "r569295a2cc8d453188f92e50d23c713b": "sec_529_flag",
    "r77a4c5838e7d4457b2a83ae90ff7e3a8": "sec_529_details",
    "r217d73eb0ae646b1977dedbf09def722": "qcd_charity_ira",
    "r8f1c9fcdd21143fa948e889e672e614e": "est_tax_flag",
    "re7f5703ac2c241c5bc9b2128838b6902": "est_tax_details",
    "r897ab462ebe340d78d68f567213f585b": "income_diff_next_flag",
    "r14ccf072c2cd477d81f88754e759f2d5": "updated_next_income_info",
    "r84dfdaee7c6f428d82c8f2620478a12c": "estate_wealth_talk",
    "r7d89b919cf85421aa9934ea7aa9ef487": "future_charity_intent",
    "r92da72a1acca42f19b9958e710704fa1": "employer_benefit_talk",
    "r4d3f5aa0ea5146af962c2fb4e0a73db4": "overtime_tips",
    "r63cd88dc4ae64a69b5e9c95df003089f": "household_employees",
    "r285ecb738f4e4b82856375eda81cd322": "foreign_accounts",
    "r529dc66ce6ce48a0b0dbc010354ece79": "gifts_over_19k",
    "r2126f1864ac84b3da2d34b3126bd4e75": "irs_auth",
    "r865aa21795b746feaedb005a41aafb7f": "pres_fund_taxpayer",
    "rb83a5e37ebee46dd9e36c49229f1bc79": "pres_fund_spouse",
    "rb084a34f42314238bd47a0ac0d83c7d6": "final_package_pref",
    "rf7be74b15dec4daa9f93bb7b3b8190fc": "additional_comments",
    "r8317f2e8061f4b9e97fef60dc3ce2903": "customer_key",
}


def setup_logging(log_path: Path) -> logging.Logger:
    log_path.parent.mkdir(parents=True, exist_ok=True)
    fd = os.open(log_path, os.O_WRONLY | os.O_CREAT | os.O_APPEND, 0o600)
    os.close(fd)
    logger = logging.getLogger("taxqanda_cron")
    logger.setLevel(logging.DEBUG)
    logger.handlers.clear()

    fmt = logging.Formatter("%(asctime)s [%(levelname)s] %(message)s")
    fh = logging.FileHandler(log_path, encoding="utf-8")
    fh.setFormatter(fmt)
    sh = logging.StreamHandler(sys.stderr)
    sh.setFormatter(fmt)
    logger.addHandler(fh)
    logger.addHandler(sh)
    return logger


def require_env(name: str, logger: logging.Logger) -> str:
    val = os.environ.get(name, "").strip()
    if not val:
        logger.critical("Missing required environment variable: %s", name)
        raise SystemExit(1)
    return val


def decode_questionnaire_param(encoded_param: str | None) -> str | None:
    if not encoded_param or not isinstance(encoded_param, str):
        return None
    clean_param = encoded_param.strip().split("=")[-1]
    parts = clean_param.split("-")
    if len(parts) != 2:
        return None
    scrambled_str, checksum_str = parts[0], parts[1]
    try:
        scrambled_id = int(scrambled_str)
        provided_checksum = int(checksum_str)
        candidate_qbo_id = scrambled_id ^ SECRET_MASK
        expected_checksum = (
            (candidate_qbo_id * WEIGHTED_MULTIPLIER) + WEIGHTED_OFFSET
        ) % WEIGHTED_MODULO
        if provided_checksum == expected_checksum:
            return str(candidate_qbo_id)
        return None
    except (ValueError, TypeError):
        return None


def load_qbosp_map(csv_path: Path, logger: logging.Logger) -> dict[str, str]:
    if not csv_path.is_file():
        logger.critical("qbosp.csv not found: %s", csv_path)
        raise SystemExit(1)

    mapping: dict[str, str] = {}
    with csv_path.open("r", encoding="utf-8", errors="replace") as fh:
        reader = csv.reader(fh, delimiter=":")
        header = next(reader, None)
        if not header or header[0].strip() != "qbo_id":
            logger.critical("Unexpected qbosp.csv header in %s: %s", csv_path, header)
            raise SystemExit(1)

        for line_no, row in enumerate(reader, start=2):
            if not row:
                continue
            qbo_id = row[0].strip()
            if not qbo_id:
                continue
            raw_folder = row[2].strip() if len(row) > 2 else ""
            if len(row) > 5:
                pass
            if not raw_folder:
                continue
            clean_folder = raw_folder.removesuffix(" - SHARED").strip()
            if ".." in Path(clean_folder).parts:
                logger.error("Rejecting unsafe folder path for qbo_id=%s: %s", qbo_id, raw_folder)
                continue
            if qbo_id in mapping:
                logger.warning("Duplicate qbo_id=%s at line %d; overwriting prior mapping", qbo_id, line_no)
            mapping[qbo_id] = clean_folder

    logger.info("Loaded %d valid QBO -> SharePoint folder mappings from %s", len(mapping), csv_path)
    return mapping


def run_az_cmd(args: list[str], logger: logging.Logger) -> str:
    proc = subprocess.run(args, capture_output=True, text=True, check=False, timeout=15)
    if proc.returncode != 0 or not proc.stdout.strip():
        logger.critical("az command failed (%s): rc=%d stderr=%s", args, proc.returncode, proc.stderr.strip())
        raise SystemExit(1)
    return proc.stdout.strip()


def fetch_responses(logger: logging.Logger) -> list[dict[str, Any]]:
    tenant = run_az_cmd(["az", "account", "show", "--query", "tenantId", "-o", "tsv"], logger)
    token = run_az_cmd(
        [
            "az",
            "account",
            "get-access-token",
            "--resource",
            "https://forms.office.com",
            "--query",
            "accessToken",
            "--output",
            "tsv",
        ],
        logger,
    )
    user_id = run_az_cmd(["az", "ad", "signed-in-user", "show", "--query", "id", "-o", "tsv"], logger)

    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    form_id = FORMS_2026["form_id"]
    next_url: str | None = (
        f"https://forms.office.com/formapi/api/{tenant}/users/{user_id}"
        f"/light/forms('{form_id}')/responses?$expand=answers"
    )

    raw_responses: list[dict[str, Any]] = []
    page = 0
    while next_url:
        page += 1
        logger.debug("Fetching Forms responses page %d", page)
        rsp = requests.get(next_url, headers=headers, timeout=20)
        rsp.raise_for_status()
        payload = rsp.json()
        batch = payload.get("value", [])
        raw_responses.extend(batch)
        logger.debug("Page %d returned %d responses (total=%d)", page, len(batch), len(raw_responses))
        next_url = payload.get("@odata.nextLink")

    deduped: dict[str, dict[str, Any]] = {}
    for idx, resp in enumerate(raw_responses):
        record: dict[str, Any] = {"_id": idx}
        try:
            ans_list = json.loads(resp.get("answers", "[]"))
        except (ValueError, TypeError) as exc:
            logger.error("Malformed answers JSON for response #%d: %s", idx, exc)
            continue

        for ans in ans_list:
            qid = ans.get("questionId", "")
            val = (ans.get("answer1") or "").strip()
            key = QUESTION_ID_MAP.get(qid)
            if key and val and key not in record:
                record[key] = val

        if not record.get("client_name"):
            record["client_name"] = f"Respondent #{idx + 1}"

        raw_key = (record.get("customer_key") or "").strip()
        qbo_id = decode_questionnaire_param(raw_key)
        if not qbo_id:
            logger.error("Skipping response #%d (%s): invalid/missing customer_key=%r", idx, record["client_name"], raw_key)
            continue

        record["_qbo_id"] = qbo_id
        deduped[qbo_id] = record

    logger.info("Fetched %d raw responses; %d unique valid QBO IDs after decode/dedup", len(raw_responses), len(deduped))
    return list(deduped.values())


def build_inlined_html(record: dict[str, Any], css_text: str, js_text: str) -> str:
    boot_payload = {
        "formKey": FORMS_2026["key"],
        "formMeta": FORMS_2026,
        "availableForms": [{"key": FORMS_2026["key"], "label": FORMS_2026["label"]}],
        "respondents": [record],
        "initialIdx": 0,
        "notFoundKey": None,
        "embedMode": True,
        "generatedDate": datetime.now().strftime("%m/%d/%Y"),
    }
    boot_json = json.dumps(boot_payload).replace("</", "<\\/")
    safe_css = css_text.replace("</style", "<\\/style")
    safe_js = js_text.replace("</script", "<\\/script")

    return f"""<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <title>{html.escape(FORMS_2026['tax_year'])} Tax Q&amp;A One-Page Summary</title>
    <style>{safe_css}</style>
</head>
<body class="embed-mode">
    <header>
        <div class="header-left">
            <h2 id="header-title">{html.escape(FORMS_2026['tax_year'])} Tax Q&amp;A Summary</h2>
            <span id="header-meta" class="meta-tag" style="display:none;"></span>
            <div id="status-strip" class="status-strip" style="display:none;"></div>
        </div>
        <div id="controls-container" class="controls no-print" style="display:none;"></div>
    </header>
    <div id="highlights-banner" class="highlights-banner"></div>
    <div class="bento-grid">
        <div class="bento-col">
            <div class="card"><h3>1. Engagement &amp; Identity</h3><div id="group-engagement"></div></div>
            <div class="card card-grow"><h3>2. Family &amp; Dependents</h3><div id="group-family"></div></div>
        </div>
        <div class="bento-col">
            <div class="card card-grow"><h3>3. Income, Deductions &amp; Real Estate</h3><div id="group-tax-activity"></div></div>
        </div>
        <div class="bento-col">
            <div class="card"><h3>4. Est. Taxes &amp; Forward Planning</h3><div id="group-planning"></div></div>
            <div class="card card-grow"><h3>5. Banking &amp; Compliance</h3><div id="group-banking-compliance"></div></div>
        </div>
    </div>
    <script>window.TAX_QANDA_BOOT = {boot_json};</script>
    <script>{safe_js}</script>
</body>
</html>
"""


def upload_via_m365(site_url: str, sp_folder: str, pdf_path: Path, logger: logging.Logger) -> None:
    cmd = [
        "m365",
        "spo",
        "file",
        "add",
        "--webUrl",
        site_url,
        "--folder",
        sp_folder,
        "--path",
        str(pdf_path),
        "--fileName",
        "Tax_Questionnaire.pdf",
        "--overwrite",
        "-o",
        "json",
    ]
    logger.debug("Running m365 upload: %s", " ".join(cmd))
    proc = subprocess.run(cmd, capture_output=True, text=True, check=False, timeout=60)
    if proc.returncode != 0:
        raise RuntimeError(f"m365 spo file add failed (rc={proc.returncode}): {proc.stderr.strip()}")


def mark_questionnaire_returned(drafts_dir: Path, qbo_id: str, logger: logging.Logger) -> None:
    for path in drafts_dir.glob(f"{qbo_id}_*.json"):
        mode = path.stat().st_mode
        write_bits = stat.S_IWUSR | stat.S_IWGRP
        was_locked = not bool(mode & write_bits)
        try:
            if was_locked:
                os.chmod(path, mode | write_bits)
            data = json.loads(path.read_text(encoding="utf-8"))
            data["questionnaire_status"] = "returned"
            path.write_text(json.dumps(data, indent=2), encoding="utf-8")
        except Exception as exc:
            logger.warning("Draft update failed for %s: %s", path, exc)
        finally:
            if was_locked:
                os.chmod(path, path.stat().st_mode & ~write_bits)


def main() -> None:
    parser = argparse.ArgumentParser(description="Cron job to render and upload Tax_Questionnaire.pdf")
    parser.add_argument("--log-file", type=Path, default=Path("/tmp/taxform.log"))
    parser.add_argument(
        "--dry-run",
        nargs="?",
        const="/tmp",
        default=None,
        type=Path,
        metavar="DIR",
        help="Render PDFs without uploading via m365; save and log inspection details to DIR (default: /tmp)",
    )
    args = parser.parse_args()

    logger = setup_logging(args.log_file)
    dry_run = args.dry_run is not None
    dry_run_dir: Path | None = args.dry_run
    logger.info("Starting taxqanda cron run (dry_run=%s, dry_run_dir=%s)", dry_run, dry_run_dir)

    doc_root = Path(require_env("DOCUMENT_ROOT", logger))
    drafts_dir = doc_root / ("sandbox-engagements" if os.environ.get("PIPELINE_SANDBOX") else "engagements")
    sp_mount_root = Path(require_env("SP_MOUNT_ROOT", logger))
    sp_site_url = require_env("SP_SITE_URL", logger)

    if not dry_run and shutil.which("m365") is None:
        logger.critical("m365 CLI not found in PATH")
        raise SystemExit(1)

    if dry_run_dir is not None:
        dry_run_dir.mkdir(parents=True, exist_ok=True)
        if dry_run_dir.resolve() != Path("/tmp").resolve():
            os.chmod(dry_run_dir, 0o700)

    css_path = doc_root / "css" / "taxqanda.css"
    js_path = doc_root / "js" / "taxqanda.js"
    qbosp_path = doc_root / "etc" / "qbosp.csv"

    for asset in (css_path, js_path):
        if not asset.is_file():
            logger.critical("Required asset missing: %s", asset)
            raise SystemExit(1)

    css_text = css_path.read_text(encoding="utf-8")
    js_text = js_path.read_text(encoding="utf-8")
    qbo_map = load_qbosp_map(qbosp_path, logger)

    try:
        records = fetch_responses(logger)
    except Exception as exc:
        logger.critical("Failed fetching Forms responses: %s", exc)
        raise SystemExit(1)

    uploaded = 0
    dry_run_rendered = 0
    skipped = 0
    errors = 0

    with tempfile.TemporaryDirectory(prefix="taxqanda_") as tmp_dir_str:
        tmp_dir = Path(tmp_dir_str)
        os.chmod(tmp_dir, 0o700)

        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)
            try:
                page = browser.new_page()
                for rec in records:
                    qbo_id = rec["_qbo_id"]
                    client_name = rec["client_name"]
                    clean_folder = qbo_map.get(qbo_id)
                    if not clean_folder:
                        logger.error("QBO ID %s (%s) not found in qbosp.csv or has empty folder", qbo_id, client_name)
                        errors += 1
                        continue

                    mount_pdf = sp_mount_root / clean_folder / "2026" / "BU Detail" / "Tax_Questionnaire.pdf"
                    logger.debug("Checking existence on rclone mount: %s", mount_pdf)
                    if mount_pdf.is_file():
                        logger.info("Skipping QBO ID %s (%s): already exists at %s", qbo_id, client_name, mount_pdf)
                        skipped += 1
                        continue

                    html_path = tmp_dir / f"{qbo_id}.html"
                    pdf_path = tmp_dir / f"{qbo_id}.pdf"
                    try:
                        html_doc = build_inlined_html(rec, css_text, js_text)
                        fd = os.open(html_path, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
                        with os.fdopen(fd, "w", encoding="utf-8") as hf:
                            hf.write(html_doc)

                        page.goto(html_path.as_uri(), wait_until="domcontentloaded", timeout=30000)
                        page.wait_for_selector(
                            "#group-engagement .item-row, #group-engagement .empty-placeholder",
                            timeout=15000,
                        )
                        page.pdf(
                            path=str(pdf_path),
                            format="Letter",
                            landscape=True,
                            print_background=True,
                            margin={"top": "0.2in", "right": "0.2in", "bottom": "0.2in", "left": "0.2in"},
                        )
                        os.chmod(pdf_path, 0o600)

                        sp_folder = f"Shared Documents/{clean_folder}/2026/BU Detail"
                        if dry_run and dry_run_dir is not None:
                            out_pdf = dry_run_dir / f"{qbo_id}_Tax_Questionnaire.pdf"
                            out_fd = os.open(out_pdf, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
                            os.close(out_fd)
                            shutil.copyfile(pdf_path, out_pdf)
                            os.chmod(out_pdf, 0o600)
                            logger.info(
                                "[DRY-RUN] Rendered QBO ID %s (%s) -> %s (would upload to %s)",
                                qbo_id,
                                client_name,
                                out_pdf,
                                sp_folder,
                            )
                            logger.info("[INSPECT] %s (%d bytes)", out_pdf, out_pdf.stat().st_size)
                            dry_run_rendered += 1
                        else:
                            upload_via_m365(sp_site_url, sp_folder, pdf_path, logger)
                            logger.info(
                                "Uploaded Tax_Questionnaire.pdf for QBO ID %s (%s) -> %s",
                                qbo_id,
                                client_name,
                                sp_folder,
                            )
                            uploaded += 1
                            mark_questionnaire_returned(drafts_dir, qbo_id, logger)
                    except Exception as exc:
                        logger.error("Failed QBO ID %s (%s): %s", qbo_id, client_name, exc)
                        errors += 1
                    finally:
                        for artifact in (html_path, pdf_path):
                            if artifact.exists():
                                artifact.unlink()
            finally:
                browser.close()

    logger.info(
        "Cron finished: uploaded=%d dry_run_rendered=%d skipped=%d errors=%d",
        uploaded,
        dry_run_rendered,
        skipped,
        errors,
    )
    if errors > 0:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
