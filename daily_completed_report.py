#!/usr/bin/env python3
"""
Daily Completed Records Report
=============================

Fetches completed records from all SRMC BOT Completed lists in SharePoint,
filtered by today's date (or a given date), and sends an email summary.

Usage:
    python daily_completed_report.py              # Get ALL records
    python daily_completed_report.py 2026-03-04    # Get records for given date (YYYY-MM-DD)

Environment:
    Requires .env with SharePoint credentials.
    Completed lists are discovered dynamically via list_srmc_bot_completed_lists().
"""

import logging
import os
import sys
from datetime import datetime
from html import escape
from typing import Any, Dict, List, Optional

from dotenv import load_dotenv

from config.config import get_config
from sharepoint_utils import SharePointClient
from archive_list_utils import list_srmc_bot_completed_lists
from mailer import get_email_recipients, send_email_smtp

# Load .env from project root
_project_root = os.path.dirname(os.path.abspath(__file__))
_env_path = os.path.join(_project_root, ".env")
if os.path.exists(_env_path):
    load_dotenv(_env_path)

logger = logging.getLogger(__name__)


def _parse_date_from_value(value: Any) -> Optional[datetime]:
    """Parse datetime from SharePoint field (ISO string or similar)."""
    if not value:
        return None
    if isinstance(value, datetime):
        return value
    try:
        s = str(value).strip()
        if not s:
            return None
        # Handle ISO format: 2026-03-04T10:30:00Z or 2026-03-04T10:30:00
        if "T" in s:
            s = s.split("T")[0]
        return datetime.strptime(s[:10], "%Y-%m-%d")
    except (ValueError, TypeError):
        return None


def get_completed_records(
    client: SharePointClient,
    list_id: str,
    target_date: Optional[datetime] = None,
) -> List[Dict[str, Any]]:
    """
    Get completed records from the SharePoint list.

    Args:
        client: SharePointClient instance
        list_id: SharePoint completed list ID
        target_date: If provided, filter by createdat/updatedat on this date.
                     If None, return ALL records.

    Returns:
        List of record dicts with fileid, filename, createdat, updatedat, etc.
    """
    all_items = client.get_all_list_items(list_id)

    def _extract_record(fields: Dict[str, Any]) -> Dict[str, Any]:
        return {
            "fileid": fields.get("fileid", ""),
            "filename": fields.get("filename", ""),
            "outputfilename": fields.get("outputfilename", ""),
            "processingstatus": fields.get("processingstatus", ""),
            "approvedstatus": fields.get("approvedstatus", ""),
            "createdat": fields.get("createdat", ""),
            "updatedat": fields.get("updatedat", ""),
            "inputfolderpath": fields.get("inputfolderpath", ""),
            "outputfolderpath": fields.get("outputfolderpath", ""),
            "errormessage": fields.get("errormessage", ""),
        }

    if target_date is None:
        filtered = []
        for item in all_items:
            fields = item.get("fields", {})
            filtered.append(_extract_record(fields))
        filtered.sort(key=lambda x: x.get("createdat", "") or x.get("updatedat", ""), reverse=True)
        logger.info(f"Found {len(filtered)} completed records (all)")
        return filtered

    # Filter by date
    target_str = target_date.strftime("%Y-%m-%d")
    filtered: List[Dict[str, Any]] = []
    for item in all_items:
        fields = item.get("fields", {})
        created_at = _parse_date_from_value(fields.get("createdat"))
        updated_at = _parse_date_from_value(fields.get("updatedat"))

        created_ok = created_at and created_at.strftime("%Y-%m-%d") == target_str
        updated_ok = updated_at and updated_at.strftime("%Y-%m-%d") == target_str

        if created_ok or updated_ok:
            filtered.append(_extract_record(fields))

    filtered.sort(key=lambda x: x.get("createdat", "") or x.get("updatedat", ""), reverse=True)
    logger.info(f"Found {len(filtered)} completed records for {target_str}")
    return filtered


def send_daily_completed_email(
    records: List[Dict[str, Any]],
    target_date: Optional[datetime] = None,
) -> bool:
    """
    Send an email with the completed records summary via SMTP (same as mailer module).

    Args:
        records: List of record dicts from get_completed_records
        target_date: The report date, or None for "all records" report

    Returns:
        True if email sent successfully, False otherwise
    """
    report_date_str = target_date.strftime("%Y-%m-%d") if target_date else "All"
    count = len(records)

    # Build HTML table rows
    rows_html = ""
    for r in records:
        filename = escape(str(r.get("filename", "-")))
        output = escape(str(r.get("outputfilename", "-")))
        status = escape(str(r.get("processingstatus", "-")))
        created = escape(str(r.get("createdat", "-"))[:19]) if r.get("createdat") else "-"
        input_path = escape(str(r.get("inputfolderpath", "-"))) if r.get("inputfolderpath") else "-"
        output_path = escape(str(r.get("outputfolderpath", "-"))) if r.get("outputfolderpath") else "-"
        error_msg = escape(str(r.get("errormessage", "-"))) if r.get("errormessage") else "-"
        error_cell_style = " style='color:#c0392b;'" if error_msg != "-" else ""
        rows_html += (
            f"<tr><td>{filename}</td><td>{output}</td><td>{status}</td>"
            f"<td>{input_path}</td><td>{output_path}</td>"
            f"<td{error_cell_style}>{error_msg}</td><td>{created}</td></tr>"
        )

    if not rows_html:
        rows_html = "<tr><td colspan='7'>No records found</td></tr>"

    body = f"""<html>
<body style='font-family:Segoe UI, Arial, sans-serif; font-size:13px; color:#222; margin:16px;'>
  <h2 style='color:#1a5276; margin-bottom:8px;'>Completed Records Report</h2>
  <p style='margin-bottom:12px;'>
    <b>Date:</b> {report_date_str}<br>
    <b>Total Records:</b> {count}
  </p>
  <table cellpadding='8' cellspacing='0' style='border-collapse:collapse; border:1px solid #ddd; width:100%;'>
    <thead>
      <tr style='background:#1a5276; color:white;'>
        <th style='text-align:left;'>Filename</th>
        <th style='text-align:left;'>Output Filename</th>
        <th style='text-align:left;'>Status</th>
        <th style='text-align:left;'>Input Folder</th>
        <th style='text-align:left;'>Output Folder</th>
        <th style='text-align:left;'>Error Message</th>
        <th style='text-align:left;'>Created At</th>
      </tr>
    </thead>
    <tbody>
      {rows_html}
    </tbody>
  </table>
  <p style='margin-top:16px; font-size:11px; color:#666;'>
    SRMC Hospital Bot - Daily Report
  </p>
</body>
</html>"""

    recipients = get_email_recipients(category="developers")
    subject = f"SRMC Hospital Bot - Completed Records - {report_date_str} ({count} records)"
    sent = send_email_smtp(recipients, subject, body)
    if sent:
        logger.info("Completed report email sent for %s", report_date_str)
    return sent


def run_report(target_date: Optional[datetime] = None) -> bool:
    """
    Main entry: discover all SRMC BOT Completed lists, fetch records
    from each, aggregate, and send email.

    Args:
        target_date: If provided, filter by this date. If None, get ALL records.

    Returns:
        True if email sent successfully, False otherwise
    """
    try:
        cfg = get_config()
        sp_config = cfg["sharepoint"]

        client = SharePointClient(
            tenant_id=sp_config.tenant_id,
            client_id=sp_config.client_id,
            client_secret=sp_config.client_secret,
            site_id=sp_config.site_id,
            list_id=sp_config.list_id,
            completed_list_id="",
        )

        completed_lists = list_srmc_bot_completed_lists(client=client)
        if not completed_lists:
            logger.warning("No SRMC BOT Completed lists found in SharePoint")
            return send_daily_completed_email([], target_date)

        all_records: List[Dict[str, Any]] = []
        for entry in completed_lists:
            lid = entry["list_id"]
            lname = entry.get("list_name", "")
            recs = get_completed_records(client, lid, target_date)
            logger.info("List '%s': %d records", lname, len(recs))
            all_records.extend(recs)

        all_records.sort(
            key=lambda x: x.get("createdat", "") or x.get("updatedat", ""),
            reverse=True,
        )
        logger.info("Total aggregated records across %d list(s): %d", len(completed_lists), len(all_records))

        return send_daily_completed_email(all_records, target_date)

    except Exception as e:
        logger.exception(f"Error running daily completed report: {e}")
        return False


if __name__ == "__main__":
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
    )

    target = None
    if len(sys.argv) > 1:
        try:
            target = datetime.strptime(sys.argv[1], "%Y-%m-%d")
        except ValueError:
            logger.error("Invalid date format. Use YYYY-MM-DD")
            sys.exit(1)

    success = run_report(target_date=target)
    sys.exit(0 if success else 1)
