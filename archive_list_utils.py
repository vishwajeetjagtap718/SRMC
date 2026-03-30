#!/usr/bin/env python3
"""
Utilities for creating the SharePoint archive list.
Used when moving records from the main list to keep it under the 5K threshold.
Creates a new list with the same column structure as the main list.

Structure reference: bkup/test_create_list_structure.py REQUIRED_COLUMNS
(Same columns: File ID, Filename, Base 64 GUID, Approved Status, Processing Status,
XML, Output File Name, Created At, Updated At, Retry Count. Title comes from genericList template.)
"""

import json
import logging
import os
from datetime import datetime
from typing import Dict, Any, List, Optional

import requests

from sharepoint_utils import SharePointClient
from config.config import get_config

logger = logging.getLogger(__name__)

# Column schema - must match columns used by save_record_to_completed_list (excludes Title)
ARCHIVE_LIST_COLUMNS = [
    {"internal_name": "fileid", "display_name": "File ID", "type": "text"},
    {"internal_name": "filename", "display_name": "Filename", "type": "text"},
    {"internal_name": "base64guid", "display_name": "Base 64 GUID", "type": "text"},
    {"internal_name": "approvedstatus", "display_name": "Approved Status", "type": "text"},
    {"internal_name": "processingstatus", "display_name": "Processing Status", "type": "text"},
    {"internal_name": "xml", "display_name": "XML", "type": "note"},
    {"internal_name": "outputfilename", "display_name": "Output File Name", "type": "text"},
    {"internal_name": "createdat", "display_name": "Created At", "type": "datetime"},
    {"internal_name": "updatedat", "display_name": "Updated At", "type": "datetime"},
    {"internal_name": "retrycount", "display_name": "Retry Count", "type": "number"},
    {"internal_name": "inputfolderpath", "display_name": "Input Folder Path", "type": "text"},
    {"internal_name": "outputfolderpath", "display_name": "Output Folder Path", "type": "text"},
    {"internal_name": "errormessage", "display_name": "Error Message", "type": "text"},
]

# JSON file path for archive list registry (same directory as this module)
_SHAREPOINT_LIST_JSON_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "sharepoint_list.json")


def _load_sharepoint_list_json() -> Dict[str, Any]:
    """Load sharepoint_list.json. Returns default structure if file missing or invalid."""
    default = {"archive_lists": []}
    try:
        if os.path.exists(_SHAREPOINT_LIST_JSON_PATH):
            with open(_SHAREPOINT_LIST_JSON_PATH, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data.get("archive_lists"), list):
                    return data
    except (json.JSONDecodeError, OSError) as e:
        logger.warning("Could not load sharepoint_list.json: %s. Using default.", e)
    return default


def _save_sharepoint_list_json(data: Dict[str, Any]) -> bool:
    """Save data to sharepoint_list.json. Returns True on success."""
    try:
        with open(_SHAREPOINT_LIST_JSON_PATH, "w", encoding="utf-8") as f:
            json.dump(data, f, indent=2, ensure_ascii=False)
        return True
    except OSError as e:
        logger.error("Could not save sharepoint_list.json: %s", e)
        return False


def add_archive_to_registry(list_id: str, list_name: str) -> bool:
    """Append a created archive list to sharepoint_list.json."""
    data = _load_sharepoint_list_json()
    entry = {
        "list_id": list_id,
        "list_name": list_name,
        "created_at": datetime.now().isoformat(),
    }
    data.setdefault("archive_lists", []).append(entry)
    return _save_sharepoint_list_json(data)


def get_archive_lists_from_registry() -> List[Dict[str, str]]:
    """Return list of archive entries from sharepoint_list.json."""
    data = _load_sharepoint_list_json()
    return data.get("archive_lists", [])


def _get_existing_column_names(client: SharePointClient, list_id: str) -> set:
    """Fetch existing column names for a list. Returns set of internal names (lowercase)."""
    try:
        url = f"{client.graph_endpoint}/sites/{client.site_id}/lists/{list_id}/columns"
        resp = requests.get(url, headers=client._headers(), timeout=60)
        if resp.status_code != 200:
            return set()
        items = resp.json().get("value", [])
        return {c.get("name", "").lower() for c in items if c.get("name")}
    except Exception as e:
        logger.warning("Could not fetch columns for list %s: %s", list_id, e)
        return set()


def _ensure_list_has_archive_columns(client: SharePointClient, list_id: str) -> None:
    """Ensure list has all ARCHIVE_LIST_COLUMNS. Adds any missing columns (e.g. for older lists)."""
    existing = _get_existing_column_names(client, list_id)
    site_id = client.site_id
    for col in ARCHIVE_LIST_COLUMNS:
        name = col.get("internal_name", "").lower()
        if name and name not in existing:
            if _create_column(client, site_id, list_id, col):
                existing.add(name)


def _create_column(
    client: SharePointClient,
    site_id: str,
    list_id: str,
    col: Dict[str, Any],
) -> bool:
    """Create a single column in the list."""
    headers = client._headers()
    headers["Content-Type"] = "application/json"
    url = f"{client.graph_endpoint}/sites/{site_id}/lists/{list_id}/columns"

    payload = {
        "name": col["internal_name"],
        "displayName": col.get("display_name", col["internal_name"]),
    }

    col_type = col["type"]
    if col_type == "text":
        payload["text"] = {"allowMultipleLines": False, "maxLength": 255}
        payload["indexed"] = True
    elif col_type == "number":
        payload["number"] = {}
        payload["indexed"] = True
    elif col_type == "note":
        payload["text"] = {"allowMultipleLines": True, "maxLength": 10000}
        payload["indexed"] = False
    elif col_type == "datetime":
        payload["dateTime"] = {"format": "dateTime"}
        payload["indexed"] = True
    else:
        payload["text"] = {"allowMultipleLines": False, "maxLength": 255}
        payload["indexed"] = True

    try:
        resp = requests.post(url, headers=headers, json=payload, timeout=60)
        if resp.status_code in (200, 201):
            logger.info("Created column: %s", col["internal_name"])
            return True
        logger.warning("Failed to create column %s: HTTP %s %s", col["internal_name"], resp.status_code, resp.text)
        return False
    except Exception as e:
        logger.error("Error creating column %s: %s", col["internal_name"], e)
        return False


def _ensure_list_has_archive_columns(client: SharePointClient, list_id: str) -> None:
    """
    Ensure the list has all ARCHIVE_LIST_COLUMNS. Adds any missing columns.
    Fixes older lists created before inputfolderpath, outputfolderpath, errormessage were added.
    """
    site_id = client.site_id
    url = f"{client.graph_endpoint}/sites/{site_id}/lists/{list_id}/columns"
    try:
        resp = requests.get(url, headers=client._headers(), timeout=60)
        if resp.status_code != 200:
            logger.warning("Could not fetch columns for list %s: HTTP %s", list_id, resp.status_code)
            return
        existing = {c.get("name", "").lower() for c in resp.json().get("value", [])}
        for col in ARCHIVE_LIST_COLUMNS:
            if col["internal_name"].lower() not in existing:
                logger.info("Adding missing column %s to list %s", col["internal_name"], list_id)
                _create_column(client, site_id, list_id, col)
    except Exception as e:
        logger.warning("Error ensuring columns for list %s: %s", list_id, e)


def create_archive_list(
    display_name: Optional[str] = None,
    client: Optional[SharePointClient] = None,
) -> Optional[str]:
    """
    Create a new SharePoint list for archiving, with the same columns as the main list.

    Args:
        display_name: Display name for the new list. If None, uses
            "SRMC BOT Completed Records {date}" (e.g. "SRMC BOT Completed Records 2026-02-21").
        client: SharePointClient instance. If None, one is created from config.

    Returns:
        The new list ID (GUID string), or None if creation failed.
    """
    if display_name is None:
        display_name = f"SRMC BOT Completed {datetime.now().strftime('%Y%m%d%H%M%S')}"
    if client is None:
        cfg = get_config()
        sp_config = cfg["sharepoint"]
        client = SharePointClient(
            tenant_id=sp_config.tenant_id,
            client_id=sp_config.client_id,
            client_secret=sp_config.client_secret,
            site_id=sp_config.site_id,
            list_id=sp_config.list_id,
            completed_list_id="",  # Resolved at runtime via get_or_create_active_completed_list
        )

    # Ensure unique name: if same display_name exists, append _1, _2, etc.
    existing = list_srmc_bot_completed_lists(client=client)
    existing_names = {lst["list_name"] for lst in existing}
    base_name = display_name
    suffix = 0
    while display_name in existing_names:
        suffix += 1
        display_name = f"{base_name}_{suffix}"
    if suffix > 0:
        logger.info("List name '%s' already exists; using '%s'", base_name, display_name)

    site_id = client.site_id
    headers = client._headers()
    headers["Content-Type"] = "application/json"

    create_url = f"{client.graph_endpoint}/sites/{site_id}/lists"
    create_payload = {
        "displayName": display_name,
        "list": {"template": "genericList"},
    }

    try:
        resp = requests.post(create_url, headers=headers, json=create_payload, timeout=60)
        if resp.status_code not in (200, 201):
            logger.error("Failed to create list: HTTP %s %s", resp.status_code, resp.text)
            return None

        created = resp.json()
        list_id = created.get("id")
        if not list_id:
            logger.error("Create response missing list id: %s", created)
            return None

        logger.info("Created list '%s' with id=%s", display_name, list_id)

        for col in ARCHIVE_LIST_COLUMNS:
            if not _create_column(client, site_id, list_id, col):
                logger.warning("Continuing despite column failure: %s", col["internal_name"])

        if add_archive_to_registry(list_id=list_id, list_name=display_name):
            logger.info("Added archive list to sharepoint_list.json")
        else:
            logger.warning("Failed to update sharepoint_list.json")

        return list_id

    except Exception as e:
        logger.exception("Error creating archive list: %s", e)
        return None


def list_srmc_bot_completed_lists(
    name_prefix: str = "SRMC BOT Completed",
    client: Optional[SharePointClient] = None,
) -> List[Dict[str, str]]:
    """
    List all SharePoint lists whose display name starts with the given prefix.
    Returns list of dicts with 'list_id' and 'list_name' (displayName).

    Args:
        name_prefix: Prefix to match (default "SRMC BOT Completed").
        client: SharePointClient instance. If None, one is created from config.

    Returns:
        List of {"list_id": "...", "list_name": "..."} for matching lists.
    """
    if client is None:
        cfg = get_config()
        sp_config = cfg["sharepoint"]
        client = SharePointClient(
            tenant_id=sp_config.tenant_id,
            client_id=sp_config.client_id,
            client_secret=sp_config.client_secret,
            site_id=sp_config.site_id,
            list_id=sp_config.list_id,
            completed_list_id="",  # Resolved at runtime via get_or_create_active_completed_list
        )

    site_id = client.site_id
    url = f"{client.graph_endpoint}/sites/{site_id}/lists"

    try:
        resp = requests.get(url, headers=client._headers(), timeout=60)
        resp.raise_for_status()
        items = resp.json().get("value", [])
        out = []
        for lst in items:
            display_name = lst.get("displayName", "")
            if display_name.startswith(name_prefix):
                out.append({
                    "list_id": lst.get("id", ""),
                    "list_name": display_name,
                })
        return out
    except Exception as e:
        logger.exception("Error listing SRMC BOT Completed lists: %s", e)
        return []


def get_or_create_active_completed_list(
    client: Optional[SharePointClient] = None,
    archive_threshold: Optional[int] = None,
) -> Optional[str]:
    """
    Get the active completed list ID for new records.
    - If no SRMC BOT Completed list exists, creates one.
    - If the latest list is at or above ARCHIVE_THRESHOLD, creates a new list.
    - Otherwise returns the latest list.
    No local storage needed - resolved from SharePoint at runtime.

    Args:
        client: SharePointClient instance. If None, created from config.
        archive_threshold: Row count that triggers a new list. If None, read from config.

    Returns:
        List ID string, or None if creation/resolution failed.
    """
    cfg = get_config()
    sp_config = cfg["sharepoint"]

    if archive_threshold is None:
        archive_threshold = sp_config.archive_threshold

    if client is None:
        client = SharePointClient(
            tenant_id=sp_config.tenant_id,
            client_id=sp_config.client_id,
            client_secret=sp_config.client_secret,
            site_id=sp_config.site_id,
            list_id=sp_config.list_id,
            completed_list_id="",
        )

    lists_found = list_srmc_bot_completed_lists(client=client)
    if not lists_found:
        logger.info("No SRMC BOT Completed list found; creating initial list")
        return create_archive_list(client=client)

    # Sort by list_name (format: SRMC BOT Completed YYYYMMDDHHmmss) - latest = max
    latest = max(lists_found, key=lambda x: x["list_name"])
    list_id = latest["list_id"]
    list_name = latest["list_name"]

    # Check if current active list has reached the threshold
    count = client.get_list_item_count(list_id)
    logger.info("Active completed list '%s' has %d items (threshold=%d)", list_name, count, archive_threshold)

    if count >= archive_threshold:
        logger.info(
            "Active completed list '%s' reached threshold (%d >= %d); creating new list",
            list_name, count, archive_threshold,
        )
        new_list_id = create_archive_list(client=client)
        if new_list_id:
            return new_list_id
        logger.error("Failed to create new completed list; continuing with full list %s", list_id)
        return list_id

    # Ensure older lists have all required columns
    _ensure_list_has_archive_columns(client, list_id)
    return list_id


if __name__ == "__main__":
    import sys
    from config.logging_config import setup_logging, get_logger
    # for i in get_archive_lists_from_registry():
    #     print(i.get('list_id'))


    setup_logging()
    log = get_logger("archive_list_utils")

    if len(sys.argv) > 1 and sys.argv[1].lower() in ("--list", "-l", "list"):
        # List mode: python archive_list_utils.py --list
        lists_found = list_srmc_bot_completed_lists()
        print(f"Lists starting with 'SRMC BOT Completed' ({len(lists_found)} found):")
        print("-" * 60)
        for item in lists_found:
            print(f"  {item['list_name']}")
            print(f"    List ID: {item['list_id']}")
    else:
        # Create mode: python archive_list_utils.py [optional_custom_name]
        name = sys.argv[1] if len(sys.argv) > 1 else None
        log.info("Creating archive list: %s", name or "(default with date)")
        list_id = create_archive_list(display_name=name)
        if list_id:
            print(f"Archive list created. List ID: {list_id}")
            print(f"Add to .env: SHAREPOINT_ARCHIVE_LIST_ID={list_id}")
        else:
            print("Failed to create archive list")
            sys.exit(1)
