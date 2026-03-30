#!/usr/bin/env python3
"""
SRMC New Flow - SharePoint Utilities
=====================================
Provides SharePoint operations including:
- File operations (list, download, upload)
- SharePoint list operations (CRUD operations mirroring dbhelper.py)
- SharePoint watcher for polling folders

All operations use Microsoft Graph API with automatic token management.
"""

import json
import os
import time
import logging
import uuid
from datetime import datetime
from typing import Dict, Any, List, Optional
from urllib.parse import quote
from xml.etree.ElementTree import Element, tostring

import requests
import msal

from config.config import get_config

# Delta sync state file
DELTA_STATE_FILE = "delta_state.json"


def load_delta_state() -> Optional[str]:
    """Load saved deltaLink for incremental sync. Returns None if no saved state."""
    if not os.path.exists(DELTA_STATE_FILE):
        return None
    with open(DELTA_STATE_FILE, "r", encoding="utf-8") as f:
        data = json.load(f)
        return data.get("deltaLink")


def save_delta_state(delta_link: str) -> None:
    """Save deltaLink for next incremental sync."""
    with open(DELTA_STATE_FILE, "w", encoding="utf-8") as f:
        json.dump({"deltaLink": delta_link}, f, indent=2)


class SharePointClient:
    """Microsoft Graph API client for SharePoint operations (list PDFs only)."""

    def __init__(self, tenant_id: str, client_id: str, client_secret: str, site_id: str, list_id: str, completed_list_id: str, retry_count: int = 3, retry_delay: int = 2):
        self.tenant_id = tenant_id
        self.client_id = client_id
        self.client_secret = client_secret
        self.site_id = site_id
        self.list_id = list_id
        self.completed_list_id = completed_list_id
        self.retry_count = retry_count
        self.retry_delay = retry_delay
        self.authority = f"https://login.microsoftonline.com/{tenant_id}"
        self.scope = ["https://graph.microsoft.com/.default"]
        self.graph_endpoint = "https://graph.microsoft.com/v1.0"

        self._access_token: str | None = None
        self._token_expiry: float | None = None

        self._app = msal.ConfidentialClientApplication(
            self.client_id,
            authority=self.authority,
            client_credential=self.client_secret,
        )

    def _get_access_token(self) -> str:
        if self._access_token and self._token_expiry and time.time() < self._token_expiry:
            return self._access_token

        result = self._app.acquire_token_for_client(scopes=self.scope)
        if "access_token" not in result:
            raise RuntimeError(
                f"Failed to get access token: {result.get('error_description', 'Unknown error')}"
            )

        self._access_token = result["access_token"]
        # refresh token 5 minutes before expiry
        self._token_expiry = time.time() + result.get("expires_in", 3600) - 300
        return self._access_token

    def _headers(self, include_prefer: bool = False) -> Dict[str, str]:
        """Get headers for API requests. Optionally include Prefer header for non-indexed queries."""
        headers = {"Authorization": f"Bearer {self._get_access_token()}"}
        if include_prefer:
            headers["Prefer"] = "HonorNonIndexedQueriesWarningMayFailRandomly"
        return headers

    def _list_children(self, folder_path: str) -> List[Dict[str, Any]]:
        """List all direct children (files and folders) of a SharePoint folder with pagination and retry."""
        retries = 3
        delay = 2
        folder_path = (folder_path or "").strip("/").strip()
        if folder_path:
            url = f"{self.graph_endpoint}/sites/{self.site_id}/drive/root:/{folder_path}:/children"
        else:
            url = f"{self.graph_endpoint}/sites/{self.site_id}/drive/root/children"

        items: List[Dict[str, Any]] = []
        next_link: str | None = url

        while next_link:
            for attempt in range(retries):
                try:
                    resp = requests.get(next_link, headers=self._headers(), timeout=60)
                    resp.raise_for_status()
                    data = resp.json()
                    items.extend(data.get("value", []))
                    next_link = data.get("@odata.nextLink")
                    break
                except requests.exceptions.RequestException as e:
                    logging.warning(f"[SharePoint] Transient network error ({attempt+1}/{retries}) during _list_children: {e}")
                    if attempt < retries - 1:
                        time.sleep(delay)
                    else:
                        raise
                except Exception as e:
                    logging.error(f"[SharePoint] Error in _list_children: {e}")
                    raise
        return items

    def list_pdfs(self, folder_path: str) -> List[Dict[str, Any]]:
        """List all PDF files in a SharePoint folder and all its subfolders (recursive).

        Example: list_pdfs('test') returns every .pdf under test/, test/subfolder/, etc.
        """
        folder_path = (folder_path or "").strip("/").strip()
        pdfs: List[Dict[str, Any]] = []
        items = self._list_children(folder_path)

        for item in items:
            name = (item.get("name") or "").strip()
            if not name:
                continue
            if item.get("folder"):
                subpath = f"{folder_path}/{name}" if folder_path else name
                pdfs.extend(self.list_pdfs(subpath))
            elif item.get("file") and name.lower().endswith(".pdf"):
                pdfs.append(item)

        return pdfs
    def get_drive_id(self) -> str:
        """Get the default drive ID for the site with retry logic."""
        retries = self.retry_count
        delay = self.retry_delay
        
        url = f"{self.graph_endpoint}/sites/{self.site_id}/drive"
        
        for attempt in range(retries):
            try:
                resp = requests.get(url, headers=self._headers(), timeout=60)
                resp.raise_for_status()
                logging.info(f"[SharePoint] Successfully retrieved drive ID")
                return resp.json()["id"]
            except requests.exceptions.RequestException as e:
                logging.warning(f"[SharePoint] Transient network error ({attempt+1}/{retries}) during get_drive_id: {e}")
                if attempt < retries - 1:  # Don't sleep on last attempt
                    time.sleep(delay)
                else:
                    raise
            except Exception as e:
                logging.error(f"[SharePoint] Error in get_drive_id: {e}")
                raise
        
        raise Exception(f"Failed to get drive ID after {retries} attempts")

    def get_folder_id(self, drive_id: str, folder_name: str) -> str:
        """Get folder ID by path within drive with retry logic."""
        retries = self.retry_count
        delay = self.retry_delay
        
        folder_name = (folder_name or "").strip("/").strip()
        if folder_name:
            url = f"{self.graph_endpoint}/drives/{drive_id}/root:/{folder_name}"
        else:
            url = f"{self.graph_endpoint}/drives/{drive_id}/root"
        
        for attempt in range(retries):
            try:
                resp = requests.get(url, headers=self._headers(), timeout=60)
                resp.raise_for_status()
                logging.info(f"[SharePoint] Successfully retrieved folder ID for: {folder_name}")
                return resp.json()["id"]
            except requests.exceptions.RequestException as e:
                logging.warning(f"[SharePoint] Transient network error ({attempt+1}/{retries}) during get_folder_id: {e}")
                if attempt < retries - 1:  # Don't sleep on last attempt
                    time.sleep(delay)
                else:
                    raise
            except Exception as e:
                logging.error(f"[SharePoint] Error in get_folder_id: {e}")
                raise
        
        raise Exception(f"Failed to get folder ID after {retries} attempts")

    def get_delta(
        self, drive_id: str, folder_id: str, delta_link: Optional[str] = None
    ) -> Dict[str, Any]:
        """Get delta (changes) for a folder with retry logic. Uses delta_link if provided for incremental sync."""
        retries = self.retry_count
        delay = self.retry_delay
        
        url = delta_link or f"{self.graph_endpoint}/drives/{drive_id}/items/{folder_id}/delta"
        
        for attempt in range(retries):
            try:
                resp = requests.get(url, headers=self._headers(), timeout=60)
                resp.raise_for_status()
                logging.info(f"[SharePoint] Successfully retrieved delta for folder_id={folder_id}")
                return resp.json()
            except requests.exceptions.RequestException as e:
                logging.warning(f"[SharePoint] Transient network error ({attempt+1}/{retries}) during get_delta: {e}")
                if attempt < retries - 1:  # Don't sleep on last attempt
                    time.sleep(delay)
                else:
                    raise
            except Exception as e:
                logging.error(f"[SharePoint] Error in get_delta: {e}")
                raise
        
        raise Exception(f"Failed to get delta after {retries} attempts")

    def download_file(self, item_id: str) -> bytes:
        """Download a file by item ID with retry logic."""
        retries = self.retry_count
        delay = self.retry_delay
        
        headers = self._headers()
        url = f"{self.graph_endpoint}/sites/{self.site_id}/drive/items/{item_id}/content"
        
        for attempt in range(retries):
            try:
                # Add timeout to prevent hanging on large files (5 minutes max)
                response = requests.get(url, headers=headers, timeout=300)
                response.raise_for_status()
                logging.info(f"[SharePoint] File downloaded successfully: item_id={item_id}")
                return response.content
            except requests.exceptions.RequestException as e:
                logging.warning(f"[SharePoint] Transient network error ({attempt+1}/{retries}) during download of item_id={item_id}: {e}")
                if attempt < retries - 1:  # Don't sleep on last attempt
                    time.sleep(delay)
            except Exception as e:
                logging.error(f"[SharePoint] Download failed for item_id={item_id}: {e}")
                raise
        
        # If all retries exhausted, raise the last exception
        raise Exception(f"Failed to download file after {retries} attempts: item_id={item_id}")
    
    def upload_file(self, folder_path: str, filename: str, content: bytes) -> bool:
        """Upload a file to SharePoint folder with retry logic."""
        retries = self.retry_count
        delay = self.retry_delay
        
        try:
            self.ensure_folder(folder_path)
        except Exception as e:
            logging.error(f"[SharePoint] Failed to ensure folder '{folder_path}': {e}")
            raise

        # URL encode the folder path and filename
        folder_path = self._sanitize_path(folder_path)
        filename = filename.strip()
        
        headers = self._headers()
        headers["Content-Type"] = "application/pdf"
        
        if folder_path:
            url = f"{self.graph_endpoint}/sites/{self.site_id}/drive/root:/{folder_path}/{filename}:/content"
        else:
            url = f"{self.graph_endpoint}/sites/{self.site_id}/drive/root:/{filename}:/content"
        
        for attempt in range(retries):
            try:
                response = requests.put(url, headers=headers, data=content, timeout=300)
                response.raise_for_status()
                logging.info(f"[SharePoint] Document uploaded successfully: {folder_path}/{filename}")
                return True
            except requests.exceptions.RequestException as e:
                logging.warning(f"[SharePoint] Transient network error ({attempt+1}/{retries}) during upload of {filename}: {e}")
                if attempt < retries - 1:  # Don't sleep on last attempt
                    time.sleep(delay)
            except Exception as e:
                logging.error(f"[SharePoint] Upload failed for {filename}: {e}")
                break
        
        logging.error(f"[SharePoint] Upload failed for {filename} after {retries} attempts")
        return False
        
    def file_exists(self, folder_path: str, filename: str) -> bool:
        """Check if a file exists in SharePoint folder"""
        try:
            headers = self._headers()
            folder_path = self._sanitize_path(folder_path)
            filename = filename.strip()
            
            if folder_path:
                url = f"{self.graph_endpoint}/sites/{self.site_id}/drive/root:/{folder_path}/{filename}"
            else:
                url = f"{self.graph_endpoint}/sites/{self.site_id}/drive/root:/{filename}"
            
            response = requests.get(url, headers=headers)
            # If file exists, status code is 200
            # If not exists, status code is 404
            return response.status_code == 200
        except Exception as e:
            # If error occurs, assume file doesn't exist
            return False
    
    @staticmethod
    def _sanitize_path(path: str) -> str:
        if not path:
            return ""
        return path.strip().strip("/")

    def folder_exists(self, folder_path: str) -> bool:
        """Check if a folder exists in SharePoint."""
        folder_path = self._sanitize_path(folder_path)
        if not folder_path:
            return True

        headers = self._headers()
        url = f"{self.graph_endpoint}/sites/{self.site_id}/drive/root:/{folder_path}"
        response = requests.get(url, headers=headers)

        if response.status_code == 404:
            return False

        response.raise_for_status()
        data = response.json()
        return "folder" in data

    def _create_folder(self, parent_path: str, folder_name: str) -> None:
        """Create a folder under the specified parent path with retry logic."""
        retries = self.retry_count
        delay = self.retry_delay
        
        headers = self._headers()
        headers["Content-Type"] = "application/json"

        payload = {
            "name": folder_name,
            "folder": {},
            "@microsoft.graph.conflictBehavior": "fail",
        }

        if parent_path:
            url = f"{self.graph_endpoint}/sites/{self.site_id}/drive/root:/{parent_path}:/children"
        else:
            url = f"{self.graph_endpoint}/sites/{self.site_id}/drive/root/children"

        for attempt in range(retries):
            try:
                response = requests.post(url, headers=headers, json=payload, timeout=60)

                if response.status_code in (200, 201):
                    logging.info(f"[SharePoint] Successfully created folder: {folder_name}")
                    return

                if response.status_code == 409:
                    # Conflict indicates folder already exists (race condition)
                    logging.info(f"[SharePoint] Folder already exists: {folder_name}")
                    return

                response.raise_for_status()
            except requests.exceptions.RequestException as e:
                logging.warning(f"[SharePoint] Transient network error ({attempt+1}/{retries}) during _create_folder: {e}")
                if attempt < retries - 1:  # Don't sleep on last attempt
                    time.sleep(delay)
                else:
                    raise
            except Exception as e:
                logging.error(f"[SharePoint] Error in _create_folder: {e}")
                raise

    def ensure_folder(self, folder_path: str) -> None:
        """Ensure the provided folder path exists in SharePoint, creating segments as needed."""
        sanitized_path = self._sanitize_path(folder_path)
        if not sanitized_path:
            return

        segments = sanitized_path.split("/")
        current_path = ""

        for segment in segments:
            parent_path = current_path
            current_path = f"{current_path}/{segment}" if current_path else segment

            if not self.folder_exists(current_path):
                self._create_folder(parent_path, segment)

    # ---------------- SharePoint List Operations ----------------
    def find_list_item_by_fileid(self, fileid_value: str, list_id: str) -> Optional[Dict[str, Any]]:
        """Find an item by its fileid field value in a SharePoint list with retry logic.

        Args:
            fileid_value: The fileid field value to search for.
            list_id: The SharePoint list ID to search in.
        """
        retries = self.retry_count
        delay = self.retry_delay

        # Escape single quotes for OData safety
        escaped_fileid = fileid_value.replace("'", "''")
        search_url = f"{self.graph_endpoint}/sites/{self.site_id}/lists/{list_id}/items?$expand=fields&$filter=fields/fileid eq '{escaped_fileid}'"

        for attempt in range(retries):
            try:
                response = requests.get(search_url, headers=self._headers(include_prefer=False), timeout=60)

                if response.status_code == 200:
                    items = response.json().get('value', [])
                    if items:
                        logging.info(f"[SharePoint] Successfully found item by fileid: {fileid_value}")
                        return items[0]
                    return None

                # If filter query fails (non-200), fallback to fetching all items
                logging.warning(f"[SharePoint] Filter query returned status {response.status_code} for fileid={fileid_value}, falling back to full list fetch")
                all_url = f"{self.graph_endpoint}/sites/{self.site_id}/lists/{list_id}/items?$expand=fields&$top=1000"
                fallback_response = requests.get(all_url, headers=self._headers(), timeout=60)

                if fallback_response.status_code == 200:
                    all_items = fallback_response.json().get('value', [])
                    for item in all_items:
                        if item.get('fields', {}).get('fileid') == fileid_value:
                            logging.info(f"[SharePoint] Found item by fileid using fallback method: {fileid_value}")
                            return item

                return None
            except requests.exceptions.RequestException as e:
                logging.warning(f"[SharePoint] Transient network error ({attempt+1}/{retries}) during find_list_item_by_fileid: {e}")
                if attempt < retries - 1:
                    time.sleep(delay)
                else:
                    logging.error(f"[SharePoint] Find failed after {retries} attempts: {e}")
                    return None
            except Exception as e:
                logging.error(f"[SharePoint] Find failed: {e}")
                return None

        return None

    def find_list_item_by_filename(self, filename: str) -> Optional[Dict[str, Any]]:
        """Find an item by filename using Graph $filter with retry logic."""
        retries = self.retry_count
        delay = self.retry_delay
        
        # Escape single quotes for OData safety
        escaped_filename = filename.replace("'", "''")
        url = (
            f"{self.graph_endpoint}/sites/{self.site_id}"
            f"/lists/{self.list_id}/items"
            f"?$expand=fields"
            f"&$filter=fields/filename eq '{escaped_filename}'"
        )
        
        for attempt in range(retries):
            try:
                response = requests.get(url, headers=self._headers(include_prefer=True), timeout=60)
                
                if response.status_code == 200:
                    items = response.json().get("value", [])
                    if items:
                        logging.info(f"[SharePoint] Successfully found item by filename: {filename}")
                        return items[0]
                    return None
                
                logging.error(f"[SharePoint] Error {response.status_code} in find_list_item_by_filename: {response.text}")
                return None
            except requests.exceptions.RequestException as e:
                logging.warning(f"[SharePoint] Transient network error ({attempt+1}/{retries}) during find_list_item_by_filename: {e}")
                if attempt < retries - 1:  # Don't sleep on last attempt
                    time.sleep(delay)
                else:
                    logging.error(f"[SharePoint] Find by filename failed after {retries} attempts: {e}")
                    return None
            except Exception as e:
                logging.error(f"[SharePoint] Find by filename failed: {e}")
                return None
        
        return None

    def find_list_item_by_base64_guid(self, base64_guid: str) -> Optional[Dict[str, Any]]:
        """Find an item by base64guid using Graph $filter with retry logic."""
        retries = self.retry_count
        delay = self.retry_delay
        
        # Escape single quotes for OData safety
        escaped_guid = base64_guid.replace("'", "''")
        url = (
            f"{self.graph_endpoint}/sites/{self.site_id}"
            f"/lists/{self.list_id}/items"
            f"?$expand=fields"
            f"&$filter=fields/base64guid eq '{escaped_guid}'"
        )
        
        for attempt in range(retries):
            try:
                response = requests.get(url, headers=self._headers(include_prefer=True), timeout=60)
                
                if response.status_code == 200:
                    items = response.json().get("value", [])
                    if items:
                        logging.info(f"[SharePoint] Successfully found item by base64_guid: {base64_guid}")
                        return items[0]
                    return None
                
                logging.error(f"[SharePoint] Error {response.status_code} in find_list_item_by_base64_guid: {response.text}")
                return None
            except requests.exceptions.RequestException as e:
                logging.warning(f"[SharePoint] Transient network error ({attempt+1}/{retries}) during find_list_item_by_base64_guid: {e}")
                if attempt < retries - 1:  # Don't sleep on last attempt
                    time.sleep(delay)
                else:
                    logging.error(f"[SharePoint] Find by base64_guid failed after {retries} attempts: {e}")
                    return None
            except Exception as e:
                logging.error(f"[SharePoint] Find by base64_guid failed: {e}")
                return None
        
        return None

    

    def upsert_list_item(
        self,
        doc_id: str,
        filename: str,
        base64_guid: Optional[str] = None,
        approved_status: Optional[str] = None,
        processing_status: Optional[str] = None,
        xml: Optional[str] = None,
        outputfilename: Optional[str] = None,
        retrycount: Optional[int] = None,
        inputfolderpath: Optional[str] = None,
        outputfolderpath: Optional[str] = None,
        errormessage: Optional[str] = None,
    ) -> Optional[Dict[str, Any]]:
        """
        Insert or update record in SharePoint list.
        XML is always appended to existing XML, not replaced.
        
        Args:
            doc_id: Document ID (fileid field value)
            filename: File name
            base64_guid: Base64 GUID (optional)
            approved_status: Approved status (optional)
            processing_status: Processing status (optional)
            xml: XML content to append (optional)
            outputfilename: Output file name (optional)
            retrycount: Retry count to set on update (optional)
            inputfolderpath: Input folder path where file was picked up (optional)
            outputfolderpath: Output/destination folder path where file was placed (optional)
            errormessage: Human-readable error message explaining why file failed/is invalid (optional)
        """
        try:
            existing_item = self.find_list_item_by_fileid(doc_id, self.list_id)
            now = datetime.now().isoformat()
            
            if existing_item:
                # Update existing item
                item_id = existing_item['id']
                update_url = f"{self.graph_endpoint}/sites/{self.site_id}/lists/{self.list_id}/items/{item_id}/fields"
                
                headers = self._headers()
                headers["Content-Type"] = "application/json"
                
                payload = {'updatedat': now}
                
                if filename:
                    payload['filename'] = filename
                if base64_guid is not None:
                    payload['base64guid'] = base64_guid
                
              
                if approved_status is not None:
                    payload['approvedstatus'] = approved_status
                
              
                if processing_status is not None:
                    payload['processingstatus'] = processing_status
                
                if outputfilename is not None:
                    payload['outputfilename'] = outputfilename
                if retrycount is not None:
                    payload['retrycount'] = int(retrycount)
                if inputfolderpath is not None:
                    payload['inputfolderpath'] = inputfolderpath
                if outputfolderpath is not None:
                    payload['outputfolderpath'] = outputfolderpath
                if errormessage is not None:
                    payload['errormessage'] = errormessage
                
                # Always append XML to existing XML
                if xml:
                    current_xml = existing_item.get('fields', {}).get('xml', '')
                    if current_xml:
                        payload['xml'] = f"{current_xml}\n{xml}"
                    else:
                        payload['xml'] = xml
                
                # Retry logic for PATCH request
                retries = self.retry_count
                delay = self.retry_delay
                for attempt in range(retries):
                    try:
                        response = requests.patch(update_url, headers=headers, json=payload, timeout=60)
                        
                        if response.status_code == 200:
                            updated_item = response.json()
                            fields = updated_item
                            logging.info(f"[SharePoint] Successfully updated list item: doc_id={doc_id}")
                            return {
                                'id': doc_id,
                                'filename': fields.get('filename', ''),
                                'base64guid': fields.get('base64guid', ''),
                                'approvedstatus': fields.get('approvedstatus', ''),
                                'processingstatus': fields.get('processingstatus', ''),
                                'outputfilename': fields.get('outputfilename', ''),
                                'xml': fields.get('xml', ''),
                                'createdat': fields.get('createdat', ''),
                                'updatedat': fields.get('updatedat', ''),
                                'inputfolderpath': fields.get('inputfolderpath', ''),
                                'outputfolderpath': fields.get('outputfolderpath', ''),
                                'errormessage': fields.get('errormessage', ''),
                            }
                        response.raise_for_status()
                    except requests.exceptions.RequestException as e:
                        logging.warning(f"[SharePoint] Transient network error ({attempt+1}/{retries}) during upsert_list_item PATCH: {e}")
                        if attempt < retries - 1:  # Don't sleep on last attempt
                            time.sleep(delay)
                        else:
                            raise
                    except Exception as e:
                        logging.error(f"[SharePoint] Error in upsert_list_item PATCH: {e}")
                        raise
            else:
                # Create new item
                create_url = f"{self.graph_endpoint}/sites/{self.site_id}/lists/{self.list_id}/items"
                
                headers = self._headers()
                headers["Content-Type"] = "application/json"
                
                payload = {
                    'fields': {
                        'Title': filename or doc_id,
                        'fileid': doc_id,
                        'filename': filename,
                        'createdat': now,
                        'updatedat': now
                    }
                }
                
                if base64_guid:
                    payload['fields']['base64guid'] = base64_guid
                if approved_status is not None:
                    payload['fields']['approvedstatus'] = approved_status
                if processing_status is not None:
                    payload['fields']['processingstatus'] = processing_status
                if outputfilename is not None:
                    payload['fields']['outputfilename'] = outputfilename
                if xml:
                    payload['fields']['xml'] = xml
                if inputfolderpath is not None:
                    payload['fields']['inputfolderpath'] = inputfolderpath
                if outputfolderpath is not None:
                    payload['fields']['outputfolderpath'] = outputfolderpath
                if errormessage is not None:
                    payload['fields']['errormessage'] = errormessage
                
                # Retry logic for POST request
                retries = self.retry_count
                delay = self.retry_delay
                for attempt in range(retries):
                    try:
                        response = requests.post(create_url, headers=headers, json=payload, timeout=60)
                        
                        if response.status_code == 201:
                            created_item = response.json()
                            fields = created_item.get('fields', {})
                            logging.info(f"[SharePoint] Successfully created list item: doc_id={doc_id}")
                            return {
                                'id': doc_id,
                                'filename': fields.get('filename', ''),
                                'base64guid': fields.get('base64guid', ''),
                                'approvedstatus': fields.get('approvedstatus', ''),
                                'processingstatus': fields.get('processingstatus', ''),
                                'outputfilename': fields.get('outputfilename', ''),
                                'xml': fields.get('xml', ''),
                                'createdat': fields.get('createdat', ''),
                                'updatedat': fields.get('updatedat', ''),
                                'inputfolderpath': fields.get('inputfolderpath', ''),
                                'outputfolderpath': fields.get('outputfolderpath', ''),
                                'errormessage': fields.get('errormessage', ''),
                            }
                        response.raise_for_status()
                    except requests.exceptions.RequestException as e:
                        logging.warning(f"[SharePoint] Transient network error ({attempt+1}/{retries}) during upsert_list_item POST: {e}")
                        if attempt < retries - 1:  # Don't sleep on last attempt
                            time.sleep(delay)
                        else:
                            raise
                    except Exception as e:
                        logging.error(f"[SharePoint] Error in upsert_list_item POST: {e}")
                        raise
            
            return None
        except Exception as e:
            logging.error(f"SharePoint operation failed (upsert_list_item): {e}")
            return None

    def update_list_item_fields(self, list_id: str, item_id: str, **field_updates) -> bool:
        """Update one or more fields of a list item by item id. Returns True on success.
        Uses same PATCH pattern as upsert_list_item: includes updatedat and retry logic.
        """
        if not field_updates:
            return True
        update_url = f"{self.graph_endpoint}/sites/{self.site_id}/lists/{list_id}/items/{item_id}/fields"
        headers = self._headers()
        headers["Content-Type"] = "application/json"
        payload = dict(field_updates)
        payload['updatedat'] = datetime.now().isoformat()
        retries = self.retry_count
        delay = self.retry_delay
        for attempt in range(retries):
            try:
                response = requests.patch(update_url, headers=headers, json=payload, timeout=60)
                if response.status_code == 200:
                    return True
                logging.warning(f"[SharePoint] update_list_item_fields HTTP {response.status_code}: {response.text}")
                if attempt < retries - 1:
                    time.sleep(delay)
            except requests.exceptions.RequestException as e:
                logging.warning(f"[SharePoint] Transient error ({attempt+1}/{retries}) during update_list_item_fields: {e}")
                if attempt < retries - 1:
                    time.sleep(delay)
                else:
                    logging.error(f"[SharePoint] update_list_item_fields failed after {retries} attempts: {e}")
                    return False
            except Exception as e:
                logging.error(f"[SharePoint] update_list_item_fields failed: {e}")
                return False
        return False

    def get_list_items_by_status(
        self,
        list_id: str,
        approved_status: Optional[str] = None,
        processing_status: Optional[str] = None
    ) -> List[Dict[str, Any]]:
        """
        Get documents by approved_status and/or processing_status from SharePoint list.
        
        Args:
            list_id: SharePoint list ID
            approved_status: Filter by approved_status (optional)
            processing_status: Filter by processing_status (optional)
                            Note: Both fields are separate in SharePoint
        """
        try:
            # Build filter query with AND logic when both are provided
            filter_parts = []
            if approved_status:
                filter_parts.append(f"fields/approvedstatus eq '{approved_status}'")
            if processing_status:
                filter_parts.append(f"fields/processingstatus eq '{processing_status}'")
            
            if not filter_parts:
                return []
            
            # Use AND operator - both conditions must match
            filter_query = " and ".join(filter_parts)
            
            # Try API filter with retry logic
            filter_url = f"{self.graph_endpoint}/sites/{self.site_id}/lists/{list_id}/items?$expand=fields&$filter={filter_query}"
            retries = self.retry_count
            delay = self.retry_delay
            
            for attempt in range(retries):
                try:
                    response = requests.get(filter_url, headers=self._headers(include_prefer=True), timeout=60)
                    
                    if response.status_code == 200:
                        items = response.json().get('value', [])
                        filtered = []
                        
                        for item in items:
                            fields = item.get('fields', {})
                            item_approved_status = fields.get('approvedstatus', '')
                            item_processing_status = fields.get('processingstatus', '')
                            
                            filtered.append({
                                'id': fields.get('fileid', ''),
                                'list_item_id': item.get('id'),  # SharePoint list item ID for PATCH
                                'filename': fields.get('filename', ''),
                                'base64_guid': fields.get('base64guid', ''),
                                'approved_status': item_approved_status,
                                'processing_status': item_processing_status,
                                'outputfilename': fields.get('outputfilename', ''),
                                'xml': fields.get('xml', ''),
                                'created_at': fields.get('createdat', ''),
                                'updated_at': fields.get('updatedat', '')
                            })
                        
                        filtered.sort(key=lambda x: x.get('updated_at', ''), reverse=True)
                        logging.info(f"[SharePoint] Successfully retrieved {len(filtered)} list items by status")
                        return filtered
                    
                    response.raise_for_status()
                except requests.exceptions.RequestException as e:
                    logging.warning(f"[SharePoint] Transient network error ({attempt+1}/{retries}) during get_list_items_by_status: {e}")
                    if attempt < retries - 1:  # Don't sleep on last attempt
                        time.sleep(delay)
                    else:
                        logging.error(f"[SharePoint] Failed to get list items by status after {retries} attempts")
                        return []
                except Exception as e:
                    logging.error(f"[SharePoint] Error in get_list_items_by_status: {e}")
                    return []
            
            return []
        except Exception as e:
            logging.error(f"SharePoint fetch failed: {e}")
            return []

    def get_all_list_items(self, list_id: str) -> List[Dict[str, Any]]:
        """
        Get all items from a SharePoint list with pagination.
        Returns list of items with expanded fields.
        """
        all_items: List[Dict[str, Any]] = []
        url = f"{self.graph_endpoint}/sites/{self.site_id}/lists/{list_id}/items?$expand=fields&$top=500"
        retries = self.retry_count
        delay = self.retry_delay

        while url:
            for attempt in range(retries):
                try:
                    response = requests.get(url, headers=self._headers(include_prefer=True), timeout=60)
                    if response.status_code == 200:
                        data = response.json()
                        all_items.extend(data.get("value", []))
                        url = data.get("@odata.nextLink")
                        break
                    response.raise_for_status()
                except requests.exceptions.RequestException as e:
                    logging.warning(
                        f"[SharePoint] Transient error ({attempt+1}/{retries}) in get_all_list_items: {e}"
                    )
                    if attempt < retries - 1:
                        time.sleep(delay)
                    else:
                        logging.error("[SharePoint] get_all_list_items failed after retries")
                        return all_items
                except Exception as e:
                    logging.error(f"[SharePoint] Error in get_all_list_items: {e}")
                    return all_items
            else:
                url = None

        logging.info(f"[SharePoint] Retrieved {len(all_items)} items from list")
        return all_items

    def get_list_item_count(self, list_id: str) -> int:
        """
        Get the item count for a SharePoint list.
        Uses pagination (Microsoft Graph does not support $count on list items).
        Fetches minimal data ($select=id) for efficiency.

        Args:
            list_id: SharePoint list ID.

        Returns:
            Total number of items in the list. Returns 0 on error.
        """
        url = (
            f"{self.graph_endpoint}/sites/{self.site_id}/lists/{list_id}/items"
            f"?$select=id&$top=500"
        )
        retries = self.retry_count
        delay = self.retry_delay
        total = 0

        while url:
            for attempt in range(retries):
                try:
                    response = requests.get(
                        url, headers=self._headers(include_prefer=True), timeout=60
                    )
                    if response.status_code == 200:
                        data = response.json()
                        items = data.get("value", [])
                        total += len(items)
                        url = data.get("@odata.nextLink")
                        break
                    response.raise_for_status()
                except requests.exceptions.RequestException as e:
                    logging.warning(
                        f"[SharePoint] Transient error ({attempt+1}/{retries}) in get_list_item_count: {e}"
                    )
                    if attempt < retries - 1:
                        time.sleep(delay)
                    else:
                        logging.error("[SharePoint] get_list_item_count failed after retries")
                        return 0
                except Exception as e:
                    logging.error(f"[SharePoint] Error in get_list_item_count: {e}")
                    return 0
            else:
                url = None

        logging.info(f"[SharePoint] List {list_id} has {total} items")
        return total

    def get_error_records(
        self,
        list_id: str,
        max_retry_count: int = 3,
        processing_status: str = "Failed",
    ) -> List[Dict[str, Any]]:
        """
        Get list items in error/failed state with retry count <= max_retry_count.
        Single API call with $filter: processing_status and
        (retrycount eq null or retrycount le max_retry_count).
        Replicates the fetch/parse/retry logic without changing get_list_items_by_status.
        """
        try:
            filter_query = (
                f"fields/processingstatus eq '{processing_status}' and "
                f"(fields/retrycount eq null or fields/retrycount le {max_retry_count})"
            )
            encoded_filter = quote(filter_query, safe="()'")
            filter_url = (
                f"{self.graph_endpoint}/sites/{self.site_id}/lists/{list_id}/items"
                f"?$expand=fields&$filter={encoded_filter}"
            )
            retries = self.retry_count
            delay = self.retry_delay

            for attempt in range(retries):
                try:
                    response = requests.get(
                        filter_url, headers=self._headers(include_prefer=True), timeout=60
                    )
                    if response.status_code == 200:
                        items = response.json().get("value", [])
                        filtered = []
                        for item in items:
                            fields = item.get("fields", {})
                            filtered.append({
                                "id": fields.get("fileid", ""),
                                "list_item_id": item.get("id"),
                                "filename": fields.get("filename", ""),
                                "base64_guid": fields.get("base64guid", ""),
                                "approved_status": fields.get("approvedstatus", ""),
                                "processing_status": fields.get("processingstatus", ""),
                                "outputfilename": fields.get("outputfilename", ""),
                                "xml": fields.get("xml", ""),
                                "created_at": fields.get("createdat", ""),
                                "updated_at": fields.get("updatedat", ""),
                                "retrycount": fields.get("retrycount"),
                            })
                        filtered.sort(key=lambda x: x.get("updated_at", ""), reverse=True)
                        logging.info(
                            f"[SharePoint] get_error_records: retrieved {len(filtered)} items "
                            f"(status={processing_status!r}, retrycount<={max_retry_count})"
                        )
                        return filtered
                    response.raise_for_status()
                except requests.exceptions.RequestException as e:
                    logging.warning(
                        f"[SharePoint] Transient error ({attempt+1}/{retries}) in get_error_records: {e}"
                    )
                    if attempt < retries - 1:
                        time.sleep(delay)
                    else:
                        logging.error(
                            f"[SharePoint] get_error_records failed after {retries} attempts"
                        )
                        return []
                except Exception as e:
                    logging.error(f"[SharePoint] get_error_records failed: {e}")
                    return []
            return []
        except Exception as e:
            logging.error(f"[SharePoint] get_error_records failed: {e}")
            return []

    def save_record_to_completed_list(
        self, 
        fileid: str,
        processing_status: Optional[str] = None,
        approved_status: Optional[str] = None,
        outputfilename: Optional[str] = None,
        xml: Optional[str] = None,
        inputfolderpath: Optional[str] = None,
        outputfolderpath: Optional[str] = None,
        errormessage: Optional[str] = None,
    ) -> bool:
        """
        Save a single record to the completed list by copying it from the source list.
        The record remains in the source list (not moved, just copied).
        
        Args:
            fileid: The fileid of the record to save
            processing_status: Optional processing status to override source data
            approved_status: Optional approved status to override source data
            outputfilename: Optional output filename to override source data
            xml: Optional XML to override source data (will replace, not append)
            inputfolderpath: Optional input folder path to override source data
            outputfolderpath: Optional output folder path to override source data
            errormessage: Optional error message to override source data
            
        Returns:
            True if successfully saved, False otherwise
        """
        try:
            # Get the record from source list
            source_item = self.find_list_item_by_fileid(fileid, self.list_id)
            if not source_item:
                logging.warning(f"[SharePoint] Source item not found for fileid {fileid} - cannot save to completed list")
                return False

            # Check if item already exists in completed list
            existing = self.find_list_item_by_fileid(fileid, self.completed_list_id)
            if existing:
                logging.debug(f"[SharePoint] Item {fileid} already exists in completed list - skipping")
                return True
            
            # Get fields from source item
            fields = source_item.get('fields', {})
            filename = fields.get('filename', '')
            
            # Create item in completed list
            create_url = f"{self.graph_endpoint}/sites/{self.site_id}/lists/{self.completed_list_id}/items"
            
            headers = self._headers()
            headers["Content-Type"] = "application/json"
            
            now = datetime.now().isoformat()
            payload = {
                'fields': {
                    'Title': filename or fileid,
                    'fileid': fileid,
                    'filename': filename,
                    'createdat': fields.get('createdat', now),
                    'updatedat': now
                }
            }
            
            # Use provided parameters if available, otherwise use source item data
            if processing_status is not None:
                payload['fields']['processingstatus'] = processing_status
            elif fields.get('processingstatus'):
                payload['fields']['processingstatus'] = fields['processingstatus']
            
            if approved_status is not None:
                payload['fields']['approvedstatus'] = approved_status
            elif fields.get('approvedstatus'):
                payload['fields']['approvedstatus'] = fields['approvedstatus']
            
            if outputfilename is not None:
                payload['fields']['outputfilename'] = outputfilename
            elif fields.get('outputfilename'):
                payload['fields']['outputfilename'] = fields['outputfilename']
            
            # Handle XML: append new XML to source XML (preserve all logs)
            if xml is not None:
                source_xml = fields.get('xml', '')
                if source_xml:
                    payload['fields']['xml'] = f"{source_xml}\n{xml}"
                else:
                    payload['fields']['xml'] = xml
            elif fields.get('xml'):
                payload['fields']['xml'] = fields['xml']
            
            # Always copy base64guid from source if available
            if fields.get('base64guid'):
                payload['fields']['base64guid'] = fields['base64guid']
            
            if inputfolderpath is not None:
                payload['fields']['inputfolderpath'] = inputfolderpath
            elif fields.get('inputfolderpath'):
                payload['fields']['inputfolderpath'] = fields['inputfolderpath']
            
            if outputfolderpath is not None:
                payload['fields']['outputfolderpath'] = outputfolderpath
            elif fields.get('outputfolderpath'):
                payload['fields']['outputfolderpath'] = fields['outputfolderpath']
            
            if errormessage is not None:
                payload['fields']['errormessage'] = errormessage
            elif fields.get('errormessage'):
                payload['fields']['errormessage'] = fields['errormessage']
            
            # Create in completed list with retry logic
            retries = self.retry_count
            delay = self.retry_delay
            
            for attempt in range(retries):
                try:
                    response = requests.post(create_url, headers=headers, json=payload, timeout=60)
                    
                    if response.status_code == 201:
                        logging.info(f"[SharePoint] Successfully saved record {filename} (fileid: {fileid}) to completed list")
                        return True
                    
                    response.raise_for_status()
                except requests.exceptions.RequestException as e:
                    logging.warning(f"[SharePoint] Transient network error ({attempt+1}/{retries}) during save_record_to_completed_list: {e}")
                    if attempt < retries - 1:
                        time.sleep(delay)
                    else:
                        logging.error(f"[SharePoint] Failed to save {fileid} to completed list: HTTP {response.status_code if 'response' in locals() else 'N/A'} - {response.text if 'response' in locals() else str(e)}")
                        return False
                except Exception as e:
                    logging.error(f"[SharePoint] Error saving record {fileid} to completed list: {e}")
                    return False
            
            return False
            
        except Exception as e:
            logging.error(f"[SharePoint] Error in save_record_to_completed_list: {e}")
            return False
    
    def delete_record_from_list(self, fileid: str) -> bool:
        """
        Delete a record from the source list by fileid.
        
        Args:
            fileid: The fileid of the record to delete
            
        Returns:
            True if successfully deleted, False otherwise
        """
        try:
            # Get the record from source list to get SharePoint item ID
            source_item = self.find_list_item_by_fileid(fileid, self.list_id)
            if not source_item:
                logging.warning(f"[SharePoint] Source item not found for fileid {fileid} - cannot delete")
                return False
            
            # Get SharePoint item ID for deletion
            item_id = source_item['id']
            
            # Delete using private method
            return self._delete_list_item(item_id, self.list_id)
            
        except Exception as e:
            logging.error(f"[SharePoint] Error in delete_record_from_list: {e}")
            return False
    

    def _delete_list_item(self, item_id: str, list_id: str) -> bool:
        """Delete a list item by its SharePoint item ID."""
        retries = self.retry_count
        delay = self.retry_delay
        
        delete_url = f"{self.graph_endpoint}/sites/{self.site_id}/lists/{list_id}/items/{item_id}"
        
        for attempt in range(retries):
            try:
                response = requests.delete(delete_url, headers=self._headers(), timeout=60)
                
                if response.status_code in [200, 204]:
                    logging.info(f"[SharePoint] Successfully deleted list item: {item_id}")
                    return True
                
                response.raise_for_status()
            except requests.exceptions.RequestException as e:
                logging.warning(f"[SharePoint] Transient network error ({attempt+1}/{retries}) during delete_list_item: {e}")
                if attempt < retries - 1:
                    time.sleep(delay)
                else:
                    logging.error(f"[SharePoint] Failed to delete item {item_id} after {retries} attempts")
                    return False
            except Exception as e:
                logging.error(f"[SharePoint] Error deleting item {item_id}: {e}")
                return False
        
        return False

    
    def copy_file(
        self,
        drive_id: str,
        source_file_id: str,
        destination_folder_id: str,
        new_name: Optional[str] = None,
        wait_for_completion: bool = False,
        poll_interval: int = 2,
        timeout: int = 30
    ) -> bool:
        """
        Copy a file to another folder with retry logic.
        
        Args:
            drive_id: Drive ID
            source_file_id: Source file item ID
            destination_folder_id: Destination folder item ID
            new_name: Rename file during copy (optional)
            wait_for_completion: If True, poll and return upload status (True if success, else False)
            poll_interval: Seconds between polls
            timeout: Max wait time for copy completion

        Returns:
            True if upload succeeds, False otherwise
        """
        retries = self.retry_count
        delay = self.retry_delay

        url = f"{self.graph_endpoint}/drives/{drive_id}/items/{source_file_id}/copy"

        payload = {
            "parentReference": {
                "id": destination_folder_id
            }
        }

        if new_name:
            payload["name"] = new_name

        for attempt in range(retries):
            try:
                response = requests.post(url, headers=self._headers(), json=payload, timeout=60)

                if response.status_code != 202:
                    try:
                        response.raise_for_status()
                    except Exception as e:
                        logging.error(f"[SharePoint] Copy failed for source_file_id={source_file_id}: {e}")
                        return False

                logging.info(f"[SharePoint] File copy initiated successfully: source_file_id={source_file_id}, new_name={new_name}")
                
                if not wait_for_completion or not new_name:
                    return True

                # Poll destination folder to find copied file
                start_time = time.time()

                while time.time() - start_time < timeout:
                    item_id = self.get_item_by_name_in_folder(
                        drive_id,
                        destination_folder_id,
                        new_name
                    )
                    if item_id:
                        logging.info(f"[SharePoint] File copy completed: source_file_id={source_file_id}, new_name={new_name}")
                        return True

                    time.sleep(poll_interval)

                logging.warning(f"[SharePoint] Copy completion timeout for source_file_id={source_file_id}, new_name={new_name}")
                return False
                
            except requests.exceptions.RequestException as e:
                logging.warning(f"[SharePoint] Transient network error ({attempt+1}/{retries}) during copy of source_file_id={source_file_id}: {e}")
                if attempt < retries - 1:  # Don't sleep on last attempt
                    time.sleep(delay)
            except Exception as e:
                logging.error(f"[SharePoint] Copy failed for source_file_id={source_file_id}: {e}")
                return False

        logging.error(f"[SharePoint] Copy failed for source_file_id={source_file_id} after {retries} attempts")
        return False

    def list_exists(self, list_id: str) -> bool:
        """
        Check if a SharePoint list exists.
        
        Args:
            list_id: SharePoint list ID to check
        
        Returns:
            True if list exists, False otherwise
        """
        try:
            url = f"{self.graph_endpoint}/sites/{self.site_id}/lists/{list_id}"
            response = requests.get(url, headers=self._headers(), timeout=60)
            return response.status_code == 200
        except Exception as e:
            logging.warning(f"[SharePoint] Error checking if list exists: {e}")
            return False



def create_xml_entry(action: str, message: str, details: Optional[Dict[str, Any]] = None) -> str:
    """Create an XML audit trail entry"""
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    
    entry = Element("Entry")
    entry.set("timestamp", timestamp)
    entry.set("action", action)
    
    msg_elem = Element("Message")
    msg_elem.text = message
    entry.append(msg_elem)
    
    if details:
        details_elem = Element("Details")
        for key, value in details.items():
            if key == "logs" and isinstance(value, list):
                logs_elem = Element("Logs")
                for log_entry in value:
                    if isinstance(log_entry, dict):
                        log_item = Element("LogEntry")
                        for log_key, log_value in log_entry.items():
                            log_sub_item = Element(log_key)
                            log_sub_item.text = str(log_value)
                            log_item.append(log_sub_item)
                        logs_elem.append(log_item)
                details_elem.append(logs_elem)
            else:
                detail_item = Element(key)
                detail_item.text = str(value)
                details_elem.append(detail_item)
        entry.append(details_elem)
    
    xml_str = tostring(entry, encoding='unicode')
    return xml_str





if __name__ == "__main__":
   cfg = get_config()
   sharepoint_config = cfg["sharepoint"]
   client = SharePointClient(
       tenant_id=sharepoint_config.tenant_id,
       client_id=sharepoint_config.client_id,
       client_secret=sharepoint_config.client_secret,
       site_id=sharepoint_config.site_id,
       list_id=sharepoint_config.list_id,
       completed_list_id=sharepoint_config.completed_list_id
   )
   print(client._get_access_token())

#    client.move_completed_records_to_completed_list()
#    files = client.list_pdfs(sharepoint_config.input_folder_path)
#    print(client.file_exists(sharepoint_config.input_folder_path, "Demo Facesheet (1) (1).pdf"))
