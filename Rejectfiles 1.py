import os
import sys
import os, time
import shutil
import paramiko
import json
import datetime
import ast
import glob
import pandas as pd
import win32com.client
import sys
import getpass
import tempfile
import pythoncom
import gc
import xml.etree.ElementTree as ET

project_root = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
sys.path.insert(1, project_root)
from BSC_Itemization_Code.BSC_EXPORT.Config.config_sheet_loader import load_excel_all_sheets

# Export db_helper reads CPATH at import time — set before importing Database.db_helper
path = r"\\USAZ-BSCUAT01\BSC_ItemizedBill\RPA\FTP Files\Rejected Files"

_export_dir = os.path.dirname(os.path.abspath(__file__))
config_path = os.path.join(_export_dir, "Config", "Config.xlsx")
# config_path = os.environ.get("CPATH")
os.environ.setdefault("CPATH", config_path)
result_dict = load_excel_all_sheets(config_path)

from BSC_Itemization_Code.BSC_EXPORT.Database.db_helper import fetch_record, fetch_record_by_prefix


def _dcn_key_from_filename(filename):
    stem = os.path.splitext(filename)[0]
    return "_".join(stem.split("_")[:5])


def download_from_sftp(config_path):
    local_folder = None
    downloaded_count = 0
    try:
        print("------ SFTP Download Started ------")

        sftp_host = result_dict["SFTP_HOST_IP"]
        sftp_port = int(result_dict.get("sftp_port", 22))
        sftp_user = result_dict["SFTP_USER"]
        sftp_pass = result_dict["SFTP_PASSWORD"]
        remote_folder = result_dict["SMTP_Rejected_Dir"]
        print("remotepath:", remote_folder)

        local_folder = path
        print("path:", path)
        os.makedirs(local_folder, exist_ok=True)

        local_approved = result_dict.get("Approved_Local_FolderPath", "")
        if not local_approved:
            print("[WARN] No Approved_Local_FolderPath found in config.")
        else:
            os.makedirs(local_approved, exist_ok=True)

        transport = paramiko.Transport((sftp_host, sftp_port))
        transport.connect(username=sftp_user, password=sftp_pass)
        sftp = paramiko.SFTPClient.from_transport(transport)

        sftp.chdir(remote_folder)
        files = sftp.listdir()

        for filename in files:
            server_path = os.path.join(remote_folder, filename)
            local_new_path = os.path.join(local_folder, filename)
            local_approved_path = os.path.join(local_approved, filename) if local_approved else None

            try:
                sftp.get(filename, local_new_path)
                downloaded_count += 1

                if local_approved_path:
                    print(f"[OK] Copied to Rejected  Folder: {filename}")

                sftp.remove(filename)
                print(f"[OK] Deleted from SFTP: {filename}")

            except Exception as e:
                print(f"[ERROR] Failed processing '{filename}': {e}")

        sftp.close()
        transport.close()

    except Exception as e:
        print(f"[CRITICAL] SFTP failed: {e}")

    return local_folder, downloaded_count
#------------------------------------------------------------------------------------
import requests
def reject_file_by_uuid(uuid):
    try:
        url = f"https://base64.ai/api/result/{uuid}"
        headers = {
            'Authorization': 'ApiKey rpa.bscitemizationprod@firstsource.com:8da0b866-8007-4cd2-93b6-f668307ed2d1',
            'Content-Type': 'application/json'
        }
        # Step 1: GET existing results
        get_response = requests.get(url, headers=headers)
       
        result_json = get_response.json()
        current_status = result_json.get("result", [{}])[0].get("status", "").lower()
        # 🔥 Condition check
        if current_status != "needsreview":
            print("*"*8)
            print(current_status)
            print(get_response.status_code)
            print(type(get_response.status_code))
            print("*"*8)
            return {
                "status": current_status,
                "status_code": get_response.status_code
            }
        # Extract existing results
        existing_results = result_json.get("result", {})
        # Step 2: POST reject request
        post_response = requests.post(
            url,
            headers=headers,
            json={
                "status": "rejected",
                "results": existing_results
            }
        )
        if post_response.status_code == 200:
            current_status = "rejected"
        else:
            current_status = None
        return {
            "status": current_status,
            "status_code": post_response.status_code
        }
    except Exception as e:
        print(f"Error: {e}")
        return {
            "status": None,
            "status_code": None
        }

# -------------------------------------------------------------------------
def create_rej_file(sid, output_dir):
    """
    Creates a .rej file using the given SID as filename.
 
    Args:
        sid (str): sDocId from database
        output_dir (str): Folder where .rej file will be created
    """
    try:
        if not sid:
            print("[WARN] SID is empty, skipping .rej file creation")
            return None
 
        # Ensure directory exists
        os.makedirs(output_dir, exist_ok=True)
 
        # Create file name
        file_name = f"{sid}.rej"
        file_path = os.path.join(output_dir, file_name)
 
        # Create empty .rej file (or add content if needed)
        with open(file_path, "w") as f:
            f.write(f"Rejected File for SID: {sid}\n")
 
        print(f"[OK] .rej file created: {file_path}")
        return file_path
 
    except Exception as e:
        print(f"[ERROR] Failed to create .rej file for SID {sid}: {e}")
        return None
#--------------------------------------------------------------------------
local_folder, downloaded_count = download_from_sftp(config_path)
print(f"[INFO] Total files downloaded from SFTP: {downloaded_count}")

documents_path = os.path.join(os.path.expanduser("~"), "Documents")
_completed_rel = result_dict.get("Export_Completed_FolderPath")
if not _completed_rel:
    print("[WARN] Export_Completed_FolderPath missing in Config.xlsx; sid-folder checks will be wrong.")
completed_folder = (_completed_rel or "")

# List files, map to DCN key, dedupe in one pass (dict.fromkeys keeps first-seen order; bare set() would not)
if os.path.isdir(path):
    unique_dcn_keys = list(
        dict.fromkeys(
            _dcn_key_from_filename(f)
            for f in os.listdir(path)
            if os.path.isfile(os.path.join(path, f))
        )
    )
else:
    unique_dcn_keys = []

print(f"Unique DCN keys ({len(unique_dcn_keys)}):", unique_dcn_keys)

for dcn_key in unique_dcn_keys:
    row = fetch_record(dcn_key)
    match_type = "exact"
    if not row:
        row = fetch_record_by_prefix(dcn_key)
        match_type = "prefix (LIKE)"
    if row:
        try:
            sid = row.sDocId
            print("sid",sid)
            rej_output_folder = result_dict.get("Export_Sympraxis_Path")
            if sid:
                 create_rej_file(sid, rej_output_folder)
 

   
        except Exception:
            sid = row[0] if row else None
        print(
            f"[DB MATCH] lookup_key={dcn_key!r} | "
            f"match={match_type} | sDocId={sid!r}"
        )
        sid_folder = os.path.join(completed_folder, str(sid))
        if not os.path.isdir(sid_folder):
            os.makedirs(sid_folder, exist_ok=True)
            print(f"[INFO] Created Completed sid folder: {sid_folder!r}")

        print(row.xmlAuditTrail)
        root = ET.fromstring(row.xmlAuditTrail)
        dcn_uuid_map = {}
        count=0
        q_row_count =sum(
            1 for row in root.findall("row")
            if "Q" in row.attrib
            )
        print("Row count having Q:",q_row_count)
        q_with_colon_count = sum(
            1 for row in root.findall("row")
            if row.get("Q") and ":" in row.get("Q")
            )
        print("Row count having Q with ':' :", q_with_colon_count)
        while count < q_with_colon_count:
            for row in root.findall("row"):
                q_value = row.get("Q")
                if q_value and ":" in q_value:
                    uuid_after_colon = q_value.split(":", 1)[1].strip()
                    dcn_before_colon = q_value.split(":", 1)[0].strip()
                    dcn_uuid_map[dcn_before_colon] = uuid_after_colon
                    print("UUID:", uuid_after_colon)
                    print("DCN Name:", dcn_before_colon)
                    count +=  1  
                    if count >= q_with_colon_count:
                        break

        print(f"[MAP for dcn_key={dcn_key!r}]", dcn_uuid_map)
        
        for dcn_before_colon, uuid_after_colon in dcn_uuid_map.items():
            try:
                # reject_file_by_uuid returns a dict: {"status": str|None, "status_code": int|None}
                api_result = reject_file_by_uuid(uuid_after_colon)
                status_code = api_result.get("status_code")
                api_status = api_result.get("status")

                if status_code != 200:
                    print("$"*10)
                    print("dcn before colon :",dcn_before_colon)
                    print("UUID",uuid_after_colon)
                    print("HTTP status_code:", status_code)
                    print("API status (document):", api_status)
                    print("Full API result:", api_result)
                    print("$"*10)
                    print("sending err mail here", status_code)
                    print("END")

                print(
                    f"[API] dcn_key={dcn_key!r} dcn_before_colon={dcn_before_colon!r} "
                    f"http_status={status_code} api_status={api_status!r}"
                )

                if status_code == 200:
                    dest_dir = os.path.join(sid_folder, dcn_before_colon)
                    os.makedirs(dest_dir, exist_ok=True)
                    move_name = dcn_before_colon + ".xlsx"
                    src = os.path.join(path, move_name)
                    if not os.path.isfile(src):
                        print(
                            f"[WARN] Not in Rejected (skip move): {dcn_before_colon!r} | "
                            f"dcn_key={dcn_key!r}"
                        )
                    else:
                        dest = os.path.join(dest_dir, os.path.basename(src))
                        try:
                            shutil.move(src, dest)
                            print(f"[MOVE] {move_name!r} -> {dest!r}")
                        except Exception as move_e:
                            print(f"[ERROR] Move failed {move_name!r}: {move_e}")

            except Exception as e:
                print(f"[API ERROR] dcn_key={dcn_key!r} dcn_before_colon={dcn_before_colon!r}: {e}")
                
    else:
        print(f"[DB NO MATCH] lookup_key={dcn_key!r}")

