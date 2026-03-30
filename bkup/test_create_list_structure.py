#!/usr/bin/env python3
"""
Script to create/verify the column structure for SharePoint list.
This will check if required columns exist and create them if missing.

Required Columns:
- Title (default - keep)
- File ID (fileid - Single line of text)
- Filename (filename - Single line of text)
- Base 64 GUID (base64guid - Single line of text)
- Approved Status (approvedstatus - Single line of text)
- Processing Status (processingstatus - Single line of text)
- XML (xml - Multiple lines of text)
- Output file name (outputfilename - Single line of text)
- Created At (createdat - DateTime)
- Updated At (updatedat - DateTime)
- Retry Count (retrycount - Number)
"""

from sharepoint_utils import SharePointClient
from config.config import get_config
import requests
import json

# List ID to work with
LIST_ID = "898b5ff7-23aa-4be1-83bc-fb92496fdcc5"

# Column definitions
REQUIRED_COLUMNS = {
    'Title': {
        'internal_name': 'Title',
        'type': 'text',
        'required': True,
        'is_default': True  # Default SharePoint column
    },
    'File ID': {
        'internal_name': 'fileid',
        'type': 'text',  # Single line of text
        'required': False,
        'is_default': False
    },
    'Filename': {
        'internal_name': 'filename',
        'type': 'text',  # Single line of text
        'required': False,
        'is_default': False
    },
    'Base 64 GUID': {
        'internal_name': 'base64guid',
        'type': 'text',  # Single line of text
        'required': False,
        'is_default': False
    },
    'Approved Status': {
        'internal_name': 'approvedstatus',
        'type': 'text',  # Single line of text
        'required': False,
        'is_default': False
    },
    'Processing Status': {
        'internal_name': 'processingstatus',
        'type': 'text',  # Single line of text
        'required': False,
        'is_default': False
    },
    'XML': {
        'internal_name': 'xml',
        'type': 'note',  # Multiple lines of text
        'required': False,
        'is_default': False
    },
    'Output File Name': {
        'internal_name': 'outputfilename',
        'type': 'text',  # Single line of text
        'required': False,
        'is_default': False
    },
    'Created At': {
        'internal_name': 'createdat',
        'type': 'datetime',
        'required': False,
        'is_default': False
    },
    'Updated At': {
        'internal_name': 'updatedat',
        'type': 'datetime',
        'required': False,
        'is_default': False
    },
    'Retry Count': {
        'internal_name': 'retrycount',
        'type': 'number',
        'required': False,
        'is_default': False
    }
    ,
    'Input Folder Path': {
        'internal_name': 'inputfolderpath',
        'type': 'text',
        'required': False,
        'is_default': False
    },
    'Output Folder Path': {
        'internal_name': 'outputfolderpath',
        'type': 'text',
        'required': False,
        'is_default': False
    },
    'Error Message': {
        'internal_name': 'errormessage',
        'type': 'text',
        'required': False,
        'is_default': False
    }
    
}

def get_list_columns(site_id: str, list_id: str, client: SharePointClient):
    """Get all columns from a SharePoint list."""
    headers = client._headers()
    url = f"{client.graph_endpoint}/sites/{site_id}/lists/{list_id}/columns"
    
    resp = requests.get(url, headers=headers, timeout=60)
    if resp.status_code == 200:
        return resp.json().get('value', [])
    else:
        print(f"❌ Error getting columns: HTTP {resp.status_code}")
        print(f"Response: {resp.text}")
        return []

def delete_column(site_id: str, list_id: str, column_id: str, column_name: str, client: SharePointClient):
    """Delete a column from SharePoint list."""
    headers = client._headers()
    url = f"{client.graph_endpoint}/sites/{site_id}/lists/{list_id}/columns/{column_id}"
    
    try:
        resp = requests.delete(url, headers=headers, timeout=60)
        
        if resp.status_code in [200, 204]:
            print(f"  ✅ Deleted column: {column_name}")
            return True
        else:
            print(f"  ❌ Failed to delete {column_name}: HTTP {resp.status_code}")
            print(f"     Response: {resp.text}")
            return False
    except Exception as e:
        print(f"  ❌ Error deleting {column_name}: {e}")
        return False

def create_column(site_id: str, list_id: str, column_def: dict, client: SharePointClient):
    """Create a column in SharePoint list."""
    headers = client._headers()
    headers["Content-Type"] = "application/json"
    
    url = f"{client.graph_endpoint}/sites/{site_id}/lists/{list_id}/columns"
    
    # Build column definition based on type
    column_name = column_def['internal_name']
    display_name = column_def.get('display_name', column_name)
    column_type = column_def['type']
    
    payload = {
        "name": column_name,
        "displayName": display_name
    }
    
    # Add type-specific properties
    if column_type == 'text':
        # Single line of text
        payload["text"] = {
            "allowMultipleLines": False,
            "maxLength": 255
        }
        payload["indexed"] = True  # Enable indexing for single-line text
    elif column_type == 'number':
        payload["number"] = {}
        payload["indexed"] = True  # Enable indexing for number
    elif column_type == 'choice':
        payload["choice"] = {
            "allowTextEntry": False,
            "choices": column_def.get('choices', []),
            "displayAs": "dropDownMenu"
        }
        payload["indexed"] = True  # Enable indexing for choice
    elif column_type == 'note':
        # Multiple lines of text (Note fields cannot be indexed in SharePoint)
        payload["text"] = {
            "allowMultipleLines": True,
            "maxLength": 10000
        }
        payload["indexed"] = False  # Note fields cannot be indexed
    elif column_type == 'datetime':
        payload["dateTime"] = {
            "format": "dateTime"
        }
        payload["indexed"] = True  # Enable indexing for datetime
    
    try:
        resp = requests.post(url, headers=headers, json=payload, timeout=60)
        
        if resp.status_code in [200, 201]:
            created_col = resp.json()
            print(f"  ✅ Created column: {display_name} ({column_name})")
            return True
        else:
            print(f"  ❌ Failed to create {display_name}: HTTP {resp.status_code}")
            print(f"     Response: {resp.text}")
            return False
    except Exception as e:
        print(f"  ❌ Error creating {display_name}: {e}")
        return False

def verify_and_create_structure():
    """Verify and create the required column structure."""
    
    try:
        # Load configuration
        cfg = get_config()
        sharepoint_config = cfg["sharepoint"]
        site_id = sharepoint_config.site_id
        
        # Initialize SharePoint client
        client = SharePointClient(
            tenant_id=sharepoint_config.tenant_id,
            client_id=sharepoint_config.client_id,
            client_secret=sharepoint_config.client_secret,
            site_id=site_id,
            list_id=LIST_ID,
            completed_list_id=sharepoint_config.completed_list_id
        )
        
        print("=" * 80)
        print("SharePoint List Structure Setup")
        print("=" * 80)
        print(f"Site ID: {site_id}")
        print(f"List ID: {LIST_ID}")
        print()
        
        # Get list info
        headers = client._headers()
        list_info_url = f"{client.graph_endpoint}/sites/{site_id}/lists/{LIST_ID}"
        resp = requests.get(list_info_url, headers=headers, timeout=60)
        
        if resp.status_code != 200:
            print(f"❌ Error: Cannot access list. HTTP {resp.status_code}")
            print(f"Response: {resp.text}")
            return
        
        list_info = resp.json()
        print(f"List Name: {list_info.get('displayName', 'N/A')}")
        print()
        
        # Get existing columns
        print("🔍 Checking existing columns...")
        existing_columns = get_list_columns(site_id, LIST_ID, client)
        
        print(f"   Found {len(existing_columns)} existing columns")
        print()
        
        # Get required internal names (lowercase for comparison)
        required_internal_names = {col_def['internal_name'].lower() for col_def in REQUIRED_COLUMNS.values()}
        required_internal_names.add('title')  # Keep Title
        
        # Delete existing non-default columns
        print("=" * 80)
        print("Deleting existing columns (keeping Title)...")
        print("=" * 80)
        print()
        
        columns_to_delete = []
        for col in existing_columns:
            col_name = col.get('name', '').lower()
            col_id = col.get('id', '')
            display_name = col.get('displayName', col_name)
            
            # Skip Title and system columns
            if col_name == 'title' or col.get('readOnly', False) or col.get('hidden', False):
                print(f"  ⏭️  Skipping: {display_name} ({col_name}) - Default/System column")
                continue
            
            # Delete if not in required columns
            if col_name not in required_internal_names:
                columns_to_delete.append((col_id, col_name, display_name))
        
        if columns_to_delete:
            for col_id, col_name, display_name in columns_to_delete:
                delete_column(site_id, LIST_ID, col_id, display_name, client)
            print()
            print("✅ Column deletion completed!")
            print()
        else:
            print("  ℹ️  No columns to delete")
            print()
        
        # Get columns again after deletion
        print("🔍 Checking columns after deletion...")
        existing_columns = get_list_columns(site_id, LIST_ID, client)
        
        # Create a map of existing columns by internal name
        existing_column_map = {}
        for col in existing_columns:
            col_name = col.get('name', '').lower()
            existing_column_map[col_name] = col
        
        print(f"   Found {len(existing_columns)} columns remaining")
        print()
        
        # Check which columns need to be created
        print("=" * 80)
        print("Column Status:")
        print("=" * 80)
        
        missing_columns = []
        for display_name, column_def in REQUIRED_COLUMNS.items():
            internal_name = column_def['internal_name'].lower()
            is_default = column_def.get('is_default', False)
            
            if internal_name in existing_column_map:
                col = existing_column_map[internal_name]
                print(f"  ✅ {display_name:25} ({internal_name:20}) - EXISTS")
            elif is_default:
                print(f"  ℹ️  {display_name:25} ({internal_name:20}) - DEFAULT (should exist)")
            else:
                print(f"  ❌ {display_name:25} ({internal_name:20}) - MISSING")
                missing_columns.append((display_name, column_def))
        
        print()
        
        # Create all required columns
        if missing_columns:
            print("=" * 80)
            print(f"Creating {len(missing_columns)} column(s)...")
            print("=" * 80)
            print()
            
            for display_name, column_def in missing_columns:
                column_def['display_name'] = display_name
                create_column(site_id, LIST_ID, column_def, client)
            
            print()
            print("✅ Column creation completed!")
            print()
        else:
            print("=" * 80)
            print("✅ All required columns already exist!")
            print("=" * 80)
        
        # Final verification
        print()
        print("🔍 Final verification...")
        existing_columns = get_list_columns(site_id, LIST_ID, client)
        existing_column_map = {}
        for col in existing_columns:
            col_name = col.get('name', '').lower()
            existing_column_map[col_name] = col
        
        print()
        print("=" * 80)
        print("Final Column Status:")
        print("=" * 80)
        
        all_found = True
        for display_name, column_def in REQUIRED_COLUMNS.items():
            internal_name = column_def['internal_name'].lower()
            is_default = column_def.get('is_default', False)
            
            if internal_name in existing_column_map:
                print(f"  ✅ {display_name:25} ({internal_name:20})")
            elif is_default:
                print(f"  ℹ️  {display_name:25} ({internal_name:20}) - DEFAULT")
            else:
                print(f"  ❌ {display_name:25} ({internal_name:20}) - STILL MISSING")
                all_found = False
        
        if all_found:
            print()
            print("=" * 80)
            print("✅ All required columns are present!")
            print("=" * 80)
        else:
            print()
            print("⚠️  Some columns are still missing. Please check permissions.")
        
        # Show all columns
        print()
        print("=" * 80)
        print("All Columns in List:")
        print("=" * 80)
        for col in existing_columns:
            col_name = col.get('name', 'N/A')
            display_name = col.get('displayName', col_name)
            col_type = col.get('text', col.get('number', col.get('choice', col.get('dateTime', 'unknown'))))
            print(f"  - {display_name:30} ({col_name:20}) - Type: {str(col_type)[:30]}")
        
    except Exception as e:
        print(f"❌ Error: {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    verify_and_create_structure()

