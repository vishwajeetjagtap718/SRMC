#!/usr/bin/env python3
"""
Script to get all column names for a specific SharePoint list.
This will show the actual internal field names used by SharePoint.
"""

from sharepoint_utils import SharePointClient
from config.config import get_config
import requests
import json

# List ID to query
LIST_ID = "898b5ff7-23aa-4be1-83bc-fb92496fdcc5"

def get_list_columns(site_id: str, list_id: str, client: SharePointClient):
    """Get all columns from a SharePoint list."""
    print("=" * 80)
    print("SharePoint List Columns")
    print("=" * 80)
    print(f"List ID: {list_id}\n")
    
    headers = client._headers()
    
    # Get list columns
    columns_url = f"{client.graph_endpoint}/sites/{site_id}/lists/{list_id}/columns"
    
    try:
        response = requests.get(columns_url, headers=headers, timeout=60)
        response.raise_for_status()
        
        columns = response.json().get('value', [])
        
        print(f"Found {len(columns)} columns:\n")
        print(f"{'Display Name':<30} {'Internal Name':<30} {'Type':<20} {'Required':<10}")
        print("-" * 90)
        
        for col in columns:
            display_name = col.get('displayName', 'N/A')
            internal_name = col.get('name', 'N/A')
            col_type = col.get('text', {}).get('type', col.get('type', 'N/A'))
            if isinstance(col_type, dict):
                col_type = str(col_type)
            required = col.get('required', False)
            
            print(f"{display_name:<30} {internal_name:<30} {str(col_type):<20} {str(required):<10}")
        
        print("\n" + "=" * 80)
        print("Column Details (JSON):")
        print("=" * 80)
        print(json.dumps(columns, indent=2))
        
    except Exception as e:
        print(f"❌ Error fetching columns: {e}")
        if hasattr(e, 'response') and e.response is not None:
            print(f"Response: {e.response.text}")

def get_list_items_sample(site_id: str, list_id: str, client: SharePointClient):
    """Get a sample item to see actual field names in use."""
    print("\n" + "=" * 80)
    print("Sample List Item (to see actual field names)")
    print("=" * 80)
    
    headers = client._headers()
    
    # Get first item with fields expanded
    items_url = f"{client.graph_endpoint}/sites/{site_id}/lists/{list_id}/items?$expand=fields&$top=1"
    
    try:
        response = requests.get(items_url, headers=headers, timeout=60)
        response.raise_for_status()
        
        items = response.json().get('value', [])
        
        if items:
            item = items[0]
            fields = item.get('fields', {})
            
            print(f"\nFound {len(items)} item(s). Showing first item's fields:\n")
            print(f"{'Field Name':<30} {'Value':<50}")
            print("-" * 80)
            
            for field_name, field_value in sorted(fields.items()):
                # Truncate long values
                value_str = str(field_value)
                if len(value_str) > 50:
                    value_str = value_str[:47] + "..."
                print(f"{field_name:<30} {value_str:<50}")
        else:
            print("No items found in the list.")
            
    except Exception as e:
        print(f"❌ Error fetching items: {e}")
        if hasattr(e, 'response') and e.response is not None:
            print(f"Response: {e.response.text}")

if __name__ == "__main__":
    try:
        cfg = get_config()
        sharepoint_config = cfg["sharepoint"]
        
        client = SharePointClient(
            tenant_id=sharepoint_config.tenant_id,
            client_id=sharepoint_config.client_id,
            client_secret=sharepoint_config.client_secret,
            site_id=sharepoint_config.site_id,
            list_id=LIST_ID,
            completed_list_id=sharepoint_config.completed_list_id
        )
        
        # Get columns
        get_list_columns(sharepoint_config.site_id, LIST_ID, client)
        
        # Get sample item
        get_list_items_sample(sharepoint_config.site_id, LIST_ID, client)
        
    except Exception as e:
        print(f"❌ Error: {e}")
        import traceback
        traceback.print_exc()

