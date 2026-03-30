#!/usr/bin/env python3
"""
Test script to query SharePoint list and display field names and values.
This will help identify the actual internal field names used in SharePoint.

Expected Columns in SharePoint List:
- Title
- ID
- Filename
- Base 64 GUID
- Approved Status
- Processing Status
- XML
- Created At
- Updated At
"""

from sharepoint_utils import SharePointClient
from config.config import get_config
import json
import requests

def find_site_by_name(site_name: str, tenant_id: str, client: SharePointClient) -> str:
    """Find SharePoint site by name and return its site_id."""
    print(f"🔍 Searching for site: '{site_name}'...")
    
    headers = client._headers()
    
    # Search for sites
    # Option 1: Search by display name
    search_url = f"{client.graph_endpoint}/sites?$search=\"{site_name}\""
    resp = requests.get(search_url, headers=headers, timeout=60)
    
    if resp.status_code == 200:
        sites = resp.json().get('value', [])
        for site in sites:
            if site.get('displayName') == site_name or site.get('name') == site_name:
                site_id = site.get('id')
                print(f"✅ Found site: {site_name}")
                print(f"   Site ID: {site_id}")
                print(f"   Web URL: {site.get('webUrl', 'N/A')}")
                return site_id
    
    # Option 2: Search all sites
    print("   Trying alternative search method...")
    all_sites_url = f"{client.graph_endpoint}/sites?$filter=displayName eq '{site_name}'"
    resp = requests.get(all_sites_url, headers=headers, timeout=60)
    
    if resp.status_code == 200:
        sites = resp.json().get('value', [])
        if sites:
            site_id = sites[0].get('id')
            print(f"✅ Found site: {site_name}")
            print(f"   Site ID: {site_id}")
            return site_id
    
    # Option 3: List all sites and search manually
    print("   Listing all accessible sites...")
    all_sites_url = f"{client.graph_endpoint}/sites?$top=100"
    resp = requests.get(all_sites_url, headers=headers, timeout=60)
    
    if resp.status_code == 200:
        sites = resp.json().get('value', [])
        print(f"   Found {len(sites)} accessible sites")
        for site in sites:
            display_name = site.get('displayName', '')
            name = site.get('name', '')
            if site_name.lower() in display_name.lower() or site_name.lower() in name.lower():
                site_id = site.get('id')
                print(f"✅ Found matching site: {display_name}")
                print(f"   Site ID: {site_id}")
                print(f"   Web URL: {site.get('webUrl', 'N/A')}")
                return site_id
    
    raise Exception(f"Site '{site_name}' not found. Please check the site name and permissions.")

def find_list_in_site(site_id: str, list_name: str, client: SharePointClient) -> str:
    """Find list by name in a site and return its list_id."""
    print(f"🔍 Searching for list in site...")
    
    headers = client._headers()
    
    # Get all lists in the site
    lists_url = f"{client.graph_endpoint}/sites/{site_id}/lists"
    resp = requests.get(lists_url, headers=headers, timeout=60)
    
    if resp.status_code == 200:
        lists = resp.json().get('value', [])
        print(f"   Found {len(lists)} lists in site")
        
        for lst in lists:
            display_name = lst.get('displayName', '')
            name = lst.get('name', '')
            list_id = lst.get('id')
            print(f"   - {display_name} (ID: {list_id})")
            
            if list_name and (list_name.lower() in display_name.lower() or list_name.lower() in name.lower()):
                print(f"✅ Found list: {display_name}")
                print(f"   List ID: {list_id}")
                return list_id
        
        # If no list name specified, return the first list or use config
        if lists:
            first_list = lists[0]
            print(f"✅ Using first list: {first_list.get('displayName')}")
            print(f"   List ID: {first_list.get('id')}")
            return first_list.get('id')
    
    raise Exception(f"Could not retrieve lists from site. HTTP {resp.status_code}")

def test_query_sharepoint_list():
    """Query SharePoint list and display all field names and sample values."""
    
    try:
        # Load configuration
        cfg = get_config()
        sharepoint_config = cfg["sharepoint"]
        
        # Use the specific list ID provided
        list_id = "be20c144-4059-4082-a32b-c2b5f9f806c8"
        site_id = sharepoint_config.site_id
        
        # Initialize SharePoint client
        client = SharePointClient(
            tenant_id=sharepoint_config.tenant_id,
            client_id=sharepoint_config.client_id,
            client_secret=sharepoint_config.client_secret,
            site_id=site_id,
            list_id=list_id
        )
        
        print("=" * 80)
        print("SharePoint List Query Test - SRMC OCR Bot")
        print("=" * 80)
        print(f"Site ID: {site_id}")
        print(f"List ID: {list_id}")
        print()
        
        print("Expected Columns:")
        print("  - Title")
        print("  - ID")
        print("  - Filename")
        print("  - Base 64 GUID")
        print("  - Approved Status")
        print("  - Processing Status")
        print("  - XML")
        print("  - Created At")
        print("  - Updated At")
        print()
        
        # First, get list info to show list name
        list_info_url = f"{client.graph_endpoint}/sites/{site_id}/lists/{list_id}"
        headers = client._headers()
        resp = requests.get(list_info_url, headers=headers, timeout=60)
        
        if resp.status_code == 200:
            list_info = resp.json()
            print(f"List Name: {list_info.get('displayName', 'N/A')}")
            print(f"List Template: {list_info.get('list', {}).get('template', 'N/A')}")
            print()
        
        # Query all items from the list
        url = f"{client.graph_endpoint}/sites/{site_id}/lists/{list_id}/items?$expand=fields&$top=5"
        
        headers = client._headers()
        
        print("Fetching items from SharePoint list...")
        print()
        
        resp = requests.get(url, headers=headers, timeout=60)
        
        if resp.status_code != 200:
            print(f"❌ Error: HTTP {resp.status_code}")
            print(f"Response: {resp.text}")
            print()
            print("Troubleshooting:")
            print(f"  - Site ID: {site_id}")
            print(f"  - List ID: {list_id}")
            print(f"  - URL: {url}")
            return
        
        data = resp.json()
        items = data.get('value', [])
        
        print(f"✅ Found {len(items)} item(s) in the list")
        print()
        
        if not items:
            print("⚠️  No items found in the list. Please add at least one item to test.")
            print()
            print("To test, you can:")
            print("  1. Manually add an item in SharePoint")
            print("  2. Or the script will create one automatically when processing files")
            return
        
        # Display field information for each item
        for idx, item in enumerate(items, 1):
            print(f"{'=' * 80}")
            print(f"Item #{idx}")
            print(f"{'=' * 80}")
            
            # Get the item ID (system field)
            item_id = item.get('id', 'N/A')
            print(f"System Item ID: {item_id}")
            print()
            
            # Get all fields
            fields = item.get('fields', {})
            
            print("Internal Field Names (API) and Values:")
            print("-" * 80)
            
            # Expected field mappings (display name -> possible internal names)
            expected_fields = {
                'Title': ['title'],
                'ID': [ 'id'],
                'Filename': ['filename'],
                'Base 64 GUID': ['base64guid'],
                'Approved Status': ['approvedstatus'],
                'Processing Status': ['processingstatus'],
                'XML': ['xml'],
                'Created At': ['createdat'],
                'Updated At': ['updatedat']
            }
            
            # Display all fields with their values
            found_fields = {}
            for field_name, field_value in sorted(fields.items()):
                # Truncate long values for display
                display_value = str(field_value)
                if len(display_value) > 100:
                    display_value = display_value[:100] + "..."
                
                # Try to match with expected fields
                matched_display = None
                for display_name, possible_internals in expected_fields.items():
                    if field_name in possible_internals:
                        matched_display = display_name
                        break
                
                if matched_display:
                    print(f"  {field_name:30} = {display_value:50} [→ {matched_display}]")
                    found_fields[matched_display] = field_name
                else:
                    print(f"  {field_name:30} = {display_value:50} [→ ? Unknown]")
            
            print()
            
            # Show mapping summary
            print("Field Name Mapping (Display Name → Internal API Name):")
            print("-" * 80)
            for display_name in ['Title', 'ID', 'Filename', 'Base 64 GUID', 'Approved Status', 
                                 'Processing Status', 'XML', 'Created At', 'Updated At']:
                internal_name = found_fields.get(display_name, 'NOT FOUND')
                status = "✅" if internal_name != 'NOT FOUND' else "❌"
                print(f"  {status} {display_name:25} → {internal_name}")
            
            print()
            
            # Also show the raw JSON structure for the first item
            if idx == 1:
                print("Raw JSON Structure (first item only):")
                print("-" * 80)
                print(json.dumps(item, indent=2, default=str))
                print()
        
        # Summary of all unique field names found
        print("=" * 80)
        print("Summary: All Internal Field Names Found")
        print("=" * 80)
        
        all_field_names = set()
        for item in items:
            fields = item.get('fields', {})
            all_field_names.update(fields.keys())
        
        print(f"Total unique field names: {len(all_field_names)}")
        print()
        print("Internal Field Names (alphabetical):")
        for field_name in sorted(all_field_names):
            print(f"  - {field_name}")
        
        print()
        print("=" * 80)
        print("Test completed successfully!")
        print("=" * 80)
        print()
        print("📝 Next Steps:")
        print("  1. Review the field name mappings above")
        print("  2. Share the output to update the code with correct internal field names")
        print("  3. The code will be updated to match your SharePoint list structure")
        
    except Exception as e:
        print(f"❌ Error: {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    test_query_sharepoint_list()

