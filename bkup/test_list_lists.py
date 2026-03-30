#!/usr/bin/env python3
"""
Test script to list all lists in a SharePoint site.
"""

from sharepoint_utils import SharePointClient
from config.config import get_config
import requests

def list_all_lists():
    """List all lists in the SharePoint site."""
    
    try:
        # Load configuration
        cfg = get_config()
        sharepoint_config = cfg["sharepoint"]
        print(sharepoint_config)
        
        # Initialize SharePoint client
        client = SharePointClient(
            tenant_id=sharepoint_config.tenant_id,
            client_id=sharepoint_config.client_id,
            client_secret=sharepoint_config.client_secret,
            site_id=sharepoint_config.site_id,
            list_id=sharepoint_config.list_id,
            completed_list_id=sharepoint_config.completed_list_id
        )
        
        print("=" * 80)
        print("SharePoint Lists Listing")
        print("=" * 80)
        print(f"Site ID: {sharepoint_config.site_id}")
        print()
        
        headers = client._headers()
        
        # Get all lists in the site
        print("🔍 Fetching all lists from the site...")
        print()
        
        lists_url = f"{client.graph_endpoint}/sites/{sharepoint_config.site_id}/lists"
        resp = requests.get(lists_url, headers=headers, timeout=60)
        
        if resp.status_code != 200:
            print(f"❌ Error: HTTP {resp.status_code}")
            print(f"Response: {resp.text}")
            print()
            print("Troubleshooting:")
            print(f"  - Site ID: {sharepoint_config.site_id}")
            print(f"  - URL: {lists_url}")
            return
        
        data = resp.json()
        lists = data.get('value', [])
        
        print(f"✅ Found {len(lists)} list(s) in the site")
        print()
        
        if not lists:
            print("⚠️  No lists found in this site.")
            return
        
        # Display all lists
        print("=" * 80)
        print("All Lists in Site:")
        print("=" * 80)
        print()
        
        for idx, lst in enumerate(lists, 1):
            list_id = lst.get('id', 'N/A')
            display_name = lst.get('displayName', 'N/A')
            name = lst.get('name', 'N/A')
            description = lst.get('description', '')
            list_template = lst.get('list', {}).get('template', 'N/A')
            web_url = lst.get('webUrl', 'N/A')
            
            print(f"List #{idx}")
            print("-" * 80)
            print(f"  Display Name: {display_name}")
            print(f"  Name:         {name}")
            print(f"  List ID:      {list_id}")
            print(f"  Template:     {list_template}")
            print(f"  Web URL:      {web_url}")
            if description:
                print(f"  Description:  {description}")
            print()
        
        # Summary table
        print("=" * 80)
        print("Summary Table:")
        print("=" * 80)
        print(f"{'#':<4} {'Display Name':<40} {'List ID':<50}")
        print("-" * 100)
        
        for idx, lst in enumerate(lists, 1):
            list_id = lst.get('id', 'N/A')
            display_name = lst.get('displayName', 'N/A')
            # Truncate if too long
            if len(display_name) > 38:
                display_name = display_name[:35] + "..."
            if len(list_id) > 48:
                list_id = list_id[:45] + "..."
            print(f"{idx:<4} {display_name:<40} {list_id:<50}")
        
        print()
        
        # Show the list from config if it exists
        if sharepoint_config.list_id:
            print("=" * 80)
            print(f"Config List ID: {sharepoint_config.list_id}")
            print("=" * 80)
            
            found = False
            for lst in lists:
                if lst.get('id') == sharepoint_config.list_id:
                    found = True
                    print(f"✅ Found in site!")
                    print(f"   Display Name: {lst.get('displayName')}")
                    print(f"   Name: {lst.get('name')}")
                    break
            
            if not found:
                print(f"❌ List ID from config not found in this site")
                print(f"   Please check if the list ID is correct")
        
        print()
        print("=" * 80)
        print("Test completed successfully!")
        print("=" * 80)
        
    except Exception as e:
        print(f"❌ Error: {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    list_all_lists()

