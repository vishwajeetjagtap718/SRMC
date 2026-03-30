#!/usr/bin/env python3
"""
Test script to list all accessible SharePoint sites.
This helps identify available sites and their IDs.
"""

from sharepoint_utils import SharePointClient
from config.config import get_config
import json

def list_all_sites():
    """List all accessible SharePoint sites."""
    
    try:
        # Load configuration
        cfg = get_config()
        sharepoint_config = cfg["sharepoint"]
        
        # Initialize SharePoint client
        client = SharePointClient(
            tenant_id=sharepoint_config.tenant_id,
            client_id=sharepoint_config.client_id,
            client_secret=sharepoint_config.client_secret,
            site_id=sharepoint_config.site_id,  # Not needed for listing sites
            list_id=sharepoint_config.list_id   # Not needed for listing sites
        )
        
        print("=" * 80)
        print("SharePoint Sites Listing")
        print("=" * 80)
        print(f"Tenant ID: {sharepoint_config.tenant_id}")
        print()
        
        headers = client._headers()
        import requests
        
        # Method 1: Get all sites
        print("🔍 Fetching all accessible sites...")
        print()
        
        sites_url = f"{client.graph_endpoint}/sites?$top=200"
        resp = requests.get(sites_url, headers=headers, timeout=60)
        
        if resp.status_code != 200:
            print(f"❌ Error: HTTP {resp.status_code}")
            print(f"Response: {resp.text}")
            return
        
        data = resp.json()
        sites = data.get('value', [])
        
        print(f"✅ Found {len(sites)} accessible site(s)")
        print()
        
        if not sites:
            print("⚠️  No sites found. Check your permissions and tenant configuration.")
            return
        
        # Display all sites
        print("=" * 80)
        print("All Accessible Sites:")
        print("=" * 80)
        print()
        
        for idx, site in enumerate(sites, 1):
            site_id = site.get('id', 'N/A')
            display_name = site.get('displayName', 'N/A')
            name = site.get('name', 'N/A')
            web_url = site.get('webUrl', 'N/A')
            description = site.get('description', '')
            
            print(f"Site #{idx}")
            print("-" * 80)
            print(f"  Display Name: {display_name}")
            print(f"  Name:         {name}")
            print(f"  Site ID:      {site_id}")
            print(f"  Web URL:      {web_url}")
            if description:
                print(f"  Description:  {description}")
            print()
        
        # Summary table
        print("=" * 80)
        print("Summary Table:")
        print("=" * 80)
        print(f"{'#':<4} {'Display Name':<40} {'Site ID':<50}")
        print("-" * 100)
        
        for idx, site in enumerate(sites, 1):
            site_id = site.get('id', 'N/A')
            display_name = site.get('displayName', 'N/A')
            # Truncate if too long
            if len(display_name) > 38:
                display_name = display_name[:35] + "..."
            if len(site_id) > 48:
                site_id = site_id[:45] + "..."
            print(f"{idx:<4} {display_name:<40} {site_id:<50}")
        
        print()
        
        # Search for specific site name
        search_name = "SRMC OCR Bot"
        print("=" * 80)
        print(f"Searching for site containing: '{search_name}'")
        print("=" * 80)
        print()
        
        matching_sites = []
        for site in sites:
            display_name = site.get('displayName', '').lower()
            name = site.get('name', '').lower()
            if search_name.lower() in display_name or search_name.lower() in name:
                matching_sites.append(site)
        
        if matching_sites:
            print(f"✅ Found {len(matching_sites)} matching site(s):")
            print()
            for site in matching_sites:
                print(f"  • {site.get('displayName')}")
                print(f"    Site ID: {site.get('id')}")
                print(f"    Web URL: {site.get('webUrl')}")
                print()
        else:
            print(f"❌ No sites found matching '{search_name}'")
            print()
            print("Available site names:")
            for site in sites[:10]:  # Show first 10
                print(f"  - {site.get('displayName')}")
            if len(sites) > 10:
                print(f"  ... and {len(sites) - 10} more")
        
        print()
        print("=" * 80)
        print("Test completed successfully!")
        print("=" * 80)
        print()
        print("📝 Next Steps:")
        print("  1. Find your site name from the list above")
        print("  2. Use the site ID in your configuration")
        print("  3. Or update test_sharepoint_query.py with the correct site name")
        
    except Exception as e:
        print(f"❌ Error: {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    list_all_sites()

