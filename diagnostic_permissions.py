#!/usr/bin/env python3
"""
Diagnostic script to check Office 365 API permissions and configuration.
"""

import json
import sys
from office365_api import Office365DistributionList

CONFIG_FILE = f"{os.environ.get('HOME')}/.o365_config.json"

def check_config():
    """Check if configuration file is properly set up."""
    print("="*60)
    print("CHECKING CONFIGURATION")
    print("="*60)

    try:
        with open(CONFIG_FILE, 'r') as f:
            config = json.load(f)

        print("✓ Configuration file found")

        if config.get('tenant_id'):
            print(f"✓ Tenant ID: {config['tenant_id'][:8]}...")
        else:
            print("✗ Tenant ID missing!")
            return False

        if config.get('client_id'):
            print(f"✓ Client ID: {config['client_id'][:8]}...")
        else:
            print("✗ Client ID missing!")
            return False

        if config.get('client_secret'):
            print("✓ Client Secret: configured (app-only mode)")
            print("  → Will use Application permissions")
        else:
            print("✓ No Client Secret (interactive mode)")
            print("  → Will use Delegated permissions")

        return True

    except FileNotFoundError:
        print(f"✗ Configuration file '{CONFIG_FILE}' not found!")
        return False
    except json.JSONDecodeError:
        print("✗ Configuration file is not valid JSON!")
        return False

def test_authentication():
    """Test authentication."""
    print("\n" + "="*60)
    print("TESTING AUTHENTICATION")
    print("="*60)

    try:
        o365 = Office365DistributionList()
        if o365.authenticate():
            print("✓ Authentication successful!")
            return o365
        else:
            print("✗ Authentication failed!")
            return None
    except Exception as e:
        print(f"✗ Authentication error: {e}")
        return None

def test_permissions(o365):
    """Test API permissions."""
    print("\n" + "="*60)
    print("TESTING API PERMISSIONS")
    print("="*60)

    try:
        # Try to list distribution lists
        print("Attempting to read distribution lists...")
        lists = o365.get_distribution_lists()
        print(f"✓ Successfully read {len(lists)} distribution lists")
        return True
    except Exception as e:
        print(f"✗ Failed to read distribution lists")
        print(f"   Error: {e}")

        if "403" in str(e) or "Authorization_RequestDenied" in str(e):
            print("\n" + "!"*60)
            print("PERMISSIONS ERROR")
            print("!"*60)
            print("Your app is authenticated but lacks permissions.")
            print("\nYou need to:")
            print("1. Go to Azure Portal > App registrations > Your app")
            print("2. Go to API permissions")
            print("3. Add Application permissions (not Delegated):")
            print("   - Group.ReadWrite.All")
            print("   - User.Read.All")
            print("4. Click 'Grant admin consent'")
            print("\nSee 'fix_permissions.md' for detailed instructions.")

        return False

def main():
    print("\n" + "="*60)
    print("OFFICE 365 PERMISSIONS DIAGNOSTIC")
    print("="*60 + "\n")

    # Check configuration
    if not check_config():
        print("\n✗ Configuration check failed!")
        print("Please fix your o365_config.json file.")
        sys.exit(1)

    # Test authentication
    o365 = test_authentication()
    if not o365:
        print("\n✗ Authentication failed!")
        print("Please check your credentials in o365_config.json")
        sys.exit(1)

    # Test permissions
    if not test_permissions(o365):
        print("\n✗ Permissions test failed!")
        print("\nSee 'fix_permissions.md' for instructions on how to fix this.")
        sys.exit(1)

    print("\n" + "="*60)
    print("✓ ALL CHECKS PASSED!")
    print("="*60)
    print("Your Office 365 integration is properly configured.")
    print("\nYou can now use:")
    print("  python3 test_o365.py")
    print("  python3 mail_dist_list_update.py --sync-distlist 'List Name'")

if __name__ == "__main__":
    main()
