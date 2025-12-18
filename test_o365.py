#!/usr/bin/env python3
"""
Simple test script for Office 365 API connection.
"""

from office365_api import Office365DistributionList

def main():
    print("Testing Office 365 API connection...")
    print("="*60)

    # Create API instance
    o365 = Office365DistributionList()

    # Authenticate (will automatically use client_secret since it's configured)
    if not o365.authenticate():
        print("Authentication failed!")
        return

    # List all distribution lists
    print("\nFetching distribution lists...")
    lists = o365.get_distribution_lists()

    print(f"\nFound {len(lists)} distribution lists:")
    print("="*60)
    for dl in lists:
        print(f"  • {dl['displayName']}")
        print(f"    Email: {dl.get('mail', 'N/A')}")
        print(f"    ID: {dl['id']}")
        print()

if __name__ == "__main__":
    main()
