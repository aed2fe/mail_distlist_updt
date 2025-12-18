#!/usr/bin/env python3
"""
Extract email addresses and kindergarten groups from the address list.

This script reads an Excel file and extracts:
- Column A: Kindergarten Group
- Column X: Email Address 1
- Column Y: Email Address 2

The results are saved to a CSV file and can be synced with Microsoft 365 distribution lists.
"""

from calendar import c
import csv
from collections import defaultdict
import argparse
import sys
import os

CONFIG_FILE = f"{os.environ.get('HOME')}/.o365_config.json"
# Check for openpyxl availability
try:
    from openpyxl import load_workbook
except ImportError:
    print("Error: openpyxl is not installed!", file=sys.stderr)
    print("\nPlease install it using one of these methods:", file=sys.stderr)
    print("  1. Run: python3 -m pip install --user openpyxl", file=sys.stderr)
    print("  2. Run: pip3 install --user openpyxl", file=sys.stderr)
    print("  3. Run: sudo apt-get install python3-openpyxl (on Debian/Ubuntu)", file=sys.stderr)
    print("  4. Run the setup script: ./setup.sh", file=sys.stderr)
    print("\nSee INSTALL.md for more detailed instructions.", file=sys.stderr)
    sys.exit(1)


def extract_email_data(excel_file):
    """
    Extract kindergarten groups and email addresses from the Excel file.

    Args:
        excel_file (str): Path to the Excel file

    Returns:
        list: List of dictionaries containing group and email information
    """
    # Load the workbook
    workbook = load_workbook(excel_file, data_only=True)
    sheet = workbook.active

    # Store the extracted data
    email_data = []

    # Iterate through rows (skip header row)
    # Assuming row 1 contains headers
    for row_idx, row in enumerate(sheet.iter_rows(min_row=2, values_only=True), start=2):
        kindergarten_group = row[0] if len(row) > 0 else None  # Column A (index 0)
        email1 = row[23] if len(row) > 23 else None  # Column X (index 23)
        email2 = row[24] if len(row) > 24 else None  # Column Y (index 24)

        # Skip rows without a kindergarten group
        if not kindergarten_group:
            continue

        # Add email1 if it exists
        if email1 and str(email1).strip():
            email_data.append({
                'group': str(kindergarten_group).strip(),
                'email': str(email1).strip().lower(),
                'row': row_idx
            })

        # Add email2 if it exists
        if email2 and str(email2).strip():
            email_data.append({
                'group': str(kindergarten_group).strip(),
                'email': str(email2).strip().lower(),
                'row': row_idx
            })

    return email_data


def save_to_csv(email_data, output_file='email_list.csv'):
    """Save the extracted data to a CSV file."""
    with open(output_file, 'w', newline='', encoding='utf-8') as csvfile:
        fieldnames = ['group', 'email', 'row']
        writer = csv.DictWriter(csvfile, fieldnames=fieldnames)

        writer.writeheader()
        for item in email_data:
            writer.writerow(item)

    print(f"Data saved to {output_file}")


def group_by_kindergarten(email_data):
    """Group emails by kindergarten group."""
    grouped = defaultdict(list)
    for item in email_data:
        grouped[item['group']].append(item['email'])
    return dict(grouped)


def sync_with_office365(grouped_emails, distlist_name, dry_run=True):
    """
    Sync email addresses with Microsoft 365 distribution list.

    Args:
        grouped_emails: Dictionary of group names to email lists
        distlist_name: Name or email of the distribution list to sync
        dry_run: If True, only show what would be changed without making changes
    """
    try:
        from office365_api import Office365DistributionList
    except ImportError:
        print("Error: office365_api.py not found!", file=sys.stderr)
        return

    # Initialize Office 365 API
    o365 = Office365DistributionList(config_file=CONFIG_FILE)

    # Authenticate (automatically uses best method)
    print("\nAuthenticating with Microsoft 365...")
    if not o365.authenticate():
        print("Authentication failed!", file=sys.stderr)
        return

    # Find the distribution list
    print(f"\nLooking for distribution list: {distlist_name}")
    dist_list = o365.find_distribution_list(distlist_name)
    if dist_list:
        print(f"Distribution List id: {dist_list['id']}")
        member = o365.get_distribution_list_members(dist_list['id'])
        print(f"List member: {member}")

        for group, emails in sorted(grouped_emails.items()):
            if group == distlist_name:
                print(f"\n{group}:")
                target_set = set(member)
                root_set = set(emails)

                to_be_removed = target_set - root_set
                to_be_added = root_set - target_set

                print(f"to be added: {to_be_added}")
                print(f"to be removed: {to_be_removed}")


def check_email_in_distlist(distlist_name, email):
    try:
        from office365_api import Office365DistributionList
    except ImportError:
        print("Error: office365_api.py not found!", file=sys.stderr)
        return

    # Initialize Office 365 API
    o365 = Office365DistributionList(config_file=CONFIG_FILE)

    # Authenticate (automatically uses best method)
    print("\nAuthenticating with Microsoft 365...")
    if not o365.authenticate():
        print("Authentication failed!", file=sys.stderr)
        return

    member = None
    dist_list = o365.find_distribution_list(distlist_name)
    if dist_list:
        print(f"Distribution List id: {dist_list['id']}")
        member = o365.get_distribution_list_members(dist_list['id'])

    if email in member:
        print(f"Email {email} is already in the distribution list.")
    else:
        print(f"Email {email} is not in the distribution list.")

def main():
    parser = argparse.ArgumentParser(
        description='Extract email addresses and kindergarten groups from an Excel file and sync with Office 365.',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  # Extract emails only
  %(prog)s input.xlsx

  # Extract and show sync preview with Office 365
  %(prog)s input.xlsx --sync-distlist "Kindergarten Parents"

  # Extract and actually sync with Office 365
  %(prog)s input.xlsx --sync-distlist "Kindergarten Parents" --sync-apply
        """
    )

    parser.add_argument(
        'excel_file',
        nargs='?',
        default='PB_Adressliste_Gesamt_Dez2025.xlsx',
        help='Path to the Excel file (default: PB_Adressliste_Gesamt_Dez2025.xlsx)'
    )

    parser.add_argument(
        '-o', '--output',
        default='email_list.csv',
        help='Output CSV file name (default: email_list.csv)'
    )

    parser.add_argument(
        '--sync-distlist',
        metavar='NAME',
        help='Name or email of the Office 365 distribution list to sync with'
    )

    parser.add_argument(
        '--sync-apply',
        action='store_true',
        help='Actually apply changes to the distribution list (default is dry-run)'
    )

    parser.add_argument(
        '--check_email',
        metavar='NAME',
        help='Check if the email address is in the distribution list'
    )

    args = parser.parse_args()

    # Check if the Excel file exists
    if not os.path.isfile(args.excel_file):
        print(f"Error: File '{args.excel_file}' not found!", file=sys.stderr)
        sys.exit(1)

    print(f"Reading {args.excel_file}...")

    try:
        email_data = extract_email_data(args.excel_file)
    except Exception as e:
        print(f"Error reading Excel file: {e}", file=sys.stderr)
        sys.exit(1)

    print(f"\nFound {len(email_data)} email addresses")

    # Save to CSV
    save_to_csv(email_data, args.output)

    # Group by kindergarten and display
    grouped_emails = group_by_kindergarten(email_data)

    print("\n" + "="*60)
    print("Email addresses grouped by Kindergarten:")
    print("="*60)
    for group, emails in sorted(grouped_emails.items()):
        print(f"\n{group}:")
        for email in emails:
            print(f"  - {email}")

    print(f"\n\nTotal groups: {len(grouped_emails)}")
    print(f"Total emails: {len(email_data)}")

    # Sync with Office 365 if requested
    if args.check_email:
        check_email_in_distlist(args.sync_distlist, args.check_email)
    elif args.sync_distlist:
        sync_with_office365(grouped_emails, args.sync_distlist, dry_run=not args.sync_apply)


if __name__ == "__main__":
    main()
