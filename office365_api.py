#!/usr/bin/env python3
"""
Microsoft 365 / Office 365 API integration for managing distribution lists.

This module uses Microsoft Graph API to interact with distribution lists.
"""

import json
import sys
import os
from typing import List, Dict, Optional

CONFIG_FILE = f"{os.environ.get('HOME')}/.o365_config.json"

try:
    import requests
except ImportError:
    print("Error: requests library is not installed!", file=sys.stderr)
    print("Install it with: python3 -m pip install --user requests", file=sys.stderr)
    sys.exit(1)

try:
    from msal import ConfidentialClientApplication, PublicClientApplication
except ImportError:
    print("Error: msal library is not installed!", file=sys.stderr)
    print("Install it with: python3 -m pip install --user msal", file=sys.stderr)
    sys.exit(1)


class Office365DistributionList:
    """Interface for Microsoft 365 Distribution Lists via Graph API."""

    def __init__(self, config_file=CONFIG_FILE):
        """
        Initialize the Office 365 API client.

        Args:
            config_file: Path to the configuration file containing credentials
        """
        self.config = self._load_config(config_file)
        self.access_token = None
        self.graph_endpoint = 'https://graph.microsoft.com/v1.0'

    def _load_config(self, config_file):
        """Load configuration from JSON file."""
        if not os.path.exists(config_file):
            print(f"Error: Configuration file '{config_file}' not found!", file=sys.stderr)
            print("Please create it using 'o365_config.json.template' as a template.", file=sys.stderr)
            sys.exit(1)

        with open(config_file, 'r') as f:
            return json.load(f)

    def authenticate(self):
        """
        Authenticate using the best available method.
        Tries client secret first (for app-only), then falls back to interactive.
        """
        # If client_secret is available, use it
        if self.config.get('client_secret'):
            print("Using client secret authentication (app-only access)...")
            return self.authenticate_with_secret()
        else:
            print("Using interactive authentication (delegated access)...")
            return self.authenticate_interactive()

    def authenticate_interactive(self):
        """
        Authenticate using interactive browser login (device code flow).
        Good for initial setup and testing.
        Note: This requires the app to be configured as a "Public client" in Azure AD.
        """
        # Check if we should use client secret instead
        if self.config.get('client_secret'):
            print("Note: Client secret is configured. Using app-only authentication instead of interactive.")
            print("If you want to use interactive mode, remove 'client_secret' from o365_config.json")
            return self.authenticate_with_secret()

        app = PublicClientApplication(
            client_id=self.config['client_id'],
            authority=f"https://login.microsoftonline.com/{self.config['tenant_id']}"
        )

        # Get accounts from cache
        accounts = app.get_accounts()
        result = None

        if accounts:
            # Try to get token silently
            result = app.acquire_token_silent(
                scopes=self.config['scopes'],
                account=accounts[0]
            )

        if not result:
            # Interactive login
            flow = app.initiate_device_flow(scopes=self.config['scopes'])

            if "user_code" not in flow:
                raise ValueError("Failed to create device flow")

            print("\n" + "="*60)
            print("AUTHENTICATION REQUIRED")
            print("="*60)
            print(flow["message"])
            print("="*60 + "\n")

            result = app.acquire_token_by_device_flow(flow)

        if "access_token" in result:
            self.access_token = result["access_token"]
            print("Authentication successful!")
            return True
        else:
            print(f"Authentication failed: {result.get('error_description', 'Unknown error')}", file=sys.stderr)
            return False

    def authenticate_with_secret(self):
        """
        Authenticate using client secret (for automated/unattended scripts).
        This uses app-only access (application permissions, not delegated).
        """
        if 'client_secret' not in self.config:
            print("Error: client_secret not found in config!", file=sys.stderr)
            print("Add a client_secret to your o365_config.json or use authenticate_interactive()", file=sys.stderr)
            return False

        app = ConfidentialClientApplication(
            client_id=self.config['client_id'],
            client_credential=self.config['client_secret'],
            authority=f"https://login.microsoftonline.com/{self.config['tenant_id']}"
        )

        # For app-only access, use .default scope
        result = app.acquire_token_for_client(scopes=['https://graph.microsoft.com/.default'])

        if "access_token" in result:
            self.access_token = result["access_token"]
            print("Authentication successful (app-only access)!")
            return True
        else:
            print(f"Authentication failed: {result.get('error_description', 'Unknown error')}", file=sys.stderr)
            return False

    def _make_request(self, method, endpoint, data=None):
        """Make an authenticated request to Microsoft Graph API."""
        if not self.access_token:
            raise Exception("Not authenticated! Call authenticate(), authenticate_interactive() or authenticate_with_secret() first.")

        headers = {
            'Authorization': f'Bearer {self.access_token}',
            'Content-Type': 'application/json'
        }

        url = f"{self.graph_endpoint}/{endpoint}"

        if method == 'GET':
            response = requests.get(url, headers=headers)
        elif method == 'POST':
            response = requests.post(url, headers=headers, json=data)
        elif method == 'PATCH':
            response = requests.patch(url, headers=headers, json=data)
        elif method == 'DELETE':
            response = requests.delete(url, headers=headers)
        else:
            raise ValueError(f"Unsupported HTTP method: {method}")

        if response.status_code in [200, 201, 204]:
            return response.json() if response.content else {}
        else:
            print(f"API Error: {response.status_code}", file=sys.stderr)
            print(f"Response: {response.text}", file=sys.stderr)
            response.raise_for_status()

    def get_distribution_lists(self) -> List[Dict]:
        """Get all distribution lists/groups."""
        endpoint = "groups?$filter=mailEnabled eq true and securityEnabled eq false"
        result = self._make_request('GET', endpoint)
        return result.get('value', [])

    def get_distribution_list_members(self, group_id: str) -> List[str]:
        """
        Get members of a specific distribution list.

        Args:
            group_id: The ID of the distribution list

        Returns:
            List of email addresses
        """
        emails = []

        # Get orgContacts - fetch individual details for each
        print(f"DEBUG: Fetching orgContacts list...")
        try:
            endpoint = f"groups/{group_id}/members/microsoft.graph.orgContact?$select=id"
            result = self._make_request('GET', endpoint)
            org_contacts = result.get('value', [])
            #print(f"DEBUG: Found {len(org_contacts)} orgContacts")

            for contact in org_contacts:
                contact_id = contact.get('id')
                #print(f"DEBUG: Fetching details for contact {contact_id}...")
                try:
                    # Fetch individual contact details
                    detail_endpoint = f"contacts/{contact_id}"
                    contact_detail = self._make_request('GET', detail_endpoint)

                    email_addresses = contact_detail.get('emailAddresses', [])
                    mail = contact_detail.get('mail')

                    #print(f"DEBUG: Contact details - mail={mail}, emailAddresses={email_addresses}")

                    if mail:
                        #print(f"DEBUG: Adding email from mail: {mail}")
                        emails.append(mail.lower())
                    elif email_addresses and len(email_addresses) > 0:
                        email = email_addresses[0].get('address')
                        if email:
                            #print(f"DEBUG: Adding email from emailAddresses: {email}")
                            emails.append(email.lower())
                except Exception as e:
                    print(f"DEBUG: Error fetching contact {contact_id} details: {e}")

        except Exception as e:
            print(f"DEBUG: Error fetching orgContacts: {e}")

        # Also get regular users
        #print(f"DEBUG: Fetching users...")
        try:
            user_endpoint = f"groups/{group_id}/members/microsoft.graph.user?$select=id,mail,userPrincipalName"
            result = self._make_request('GET', user_endpoint)
            users = result.get('value', [])
            #print(f"DEBUG: Found {len(users)} users")

            for user in users:
                email = user.get('mail') or user.get('userPrincipalName')
                if email:
                    #print(f"DEBUG: Adding user email: {email}")
                    emails.append(email.lower())
        except Exception as e:
            print(f"DEBUG: Error fetching users: {e}")

        return emails

    def find_distribution_list(self, name: str) -> Optional[Dict]:
        """
        Find a distribution list by name.

        Args:
            name: Name or email of the distribution list

        Returns:
            Distribution list object or None
        """
        lists = self.get_distribution_lists()
        with open("distribution_lists.json", "w") as f:
            json.dump(lists, f, indent=2)

        #print(f"found distlists: {lists}")

        for dl in lists:
            if (dl.get('displayName', '').lower() == name.lower() or
                dl.get('mail', '').lower() == name.lower()):
                print(f"Found distribution list: {dl.get('displayName', '').lower()}")
                return dl

        return None

    def add_member_to_distribution_list(self, group_id: str, user_email: str) -> bool:
        """Add a member to a distribution list."""
        # First, get the user object
        endpoint = f"users/{user_email}"
        try:
            user = self._make_request('GET', endpoint)
            user_id = user['id']
        except Exception as e:
            print(f"Error finding user {user_email}: {e}", file=sys.stderr)
            return False

        # Add user to group
        endpoint = f"groups/{group_id}/members/$ref"
        data = {
            "@odata.id": f"https://graph.microsoft.com/v1.0/directoryObjects/{user_id}"
        }

        try:
            self._make_request('POST', endpoint, data)
            return True
        except Exception as e:
            print(f"Error adding {user_email} to distribution list: {e}", file=sys.stderr)
            return False

    def remove_member_from_distribution_list(self, group_id: str, user_email: str) -> bool:
        """Remove a member from a distribution list."""
        # Get current members to find the user ID
        endpoint = f"groups/{group_id}/members"
        result = self._make_request('GET', endpoint)
        members = result.get('value', [])

        user_id = None
        for member in members:
            email = member.get('mail') or member.get('userPrincipalName')
            if email and email.lower() == user_email.lower():
                user_id = member['id']
                break

        if not user_id:
            print(f"User {user_email} not found in distribution list", file=sys.stderr)
            return False

        # Remove user from group
        endpoint = f"groups/{group_id}/members/{user_id}/$ref"

        try:
            self._make_request('DELETE', endpoint)
            return True
        except Exception as e:
            print(f"Error removing {user_email} from distribution list: {e}", file=sys.stderr)
            return False
