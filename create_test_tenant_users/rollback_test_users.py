#!/usr/bin/env python3
"""
rollback_test_users.py

Purpose:
    - Read unique_upns.json
    - Delete each user from the tenant using Microsoft Graph
    - Log successes, failures, and missing users

Requirements:
    msal requests python-dotenv

Environment variables required:
    CLIENT_ID
    TENANT_ID
    CLIENT_SECRET

Usage:
    python rollback_test_users.py unique_upns.json
"""

import json
import os
import sys
from pathlib import Path

import msal
import requests
from dotenv import load_dotenv

# Configuration and environment setup
GRAPH_SCOPE = ["https://graph.microsoft.com/.default"]
GRAPH_API = "https://graph.microsoft.com/v1.0"

# Load environment variables
load_dotenv()

CLIENT_ID = os.getenv("CLIENT_ID")
TENANT_ID = os.getenv("TENANT_ID")
CLIENT_SECRET = os.getenv("CLIENT_SECRET")

if not all([CLIENT_ID, TENANT_ID, CLIENT_SECRET]):
    print("ERROR: Missing environment variables CLIENT_ID, TENANT_ID, CLIENT_SECRET")
    sys.exit(1)


# Authenticate to Graph
def get_graph_token() -> str:
    """Authenticate using client credentials and return a Graph API token."""
    app = msal.ConfidentialClientApplication(
        CLIENT_ID,
        authority=f"https://login.microsoftonline.com/{TENANT_ID}",
        client_credential=CLIENT_SECRET,
    )

    result = app.acquire_token_silent(GRAPH_SCOPE, account=None)
    if not result:
        result = app.acquire_token_for_client(scopes=GRAPH_SCOPE)

    if "access_token" not in result:
        raise Exception(f"Failed to obtain Graph token: {result}")

    return result["access_token"]


def graph_get_user(upn: str, token: str):
    """Return user object if it exists, else None."""
    url = f"{GRAPH_API}/users/{upn}"
    headers = {"Authorization": f"Bearer {token}"}

    r = requests.get(url, headers=headers)
    if r.status_code == 200:
        return r.json()
    return None


def graph_delete_user(object_id: str, token: str):
    """Delete user by object ID."""
    url = f"{GRAPH_API}/users/{object_id}"
    headers = {"Authorization": f"Bearer {token}"}

    r = requests.delete(url, headers=headers)
    return r.status_code in [204, 202]


def rollback_users(json_path: str):
    """Delete users listed in unique_upns.json."""
    token = get_graph_token()

    upns = json.loads(Path(json_path).read_text())

    results = {"deleted": [], "not_found": [], "failed": []}

    for upn in upns:
        print(f"Processing: {upn}")

        user = graph_get_user(upn, token)
        if not user:
            results["not_found"].append(upn)
            print(" - User not found")
            continue

        object_id = user["id"]
        print(f" - Found user with objectId: {object_id}")

        success = graph_delete_user(object_id, token)
        if success:
            results["deleted"].append({"upn": upn, "object_id": object_id})
            print(" - Deleted")
        else:
            results["failed"].append({"upn": upn, "object_id": object_id})
            print(" - FAILED to delete")

    # Write results
    Path("rollback_results.json").write_text(json.dumps(results, indent=2))

    print("\nRollback complete.")
    print(f"Deleted: {len(results['deleted'])}")
    print(f"Not found: {len(results['not_found'])}")
    print(f"Failed: {len(results['failed'])}")


def main():
    if len(sys.argv) != 2:
        print("Usage: python rollback_test_users.py unique_upns.json")
        sys.exit(1)

    rollback_users(sys.argv[1])


if __name__ == "__main__":
    main()
