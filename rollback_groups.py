#!/usr/bin/env python3
"""
rollback_groups.py

Purpose:
    - if the terraform apply failed and/or produced an error so terraform destroy can't complete
    - Uses the terraform target group file of pre_validated_groups.json
    - For each group name, check if the group exists in Entra ID
    - Delete the group if it exists
    - Produce rollback_groups_report.json

Requirements:
    msal requests python-dotenv

Environment variables: (can be read from .env)
    CLIENT_ID
    TENANT_ID
    CLIENT_SECRET
"""

import json
import sys
from pathlib import Path
import msal
import requests
from dotenv import load_dotenv
import os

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


# Graph helper functions
def get_graph_token():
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


def find_group_by_name(group_name, token):
    url = f"{GRAPH_API}/groups?$filter=displayName eq '{group_name}'"
    headers = {"Authorization": f"Bearer {token}"}

    r = requests.get(url, headers=headers)
    if r.status_code != 200:
        return None

    data = r.json()
    if "value" in data and len(data["value"]) > 0:
        return data["value"][0]  # first match

    return None


def delete_group(group_id, token):
    url = f"{GRAPH_API}/groups/{group_id}"
    headers = {"Authorization": f"Bearer {token}"}

    r = requests.delete(url, headers=headers)
    return r.status_code in [204, 202]


def rollback_groups(json_path):
    token = get_graph_token()

    groups = json.loads(Path(json_path).read_text())["groups"]

    results = {"deleted": [], "not_found": [], "failed": []}

    for g in groups:
        name = g["group_name"]
        print(f"Checking: {name}")

        group = find_group_by_name(name, token)

        if not group:
            print(" - Not found")
            results["not_found"].append(name)
            continue

        group_id = group["id"]
        print(f" - Found group with ID: {group_id}")

        if delete_group(group_id, token):
            print(" - Deleted")
            results["deleted"].append({"group_name": name, "id": group_id})
        else:
            print(" - FAILED to delete")
            results["failed"].append({"group_name": name, "id": group_id})

    Path("rollback_groups_report.json").write_text(json.dumps(results, indent=2))

    print("\nRollback complete.")
    print(f"Deleted: {len(results['deleted'])}")
    print(f"Not found: {len(results['not_found'])}")
    print(f"Failed: {len(results['failed'])}")


def main():
    if len(sys.argv) != 2:
        print("Usage: python rollback_groups.py pre_validated_groups.json")
        sys.exit(1)

    rollback_groups(sys.argv[1])


if __name__ == "__main__":
    main()
