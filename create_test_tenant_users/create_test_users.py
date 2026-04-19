#!/usr/bin/env python3
"""
create_test_users.py

Purpose:
    - Parse the input CSV file
    - Extract all UPNs (owner_upn + members_upns)
    - Validate email structure
    - Create users in a test tenant using Microsoft Graph
    - Log invalid UPNs and include them in user_creation_results.json
    - Log successfully created users to created_users.csv

Requirements:
    msal requests python-dotenv

Environment variables required:
    CLIENT_ID
    TENANT_ID
    CLIENT_SECRET

Usage:
    python create_test_users.py groups.csv
"""

import csv
import json
import os
import re
import sys
from pathlib import Path
from typing import dict, list

import msal
import requests
from dotenv import load_dotenv

# Configuration and environment setup

REQUIRED_COLUMNS = [
    "group_name",
    "description",
    "mail_nickname",
    "group_type",
    "assignable_to_role",
    "owner_upn",
    "members_upns",
]

EMAIL_REGEX = re.compile(r"^[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}$")

GRAPH_SCOPE = ["https://graph.microsoft.com/.default"]
GRAPH_API = "https://graph.microsoft.com/v1.0"

# Load environment variables
load_dotenv()

CLIENT_ID = os.getenv("CLIENT_ID")
TENANT_ID = os.getenv("TENANT_ID")
CLIENT_SECRET = os.getenv("CLIENT_SECRET")

TEST_USER_PASSWORD = os.getenv("TEST_USER_PASSWORD")

if not TEST_USER_PASSWORD:
    raise ValueError("TEST_USER_PASSWORD is not set in the .env file")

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


# Create users with an api call to Graph
def graph_create_user(upn: str, token: str) -> dict:
    """Create a test user in Entra ID."""
    url = f"{GRAPH_API}/users"
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}

    # user template
    body = {
        "accountEnabled": True,
        "displayName": upn.split("@")[0],
        "mailNickname": upn.split("@")[0].replace(".", "_"),
        "userPrincipalName": upn,
        "passwordProfile": {
            "forceChangePasswordNextSignIn": False,
            "password": TEST_USER_PASSWORD,
        },
    }

    r = requests.post(url, headers=headers, json=body)

    if r.status_code in [200, 201]:
        return {"success": True, "response": r.json()}

    return {"success": False, "error": r.text}


def extract_upns(csv_path: str) -> list[str]:
    """Extract and validate UPNs from CSV."""
    valid_upns = set()
    invalid_upns = []

    with open(csv_path, newline="", encoding="utf-8") as f:
        reader = csv.DictReader(f)

        missing = [c for c in REQUIRED_COLUMNS if c not in reader.fieldnames]
        if missing:
            raise Exception(f"CSV missing required columns: {missing}")

        for row in reader:
            owner = row["owner_upn"].strip()
            members_raw = row["members_upns"].strip()

            if owner and EMAIL_REGEX.match(owner):
                valid_upns.add(owner)
            else:
                invalid_upns.append({"upn": owner, "reason": "Invalid email format"})

            # Validate members
            if members_raw:
                for m in members_raw.split(";"):
                    m = m.strip()
                    if not m:
                        continue
                    if EMAIL_REGEX.match(m):
                        valid_upns.add(m)
                    else:
                        invalid_upns.append(
                            {
                                "upn": m,
                                "reason": "Invalid email format",
                            }
                        )

    return sorted(valid_upns), invalid_upns


def create_users(valid_upns: list[str], invalid_upns: list[dict]):
    """Create users in the tenant."""
    token = get_graph_token()

    results = {"created": [], "failed": [], "invalid_upns": invalid_upns}

    # Prepare CSV log
    csv_file = Path("created_users.csv")
    with csv_file.open("w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["upn", "object_id"])

        for upn in valid_upns:
            print(f"Creating user: {upn}")
            result = graph_create_user(upn, token)

            if result["success"]:
                object_id = result["response"]["id"]
                results["created"].append({"upn": upn, "object_id": object_id})

                # Write to CSV
                writer.writerow([upn, object_id])

            else:
                results["failed"].append({"upn": upn, "error": result["error"]})

    return results


def main():
    if len(sys.argv) != 2:
        print("Usage: python create_test_users.py <groups.csv>")
        sys.exit(1)

    csv_path = sys.argv[1]

    print("Extracting and validating UPNs...")
    valid_upns, invalid_upns = extract_upns(csv_path)

    print(f"Valid UPNs: {len(valid_upns)}")
    print(f"Invalid UPNs: {len(invalid_upns)}")

    Path("unique_upns.json").write_text(json.dumps(valid_upns, indent=2))

    print("Creating users in test tenant...")
    results = create_users(valid_upns, invalid_upns)

    Path("user_creation_results.json").write_text(json.dumps(results, indent=2))

    print("Done.")
    print(f"Created: {len(results['created'])}")
    print(f"Failed: {len(results['failed'])}")
    print(f"Invalid: {len(results['invalid_upns'])}")


if __name__ == "__main__":
    main()
