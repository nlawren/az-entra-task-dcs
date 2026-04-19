#!/usr/bin/env python3
"""
pre_validate_groups.py

Purpose:
    - Validate CSV structure
    - Validate group metadata
    - Validate email structure for owner_upn and members_upns
    - Output:
        * pre-validated_groups.json
        * pre_validation_report.json
    - includes:
        * change control ID (from cli argument)
        * timestamp of report creation

Requirements:
    msal requests python-dotenv

Environment variables: (can be read from .env)
    CLIENT_ID
    TENANT_ID
    CLIENT_SECRET
"""

import csv
import json
import os
import re
import sys
from datetime import datetime, timezone
from pathlib import Path
from typing import Dict, List, Tuple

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


def graph_get_user(upn: str, token: str) -> Dict:
    """Return user object if exists, else None."""
    url = f"{GRAPH_API}/users/{upn}"
    headers = {"Authorization": f"Bearer {token}"}

    r = requests.get(url, headers=headers)
    if r.status_code == 200:
        return r.json()
    return None


# Validation helper functions
def validate_mail_nickname(nickname: str) -> bool:
    """MailNickname must be alphanumeric, no spaces."""
    return bool(re.match(r"^[a-zA-Z0-9._-]+$", nickname))


def validate_boolean(value: str) -> bool:
    return value.lower() in ["true", "false"]


def parse_boolean(value: str) -> bool:
    return value.lower() == "true"


def validate_csv(csv_path: str, change_control_id: str) -> Tuple[List[Dict], Dict]:
    """Validate CSV and return (valid_groups, report)."""

    token = get_graph_token()

    valid_groups = []
    report = {
        "change_control_id": change_control_id,
        "report_generated_at": datetime.now(timezone.utc).astimezone().isoformat(),
        "errors": [],
        "warnings": [],
        "invalid_emails": [],
        "processed_rows": 0,
        "valid_rows": 0,
    }

    with open(csv_path, newline="", encoding="utf-8") as f:
        reader = csv.DictReader(f)

        # Validate required columns
        missing = [c for c in REQUIRED_COLUMNS if c not in reader.fieldnames]
        if missing:
            raise Exception(f"CSV missing required columns: {missing}")

        seen_group_names = set()

        for row in reader:
            report["processed_rows"] += 1
            row_errors = []
            row_warnings = []

            group_name = row["group_name"].strip()
            description = row["description"].strip()
            mail_nickname = row["mail_nickname"].strip()
            group_type = row["group_type"].strip()
            assignable_to_role = row["assignable_to_role"].strip()
            owner_upn = row["owner_upn"].strip()
            members_upns = row["members_upns"].strip()
            members_raw = row["members_upns"].strip()

            # Basic field validation
            if not group_name:
                row_errors.append("group_name is required")

            if group_name in seen_group_names:
                row_errors.append(f"Duplicate group_name in CSV: {group_name}")
            else:
                seen_group_names.add(group_name)

            if group_type != "Security":
                row_errors.append(f"group_type must be 'Security', got '{group_type}'")

            if not validate_mail_nickname(mail_nickname):
                row_errors.append(f"Invalid mail_nickname: {mail_nickname}")

            if not validate_boolean(assignable_to_role):
                row_errors.append(
                    f"assignable_to_role must be true/false, got '{assignable_to_role}'"
                )

            # Validate owner email
            if owner_upn:
                if not EMAIL_REGEX.match(owner_upn):
                    report["invalid_emails"].append(
                        {
                            "group_name": group_name,
                            "email": owner_upn,
                            "reason": "Invalid email format",
                        }
                    )
                    row_errors.append(f"Invalid owner_upn email format: {owner_upn}")

            # Validate member emails
            member_upns = []
            if members_raw:
                for m in members_raw.split(";"):
                    m = m.strip()
                    if not m:
                        continue

                    if not EMAIL_REGEX.match(m):
                        report["invalid_emails"].append(
                            {
                                "group_name": group_name,
                                "email": m,
                                "reason": "Invalid email format",
                            }
                        )
                        row_errors.append(f"Invalid member email format: {m}")
                    else:
                        member_upns.append(m)

            # Validate owner exists
            owner_obj = graph_get_user(owner_upn, token)
            if not owner_obj:
                row_errors.append(f"Owner UPN not found: {owner_upn}")

            # Validate members
            member_ids = []
            if members_upns:
                for upn in members_upns.split(";"):
                    upn = upn.strip()
                    if not upn:
                        continue
                    user_obj = graph_get_user(upn, token)
                    if not user_obj:
                        row_warnings.append(f"Member not found: {upn}")
                    else:
                        member_ids.append(user_obj["id"])

            # If errors → skip row
            if row_errors:
                report["errors"].append(
                    {
                        "group_name": group_name,
                        "errors": row_errors,
                    }
                )
            if row_warnings:
                report["warnings"].append(
                    {
                        "group_name": group_name,
                        "warnings": row_warnings,
                    }
                )
                continue

            # Build validated group object
            valid_groups.append(
                {
                    "group_name": group_name,
                    "description": description,
                    "mail_nickname": mail_nickname,
                    "assignable_to_role": parse_boolean(assignable_to_role),
                    "owner_object_ids": [owner_obj["id"]],
                    "member_object_ids": member_ids,
                }
            )

            report["valid_rows"] += 1

    return valid_groups, report


def main():
    if len(sys.argv) != 3:
        print("Usage: python pre_validate_groups.py <input.csv> <change_control_id>")
        sys.exit(1)

    csv_path = sys.argv[1]
    change_control_id = sys.argv[2]

    valid_groups, report = validate_csv(csv_path, change_control_id)

    # Write outputs
    Path("pre_validated_groups.json").write_text(
        json.dumps({"groups": valid_groups}, indent=2)
    )

    Path("pre_validation_report.json").write_text(json.dumps(report, indent=2))

    print("Pre-change Validation complete.")
    print(f"Change Control ID: {change_control_id}")
    print(f"Report generated at: {report['report_generated_at']}")
    print(f"Valid groups: {report['valid_rows']}")
    print(f"Errors: {len(report['errors'])}")
    print("See pre_validated_groups.json and pre_validation_report.json")


if __name__ == "__main__":
    main()
