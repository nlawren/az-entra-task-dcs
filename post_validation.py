#!/usr/bin/env python3
"""
post_validation.py

Usage:
    python post_validation.py input.csv change_id

Output:
    - Creates a ./changes/<change_id>/ directory
    - Copies the change artefacts into that directory
    - Validates groups created
    - Validates attributes across the groups
    - Produces:
        * post_validation_report.json
        * post_validation_diff.json
        * post_validation_summary.csv

Requirements:
    msal requests python-dotenv

Environment variables: (can be read from .env)
    CLIENT_ID
    TENANT_ID
    CLIENT_SECRET
"""

import os
import sys
import json
import csv
import shutil
from pathlib import Path
from datetime import datetime, timezone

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


# Graph helper functions
def graph_get(url, token):
    headers = {"Authorization": f"Bearer {token}"}
    r = requests.get(url, headers=headers)
    if r.status_code != 200:
        return None
    return r.json()


def find_group_by_name(group_name, token):
    url = f"{GRAPH_API}/groups?$filter=displayName eq '{group_name}'"
    data = graph_get(url, token)
    if not data or "value" not in data:
        return None
    return data["value"][0] if data["value"] else None


def get_group_owners(group_id, token):
    url = f"{GRAPH_API}/groups/{group_id}/owners?$select=id"
    data = graph_get(url, token)
    if not data or "value" not in data:
        return []
    return [o["id"] for o in data["value"]]


def get_group_members(group_id, token):
    url = f"{GRAPH_API}/groups/{group_id}/members?$select=id"
    data = graph_get(url, token)
    if not data or "value" not in data:
        return []
    return [m["id"] for m in data["value"]]


def post_validate(input_csv, change_id):
    token = get_graph_token()

    # Create change directory
    change_dir = Path("changes") / change_id
    change_dir.mkdir(parents=True, exist_ok=True)

    # Copy artefacts
    artefacts = [input_csv, "pre_validated_groups.json", "pre_validation_report.json"]

    for a in artefacts:
        if Path(a).exists():
            shutil.copy(a, change_dir / Path(a).name)
        else:
            print(f"WARNING: Artefact missing: {a}")

    # Load validated groups
    validated_path = Path("pre_validated_groups.json")
    validated = json.loads(validated_path.read_text())["groups"]

    results = {
        "change_control_id": change_id,
        "report_generated_at": datetime.now(timezone.utc).astimezone().isoformat(),
        "groups_found": [],
        "groups_missing": [],
        "groups_mismatched": [],
    }

    diff_report = {}

    print("\nValidating group creation and attributes...\n")

    for g in validated:
        name = g["group_name"]
        print(f"Checking: {name}")

        group = find_group_by_name(name, token)

        if not group:
            print(" - MISSING")
            results["groups_missing"].append(name)
            continue

        group_id = group["id"]
        print(f" - FOUND (objectId: {group_id})")

        # Fetch actual attributes
        actual_description = group.get("description", "")
        actual_mail_nickname = group.get("mailNickname", "")

        actual_owners = get_group_owners(group_id, token)
        actual_members = get_group_members(group_id, token)

        # Expected attributes
        expected_description = g["description"]
        expected_mail_nickname = g["mail_nickname"]
        expected_owners = sorted(g["owner_object_ids"])
        expected_members = sorted(g["member_object_ids"])

        mismatches = {}

        if actual_description != expected_description:
            mismatches["description"] = {
                "expected": expected_description,
                "actual": actual_description,
            }

        if actual_mail_nickname != expected_mail_nickname:
            mismatches["mail_nickname"] = {
                "expected": expected_mail_nickname,
                "actual": actual_mail_nickname,
            }

        if sorted(actual_owners) != expected_owners:
            mismatches["owners"] = {
                "expected": expected_owners,
                "actual": actual_owners,
            }

        if sorted(actual_members) != expected_members:
            mismatches["members"] = {
                "expected": expected_members,
                "actual": actual_members,
            }

        if mismatches:
            print(" - ATTRIBUTE MISMATCH")
            results["groups_mismatched"].append(name)
            diff_report[name] = mismatches
        else:
            print(" - OK")

        results["groups_found"].append({"group_name": name, "object_id": group_id})

    # Write JSON reports
    (change_dir / "post_validation_report.json").write_text(
        json.dumps(results, indent=2)
    )
    (change_dir / "post_validation_diff.json").write_text(
        json.dumps(diff_report, indent=2)
    )

    # Write CSV summary
    csv_path = change_dir / "post_validation_summary.csv"
    with open(csv_path, "w", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(["group_name", "status", "object_id", "mismatch_details"])

        for g in validated:
            name = g["group_name"]

            if name in results["groups_missing"]:
                writer.writerow([name, "MISSING", "", ""])
            elif name in results["groups_mismatched"]:
                writer.writerow(
                    [
                        name,
                        "MISMATCHED",
                        next(
                            (
                                x["object_id"]
                                for x in results["groups_found"]
                                if x["group_name"] == name
                            ),
                            "",
                        ),
                        json.dumps(diff_report.get(name, {})),
                    ]
                )
            else:
                writer.writerow(
                    [
                        name,
                        "OK",
                        next(
                            (
                                x["object_id"]
                                for x in results["groups_found"]
                                if x["group_name"] == name
                            ),
                            "",
                        ),
                        "",
                    ]
                )

    print("\nPost-validation complete.")
    print(f"Groups found: {len(results['groups_found'])}")
    print(f"Groups missing: {len(results['groups_missing'])}")
    print(f"Groups mismatched: {len(results['groups_mismatched'])}")
    print(f"Reports written to: {change_dir}")


def main():
    if len(sys.argv) != 3:
        print("Usage: python post_validation.py input.csv CHG_NUMBER")
        sys.exit(1)

    input_csv = sys.argv[1]
    change_id = sys.argv[2]

    post_validate(input_csv, change_id)


if __name__ == "__main__":
    main()
