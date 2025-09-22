#!/usr/bin/env python3
"""
Fetch a GitHub Project V2 and export its items to an Excel (.xlsx) spreadsheet.
Requires Python 3.8+ and GitHub personal access token with 'project' scope.
"""

import os
import sys
import json
import argparse
from typing import Any, Dict, List

import requests
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from dotenv import load_dotenv

# Load .env file if present
load_dotenv()

GITHUB_API_URL = "https://api.github.com/graphql"
PAGE_SIZE = 100


def graphql_query(query: str, token: str) -> Dict[str, Any]:
    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/vnd.github+json",
    }
    resp = requests.post(GITHUB_API_URL, json={"query": query}, headers=headers)
    resp.raise_for_status()
    payload = resp.json()
    if "errors" in payload:
        raise RuntimeError(json.dumps(payload["errors"], indent=2))
    return payload["data"]


def get_project_id(owner: str, number: int, org: bool) -> str:
    """
    Fetch the GraphQL node ID for the ProjectV2.
    If org=True, owner is an organization login; else a user login.
    """
    if org:
        q = f'''
        query {{
          organization(login: "{owner}") {{
            projectV2(number: {number}) {{ id }}
          }}
        }}'''
        data = graphql_query(q, TOKEN)
        return data["organization"]["projectV2"]["id"]
    else:
        q = f'''
        query {{
          user(login: "{owner}") {{
            projectV2(number: {number}) {{ id }}
          }}
        }}'''
        data = graphql_query(q, TOKEN)
        return data["user"]["projectV2"]["id"]


def fetch_all_items(project_id: str) -> List[Dict[str, Any]]:
    """
    Paginate through all items in the ProjectV2, returning a flat list of nodes.
    """
    all_nodes: List[Dict[str, Any]] = []
    cursor_part = f"first: {PAGE_SIZE}"
    while True:
        q = f'''
        query {{
          node(id: "{project_id}") {{
            ... on ProjectV2 {{
              items({cursor_part}) {{
                pageInfo {{ endCursor hasNextPage }}
                nodes {{
                  id
                  content {{
                    ... on DraftIssue {{ title body }}
                    ... on Issue {{
                      title body number url
                      labels(first:20) {{ nodes {{ name }} }}
                    }}
                    ... on PullRequest {{
                      title body number url
                      labels(first:20) {{ nodes {{ name }} }}
                    }}
                  }}
                  fieldValues(first:50) {{
                    nodes {{
                      ... on ProjectV2ItemFieldTextValue {{
                        text field {{ ... on ProjectV2FieldCommon {{ name }} }}
                      }}
                      ... on ProjectV2ItemFieldNumberValue {{
                        number field {{ ... on ProjectV2FieldCommon {{ name }} }}
                      }}
                      ... on ProjectV2ItemFieldDateValue {{
                        date field {{ ... on ProjectV2FieldCommon {{ name }} }}
                      }}
                      ... on ProjectV2ItemFieldSingleSelectValue {{
                        name field {{ ... on ProjectV2FieldCommon {{ name }} }}
                      }}
                      ... on ProjectV2ItemFieldIterationValue {{
                        title field {{ ... on ProjectV2FieldCommon {{ name }} }}
                      }}
                      ... on ProjectV2ItemFieldMilestoneValue {{
                        milestone {{ title }} field {{ ... on ProjectV2FieldCommon {{ name }} }}
                      }}
                      ... on ProjectV2ItemFieldRepositoryValue {{
                        repository {{ name }} field {{ ... on ProjectV2FieldCommon {{ name }} }}
                      }}
                      ... on ProjectV2ItemFieldUserValue {{
                        users(first:10) {{ nodes {{ login }} }} field {{ ... on ProjectV2FieldCommon {{ name }} }}
                      }}
                    }}
                  }}
                }}
              }}
            }}
          }}
        }}'''
        data = graphql_query(q, TOKEN)
        items = data["node"]["items"]
        all_nodes.extend(items["nodes"])
        if not items["pageInfo"]["hasNextPage"]:
            break
        cursor = items["pageInfo"]["endCursor"]
        cursor_part = f'first: {PAGE_SIZE}, after: "{cursor}"'

    return all_nodes


def write_to_excel(rows: List[Dict[str, Any]], output_filename: str) -> None:
    """
    Given a list of row-dicts, write them into an .xlsx file with headers.
    """
    if not rows:
        print("No items found in project.")
        return

    # Determine all unique headers
    headers = sorted({key for row in rows for key in row.keys()})
    wb = Workbook()
    ws = wb.active
    ws.title = "GitHub Project"

    # Write header row
    for col_idx, header in enumerate(headers, start=1):
        ws.cell(row=1, column=col_idx, value=header)

    # Write data rows
    for row_idx, row in enumerate(rows, start=2):
        for col_idx, header in enumerate(headers, start=1):
            ws.cell(row=row_idx, column=col_idx, value=row.get(header, ""))

    # Auto-size columns
    for col_idx, header in enumerate(headers, start=1):
        col_letter = get_column_letter(col_idx)
        max_len = max(len(str(ws.cell(row=r, column=col_idx).value or "")) for r in range(1, len(rows) + 2))
        ws.column_dimensions[col_letter].width = max_len + 2

    wb.save(output_filename)
    print(f"Project exported to {output_filename}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Export GitHub ProjectV2 to Excel")
    parser.add_argument("--project-url", required=True,
                        help="URL of the GitHub project (user or org), e.g. https://github.com/users/alice/projects/2")
    parser.add_argument("--output", default="project.xlsx",
                        help="Output Excel filename (default: project.xlsx)")
    parser.add_argument("--token", default=os.getenv("GITHUB_TOKEN"),
                        help="GitHub personal access token with 'project' scope")
    args = parser.parse_args()

    if not args.token:
        print("ERROR: GitHub token must be set via --token or GITHUB_TOKEN env var.", file=sys.stderr)
        sys.exit(1)

    # Parse owner, project number, and whether it's an org
    import re
    m_org = re.match(r"https://github\.com/orgs/([^/]+)/projects/(\d+)", args.project_url)
    m_user = re.match(r"https://github\.com/users/([^/]+)/projects/(\d+)", args.project_url)
    if m_org:
        owner, num, is_org = m_org.group(1), int(m_org.group(2)), True
    elif m_user:
        owner, num, is_org = m_user.group(1), int(m_user.group(2)), False
    else:
        print("ERROR: Unable to parse project URL.", file=sys.stderr)
        sys.exit(1)

    TOKEN = args.token
    proj_id = get_project_id(owner, num, is_org)
    nodes = fetch_all_items(proj_id)

    # Filtered fields you want to extract and export
    desired_fields = {
        "Title",
        "Assignees",
        "Status",
        "Size",
        "Estimate",
        "Iteration",
        "Start Date",
        "End Date",
    }

    # Prepare rows containing only the desired fields from fieldValues
    rows = []
    for nd in nodes:
    # Initialize all desired fields with blank by default to guarantee columns
      filtered_fields = {field: "" for field in desired_fields}

      for fld in nd["fieldValues"]["nodes"]:
          fld_name = fld["field"]["name"]
          if fld_name in desired_fields:
              if fld_name == "Assignees":
                  # Join multiple assignees' logins if present
                  users = fld.get("users", {}).get("nodes", [])
                  val = ", ".join(user.get("login", "") for user in users if user.get("login"))
                  filtered_fields[fld_name] = val or ""
              elif "date" in fld and fld["date"] is not None:
                  # For date fields, convert ISO date string to human-readable (optional formatting)
                  filtered_fields[fld_name] = fld["date"] or ""
              else:
                  # For other field types (text, number, name, title, milestone, repository)
                  val = fld.get("text") or fld.get("number") or fld.get("name") or fld.get("title") \
                        or (fld.get("milestone") or {}).get("title") \
                        or (fld.get("repository") or {}).get("name") or ""
                  filtered_fields[fld_name] = val or ""

      rows.append(filtered_fields)

    write_to_excel(rows, args.output)
	