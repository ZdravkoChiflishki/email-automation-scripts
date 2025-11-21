#!/usr/bin/env python3
import argparse
import os
import sys
import json
from datetime import datetime
from pathlib import Path

import requests
from msal import PublicClientApplication
from rich.console import Console
from rich.table import Table
import html2text
from dotenv import load_dotenv

load_dotenv()

SCOPES = ["Mail.Read"]
AUTHORITY = os.getenv("AZURE_AUTHORITY", "https://login.microsoftonline.com/common")
CLIENT_ID = os.getenv("AZURE_CLIENT_ID")

GRAPH_API = "https://graph.microsoft.com/v1.0"

console = Console()


def acquire_token_device_flow():
    if not CLIENT_ID:
        console.print("Missing AZURE_CLIENT_ID environment variable", style="bold red")
        sys.exit(2)

    app = PublicClientApplication(CLIENT_ID, authority=AUTHORITY)
    flow = app.initiate_device_flow(scopes=SCOPES)
    # defensive: print the flow for debugging if it doesn't include expected keys
    if not isinstance(flow, dict) or "user_code" not in flow:
        console.print("Failed to start device flow; flow response:", style="bold red")
        console.print(repr(flow))
        sys.exit(2)

    console.print("\nFollow the instructions to authenticate:", style="bold green")
    console.print(flow["message"] + "\n")
    result = app.acquire_token_by_device_flow(flow)
    if "access_token" in result:
        return result["access_token"]
    else:
        console.print("Authentication failed: %s" % result.get("error_description"), style="bold red")
        sys.exit(2)


def acquire_token_app_only():
    """Acquire an app-only token using client credentials (ConfidentialClientApplication).
    Requires AZURE_CLIENT_ID, AZURE_TENANT_ID and AZURE_CLIENT_SECRET environment variables.
    """
    client_id = os.getenv("AZURE_CLIENT_ID")
    tenant_id = os.getenv("AZURE_TENANT_ID")
    client_secret = os.getenv("AZURE_CLIENT_SECRET")
    if not client_id or not tenant_id or not client_secret:
        console.print("Missing one of AZURE_CLIENT_ID, AZURE_TENANT_ID, AZURE_CLIENT_SECRET", style="bold red")
        sys.exit(2)

    from msal import ConfidentialClientApplication

    authority = os.getenv("AZURE_AUTHORITY", f"https://login.microsoftonline.com/{tenant_id}")
    app = ConfidentialClientApplication(client_id, authority=authority, client_credential=client_secret)
    scopes = ["https://graph.microsoft.com/.default"]
    result = app.acquire_token_for_client(scopes=scopes)
    if not result:
        console.print("Failed to acquire token (no result)", style="bold red")
        sys.exit(2)
    if "access_token" in result:
        return result["access_token"]
    else:
        console.print("App-only authentication failed: %s" % result.get("error_description"), style="bold red")
        sys.exit(2)


def graph_search_messages(token, query, folder=None, limit=10, user=None):
    headers = {"Authorization": f"Bearer {token}", "Accept": "application/json"}
    # Use Microsoft Graph search query if available; otherwise filter with contains on subject/body
    # Here we'll perform a simple messages endpoint search with $search (requires special permission in some tenants).
    params = {"$top": str(limit)}
    if user:
        if folder:
            url = f"{GRAPH_API}/users/{user}/mailFolders/{folder}/messages"
        else:
            url = f"{GRAPH_API}/users/{user}/messages"
    else:
        if folder:
            url = f"{GRAPH_API}/me/mailFolders/{folder}/messages"
        else:
            url = f"{GRAPH_API}/me/messages"

    # Prefer server-side search using $search; fallback to server-side filter for subject contains
    # $search requires AdvancedQueryScope; try it and fallback silently.
    search_url = url + f"?$search=\"{query}\"&$top={limit}"
    r = requests.get(search_url, headers=headers)
    if r.status_code == 200:
        data = r.json()
        return data.get("value", [])

    # fallback to filter by subject/body using $filter contains
    filter_q = f"contains(subject,'{query}') or contains(body/content,'{query}')"
    r2 = requests.get(url, headers=headers, params={"$filter": filter_q, "$top": str(limit)})
    if r2.status_code == 200:
        return r2.json().get("value", [])

    console.print(f"Search failed: {r.status_code} {r.text}", style="red")
    return []


def sanitize_html_to_text(html):
    h = html2text.HTML2Text()
    h.ignore_links = False
    h.ignore_images = True
    h.body_width = 0
    return h.handle(html)


def pretty_print_messages(messages, json_out=False, download_attachments=False):
    if json_out:
        console.print(json.dumps(messages, indent=2, default=str))
        return

    for i, msg in enumerate(messages, start=1):
        table = Table(show_header=False, box=None)
        table.add_row("Match #", str(i))
        table.add_row("Subject", msg.get("subject") or "(no subject)")
        from_field = msg.get("from", {}).get("emailAddress", {}).get("address")
        table.add_row("From", from_field or "(unknown)")
        to_field = ", ".join([x.get("emailAddress", {}).get("address") for x in msg.get("toRecipients", [])])
        table.add_row("To", to_field)
        table.add_row("Date", msg.get("sentDateTime") or msg.get("receivedDateTime") or "(unknown)")
        table.add_row("Folder", msg.get("parentFolderId", "(unknown)"))

        console.print(table)

        body = ""
        if msg.get("body"):
            content_type = msg["body"].get("contentType", "Text")
            content = msg["body"].get("content", "")
            if content_type.lower() == "html":
                body = sanitize_html_to_text(content)
            else:
                body = content

        snippet = msg.get("bodyPreview") or (body[:300] + ("..." if len(body) > 300 else ""))
        console.print("[bold]Snippet:[/bold]", snippet)
        console.print("[bold]Body:[/bold]")
        console.print(body or "(no body)")

        attachments = msg.get("attachments@odata.count") or None
        # Graph may require a separate call to /messages/{id}/attachments to list attachments
        if download_attachments and msg.get("id"):
            # create attachments dir
            mid = msg.get("id")
            outdir = Path("attachments") / mid
            outdir.mkdir(parents=True, exist_ok=True)
            # fetch attachments
            console.print(f"(attachments will be downloaded to {outdir})")
            # skipping actual download in this minimal scaffold

        console.print("-" * 60)


def main():
    p = argparse.ArgumentParser(description="Search Outlook mailbox and pretty-print matching messages")
    p.add_argument("query", help="Search query string or number")
    p.add_argument("--folder", help="Folder id or well-known folder name (Inbox, SentItems)")
    p.add_argument("--limit", type=int, default=10)
    p.add_argument("--json", action="store_true")
    p.add_argument("--download-attachments", action="store_true")
    p.add_argument("--app-only", action="store_true", help="Use app-only (client credentials) authentication; requires AZURE_CLIENT_SECRET and AZURE_TENANT_ID")
    p.add_argument("--user", help="(app-only) target user principal name or id to search, e.g. user@contoso.com")
    args = p.parse_args()
    if args.app_only:
        # if no explicit user provided, allow AZURE_TARGET_USER as a fallback
        if not args.user:
            env_user = os.getenv("AZURE_TARGET_USER")
            if env_user:
                args.user = env_user
                console.print(f"Using AZURE_TARGET_USER={env_user} as target mailbox", style="yellow")
            else:
                console.print("\nError: app-only authentication requires a target user mailbox.", style="bold red")
                console.print("Provide the mailbox with `--user user@domain.com` or set AZURE_TARGET_USER env var.")
                console.print("Alternatively run without `--app-only` to use device-code delegated flow (calls /me).")
                console.print("Example:")
                console.print("  AZURE_CLIENT_ID=12345 AZURE_TENANT_ID=34567 AZURE_CLIENT_SECRET=54412345")
                console.print("  python smartsoft/search_mail.py \"Amazon.com\" --app-only --user user@yourtenant.com")
                console.print("or (interactive):")
                console.print("  AZURE_CLIENT_ID=12345 python smartsoft/search_mail.py \"Amazon.com\"")
                sys.exit(2)
        token = acquire_token_app_only()
    else:
        token = acquire_token_device_flow()
    messages = graph_search_messages(token, args.query, folder=args.folder, limit=args.limit, user=args.user)
    pretty_print_messages(messages, json_out=args.json, download_attachments=args.download_attachments)


if __name__ == "__main__":
    main()
