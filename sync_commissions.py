#!/usr/bin/env python3
"""
Partners Commissions sync: QBO (GMDH company) → Google Sheets.
Runs daily via GitHub Actions at 12:00 UTC.

Sheet columns:
  A  Invoice #          | written
  B  Date               | written
  C  Customer           | written
  D  Partner            | written
  E  Invoice Amount     | written
  F  Status             | written
  G  Paid Date          | written
  H  Commission Accrued | NEVER touched (manually filled)
  I  Commission Due     | set = H when Status=Paid and H is non-empty
  J  Commission Due Date| NEVER touched (sheet formula =G+45)
  K  Commission Paid    | NEVER touched (manually filled)
"""
import base64
import json
import os
import time

import requests
import gspread
from google.oauth2.service_account import Credentials
from nacl import encoding, public as nacl_public

SPREADSHEET_ID = "1GsoZnmJEs-ud1V6JAdh9_u-Ao75OKvZTOgCnl82gy60"
SHEET_NAME = "Invoices"
PARTNER_FIELD_DEF_ID = "1000000004"
QBO_BASE = "https://quickbooks.api.intuit.com"
QBO_MINOR_VERSION = 75
PAGE_SIZE = 1000


# ---------------------------------------------------------------------------
# QBO OAuth
# ---------------------------------------------------------------------------

def refresh_qbo_token() -> str:
    client_id = os.environ["QBO_CLIENT_ID"]
    client_secret = os.environ["QBO_CLIENT_SECRET"]
    refresh_token = os.environ["QBO_REFRESH_TOKEN"]

    creds = base64.b64encode(f"{client_id}:{client_secret}".encode()).decode()
    resp = requests.post(
        "https://oauth.platform.intuit.com/oauth2/v1/tokens/bearer",
        headers={
            "Authorization": f"Basic {creds}",
            "Content-Type": "application/x-www-form-urlencoded",
            "Accept": "application/json",
        },
        data={"grant_type": "refresh_token", "refresh_token": refresh_token},
        timeout=30,
    )
    if not resp.ok:
        print(f"QBO token refresh failed [{resp.status_code}]: {resp.text}")
    resp.raise_for_status()
    tokens = resp.json()

    new_access = tokens["access_token"]
    new_refresh = tokens["refresh_token"]

    if new_refresh != refresh_token:
        _update_github_secret("QBO_REFRESH_TOKEN", new_refresh)
        print("QBO_REFRESH_TOKEN rotated and saved to GitHub secrets.")

    return new_access


def _update_github_secret(name: str, value: str) -> None:
    pat = os.environ["GH_PAT"]
    repo = os.environ["GITHUB_REPOSITORY"]
    headers = {
        "Authorization": f"Bearer {pat}",
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
    }

    key_resp = requests.get(
        f"https://api.github.com/repos/{repo}/actions/secrets/public-key",
        headers=headers,
        timeout=15,
    )
    key_resp.raise_for_status()
    key_data = key_resp.json()

    pub_key = nacl_public.PublicKey(key_data["key"].encode(), encoding.Base64Encoder())
    box = nacl_public.SealedBox(pub_key)
    encrypted = base64.b64encode(box.encrypt(value.encode())).decode()

    requests.put(
        f"https://api.github.com/repos/{repo}/actions/secrets/{name}",
        headers=headers,
        json={"encrypted_value": encrypted, "key_id": key_data["key_id"]},
        timeout=15,
    ).raise_for_status()


# ---------------------------------------------------------------------------
# QBO data fetching
# ---------------------------------------------------------------------------

def _qbo_fetch_all(access_token: str, realm_id: str, entity: str, include: str | None = None) -> list[dict]:
    url = f"{QBO_BASE}/v3/company/{realm_id}/query"
    headers = {"Authorization": f"Bearer {access_token}", "Accept": "application/json"}

    results: list[dict] = []
    start = 1

    while True:
        query = f"SELECT * FROM {entity} STARTPOSITION {start} MAXRESULTS {PAGE_SIZE}"
        params: dict = {"query": query, "minorversion": QBO_MINOR_VERSION}
        if include:
            params["include"] = include

        resp = requests.get(url, headers=headers, params=params, timeout=60)
        resp.raise_for_status()

        qr = resp.json().get("QueryResponse", {})
        page = qr.get(entity, [])
        if not page:
            break
        results.extend(page)
        if len(page) < PAGE_SIZE:
            break
        start += PAGE_SIZE
        time.sleep(0.15)

    return results


def fetch_invoices(access_token: str, realm_id: str) -> list[dict]:
    return _qbo_fetch_all(access_token, realm_id, "Invoice", include="enhancedAllCustomFields")


def fetch_payment_dates(access_token: str, realm_id: str) -> dict[str, str]:
    """Return {invoice_id: payment_date} using the latest payment date per invoice."""
    payments = _qbo_fetch_all(access_token, realm_id, "Payment")
    inv_date: dict[str, str] = {}
    for pmt in payments:
        pay_date = pmt.get("TxnDate", "")
        for line in pmt.get("Line", []):
            for lt in line.get("LinkedTxn", []):
                if lt.get("TxnType") == "Invoice":
                    inv_id = lt["TxnId"]
                    if inv_id not in inv_date or pay_date > inv_date[inv_id]:
                        inv_date[inv_id] = pay_date
    return inv_date


# ---------------------------------------------------------------------------
# Invoice parsing helpers
# ---------------------------------------------------------------------------

def _get_partner(invoice: dict) -> str:
    for cf in invoice.get("CustomField", []):
        if str(cf.get("DefinitionId", "")) == PARTNER_FIELD_DEF_ID:
            return (cf.get("StringValue") or "").strip()
    return ""


def _classify(invoice: dict) -> tuple[str, bool]:
    """Return (status_label, is_void)."""
    total = float(invoice.get("TotalAmt", 0) or 0)
    balance = float(invoice.get("Balance", 0) or 0)
    if total == 0:
        return "Void", True
    return ("Paid", False) if balance == 0 else ("Open", False)


# ---------------------------------------------------------------------------
# Google Sheets sync
# ---------------------------------------------------------------------------

def _get_worksheet() -> gspread.Worksheet:
    creds_info = json.loads(os.environ["GOOGLE_SERVICE_ACCOUNT_JSON"])
    creds = Credentials.from_service_account_info(
        creds_info,
        scopes=["https://www.googleapis.com/auth/spreadsheets"],
    )
    gc = gspread.authorize(creds)
    return gc.open_by_key(SPREADSHEET_ID).worksheet(SHEET_NAME)


def sync(ws: gspread.Worksheet, invoices: list[dict], payment_dates: dict[str, str]) -> None:
    # Read current sheet state once (row 1 = header, rows 2+ = data)
    all_rows: list[list[str]] = ws.get_all_values()
    data_rows = all_rows[1:] if len(all_rows) > 1 else []

    # invoice_num → 1-based sheet row number (row 2 = first data row)
    existing: dict[str, int] = {
        row[0].strip(): idx + 2
        for idx, row in enumerate(data_rows)
        if row and row[0].strip()
    }

    # Helper: read H value (index 7) for a given sheet row
    def h_value(sheet_row: int) -> str:
        row = all_rows[sheet_row - 1] if sheet_row - 1 < len(all_rows) else []
        return row[7].strip() if len(row) > 7 else ""

    updates: list[dict] = []
    new_rows: list[list] = []
    void_rows: list[int] = []

    for inv in invoices:
        partner = _get_partner(inv)
        if not partner:
            continue

        status, is_void = _classify(inv)
        doc_num = (inv.get("DocNumber") or "").strip()

        if is_void:
            if doc_num in existing:
                void_rows.append(existing[doc_num])
            continue

        inv_id = inv.get("Id", "")
        row_a_g: list = [
            doc_num,
            inv.get("TxnDate", ""),
            (inv.get("CustomerRef") or {}).get("name", ""),
            partner,
            inv.get("TotalAmt", ""),
            status,
            payment_dates.get(inv_id, "") if status == "Paid" else "",
        ]

        if doc_num in existing:
            sr = existing[doc_num]
            updates.append({"range": f"A{sr}:G{sr}", "values": [row_a_g]})
            if status == "Paid":
                hv = h_value(sr)
                if hv:
                    updates.append({"range": f"I{sr}", "values": [[hv]]})
        else:
            new_rows.append(row_a_g)

    # 1. Apply column A-G updates (no row count change)
    if updates:
        ws.batch_update(updates, value_input_option="USER_ENTERED")
        print(f"Updated {len(updates)} cell range(s) for existing rows.")

    # 2. Delete void rows bottom-up (preserves remaining row indices)
    for row_num in sorted(set(void_rows), reverse=True):
        ws.delete_rows(row_num)
        print(f"Deleted void invoice at row {row_num}.")

    # 3. Append new rows
    if new_rows:
        ws.append_rows(new_rows, value_input_option="USER_ENTERED")
        print(f"Appended {len(new_rows)} new invoice row(s).")

    total_partner = sum(1 for inv in invoices if _get_partner(inv) and not _classify(inv)[1])
    print(
        f"Done. Partner invoices: {total_partner} active, "
        f"{len(void_rows)} void removed, {len(new_rows)} new."
    )


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

def main() -> None:
    realm_id = os.environ["QBO_REALM_ID"]

    print("Refreshing QBO access token...")
    access_token = refresh_qbo_token()

    print("Fetching invoices from QBO...")
    invoices = fetch_invoices(access_token, realm_id)
    print(f"  Retrieved {len(invoices)} total invoices.")

    print("Fetching payment dates from QBO...")
    payment_dates = fetch_payment_dates(access_token, realm_id)
    print(f"  Payment dates found for {len(payment_dates)} invoices.")

    print("Connecting to Google Sheet...")
    ws = _get_worksheet()

    print("Syncing sheet...")
    sync(ws, invoices, payment_dates)


if __name__ == "__main__":
    main()
