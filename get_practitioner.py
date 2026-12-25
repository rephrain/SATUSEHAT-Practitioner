"""Read NIKs from nakes-oratio.xlsx, look up SATUSEHAT Practitioner IDs, write a CSV."""
import csv
import os
import sys
import time

import requests
from dotenv import load_dotenv
from openpyxl import load_workbook

load_dotenv()
BASE_URL = os.getenv("BASE_URL", "").strip().rstrip("/")
TOKEN_URL = f"{BASE_URL}/oauth2/v1/accesstoken"
PRACTITIONER_URL = f"{BASE_URL}/fhir-r4/v1/Practitioner"
NIK_SYSTEM = "https://fhir.kemkes.go.id/id/nik"
INPUT_FILE = "nakes-oratio.xlsx"
OUTPUT_FILE = "practitioner_ihs.csv"


class TokenManager:
    """Gets an access token and reuses it until shortly before it expires."""

    def __init__(self, session, client_id, client_secret):
        self.session = session
        self.client_id = client_id
        self.client_secret = client_secret
        self.token = None
        self.expires_at = 0.0

    def get(self, force=False):
        if force or not self.token or time.time() >= self.expires_at:
            r = self.session.post(
                TOKEN_URL,
                params={"grant_type": "client_credentials"},
                data={"client_id": self.client_id, "client_secret": self.client_secret},
                timeout=30,
            )
            # No retry here: a failed attempt is rate limited for 1 minute.
            if not r.ok:
                sys.exit(f"Authentication failed ({r.status_code}): {r.text}")
            body = r.json()
            self.token = body["access_token"]
            self.expires_at = time.time() + int(body.get("expires_in", 3599)) - 60
        return self.token


def clean_nik(value):
    """Return (nik, error)."""
    if isinstance(value, (int, float)):
        # Excel keeps only 15 significant digits, so a numeric 16-digit NIK is unreliable.
        return str(int(value)), "NIK stored as number; format the column as Text and re-enter"
    nik = str(value).strip().lstrip("'").replace(" ", "")
    if len(nik) != 16 or not nik.isdigit():
        return nik, "NIK is not 16 digits"
    return nik, ""


def read_rows(path):
    ws = load_workbook(path, read_only=True, data_only=True).active
    rows = ws.iter_rows(values_only=True)

    # Find the header row (the first row with a cell containing "NIK").
    for row in rows:
        headers = [str(c or "").strip().lower() for c in row]
        nik_col = next((i for i, h in enumerate(headers) if h == "nik" or h.startswith("nik ")), None)
        if nik_col is not None:
            break
    else:
        sys.exit("No 'NIK' column found in the first sheet.")

    name_col = next((i for i, h in enumerate(headers) if h.startswith(("nama", "name"))), None)

    for row in rows:
        if nik_col >= len(row) or row[nik_col] in (None, ""):
            continue
        name = row[name_col] if name_col is not None and name_col < len(row) else ""
        yield row[nik_col], str(name or "").strip()


def find_practitioner(session, tokens, nik):
    """Return (ihs_id, name, error)."""
    refreshed = False
    for attempt in range(4):
        try:
            r = session.get(
                PRACTITIONER_URL,
                params={"identifier": f"{NIK_SYSTEM}|{nik}"},
                headers={"Authorization": f"Bearer {tokens.get()}"},
                timeout=30,
            )
        except requests.RequestException as e:
            error = type(e).__name__
        else:
            if r.status_code == 401 and not refreshed:
                tokens.get(force=True)
                refreshed = True
                continue
            if r.ok:
                entries = r.json().get("entry") or []
                if not entries:
                    return "", "", "not found"
                res = entries[0]["resource"]
                names = res.get("name") or [{}]
                return res.get("id", ""), names[0].get("text", ""), ""
            error = f"HTTP {r.status_code}"
            if r.status_code != 429 and r.status_code < 500:
                return "", "", error
        time.sleep(2 ** attempt)
    return "", "", error


def main():
    client_id = os.getenv("CLIENT_ID")
    client_secret = os.getenv("CLIENT_SECRET")
    if not all([BASE_URL, client_id, client_secret]):
        sys.exit("Set BASE_URL, CLIENT_ID and CLIENT_SECRET in .env")

    session = requests.Session()
    tokens = TokenManager(session, client_id, client_secret)
    total = found = 0

    with open(OUTPUT_FILE, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(["nik", "nama", "ihs_practitioner_id", "keterangan"])
        for raw_nik, excel_name in read_rows(INPUT_FILE):
            total += 1
            nik, error = clean_nik(raw_nik)
            ihs_id = api_name = ""
            if not error:
                ihs_id, api_name, error = find_practitioner(session, tokens, nik)
                time.sleep(0.3)  # be gentle with the API
            found += bool(ihs_id)
            writer.writerow([nik, excel_name or api_name, ihs_id, error])
            f.flush()
            print(f"[{total}] ****{nik[-4:]}: {ihs_id or error}")

    print(f"Done: {found}/{total} found. Saved to {OUTPUT_FILE}")


if __name__ == "__main__":
    main()