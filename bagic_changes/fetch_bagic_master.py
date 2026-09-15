"""Fetch the full BAGIC vehicle master from the Bajaj Allianz API into a CSV.

The API is paginated (page starts at 0); we keep requesting pages until
`hasNext` is False and write every record to one CSV.

Credentials are NEVER hardcoded here. The API key is read from the environment
(or from the git-ignored `.env` file at the repo root):

    BAGIC_API_KEY=...          # required, sent as the X-API-Key header
    BAGIC_API_URL=...          # optional, defaults to the production endpoint

Usage:
    python bagic_changes/fetch_bagic_master.py
    python bagic_changes/fetch_bagic_master.py --size 5000 --out my_dump.csv

The CSV it writes uses snake_case headers (vehicle_code, vehicle_make, ...),
which is exactly the layout `compare_bagic.py` / `bagic.py` expect as the
NEW master.
"""

import argparse
import csv
import os
import re
import sys
import time
from datetime import date
from pathlib import Path

import requests

try:
    from dotenv import load_dotenv
except ImportError:  # dotenv is optional - plain env vars work too
    load_dotenv = None

HERE = Path(__file__).resolve().parent
REPO_ROOT = HERE.parent

DEFAULT_URL = "https://webapi.bajajgeneral.com/BagicVehicleVerification/api/v1/vehicles"
DEFAULT_SIZE = 1000
MAX_RETRIES = 5
RETRY_BACKOFF = 3  # seconds, multiplied by the attempt number

# Column order for the CSV. Anything the API returns that is not listed here is
# appended at the end, so a new API field never gets silently dropped.
PREFERRED_ORDER = [
    "vehicle_code",
    "vehicle_make", "vehicle_make_code",
    "vehicle_model", "vehicle_model_code",
    "vehicle_subtype", "vehicle_subtype_code",
    "vehicle_type", "vehicle_type_code",
    "cubic_capacity", "carrying_capacity", "vehicle_gvw",
    "fuel", "model_type", "vehicle_segment", "kw",
]


def load_env():
    """Load the git-ignored .env (repo root, then this folder) if present."""
    if load_dotenv is None:
        return
    for candidate in (REPO_ROOT / ".env", HERE / ".env"):
        if candidate.exists():
            load_dotenv(candidate, override=False)


def mask(secret: str) -> str:
    """Show only enough of a key to confirm which one is in use."""
    if not secret:
        return "<empty>"
    if len(secret) <= 4:
        return "*" * len(secret)
    return f"{secret[:2]}{'*' * (len(secret) - 4)}{secret[-2:]}"


def to_snake(name: str) -> str:
    """vehicleTypeCode -> vehicle_type_code"""
    return re.sub(r"(?<!^)(?=[A-Z])", "_", name).lower()


def fetch_page(session: requests.Session, url: str, page: int, size: int, timeout: int) -> dict:
    """GET one page, retrying on network errors / 429 / 5xx."""
    last_error = None
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            resp = session.get(url, params={"page": page, "size": size}, timeout=timeout)
            if resp.status_code in (401, 403):
                # Do not retry an auth failure - the key is wrong.
                raise SystemExit(
                    f"Authentication failed (HTTP {resp.status_code}). "
                    "Check BAGIC_API_KEY in your .env file."
                )
            if resp.status_code in (429, 500, 502, 503, 504):
                raise requests.HTTPError(f"HTTP {resp.status_code}")
            resp.raise_for_status()
            return resp.json()
        except (requests.RequestException, ValueError) as e:
            last_error = e
            if attempt == MAX_RETRIES:
                break
            wait = RETRY_BACKOFF * attempt
            print(f"  page {page}: {e} - retry {attempt}/{MAX_RETRIES - 1} in {wait}s")
            time.sleep(wait)
    raise SystemExit(f"Giving up on page {page} after {MAX_RETRIES} attempts: {last_error}")


def fetch_all(url, api_key, size, start_page, max_pages, timeout):
    session = requests.Session()
    session.headers.update({"X-API-Key": api_key, "Accept": "application/json"})

    rows, page, pages_done = [], start_page, 0
    total_records = total_pages = None

    while True:
        payload = fetch_page(session, url, page, size, timeout)

        if total_records is None:
            total_records = payload.get("totalRecords")
            total_pages = payload.get("totalPages")
            print(f"totalRecords={total_records}  totalPages={total_pages}  pageSize={size}")

        batch = payload.get("data") or []
        rows.extend(batch)
        pages_done += 1
        print(f"  page {page}: +{len(batch)} rows (running total {len(rows)})")

        if not payload.get("hasNext") or not batch:
            break
        if max_pages is not None and pages_done >= max_pages:
            print(f"Stopping early: --max-pages {max_pages} reached.")
            break
        page += 1

    if total_records is not None and len(rows) != total_records:
        print(f"WARNING: fetched {len(rows)} rows but API reported "
              f"totalRecords={total_records}.")
    return rows


def write_csv(rows, out_path: Path, raw_headers: bool) -> None:
    if not rows:
        raise SystemExit("API returned no rows - nothing to write.")

    # Union of keys across all rows, first-seen order, so a field that only
    # appears on later records still makes it into the header.
    api_fields = list(dict.fromkeys(k for row in rows for k in row))
    header_for = {f: (f if raw_headers else to_snake(f)) for f in api_fields}

    headers = [header_for[f] for f in api_fields]
    if not raw_headers:
        ordered = [h for h in PREFERRED_ORDER if h in headers]
        headers = ordered + [h for h in headers if h not in ordered]

    out_path.parent.mkdir(parents=True, exist_ok=True)
    with out_path.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=headers, extrasaction="ignore")
        writer.writeheader()
        for row in rows:
            writer.writerow({
                header_for[k]: ("" if v is None else str(v).strip())
                for k, v in row.items()
            })
    print(f"Wrote {len(rows)} rows x {len(headers)} columns -> {out_path}")


def main():
    parser = argparse.ArgumentParser(
        description="Download the BAGIC vehicle master (paginated API) to CSV.")
    parser.add_argument("--size", type=int, default=DEFAULT_SIZE,
                        help=f"records per page (default {DEFAULT_SIZE})")
    parser.add_argument("--start-page", type=int, default=0,
                        help="first page to fetch (API pagination starts at 0)")
    parser.add_argument("--max-pages", type=int, default=None,
                        help="stop after this many pages (for a quick smoke test)")
    parser.add_argument("--timeout", type=int, default=120,
                        help="per-request timeout in seconds")
    parser.add_argument("--out", default=None,
                        help="output CSV path (default bagic_changes/bagic_api_master_<today>.csv)")
    parser.add_argument("--raw-headers", action="store_true",
                        help="keep the API's camelCase headers instead of snake_case")
    args = parser.parse_args()

    load_env()
    api_key = os.getenv("BAGIC_API_KEY", "").strip()
    if not api_key:
        sys.exit(
            "BAGIC_API_KEY is not set.\n"
            "  1. copy .env.example to .env\n"
            "  2. put the real key in BAGIC_API_KEY\n"
            "(.env is git-ignored, so the key never reaches the repo)"
        )
    url = os.getenv("BAGIC_API_URL", "").strip() or DEFAULT_URL

    out_path = Path(args.out) if args.out else HERE / f"bagic_api_master_{date.today()}.csv"

    print(f"GET {url}")
    print(f"X-API-Key: {mask(api_key)}")
    rows = fetch_all(url, api_key, args.size, args.start_page, args.max_pages, args.timeout)
    write_csv(rows, out_path, args.raw_headers)


if __name__ == "__main__":
    main()
