#!/usr/bin/env python3
"""
ip_enrich.py
============
Fills in "Location", "Hosted in AS", and "AS Name" columns for any Excel
sheet that has an "IP Address" column (IPv4 and/or IPv6), using the free
ip-api.com batch geolocation/ASN API.

USAGE
-----
    pip install pandas openpyxl requests
    python ip_enrich.py "Copy_of_New_Top_Games_July.xlsx"

    # optional: choose output path / a specific sheet only
    python ip_enrich.py input.xlsx -o output.xlsx --sheet "New Gaming Apps-June"

WHAT IT DOES
------------
1. Opens the workbook and scans every sheet (or just the one you name with
   --sheet) for a header row containing "IP Address".
2. Collects every unique IP in that column (skips blanks, private/reserved
   IPs are labeled instead of queried).
3. Sends them to ip-api.com in batches of 100 (its max per request), which
   returns country / region / city / ISP / org / ASN for each IP - works for
   both IPv4 and IPv6.
4. Writes the results into the "Location", "Hosted in AS" and "AS Name"
   columns (matched by header name, so column order doesn't matter) without
   touching any other formatting, merged cells, or data in the workbook.
5. Saves everything to a new output file.

NOTES ON ACCURACY (please read)
--------------------------------
- ASN / hosting-provider data comes straight from live global BGP routing
  tables, so it is essentially ground truth - very reliable.
- "Location" (city/country) is a best-effort geolocation of the IP block.
  For IPs that belong to a CDN or cloud edge network (AWS CloudFront,
  Cloudflare, Akamai, etc. - several of the IPv6 addresses in your sheet,
  e.g. the 2600:9000:...  range, are Amazon/CloudFront edge addresses),
  the "location" reflects the nearest edge PoP that answered, NOT
  necessarily the city where the game's backend actually lives. No IP
  geolocation source (free or paid) can guarantee pinpoint accuracy here -
  treat city-level results as indicative, and the ASN/org as the reliable
  part.
- No external service ever promises "100% accurate" geolocation - if this
  data is going into something like a compliance report, use the ASN/owner
  as the authoritative field and treat city/region as supporting context.

RATE LIMITS
-----------
ip-api.com's free endpoint allows 45 requests/minute (a "batch" of up to
100 IPs only counts as 1 request), no API key needed. This script sleeps
briefly between batches to stay under that. If you have thousands of IPs
or need higher reliability/SLA, sign up for a free ipinfo.io token and set
IPINFO_TOKEN as an environment variable - the script will automatically use
it as a fallback for any IP ip-api.com fails to resolve.
"""
import argparse
import ipaddress
import os
import sys
import time

import requests
from openpyxl import load_workbook

BATCH_URL = "http://ip-api.com/batch"
FIELDS = "status,message,country,regionName,city,isp,org,as,query"
BATCH_SIZE = 100
SLEEP_BETWEEN_BATCHES = 1.5
IPINFO_TOKEN = os.environ.get("IPINFO_TOKEN", "").strip()


def clean_ip(value):
    if value is None:
        return None
    s = str(value).strip()
    if not s:
        return None
    try:
        ipaddress.ip_address(s)
        return s
    except ValueError:
        return None


def is_private(ip_str):
    try:
        ip = ipaddress.ip_address(ip_str)
        return ip.is_private or ip.is_loopback or ip.is_link_local or ip.is_reserved
    except ValueError:
        return False


def ip_api_batch(ips):
    payload = [{"query": ip, "fields": FIELDS} for ip in ips]
    for attempt in range(4):
        try:
            resp = requests.post(BATCH_URL, json=payload, timeout=25)
            if resp.status_code == 429:
                time.sleep(5 * (attempt + 1))
                continue
            resp.raise_for_status()
            return resp.json()
        except requests.RequestException as e:
            print(f"  ! batch request failed ({e}), retrying...", file=sys.stderr)
            time.sleep(3 * (attempt + 1))
    return [{"query": ip, "status": "fail", "message": "request failed"} for ip in ips]


def ipinfo_lookup(ip):
    """Fallback single-IP lookup via ipinfo.io, only used if IPINFO_TOKEN is set
    and ip-api.com failed for that IP."""
    if not IPINFO_TOKEN:
        return None
    try:
        resp = requests.get(
            f"https://ipinfo.io/{ip}/json",
            params={"token": IPINFO_TOKEN},
            timeout=15,
        )
        resp.raise_for_status()
        data = resp.json()
        org = data.get("org", "")  # usually "ASxxxx Name"
        asn, _, asname = org.partition(" ")
        return {
            "status": "success",
            "country": data.get("country", ""),
            "regionName": data.get("region", ""),
            "city": data.get("city", ""),
            "as": org,
            "asn": asn if asn.startswith("AS") else "",
            "asname": asname or org,
        }
    except requests.RequestException:
        return None


def lookup_all(ips):
    """Return dict ip -> {'location':..., 'asn':..., 'asname':...}"""
    results = {}
    to_query = []
    for ip in ips:
        if is_private(ip):
            results[ip] = {"location": "Private/Reserved IP", "asn": "", "asname": ""}
        else:
            to_query.append(ip)

    total = len(to_query)
    for i in range(0, total, BATCH_SIZE):
        chunk = to_query[i : i + BATCH_SIZE]
        print(f"Looking up {i + 1}-{min(i + BATCH_SIZE, total)} of {total} IPs...")
        data = ip_api_batch(chunk)
        for entry in data:
            ip = entry.get("query")
            if entry.get("status") == "success":
                parts = [p for p in [entry.get("city"), entry.get("regionName"), entry.get("country")] if p]
                as_field = entry.get("as", "") or ""
                asn, _, asname = as_field.partition(" ")
                if not asname:
                    asname = entry.get("org") or entry.get("isp") or ""
                results[ip] = {
                    "location": ", ".join(parts) if parts else "Unknown",
                    "asn": asn,
                    "asname": asname,
                }
            else:
                fallback = ipinfo_lookup(ip)
                if fallback:
                    parts = [p for p in [fallback.get("city"), fallback.get("regionName"), fallback.get("country")] if p]
                    results[ip] = {
                        "location": ", ".join(parts) if parts else "Unknown",
                        "asn": fallback.get("asn", ""),
                        "asname": fallback.get("asname", ""),
                    }
                else:
                    results[ip] = {"location": "Lookup failed", "asn": "", "asname": ""}
        if i + BATCH_SIZE < total:
            time.sleep(SLEEP_BETWEEN_BATCHES)
    return results


def process_workbook(input_path, output_path, only_sheet=None):
    wb = load_workbook(input_path)
    target_sheets = [only_sheet] if only_sheet else wb.sheetnames

    sheet_plans = []
    all_ips = set()

    for name in target_sheets:
        if name not in wb.sheetnames:
            print(f"! sheet '{name}' not found, skipping", file=sys.stderr)
            continue
        ws = wb[name]
        header_row = [c.value for c in ws[1]]
        if "IP Address" not in header_row:
            continue

        col = {h: idx + 1 for idx, h in enumerate(header_row) if h}
        ip_col = col["IP Address"]
        loc_col = col.get("Location")
        asn_col = col.get("Hosted in AS")
        asname_col = col.get("AS Name")

        if not (loc_col or asn_col or asname_col):
            print(f"! sheet '{name}' has an IP Address column but no Location/"
                  f"Hosted in AS/AS Name column to fill - skipping", file=sys.stderr)
            continue

        row_ips = []
        for row in range(2, ws.max_row + 1):
            ip = clean_ip(ws.cell(row=row, column=ip_col).value)
            row_ips.append((row, ip))
            if ip:
                all_ips.add(ip)

        sheet_plans.append((name, row_ips, loc_col, asn_col, asname_col))

    if not sheet_plans:
        print("No sheet with an 'IP Address' column (plus Location/Hosted in AS/"
              "AS Name) was found. Nothing to do.", file=sys.stderr)
        sys.exit(1)

    print(f"Found {len(all_ips)} unique IP address(es) across {len(sheet_plans)} sheet(s).")
    results = lookup_all(sorted(all_ips))

    for name, row_ips, loc_col, asn_col, asname_col in sheet_plans:
        ws = wb[name]
        for row, ip in row_ips:
            if not ip:
                continue
            r = results.get(ip, {"location": "Unknown", "asn": "", "asname": ""})
            if loc_col:
                ws.cell(row=row, column=loc_col).value = r["location"]
            if asn_col:
                ws.cell(row=row, column=asn_col).value = r["asn"]
            if asname_col:
                ws.cell(row=row, column=asname_col).value = r["asname"]

    wb.save(output_path)
    print(f"\nDone. Saved: {output_path}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("input", help="Path to the input .xlsx file")
    parser.add_argument("-o", "--output", default=None, help="Path to save the output .xlsx (default: <input>_enriched.xlsx)")
    parser.add_argument("--sheet", default=None, help="Only process this sheet name (default: scan all sheets)")
    args = parser.parse_args()

    output_path = args.output or (
        os.path.splitext(args.input)[0] + "_enriched.xlsx"
    )
    process_workbook(args.input, output_path, args.sheet)
