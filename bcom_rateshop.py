#!/usr/bin/env python3
"""
Booking.com airport-transfer rate shopper.

Reads a route list (route_list.xlsx), runs the Apify actor
voyager/booking-airport-taxis-scraper once per route, writes every quote to one
Excel file, flags any dropoff that did not resolve to what you intended, and adds
editable Commission %, Margin % and Target Rate formula columns.

Every field returned by the actor is exported, and each run has a spend cap with
a y/n confirmation before anything is charged.

USAGE
    1. pip install -r requirements.txt
    2. Set your Apify token (Apify Console > Settings > API & Integrations):
         export APIFY_TOKEN=apify_api_xxxxxxxx      (macOS/Linux)
         setx APIFY_TOKEN "apify_api_xxxxxxxx"      (Windows, then reopen the terminal)
    3. Fill in route_list.xlsx
    4. python bcom_rateshop.py
       python bcom_rateshop.py my_routes.xlsx my_output.xlsx
"""

import os
import sys
import time
import difflib
import datetime as dt

import requests
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ----------------------------------------------------------------------------
# Config
# ----------------------------------------------------------------------------
ACTOR = "voyager~booking-airport-taxis-scraper"
TOKEN = os.environ.get("APIFY_TOKEN", "").strip()
ENDPOINT = f"https://api.apify.com/v2/acts/{ACTOR}/run-sync-get-dataset-items"

DEFAULT_INPUT = "route_list.xlsx"
OUTPUT_FOLDER = "Rateshopping extract"
DEFAULT_OUTPUT = os.path.join(
    OUTPUT_FOLDER, "bcom_rates_{:%Y%m%d_%H%M}.xlsx".format(dt.datetime.now()))

DEFAULT_COMMISSION = 0.20   # example value: set your own assumption
DEFAULT_MARGIN = 0.10       # example value: set your own assumption
MATCH_THRESHOLD = 0.55      # name-similarity below this gets flagged
REQUEST_TIMEOUT = 120       # seconds per route
PAUSE_BETWEEN = 1.0         # polite pause between routes

# --- Spend-cap settings ------------------------------------------------------
COST_PER_QUOTE = 0.005      # $ per result (Apify pricing)
CAP_PER_ROUTE = 0.055       # $ budget per route (running-total cap)
MAX_COST_USD = 10.00        # hard ceiling for any single run, no exceptions
AVG_QUOTES_PER_ROUTE = 9    # used only for the pre-run estimate
WORST_CASE_QUOTES = 15      # used for the "can we afford the next route?" check

# ----------------------------------------------------------------------------
# Output columns. The target-rate formula columns are added after these.
# ----------------------------------------------------------------------------
DATA_HEADERS = [
    # route identity
    "RouteID", "City", "From Polygon", "To Polygon",
    "From (resolved)", "To (intended)", "Dropoff (resolved)", "Match?",
    # quote basics
    "PickupDateTime", "Currency", "Vehicle Class", "Car Model",
    "Model Description", "Supplier", "Supplier Tier", "Price",
    # pricing extras
    "Original Price", "Discount %",
    # service details
    "M&G", "Cancellation", "Cancellation Lead (min)", "Public Transport",
    # capacity / journey
    "Bags", "Max Pax", "Driving Distance (km)", "Duration (min)", "Type",
    # availability window
    "Hour From", "Hour Until", "Frequency (min)",
    # references
    "ResultReference", "Supplier ID", "Supplier Location ID", "Price Rule ID",
    "Booking Link", "Car Image URL",
    # pickup location detail
    "Pickup locationId", "Pickup Postcode", "Pickup City", "Pickup Country",
    "Pickup Airport Code", "Pickup Location Type", "Pickup Lat", "Pickup Lng",
    "Pickup Timezone",
    # dropoff location detail
    "Dropoff locationId", "Dropoff Postcode", "Dropoff City", "Dropoff Country",
    "Dropoff Airport Code", "Dropoff Location Type", "Dropoff Lat", "Dropoff Lng",
]
CALC_HEADERS = ["Commission %", "Margin %", "Target Rate"]


# ----------------------------------------------------------------------------
# Reading the route list
# ----------------------------------------------------------------------------
def read_routes(path):
    wb = load_workbook(path, data_only=True)
    ws = wb["Routes"] if "Routes" in wb.sheetnames else wb.active
    rows = list(ws.iter_rows(values_only=True))
    header = [str(h).strip() if h is not None else "" for h in rows[0]]
    idx = {h.lower(): i for i, h in enumerate(header)}

    def get(r, *names, default=None):
        for n in names:
            if n.lower() in idx:
                v = r[idx[n.lower()]]
                if v is not None and str(v).strip() != "":
                    return v
        return default

    routes = []
    for r in rows[1:]:
        if r is None or all(c is None or str(c).strip() == "" for c in r):
            continue
        pickup = get(r, "From", "Pickup", "From (intended)")
        dropoff = get(r, "To", "Dropoff", "To (intended)")
        if not pickup or not dropoff:
            continue
        routes.append({
            "RouteID": get(r, "RouteID", "Route ID", default=""),
            "City": get(r, "City", default=""),
            "from_polygon": get(r, "From Polygon", "FromPolygon", default=""),
            "to_polygon": get(r, "To Polygon", "ToPolygon", default=""),
            "pickup": str(pickup).strip(),
            "dropoff": str(dropoff).strip(),
            "date": _fmt_date(get(r, "Date", "Pickup Date")),
            "time": _fmt_time(get(r, "Time", "Pickup Time")),
            "currency": str(get(r, "Currency", default="EUR")).strip().upper(),
            "passengers": int(get(r, "Passengers", "Pax", default=2)),
            "expected_id": str(get(r, "ExpectedDropoffId", "Expected Dropoff Id", default="")).strip(),
        })
    return routes


def _fmt_date(v):
    if v is None or str(v).strip() == "":
        return ""
    if isinstance(v, (dt.datetime, dt.date)):
        return v.strftime("%Y-%m-%d")
    return str(v).strip()


def _fmt_time(v):
    if v is None or str(v).strip() == "":
        return ""
    if isinstance(v, dt.datetime):
        return v.strftime("%H:%M")
    if isinstance(v, dt.time):
        return v.strftime("%H:%M")
    return str(v).strip()


# ----------------------------------------------------------------------------
# Calling the actor
# ----------------------------------------------------------------------------
def fetch_route(route):
    payload = {
        "pickupLocation": route["pickup"],
        "dropoffLocation": route["dropoff"],
        "numberOfPassengers": route["passengers"],
        "currency": route["currency"],
    }
    if route["date"]:
        payload["pickupDate"] = route["date"]
    if route["time"]:
        payload["pickupTime"] = route["time"]

    resp = requests.post(
        ENDPOINT,
        headers={"Authorization": f"Bearer {TOKEN}"},  # keeps the token out of error URLs
        json=payload,
        timeout=REQUEST_TIMEOUT,
    )
    resp.raise_for_status()
    return resp.json()


# ----------------------------------------------------------------------------
# Shaping the results
# ----------------------------------------------------------------------------
def _name_match(intended, resolved, expected_id, resolved_id):
    if expected_id:
        if expected_id == resolved_id:
            return "OK (id match)"
        return "ID MISMATCH - check"
    a = (intended or "").lower().split(",")[0]
    b = (resolved or "").lower().split(",")[0]
    ratio = difflib.SequenceMatcher(None, a, b).ratio()
    return "OK" if ratio >= MATCH_THRESHOLD else "CHECK name"


def _cancellation(ti):
    """Turn the three cancellation flags into one readable label."""
    if ti.get("nonRefundable"):
        return "Non-refundable"
    if ti.get("twentyFourHourCancellation"):
        return "Free 24h"
    if ti.get("twoHourCancellation"):
        return "Free 2h"
    lead = ti.get("cancellationLeadTimeMinutes")
    if lead:
        hours = int(lead) / 60
        return f"Free {hours:g}h"
    return ""


def _yesno(v):
    if v is True:
        return "Yes"
    if v is False:
        return "No"
    return ""


def flatten_items(route, items):
    out = []
    for it in items:
        pu = it.get("pickupLocation", {}) or {}
        do = it.get("dropoffLocation", {}) or {}
        ti = it.get("taxiInfo", {}) or {}
        car = ti.get("carDetails", {}) or {}
        pu_ll = pu.get("latLng", {}) or {}
        do_ll = do.get("latLng", {}) or {}
        resolved_id = do.get("locationId", "")
        out.append({
            # route identity
            "RouteID": route["RouteID"],
            "City": route["City"],
            "From Polygon": route["from_polygon"],
            "To Polygon": route["to_polygon"],
            "From (resolved)": pu.get("name", ""),
            "To (intended)": route["dropoff"],
            "Dropoff (resolved)": do.get("name", ""),
            "Match?": _name_match(route["dropoff"], do.get("name", ""),
                                  route["expected_id"], resolved_id),
            # quote basics
            "PickupDateTime": ti.get("predictedPickupDateTime", ""),
            "Currency": ti.get("currency", route["currency"]),
            "Vehicle Class": car.get("description", ""),
            "Car Model": car.get("model", ""),
            "Model Description": car.get("modelDescription", ""),
            "Supplier": ti.get("supplierName", ""),
            "Supplier Tier": ti.get("supplierCategory", ""),
            "Price": ti.get("price", ""),
            # pricing extras
            "Original Price": ti.get("originalPrice", ""),
            "Discount %": ti.get("priceDiscountPercentage", ""),
            # service details
            "M&G": _yesno(ti.get("meetAndGreet")),
            "Cancellation": _cancellation(ti),
            "Cancellation Lead (min)": ti.get("cancellationLeadTimeMinutes", ""),
            "Public Transport": _yesno(ti.get("publicTransport")),
            # capacity / journey
            "Bags": ti.get("bags", ""),
            "Max Pax": ti.get("maxPassenger", ""),
            "Driving Distance (km)": ti.get("drivingDistance", ""),
            "Duration (min)": ti.get("duration", ""),
            "Type": ti.get("type", ""),
            # availability window
            "Hour From": ti.get("hourFrom", ""),
            "Hour Until": ti.get("hourUntil", ""),
            "Frequency (min)": ti.get("frequencyMins", ""),
            # references
            "ResultReference": ti.get("resultReference", ""),
            "Supplier ID": ti.get("supplierID", ""),
            "Supplier Location ID": ti.get("supplierLocationID", ""),
            "Price Rule ID": ti.get("priceRuleID", ""),
            "Booking Link": ti.get("link", ""),
            "Car Image URL": ti.get("imageUrl", ""),
            # pickup location detail
            "Pickup locationId": pu.get("locationId", ""),
            "Pickup Postcode": pu.get("postcode", ""),
            "Pickup City": pu.get("city", ""),
            "Pickup Country": pu.get("country", ""),
            "Pickup Airport Code": pu.get("airportCode", ""),
            "Pickup Location Type": pu.get("locationType", ""),
            "Pickup Lat": pu_ll.get("latitude", ""),
            "Pickup Lng": pu_ll.get("longitude", ""),
            "Pickup Timezone": pu.get("timezone", ""),
            # dropoff location detail
            "Dropoff locationId": resolved_id,
            "Dropoff Postcode": do.get("postcode", ""),
            "Dropoff City": do.get("city", ""),
            "Dropoff Country": do.get("country", ""),
            "Dropoff Airport Code": do.get("airportCode", ""),
            "Dropoff Location Type": do.get("locationType", ""),
            "Dropoff Lat": do_ll.get("latitude", ""),
            "Dropoff Lng": do_ll.get("longitude", ""),
        })
    return out


# ----------------------------------------------------------------------------
# Writing the Excel output
# ----------------------------------------------------------------------------
def write_output(rows, path):
    folder = os.path.dirname(path)
    if folder:
        os.makedirs(folder, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Rates"

    headers = DATA_HEADERS + CALC_HEADERS
    ws.append(headers)

    price_col = DATA_HEADERS.index("Price") + 1          # 1-based
    orig_col = DATA_HEADERS.index("Original Price") + 1
    comm_col = len(DATA_HEADERS) + 1
    marg_col = len(DATA_HEADERS) + 2
    targ_col = len(DATA_HEADERS) + 3

    for i, row in enumerate(rows, start=2):
        ws.append([row.get(h, "") for h in DATA_HEADERS] +
                  [DEFAULT_COMMISSION, DEFAULT_MARGIN, None])
        p = f"{get_column_letter(price_col)}{i}"
        c = f"{get_column_letter(comm_col)}{i}"
        m = f"{get_column_letter(marg_col)}{i}"
        # Markup strip: market price -> divide out commission -> divide out margin
        ws.cell(row=i, column=targ_col).value = f"={p}/(1+{c})/(1+{m})"

    _style(ws, len(rows), price_col, orig_col, comm_col, marg_col, targ_col)
    wb.save(path)
    return path


def _style(ws, n, price_col, orig_col, comm_col, marg_col, targ_col):
    font = "Arial"
    head_fill = PatternFill("solid", start_color="1F3864")
    head_font = Font(name=font, bold=True, color="FFFFFF", size=10)
    blue = Font(name=font, color="0000FF")          # editable inputs
    black = Font(name=font, color="000000")         # formulas
    base = Font(name=font, size=10)
    thin = Side(style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    last_col = targ_col
    ccy = '#,##0.00'
    pct = '0.0%'

    for col in range(1, last_col + 1):
        cell = ws.cell(row=1, column=col)
        cell.fill = head_fill
        cell.font = head_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    for r in range(2, n + 2):
        for col in range(1, last_col + 1):
            cell = ws.cell(row=r, column=col)
            cell.border = border
            if col in (comm_col, marg_col):
                cell.font = blue
                cell.number_format = pct
            elif col in (price_col, orig_col, targ_col):
                cell.font = black if col == targ_col else base
                cell.number_format = ccy
            else:
                cell.font = base

    # sensible default widths; long text columns wider
    wide = {"From (resolved)", "To (intended)", "Dropoff (resolved)",
            "Model Description", "Booking Link", "Car Image URL",
            "Pickup locationId", "Dropoff locationId",
            "From Polygon", "To Polygon"}
    for col in range(1, last_col + 1):
        name = ws.cell(row=1, column=col).value or ""
        ws.column_dimensions[get_column_letter(col)].width = 26 if name in wide else 13

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(last_col)}{n+1}"

    # Highlight any flagged resolution
    match_col = DATA_HEADERS.index("Match?") + 1
    warn = PatternFill("solid", start_color="FFF2CC")
    for r in range(2, n + 2):
        v = ws.cell(row=r, column=match_col).value
        if v and not str(v).startswith("OK"):
            ws.cell(row=r, column=match_col).fill = warn


# ----------------------------------------------------------------------------
# Main
# ----------------------------------------------------------------------------
def main():
    args = sys.argv[1:]
    in_path = args[0] if args else DEFAULT_INPUT
    out_path = args[1] if len(args) > 1 else DEFAULT_OUTPUT

    if not TOKEN:
        sys.exit("ERROR: set APIFY_TOKEN environment variable first.")
    if not os.path.exists(in_path):
        sys.exit(f"ERROR: route list not found: {in_path}")

    routes = read_routes(in_path)
    if not routes:
        sys.exit("No valid routes found (need at least From and To).")

    # ---- Spend cap: estimate + confirm ------------------------------------
    # one worst-case route of headroom, so short route lists can finish
    run_cap = min(len(routes) * CAP_PER_ROUTE + WORST_CASE_QUOTES * COST_PER_QUOTE,
                  MAX_COST_USD)
    estimate = len(routes) * AVG_QUOTES_PER_ROUTE * COST_PER_QUOTE
    print(f"Loaded {len(routes)} route(s) from {in_path}")
    print(f"Estimated cost: ~${estimate:.2f} "
          f"({len(routes)} routes x ~{AVG_QUOTES_PER_ROUTE} quotes x ${COST_PER_QUOTE})")
    print(f"Run cap: ${run_cap:.2f}  (hard ceiling: ${MAX_COST_USD:.2f})")
    answer = input("Proceed? (y/n): ").strip().lower()
    if answer != "y":
        sys.exit("Cancelled - nothing was spent.")
    print()

    all_rows, failures, total_quotes = [], [], 0
    spent = 0.0
    capped = False

    for i, route in enumerate(routes, 1):
        # ---- can we afford the worst-case next route? ----------------------
        worst_next = WORST_CASE_QUOTES * COST_PER_QUOTE
        if spent + worst_next > run_cap:
            capped = True
            remaining = len(routes) - i + 1
            print(f"\nSPEND CAP REACHED: ${spent:.2f} spent, cap is ${run_cap:.2f}.")
            print(f"Stopping here - {remaining} route(s) not fetched. "
                  f"Results so far are saved.")
            break

        label = f"{route['pickup']} -> {route['dropoff']} [{route['currency']}]"
        print(f"[{i}/{len(routes)}] {label} ...", end=" ", flush=True)
        try:
            items = fetch_route(route)
            rows = flatten_items(route, items)
            all_rows.extend(rows)
            total_quotes += len(rows)
            spent = total_quotes * COST_PER_QUOTE
            flags = {r["Match?"] for r in rows}
            note = "" if all(f.startswith("OK") for f in flags) else "  <-- CHECK RESOLUTION"
            print(f"{len(rows)} quotes{note}")
        except requests.HTTPError as e:
            print(f"FAILED ({e.response.status_code})")
            failures.append((label, str(e)))
        except Exception as e:
            print(f"FAILED ({e})")
            failures.append((label, str(e)))
        time.sleep(PAUSE_BETWEEN)

    if not all_rows:
        sys.exit("\nNo quotes returned for any route.")

    write_output(all_rows, out_path)
    print(f"\nSaved {total_quotes} quotes")
    print(f"Output: {out_path}")
    print(f"Actual cost: ~${spent:.2f}  ({total_quotes} results x ${COST_PER_QUOTE})")
    if capped:
        print("NOTE: run stopped early at the spend cap - re-run remaining routes "
              "in a second batch, or raise CAP_PER_ROUTE at the top of the script.")
    if failures:
        print(f"\n{len(failures)} route(s) failed:")
        for label, err in failures:
            print(f"  - {label}: {err}")


if __name__ == "__main__":
    main()
