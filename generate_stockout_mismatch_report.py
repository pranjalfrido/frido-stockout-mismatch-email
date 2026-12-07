"""
Frido Stock-Out Mismatch Report Generator
Finds SKUs where website status = "Stock Out" but warehouse has sufficient inventory.

Filters applied:
  1. websiteStatus = "Stock Out"
  2. totalInvt > threshold  (Mobility/Ergo Furniture > 10, all others > 30)
  3. avgSale > 0            (actively selling — exclude no-demand SKUs)
  4. lastSaleDate is not None (exclude never-sold SKUs)
  5. category != "Spare Parts"

Data source: same pre-computed dashboard JSON the Low RTD email uses.
Run: python generate_stockout_mismatch_report.py
"""

import json
import os
import urllib.request
from datetime import datetime, timezone
from pathlib import Path

import pandas as pd
import xlsxwriter

# ── Config ────────────────────────────────────────────────────────────────────

INV_JSON_URL       = "https://frido-navigator.vercel.app/inv-data-7d.json"
LOCAL_JSON_FALLBACK = Path(__file__).parent.parent / "frido-dashboard-01" / "public" / "inv-data-7d.json"
OUTPUT_DIR         = Path(__file__).parent

HIGH_VALUE_CATEGORIES = {"Mobility", "Ergo Furniture"}
THRESHOLD_HIGH_VALUE  = 10   # for Mobility & Ergo Furniture
THRESHOLD_DEFAULT     = 30   # for all other categories

EXCLUDE_CATEGORIES = {"Spare Parts"}

# ── Fetch JSON ────────────────────────────────────────────────────────────────

def fetch_inv_json():
    cron_secret = os.environ.get("CRON_SECRET", "")
    if not cron_secret and LOCAL_JSON_FALLBACK.exists():
        print(f"No CRON_SECRET — using local fallback: {LOCAL_JSON_FALLBACK}")
        with open(LOCAL_JSON_FALLBACK) as f:
            data = json.load(f)
    else:
        print(f"Fetching dashboard JSON: {INV_JSON_URL}")
        req = urllib.request.Request(INV_JSON_URL)
        if cron_secret:
            req.add_header("x-cron-secret", cron_secret)
        with urllib.request.urlopen(req, timeout=60) as r:
            data = json.load(r)

    print(f"  asOf           : {data.get('asOf', '?')}")
    print(f"  snapshotUpdated: {data.get('lastSnapshotUpdated', '?')}")
    print(f"  Total SKUs     : {len(data.get('skus', []))}")
    return data

# ── Build Report Rows ─────────────────────────────────────────────────────────

def build_report_rows(data):
    skus  = data.get("skus", [])
    rows  = []
    skipped = {"spare_parts": 0, "below_threshold": 0, "no_avg_sale": 0, "never_sold": 0, "not_stockout": 0}

    for s in skus:
        # 1. Must be Stock Out on website
        if s.get("websiteStatus") != "Stock Out":
            skipped["not_stockout"] += 1
            continue

        category = s.get("category", "")

        # 2. Exclude Spare Parts
        if category in EXCLUDE_CATEGORIES:
            skipped["spare_parts"] += 1
            continue

        total_invt = round(s.get("totalInvt", 0) or 0)
        threshold  = THRESHOLD_HIGH_VALUE if category in HIGH_VALUE_CATEGORIES else THRESHOLD_DEFAULT

        # 3. Must have inventory above threshold
        if total_invt <= threshold:
            skipped["below_threshold"] += 1
            continue

        # 4. Must have active sales (avgSale > 0)
        avg_sale = s.get("avgSale", 0) or 0
        if avg_sale <= 0:
            skipped["no_avg_sale"] += 1
            continue

        # 5. Must have sold at least once ever (lastSaleDate not None)
        if not s.get("lastSaleDate"):
            skipped["never_sold"] += 1
            continue

        rows.append({
            "category":        category,
            "sub_category":    s.get("subCategory", ""),
            "product_id":      s.get("sku", ""),
            "total_invt":      total_invt,
            "rtd_invt":        round(s.get("rtdInvt",        0) or 0),
            "raw_invt":        round(s.get("rawInvt",        0) or 0),
            "raw_blocked":     round(s.get("rawBlockedInvt", 0) or 0),
            "avg_sale":        avg_sale,
            "doi":             s.get("doi", 0) or 0,
            "stock_status":    s.get("stockStatus",   ""),
            "website_status":  s.get("websiteStatus", ""),
            "last_sale_date":  s.get("lastSaleDate",  ""),
            "threshold":       threshold,
        })

    print(f"  Skipped — not stock out   : {skipped['not_stockout']}")
    print(f"  Skipped — spare parts     : {skipped['spare_parts']}")
    print(f"  Skipped — below threshold : {skipped['below_threshold']}")
    print(f"  Skipped — no avg sale     : {skipped['no_avg_sale']}")
    print(f"  Skipped — never sold ever : {skipped['never_sold']}")
    return rows

# ── Excel Writer ──────────────────────────────────────────────────────────────

def safe_int(val):
    try:
        if val is None:
            return 0
        f = float(val)
        return 0 if (f != f) else int(f)
    except (TypeError, ValueError):
        return 0

def write_excel(rows, report_date, output_path):
    date_str = report_date.strftime("%d %b %Y")

    NAV = "#1A3A5C"
    GRY = "#F5F5F5"
    WHT = "#FFFFFF"
    RED = "#F4CCCC"
    ORA = "#FCE5CD"
    YEL = "#FFF2CC"
    GRN = "#D9EAD3"
    BLU = "#CFE2F3"

    wb = xlsxwriter.Workbook(str(output_path))
    wb.set_properties({"title": f"Frido Stock-Out Mismatch Report {date_str}"})

    def fmt(bold=False, bg=WHT, fc="#222222", num_fmt=None, align="left",
            border=1, wrap=False, size=10):
        d = {
            "font_name": "Aptos Narrow", "font_size": size, "font_color": fc,
            "bg_color": bg, "bold": bold, "align": align, "valign": "vcenter",
            "border": border, "border_color": "#CCCCCC", "text_wrap": wrap,
        }
        if num_fmt:
            d["num_format"] = num_fmt
        return wb.add_format(d)

    F = {
        "hdr":    fmt(bold=True, bg=NAV, fc=WHT, align="center"),
        "txt":    fmt(),
        "txt_g":  fmt(bg=GRY),
        "num":    fmt(num_fmt="#,##0", align="right"),
        "num_g":  fmt(bg=GRY, num_fmt="#,##0", align="right"),
        "num_b":  fmt(bold=True, num_fmt="#,##0", align="right"),
        "num_bg": fmt(bold=True, bg=GRY, num_fmt="#,##0", align="right"),
        "ctr":    fmt(align="center"),
        "tot_t":  fmt(bold=True, bg=BLU, fc=NAV),
        "tot_n":  fmt(bold=True, bg=BLU, fc=NAV, num_fmt="#,##0", align="right"),
        "oos":    fmt(bg=RED, align="center", bold=True),
    }

    COLS = [
        ("Category",              "category",       18, "txt"),
        ("Sub-category",          "sub_category",   30, "txt"),
        ("Product ID",            "product_id",     18, "txt"),
        ("Total Inventory",       "total_invt",     16, "num_b"),
        ("RTD Inventory",         "rtd_invt",       14, "num"),
        ("RAW Inventory",         "raw_invt",       14, "num"),
        ("RAW Blocked Inventory", "raw_blocked",    20, "num"),
        ("Avg Sale (B2C)",        "avg_sale",       14, "num"),
        ("DOI",                   "doi",             7, "num"),
        ("Stock Status",          "stock_status",   14, "status"),
        ("Website Status",        "website_status", 14, "oos_col"),
        ("Last Sale Date",        "last_sale_date", 14, "txt"),
    ]

    ws = wb.add_worksheet("stockout_mismatch")
    ws.hide_gridlines(2)
    ws.set_zoom(90)
    ws.set_tab_color(NAV)
    ws.freeze_panes(1, 3)
    ws.set_row(0, 22)

    for c, (h, _, w, _) in enumerate(COLS):
        ws.write(0, c, h, F["hdr"])
        ws.set_column(c, c, w)

    df = pd.DataFrame(rows).sort_values(
        ["category", "avg_sale", "product_id"], ascending=[True, False, True]
    ).reset_index(drop=True)

    def stock_status_fmt(s):
        return {
            "Critical":   fmt(bg=RED, align="center", bold=True),
            "Low":        fmt(bg=ORA, align="center", bold=True),
            "Sufficient": fmt(bg=GRN, align="center", bold=True),
            "Excess":     fmt(bg=YEL, align="center", bold=True),
        }.get(s, F["ctr"])

    for i, (_, row) in enumerate(df.iterrows()):
        alt = (i % 2 == 1)
        for c, (_, col, _, ftype) in enumerate(COLS):
            val = row[col]
            if ftype == "txt":
                ws.write(i+1, c, str(val or ""), F["txt_g"] if alt else F["txt"])
            elif ftype == "num_b":
                ws.write(i+1, c, safe_int(val), F["num_bg"] if alt else F["num_b"])
            elif ftype == "num":
                ws.write(i+1, c, safe_int(val), F["num_g"] if alt else F["num"])
            elif ftype == "status":
                ws.write(i+1, c, str(val or ""), stock_status_fmt(str(val or "")))
            elif ftype == "oos_col":
                ws.write(i+1, c, str(val or ""), F["oos"])

    tr = len(df) + 1
    ws.write(tr, 0, "TOTAL", F["tot_t"])
    for c, (_, col, _, ftype) in enumerate(COLS[1:], start=1):
        if ftype in ("num", "num_b"):
            try:
                ws.write(tr, c, round(df[col].sum()), F["tot_n"])
            except Exception:
                ws.write(tr, c, "", F["tot_t"])
        else:
            ws.write(tr, c, "", F["tot_t"])

    wb.close()
    print(f"  Excel written: {output_path}")

# ── Email summary helpers ─────────────────────────────────────────────────────

def build_category_summary(rows):
    from collections import defaultdict
    summary = defaultdict(lambda: {"skus": set(), "total_invt": 0, "avg_sale": 0})
    for r in rows:
        summary[r["category"]]["skus"].add(r["product_id"])
        summary[r["category"]]["total_invt"] += r["total_invt"]
        summary[r["category"]]["avg_sale"]   += r["avg_sale"]

    rows_html = ""
    for i, (cat, d) in enumerate(sorted(summary.items(), key=lambda x: -x[1]["avg_sale"])):
        bg        = "#f7f9fc" if i % 2 == 1 else "#ffffff"
        threshold = THRESHOLD_HIGH_VALUE if cat in HIGH_VALUE_CATEGORIES else THRESHOLD_DEFAULT
        rows_html += f"""<tr style="background:{bg};">
            <td style="padding:5px 12px;border:1px solid #ccc;">{cat}</td>
            <td style="padding:5px 12px;border:1px solid #ccc;text-align:center;">{len(d['skus'])}</td>
            <td style="padding:5px 12px;border:1px solid #ccc;text-align:center;">{int(d['total_invt']):,}</td>
            <td style="padding:5px 12px;border:1px solid #ccc;text-align:center;">{round(d['avg_sale'], 1)}</td>
            <td style="padding:5px 12px;border:1px solid #ccc;text-align:center;">&gt; {threshold}</td>
        </tr>"""
    return rows_html

# ── Main ──────────────────────────────────────────────────────────────────────

def main():
    today = datetime.now(timezone.utc).date()

    print(f"\n{'='*60}")
    print(f"  Frido Stock-Out Mismatch Report -- {today.strftime('%d %b %Y')}")
    print(f"{'='*60}\n")

    data = fetch_inv_json()

    print("\nApplying filters...")
    rows        = build_report_rows(data)
    unique_skus = len({r["product_id"] for r in rows})
    print(f"\n  >> {unique_skus} actionable SKUs in report")

    if not rows:
        print("  No mismatches found — no report generated.")
        return None, {}

    output_filename = f"StockOut_Mismatch_{today.strftime('%d_%b_%Y')}.xlsx"
    output_path     = OUTPUT_DIR / output_filename

    print(f"\nWriting Excel: {output_filename}")
    write_excel(rows, today, output_path)

    cat_summary_html = build_category_summary(rows)

    stats = {
        "sku_count":        unique_skus,
        "report_date":      today.strftime("%d %b %Y"),
        "as_of":            data.get("asOf", ""),
        "cat_summary_html": cat_summary_html,
    }

    print(f"\n{'='*60}")
    print(f"  DONE -- {unique_skus} SKUs")
    print(f"  Saved: {output_path}")
    print(f"{'='*60}\n")

    return str(output_path), stats


if __name__ == "__main__":
    main()
