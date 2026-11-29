#!/usr/bin/env python3
"""
shopify_order_categorizer.py

Pulls a batch of Shopify orders (by order name, e.g. "DS4359") and builds an
Excel report that groups them by how many distinct product/variant lines each
order contains: Single, Double, Triple, Quadruple, Quintuple product orders.

Within each category, orders are grouped by product title. Each row shows an
order's variant breakdown, e.g. "Black / Unruled 1, Red / Unruled 2".
Orders whose line items span more than one product title land in a
"Mixed products" group within their category.

Usage:
    export SHOPIFY_SHOP="your-shop-name"          # from your-shop-name.myshopify.com
    export SHOPIFY_ACCESS_TOKEN="shpat_xxxxxxxx"   # Admin API access token

    python shopify_order_categorizer.py DS4359,DS4343,DS4348 --out report.xlsx
    # or read order IDs from a file (one per line, or comma-separated):
    python shopify_order_categorizer.py --ids-file order_ids.txt --out report.xlsx

Requirements:
    pip install requests openpyxl
"""

import argparse
import os
import sys
import requests
from datetime import datetime

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

API_VERSION = "2024-10"
MAX_CATEGORY = 5  # "single" through "quintuple" product orders
CHUNK_SIZE = 20    # order names per GraphQL search query, kept comfortably under URL/length limits

CATEGORY_NAMES = {
    1: "1 Product Order",
    2: "2 Products Order",
    3: "3 Products Order",
    4: "4 Products Order",
    5: "5 Products Order",
}

MIXED_LABEL = "Mixed products (multiple product titles in one order)"


# --------------------------------------------------------------------------
# 1. Fetch orders from Shopify
# --------------------------------------------------------------------------

def fetch_orders_from_shopify(shop, access_token, order_names):
    """Fetch order name + line items (title, variant, quantity) for a list of
    Shopify order names, via the Admin GraphQL API. Returns a list of dicts:
    [{"name": "DS4359", "items": [{"title": ..., "variant": ..., "qty": ...}]}]
    """
    url = f"https://{shop}.myshopify.com/admin/api/{API_VERSION}/graphql.json"
    headers = {
        "X-Shopify-Access-Token": access_token,
        "Content-Type": "application/json",
    }

    query = """
    query GetOrders($search: String!) {
      orders(first: 50, query: $search) {
        edges {
          node {
            name
            lineItems(first: 20) {
              edges {
                node {
                  title
                  quantity
                  variantTitle
                }
              }
            }
          }
        }
      }
    }
    """

    all_orders = []
    for i in range(0, len(order_names), CHUNK_SIZE):
        chunk = order_names[i:i + CHUNK_SIZE]
        search = " OR ".join(f"name:{name}" for name in chunk)

        resp = requests.post(
            url,
            headers=headers,
            json={"query": query, "variables": {"search": search}},
            timeout=30,
        )
        resp.raise_for_status()
        payload = resp.json()

        if "errors" in payload:
            raise RuntimeError(f"Shopify API error: {payload['errors']}")

        for edge in payload["data"]["orders"]["edges"]:
            node = edge["node"]
            items = [
                {
                    "title": item_edge["node"]["title"],
                    "variant": item_edge["node"]["variantTitle"] or "Default",
                    "qty": item_edge["node"]["quantity"],
                }
                for item_edge in node["lineItems"]["edges"]
            ]
            all_orders.append({"name": node["name"], "items": items})

    return all_orders


# --------------------------------------------------------------------------
# 2. Categorize orders
# --------------------------------------------------------------------------

def categorize_orders(orders):
    """Group orders by TOTAL QUANTITY of units in the order (1..MAX_CATEGORY+),
    then by product title within each count. So an order with a single line
    item at quantity 2 counts as a "2 products" order, same as an order with
    two separate line items at quantity 1 each. Returns:
        { total_qty: { product_title_or_MIXED_LABEL: [(order_name, items), ...] } }
    Orders totalling more than MAX_CATEGORY units are grouped under MAX_CATEGORY+.
    """
    categorized = {}

    for order in orders:
        items = order["items"]
        if not items:
            continue

        total_qty = sum(item["qty"] for item in items)
        count = min(total_qty, MAX_CATEGORY)
        titles = {item["title"] for item in items}

        if len(titles) == 1:
            group_key = next(iter(titles))
        else:
            group_key = MIXED_LABEL

        categorized.setdefault(count, {}).setdefault(group_key, []).append(
            (order["name"], items)
        )

    return categorized


def format_breakdown(items, include_title_for_mixed=False):
    """Format an order's line items as 'variant qty, variant qty, ...'.
    When include_title_for_mixed is True, each entry is prefixed with its
    product title (used for the Mixed products group).
    """
    parts = []
    for item in items:
        if include_title_for_mixed:
            parts.append(f"{item['title']} ({item['variant']}) {item['qty']}")
        else:
            parts.append(f"{item['variant']} {item['qty']}")
    return ", ".join(parts)


# --------------------------------------------------------------------------
# 3. Build the Excel workbook — one printable sheet, not separate tabs
# --------------------------------------------------------------------------

from openpyxl.worksheet.pagebreak import Break

TITLE_FILL = PatternFill(start_color="1F2933", end_color="1F2933", fill_type="solid")
CATEGORY_FILL = PatternFill(start_color="1F2933", end_color="1F2933", fill_type="solid")
GROUP_FILL = PatternFill(start_color="E4E7EB", end_color="E4E7EB", fill_type="solid")
FONT_NAME = "Arial"

THIN = Side(style="thin", color="BFBFBF")
CELL_BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def _write_merged(ws, row, value, font, fill=None, height=None, align="left"):
    ws.cell(row=row, column=1, value=value)
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
    cell = ws.cell(row=row, column=1)
    cell.font = font
    if fill:
        cell.fill = fill
    cell.alignment = Alignment(horizontal=align, vertical="center")
    if height:
        ws.row_dimensions[row].height = height
    return row + 1


def summarize_products(categorized):
    """Total quantity per product title and variant across every order.
    Returns {title: {variant: qty}}."""
    totals = {}
    for groups in categorized.values():
        for orders in groups.values():
            for _, items in orders:
                for item in items:
                    variants = totals.setdefault(item["title"], {})
                    variants[item["variant"]] = variants.get(item["variant"], 0) + item["qty"]
    return totals


def _write_product_summary(ws, row, categorized):
    """Write the product summary section on its own printed page.
    Each product gets a bold subtotal row, then one row per variant."""
    totals = summarize_products(categorized)
    grand_total = sum(q for v in totals.values() for q in v.values())

    ws.row_breaks.append(Break(id=row - 1))
    row = _write_merged(
        ws, row, f"PRODUCT SUMMARY   ({grand_total} units)",
        Font(name=FONT_NAME, size=16, bold=True, color="FFFFFF"),
        fill=CATEGORY_FILL, height=28,
    )
    row += 1

    for col, label in enumerate(["✓", "Qty", "Product / variant"], start=1):
        ws.cell(row=row, column=col, value=label).font = Font(name=FONT_NAME, size=10, bold=True)
    ws.row_dimensions[row].height = 16
    row += 1

    def write_line(qty, label, bold=False, fill=None):
        for col, value in enumerate(["", qty, label], start=1):
            c = ws.cell(row=row, column=col, value=value)
            c.font = Font(name=FONT_NAME, size=12 if bold else 11, bold=bold)
            c.border = CELL_BORDER
            c.alignment = Alignment(horizontal="center" if col == 2 else "left", vertical="center")
            if fill:
                c.fill = fill
        ws.row_dimensions[row].height = 20 if bold else 18

    for title in sorted(totals):
        variants = totals[title]
        if list(variants) == ["Default"]:
            write_line(variants["Default"], title, bold=True)
            row += 1
            continue
        write_line(sum(variants.values()), title, bold=True, fill=GROUP_FILL)
        row += 1
        for variant in sorted(variants):
            write_line(variants[variant], f"    {variant}")
            row += 1

    row += 1
    return row


def build_excel(categorized, output_path, sheet_name="Godown Pack List", shop_name="Daily Scribbless"):
    """Build a single printable sheet (not multiple tabs), grouped with big
    section headings, sized and paginated for A4 printing."""
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name

    ws.column_dimensions["A"].width = 6     # checkbox
    ws.column_dimensions["B"].width = 14    # order id
    ws.column_dimensions["C"].width = 90    # breakdown

    total_orders_all = sum(len(v) for groups in categorized.values() for v in groups.values())
    total_units_all = sum(
        item["qty"]
        for groups in categorized.values()
        for orders in groups.values()
        for _, items in orders
        for item in items
    )

    row = 1
    row = _write_merged(
        ws, row, f"{shop_name} — Packing List",
        Font(name=FONT_NAME, size=18, bold=True, color="FFFFFF"),
        fill=TITLE_FILL, height=30,
    )
    row = _write_merged(
        ws, row, f"Generated on {datetime.now().strftime('%d %B %Y')}",
        Font(name=FONT_NAME, size=16, bold=True, color="1F2933"),
        height=26,
    )
    row = _write_merged(
        ws, row,
        f"Bring these items from the godown for packing.  "
        f"{total_orders_all} orders  •  {total_units_all} units total",
        Font(name=FONT_NAME, size=11, italic=True, color="444444"),
        height=20,
    )
    row += 1

    present_counts = [c for c in range(1, MAX_CATEGORY + 1) if categorized.get(c)]

    for idx, count in enumerate(present_counts):
        groups = categorized[count]
        category_orders = sum(len(v) for v in groups.values())
        category_units = sum(item["qty"] for v in groups.values() for _, items in v for item in items)

        if idx > 0:
            # Start each category on a fresh printed page
            ws.row_breaks.append(Break(id=row - 1))

        row = _write_merged(
            ws, row,
            f"{CATEGORY_NAMES[count].upper()}   ({category_orders} orders, {category_units} units)",
            Font(name=FONT_NAME, size=16, bold=True, color="FFFFFF"),
            fill=CATEGORY_FILL, height=28,
        )
        row += 1

        # Column header row for this category
        for col, label in enumerate(["✓", "Order ID", "Variant breakdown"], start=1):
            c = ws.cell(row=row, column=col, value=label)
            c.font = Font(name=FONT_NAME, size=10, bold=True)
        ws.row_dimensions[row].height = 16
        row += 1

        product_titles = sorted(t for t in groups if t != MIXED_LABEL)
        ordered_keys = product_titles + ([MIXED_LABEL] if MIXED_LABEL in groups else [])

        for group_key in ordered_keys:
            group_orders = groups[group_key]
            group_units = sum(item["qty"] for _, items in group_orders for item in items)
            row = _write_merged(
                ws, row, f"{group_key}   ({len(group_orders)} orders, {group_units} units)",
                Font(name=FONT_NAME, size=13, bold=True),
                fill=GROUP_FILL, height=22,
            )

            is_mixed = group_key == MIXED_LABEL
            for order_name, items in group_orders:
                checkbox = ws.cell(row=row, column=1, value="")
                checkbox.border = CELL_BORDER
                checkbox.alignment = Alignment(vertical="top")
                oid = ws.cell(row=row, column=2, value=order_name)
                oid.font = Font(name=FONT_NAME, size=11)
                oid.border = CELL_BORDER
                oid.alignment = Alignment(vertical="top")
                breakdown = format_breakdown(items, include_title_for_mixed=is_mixed)
                bd = ws.cell(row=row, column=3, value=breakdown)
                bd.font = Font(name=FONT_NAME, size=11)
                bd.border = CELL_BORDER
                bd.alignment = Alignment(wrap_text=True, vertical="top")
                # Wrap long "mixed products" text instead of letting it run off the printed page
                chars_per_line = 95
                lines_needed = max(1, -(-len(breakdown) // chars_per_line))
                ws.row_dimensions[row].height = max(18, lines_needed * 15)
                row += 1

            row += 1  # blank spacer row between product groups

    row = _write_merged(
        ws, row, f"TOTAL — {total_orders_all} orders, {total_units_all} units",
        Font(name=FONT_NAME, size=13, bold=True),
        fill=GROUP_FILL, height=24,
    )

    # --- Product summary: total units per product/variant across all orders ---
    row = _write_product_summary(ws, row + 1, categorized)

    # --- Print setup: A4, portrait, fit to one page wide, print on both sides ---
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "portrait"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = 0.4
    ws.page_margins.right = 0.4
    ws.page_margins.top = 0.5
    ws.page_margins.bottom = 0.5
    ws.print_options.horizontalCentered = False
    ws.print_area = f"A1:C{row}"

    wb.save(output_path)


# --------------------------------------------------------------------------
# 4. CLI entry point
# --------------------------------------------------------------------------

def parse_order_ids(args):
    if args.ids_file:
        with open(args.ids_file) as f:
            raw = f.read()
    elif args.order_ids:
        raw = args.order_ids
    else:
        print("Provide order IDs as an argument or via --ids-file.", file=sys.stderr)
        sys.exit(1)

    ids = [x.strip() for chunk in raw.splitlines() for x in chunk.split(",")]
    return [x for x in ids if x]


def main():
    parser = argparse.ArgumentParser(description="Categorize Shopify orders by product-line count into an Excel report.")
    parser.add_argument("order_ids", nargs="?", help="Comma-separated order IDs, e.g. DS4359,DS4343")
    parser.add_argument("--ids-file", help="Path to a file with order IDs (comma-separated and/or one per line)")
    parser.add_argument("--out", default="order_report.xlsx", help="Output .xlsx path (default: order_report.xlsx)")
    args = parser.parse_args()

    shop = os.environ.get("SHOPIFY_SHOP")
    token = os.environ.get("SHOPIFY_ACCESS_TOKEN")
    if not shop or not token:
        print("Set SHOPIFY_SHOP and SHOPIFY_ACCESS_TOKEN environment variables first.", file=sys.stderr)
        sys.exit(1)

    order_ids = parse_order_ids(args)
    print(f"Fetching {len(order_ids)} orders from {shop}.myshopify.com ...")
    orders = fetch_orders_from_shopify(shop, token, order_ids)
    print(f"Retrieved {len(orders)} orders. Categorizing ...")

    categorized = categorize_orders(orders)
    build_excel(categorized, args.out)
    print(f"Saved report to {args.out}")


if __name__ == "__main__":
    main()