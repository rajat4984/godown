#!/usr/bin/env python3
"""
app.py — one-click local tool: upload a Delhivery shipping-label PDF,
get back the categorized "godown pack list" Excel file.

Pipeline (fully automated, no manual order-ID copying):
    PDF upload -> extract DS order IDs -> fetch orders from Shopify
    -> categorize by product-line count -> build printable Excel -> download

Setup:
    pip3 install flask pdfplumber openpyxl requests

    export SHOPIFY_SHOP="daily-scribbless"          # from your-shop.myshopify.com
    export SHOPIFY_ACCESS_TOKEN="shpat_xxxxxxxx"     # Admin API access token

    python3 app.py

Then open http://127.0.0.1:5000 in your browser, upload the PDF(s), and click
"Generate pack list". The .xlsx downloads automatically.
"""

import os
import re
import tempfile
import uuid

import pdfplumber
from flask import Flask, request, render_template_string, send_file, session, redirect, url_for

import shopify_order_categorizer as soc

def load_env_file():
    """Load KEY=value lines from a .env file next to this script."""
    path = os.path.join(os.path.dirname(os.path.abspath(__file__)), ".env")
    if not os.path.exists(path):
        return
    with open(path) as f:
        for line in f:
            line = line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            key, value = line.split("=", 1)
            os.environ.setdefault(key.strip(), value.strip().strip('"').strip("'"))

load_env_file()

app = Flask(__name__)
app.secret_key = os.environ.get("FLASK_SECRET_KEY", "local-only-not-a-real-secret")
app.config["MAX_CONTENT_LENGTH"] = 20 * 1024 * 1024  # 20 MB upload limit

APP_PASSWORD = os.environ.get("APP_PASSWORD", "")  # if unset, no login gate (fine for local use)

ORDER_ID_PATTERN = re.compile(r"\bDS\d+\b")

LOGIN_PAGE = """
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<title>Godown Pack List Generator</title>
<style>
  :root{ --kraft-100:#F1E6D0; --kraft-300:#D2BA8C; --kraft-700:#7C6440; --ink-900:#25201A; --stamp-600:#AE3729; --paper:#FBF7EE; }
  *{ box-sizing:border-box; }
  body{ margin:0; min-height:100vh; display:flex; align-items:center; justify-content:center; background:var(--kraft-100); font-family:-apple-system, sans-serif; color:var(--ink-900); }
  .sheet{ width:100%; max-width:360px; background:var(--paper); border:1px solid var(--kraft-300); padding:36px 32px; box-shadow:0 18px 40px -24px rgba(37,32,26,0.35); }
  h1{ font-size:20px; margin:0 0 20px; }
  input[type=password]{ width:100%; padding:10px 12px; border:1px solid var(--kraft-300); background:var(--kraft-100); font-size:14px; }
  button{ margin-top:16px; width:100%; padding:12px; font-size:14px; font-weight:600; background:var(--stamp-600); color:#fff; border:none; cursor:pointer; }
  .error{ background:rgba(174,55,41,0.08); border-left:3px solid var(--stamp-600); padding:10px 12px; font-size:13px; color:#8E2C21; margin-bottom:16px; }
</style>
</head>
<body>
<div class="sheet">
  <h1>Enter passcode</h1>
  {% if error %}<div class="error">{{ error }}</div>{% endif %}
  <form method="POST">
    <input type="password" name="password" placeholder="Passcode" autofocus required>
    <button type="submit">Enter</button>
  </form>
</div>
</body>
</html>
"""

PAGE = """
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<title>Godown Pack List Generator</title>
<style>
  :root{
    --kraft-100:#F1E6D0; --kraft-300:#D2BA8C; --kraft-700:#7C6440;
    --ink-900:#25201A; --stamp-600:#AE3729; --paper:#FBF7EE;
  }
  *{ box-sizing:border-box; }
  body{
    margin:0; min-height:100vh; display:flex; align-items:flex-start; justify-content:center;
    padding:56px 20px; background:var(--kraft-100);
    font-family:-apple-system, "IBM Plex Sans", sans-serif; color:var(--ink-900);
  }
  .sheet{
    width:100%; max-width:560px; background:var(--paper);
    border:1px solid var(--kraft-300); padding:40px 36px;
    box-shadow:0 18px 40px -24px rgba(37,32,26,0.35);
  }
  h1{ font-size:24px; margin:0 0 8px; }
  .sub{ color:var(--kraft-700); font-size:14px; line-height:1.5; margin:0 0 28px; }
  label{ display:block; font-size:13px; color:var(--kraft-700); margin:18px 0 6px; }
  input[type=file], input[type=text], input[type=password]{
    width:100%; padding:10px 12px; border:1px solid var(--kraft-300);
    background:var(--kraft-100); font-size:14px; font-family:inherit;
  }
  .hint{ font-size:12px; color:var(--kraft-700); opacity:0.8; margin-top:4px; }
  button{
    margin-top:26px; width:100%; padding:14px; font-size:15px; font-weight:600;
    background:var(--stamp-600); color:#fff; border:none; cursor:pointer;
  }
  button:hover{ background:#8E2C21; }
  .error{
    background:rgba(174,55,41,0.08); border-left:3px solid var(--stamp-600);
    padding:12px 14px; font-size:13.5px; color:#8E2C21; margin-bottom:18px;
  }
  .env-status{ font-size:12px; color:var(--kraft-700); margin-top:6px; }
</style>
</head>
<body>
<div class="sheet">
  <h1>Godown Pack List Generator</h1>
  <p class="sub">Upload today's shipping-label PDF(s). This pulls the order IDs, fetches each order from Shopify, and hands you back the printable pack list — no copying order IDs by hand.</p>

  {% if error %}<div class="error">{{ error }}</div>{% endif %}

  <form method="POST" action="/generate" enctype="multipart/form-data">
    <label for="pdfs">Shipping label PDF(s)</label>
    <input type="file" id="pdfs" name="pdfs" accept="application/pdf" multiple required>

    <label for="shop">Shopify shop name</label>
    <input type="text" id="shop" name="shop" placeholder="daily-scribbless" value="{{ default_shop }}">
    <div class="hint">From your-shop-name.myshopify.com. {{ shop_env_hint }}</div>

    <label for="token">Shopify Admin API access token</label>
    <input type="password" id="token" name="token" placeholder="shpat_..." value="">
    <div class="hint">{{ token_env_hint }}</div>

    <button type="submit">Generate pack list</button>
  </form>
</div>
</body>
</html>
"""


def extract_order_ids(pdf_path):
    """Same logic as extract_order_ids.py: find every DS<digits> token in the PDF."""
    order_ids, seen = [], set()
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text() or ""
            for match in ORDER_ID_PATTERN.findall(text):
                if match not in seen:
                    seen.add(match)
                    order_ids.append(match)
    return order_ids


@app.before_request
def require_login():
    if not APP_PASSWORD:
        return  # no password configured -> login gate disabled (local use)
    if request.endpoint in ("login", "static"):
        return
    if not session.get("authenticated"):
        return redirect(url_for("login"))


@app.route("/login", methods=["GET", "POST"])
def login():
    if not APP_PASSWORD:
        return redirect(url_for("index"))
    error = None
    if request.method == "POST":
        if request.form.get("password", "") == APP_PASSWORD:
            session["authenticated"] = True
            return redirect(url_for("index"))
        error = "Wrong passcode."
    return render_template_string(LOGIN_PAGE, error=error)


@app.route("/", methods=["GET"])
def index():
    shop_env = os.environ.get("SHOPIFY_SHOP", "")
    token_env = os.environ.get("SHOPIFY_ACCESS_TOKEN", "")
    return render_template_string(
        PAGE,
        error=None,
        default_shop=shop_env,
        shop_env_hint="Pre-filled from SHOPIFY_SHOP." if shop_env else "Leave blank only if SHOPIFY_SHOP is set in your terminal.",
        token_env_hint="Leave blank to use the SHOPIFY_ACCESS_TOKEN already set in your terminal." if token_env else "Required — SHOPIFY_ACCESS_TOKEN is not currently set in your environment.",
    )


@app.route("/generate", methods=["POST"])
def generate():
    shop = request.form.get("shop", "").strip() or os.environ.get("SHOPIFY_SHOP", "").strip()
    token = request.form.get("token", "").strip() or os.environ.get("SHOPIFY_ACCESS_TOKEN", "").strip()

    def error_page(message):
        return render_template_string(
            PAGE,
            error=message,
            default_shop=shop,
            shop_env_hint="",
            token_env_hint="",
        )

    if not shop or not token:
        return error_page("Missing Shopify shop name or access token. Set them in your terminal (export SHOPIFY_SHOP=..., export SHOPIFY_ACCESS_TOKEN=...) or fill in the fields above.")

    files = request.files.getlist("pdfs")
    if not files or files == [None]:
        return error_page("Please choose at least one PDF.")

    # 1. Extract order IDs from every uploaded PDF
    order_ids, seen = [], set()
    with tempfile.TemporaryDirectory() as tmpdir:
        for f in files:
            if not f.filename:
                continue
            path = os.path.join(tmpdir, f.filename)
            f.save(path)
            for oid in extract_order_ids(path):
                if oid not in seen:
                    seen.add(oid)
                    order_ids.append(oid)

    if not order_ids:
        return error_page("No DS order IDs were found in the uploaded PDF(s).")

    # 2. Fetch orders from Shopify
    try:
        orders = soc.fetch_orders_from_shopify(shop, token, order_ids)
    except Exception as e:
        return error_page(f"Couldn't fetch orders from Shopify: {e}")

    if not orders:
        return error_page(f"Shopify returned no matching orders for: {', '.join(order_ids)}")

    # 3. Categorize and build the Excel pack list
    categorized = soc.categorize_orders(orders)
    out_path = os.path.join(tempfile.gettempdir(), f"godown_pack_list_{uuid.uuid4().hex}.xlsx")
    soc.build_excel(categorized, out_path)

    return send_file(
        out_path,
        as_attachment=True,
        download_name="godown_pack_list.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=False)