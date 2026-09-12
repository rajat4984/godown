Godown Pack List Generator — one-click local tool
==================================================

This connects the PDF upload step directly to the Shopify report, so you
never have to copy/paste order IDs by hand again.

SETUP (once):
    cd godown-pack-list-app
    pip3 install -r requirements.txt

    export SHOPIFY_SHOP="daily-scribbless"          # from your-shop-name.myshopify.com
    export SHOPIFY_ACCESS_TOKEN="shpat_xxxxxxxx"     # Admin API access token

RUN (every time):
    python3 app.py

Then open this in your browser:
    http://127.0.0.1:5000

Upload today's shipping-label PDF(s), click "Generate pack list", and the
.xlsx file downloads automatically — fully categorized and print-ready.

Notes:
- Keep the terminal window open while you use the browser page; closing it
  stops the local server.
- The shop name and token fields in the browser are optional if you've
  already exported them in your terminal — they're pre-filled from there.
- To stop the server, go back to the terminal and press Ctrl+C.
