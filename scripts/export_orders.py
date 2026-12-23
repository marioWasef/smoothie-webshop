import datetime
import json
import os
import urllib.request
from openpyxl import Workbook

account_id = os.environ["CF_ACCOUNT_ID"]
db_id = os.environ["CF_D1_DATABASE_ID"]
token = os.environ["CF_API_TOKEN"]

url = f"https://api.cloudflare.com/client/v4/accounts/{account_id}/d1/database/{db_id}/query"
payload = json.dumps({
    "sql": """
        SELECT id, stripe_session_id, customer_name, customer_email,
               address, city_zip, items_text, total_cents, status, created_at
        FROM orders
        ORDER BY id DESC
    """
}).encode("utf-8")

req = urllib.request.Request(
    url,
    data=payload,
    headers={
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/json",
    },
    method="POST",
)

with urllib.request.urlopen(req, timeout=30) as resp:
    data = json.loads(resp.read().decode("utf-8"))

if not data.get("success"):
    raise RuntimeError(f"D1 query failed: {data}")

rows = data["result"][0].get("results", [])

wb = Workbook()
ws = wb.active
ws.title = "orders"

headers = [
    "id", "stripe_session_id", "customer_name", "customer_email",
    "address", "city_zip", "items_text", "total_eur", "status", "created_at"
]
ws.append(headers)

for r in rows:
    total_eur = round((r.get("total_cents") or 0) / 100, 2)
    ws.append([
        r.get("id"),
        r.get("stripe_session_id"),
        r.get("customer_name"),
        r.get("customer_email"),
        r.get("address"),
        r.get("city_zip"),
        r.get("items_text"),
        total_eur,
        r.get("status"),
        r.get("created_at"),
    ])

os.makedirs("exports", exist_ok=True)
date_str = datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%d")
out_path = f"exports/orders_{date_str}.xlsx"
wb.save(out_path)
print(f"Wrote {len(rows)} rows to {out_path}")
