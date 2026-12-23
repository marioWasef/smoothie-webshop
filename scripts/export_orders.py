import datetime
import json
import os
import urllib.error
import urllib.request
from openpyxl import Workbook

account_id = os.environ["CF_ACCOUNT_ID"]
db_id = os.environ["CF_D1_DATABASE_ID"]
token = os.environ["CF_API_TOKEN"]

url = f"https://api.cloudflare.com/client/v4/accounts/{account_id}/d1/database/{db_id}/query"
payload = json.dumps({
    "sql": "SELECT * FROM webhook_test_orders ORDER BY rowid DESC"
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

try:
    with urllib.request.urlopen(req, timeout=30) as resp:
        data = json.loads(resp.read().decode("utf-8"))
except urllib.error.HTTPError as e:
    body = e.read().decode("utf-8", errors="replace")
    raise RuntimeError(f"Cloudflare API HTTP {e.code}: {body}") from e

if not data.get("success"):
    raise RuntimeError(f"D1 query failed: {data}")

rows = data["result"][0].get("results", [])

wb = Workbook()
ws = wb.active
ws.title = "orders"

if rows:
    headers = list(rows[0].keys())
    ws.append(headers)
    for r in rows:
        ws.append([r.get(h) for h in headers])
else:
    ws.append(["info"])
    ws.append(["No rows in webhook_test_orders"])

os.makedirs("exports", exist_ok=True)
date_str = datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%d")
out_path = f"exports/orders_{date_str}.xlsx"
wb.save(out_path)
print(f"Wrote {len(rows)} rows to {out_path}")
