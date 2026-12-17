#!/usr/bin/env python3
"""Prepare the Vercel bundle in vercel/.

public/index.html is the app with no figures in it; the figures go into
app_data.b64 (gzip + base64), to be stored as the APP_DATA environment
variable in Vercel. /api/data only sends it after checking the Google sign-in.
Both generated files are gitignored.
"""
import base64, gzip, json
from pathlib import Path

root = Path(__file__).resolve().parent
out = root / "vercel"
data = json.loads((root / "data/items.json").read_text())
KEEP = {"id", "date", "approx", "supplier", "desc", "ref", "net", "vat", "gross", "claim", "include", "note", "cat", "kind"}
DEFAULTS = {"approx": False, "note": "", "ref": "", "claim": False, "include": True, "vat": 0}
def slim(it):
    out = {k: v for k, v in it.items() if k in KEEP and DEFAULTS.get(k, object()) != v}
    out.pop("net", None)  # rebuilt from gross - vat by api/data.js
    return out
data["items"] = [slim(it) for it in data["items"]]
blob = base64.b64encode(gzip.compress(json.dumps(data, separators=(",", ":")).encode(), 9, mtime=0)).decode()
(out / "app_data.b64").write_text(blob)  # value for the APP_DATA env var
(out / "public").mkdir(exist_ok=True)
html = (root / "app/index.html").read_text().replace("/*DATA*/", "")
(out / "public/index.html").write_text(html)
import hashlib
print("sha1", hashlib.sha1(blob.encode()).hexdigest())
print(f"index.html {len(html)/1024:.0f} KB, _data.js {len(blob)/1024:.0f} KB")
