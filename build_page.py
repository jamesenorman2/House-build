#!/usr/bin/env python3
"""Bake data/items.json into app/index.html -> dist/index.html (gitignored)."""
import json
from pathlib import Path

root = Path(__file__).resolve().parent
data = json.loads((root / "data/items.json").read_text())
blob = json.dumps(data, separators=(",", ":")).replace("</", "<\\/")
html = (root / "app/index.html").read_text().replace("/*DATA*/", blob)
(root / "dist").mkdir(exist_ok=True)
(root / "dist/index.html").write_text(html)
print(f"dist/index.html: {len(html)/1024:.0f} KB, {len(data['items'])} items")
