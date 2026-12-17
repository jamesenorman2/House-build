#!/usr/bin/env python3
"""
Build data/items.json for the house cost explorer from the OneDrive sources.

    python build_data.py --schedule VAT431NB_Claim_Schedule_v9.xlsx \
                         --tracker "VAT - Costs APR25.xlsx" \
                         --out data/items.json

Sources (all under OneDrive "Y - Babcary House"):
  * Z - Invoices/0 - HMRC Claim/VAT431NB_Claim_Schedule_v9.xlsx  -> every VAT-bearing
    materials invoice (the reconciled output of the vat-self-build pipeline).
  * Z - Invoices/1 - Spreadsheets/VAT - Costs APR25.xlsx  -> the running cost tracker:
    land, legal, fees, utilities and zero-rated labour (the "NOT VAT" lines).
  * EXTRA below -> invoices read directly from "Z - Invoices/X - NON VAT" and elsewhere
    that post-date the tracker (Jun-Dec 2026) or were never on it.

The output is personal financial data: data/ is gitignored. Keep it out of the repo.
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import re
from pathlib import Path

import openpyxl

# ---------------------------------------------------------------- categories
# (id, label, stage). Order = display order. Rules are matched top-down on
# "supplier | description", first hit wins.
CATS = [
    ("land", "Land & purchase", "Before the build"),
    ("legal", "Legal, finance & valuation", "Before the build"),
    ("design", "Design, engineering & sign-off", "Before the build"),
    ("utilities", "Utilities, roads & connections", "Groundworks"),
    ("ground", "Groundworks, drainage & concrete", "Groundworks"),
    ("masonry", "Masonry & stonework", "Shell"),
    ("structure", "Timber, floors & roof structure", "Shell"),
    ("roof", "Roof covering, gutters & fascia", "Shell"),
    ("windows", "Windows & external doors", "Shell"),
    ("insulation", "Insulation & airtightness", "Shell"),
    ("site", "Scaffolding, plant & site", "Shell"),
    ("heating", "Plumbing, heating & ventilation", "Services"),
    ("electrical", "Electrical, solar & data", "Services"),
    ("plaster", "Plastering & render", "Fit-out"),
    ("joinery", "Carpentry, joinery, doors & stairs", "Fit-out"),
    ("bathrooms", "Bathrooms & sanitaryware", "Fit-out"),
    ("kitchen", "Kitchen & appliances", "Fit-out"),
    ("tiling", "Tiling & flooring", "Fit-out"),
    ("decor", "Decorating & finishes", "Fit-out"),
    ("external", "Landscaping & external works", "External"),
    ("sundries", "Fixings, sealants & sundries", "Fit-out"),
]

RULES = [
    ("land", r"land purchase|^j ellis.*land"),
    ("legal", r"solicit|mogers|drewe?tt|drewit|s104 legal|land registry|sdlt|stamp duty|buildstore|valuation|chorl[e]?y|connels|s278 bill"),
    ("design", r"tim hb|structural|bc drawings|building control|superintend|protek|wall plate exam|commissioning|air tight|air permeab|epc|achieve green|nick gill|bat box|nhbs|beebrick"),
    ("utilities", r"wessex water|ga doble|doble|national grid|\bng\b|ng connection|section 278|\bs278\b|s104 agreement|sewer|elect? water"),
    ("heating", r"d wood plumbing|dan wood|dan plumber"),
    ("tiling", r"liam til"),
    ("masonry", r"jabbo|rose cottage"),
    ("site", r"scaffold|pump hire|brandon hire|crai?ne? hire|concrete pump|floor protection|antinox|removals"),
    ("external", r"landscap|patio|paving|path edging|groundtex|weed|ev charger|zappi|midsummer|jw landsc"),
    ("windows", r"ecohaus|internorm|glazing|velux|garage door|hormann|entrance door|yeovil windows|front door"),
    ("kitchen", r"kitchen|appliance|donovan|donvan|quooker|bora|fridge|washing machine|marks electrical|hinge"),
    ("bathrooms", r"bathroom|toilet|cistern|shower|vanity|basin|hansgrohe|wc unit|bulder depot|builder depot|sanctuary|trading depot|clasi-?seal|naturepanel|nature panel|ergonomic|bella|plumbworld|plumb world|plumbing world|waterproofing kit|mapei shower|tanking"),
    ("heating", r"plumb|ufh|underfloor|heat pump|ashp|\btrs\b|totale? renew|radiator|\brads\b|heatmiser|ventilation|bpc|mvhr|flue|sandpits|dan wood|d wood|barrier water pipe|waste fittings"),
    ("electrical", r"electric|solar|\bews\b|hager|rcbo|rcc?b|mcb|downlight|consumer|speaker|xlr|speakon|cpc|designacable|sound cables|unifi|wifi|netxl|router|tlc|quinetic|switch plate|dhl|\babb\b|duct 63"),
    ("decor", r"paint|crown|osmo|rubio|oil plus|wood finishes|masking|hi-?tec spray|spraydirect|beeswax|carpet|walter wall"),
    ("tiling", r"tile|tiling|grout|kerakoll|pro ?tiler|quorn|travertine|porcelain|backer|jackoboard|hardiebacker|levelling clip|liam"),
    ("plaster", r"plaster|render|rowe|thistle|siniat|drywall|ecorend|fassa|monocouche|multicem|scrim|bead"),
    ("joinery", r"stair|joinery|inspired|door|skirting|architrave|ironmongery|pairmaker|lining|mdf|oak|ash ?hill|ashley hill|\bash\b|ash wood|carpentry|plywood|loft stairs|doordeals"),
    ("roof", r"trebble|roofing|slate|guttering|gutter|lindab|fascia|facia|sofit|soffit|freefoam|klober|flashing|lead\b|thermapitch|roof,"),
    ("insulation", r"insulation|pir|xtratherm|surecav|surcav|rockwool|rocksilk|knauf|superglass|greenguard|kingspan|vapour|cavity (closer|stop|tray)|timloc|fire-rated cavity|fire seal|firesealsdirect|intumescent|ws insulation|airtight|radon|weep|hippo|cavity trays|css125|stop sock"),
    ("structure", r"metal work|steel|tim heal|treated length|truss|posijoist|joist|timber|cls|c24|c16|chipboard|osb|batten|carcass|redwood|par |sawn|kronospan|strap|hanger|anchor"),
    ("masonry", r"stone|blue lias|purnell|doulting|brick|block|lintel|tx110|th110|kassandra|lime|mortar|movement ties|dpc|rose cottage|pete|jabbo|cement|capping|sills"),
    ("ground", r"concrete|morris|geotextile|mesh|sub ?base|type ?[12]|shingle|40/80|sand|ballast|drain|chamber|110mm|manhole|rodding|cobden|groundwork|oversite|farley|screed|kenny|civils|membrane|earthwise|wareham|underground|riser|10mm-to-dust|6f5"),
    ("sundries", r"."),
]

STAGES = ["Before the build", "Groundworks", "Shell", "Services", "Fit-out", "External"]


def categorise(supplier: str, desc: str) -> str:
    s = f"{supplier or ''} | {desc or ''}".lower()
    for cid, pat in RULES:
        if re.search(pat, s):
            return cid
    return "sundries"


def kind_of(cat: str, supplier: str, desc: str, vat: float, source: str) -> str:
    """Land / Fees / Labour / Materials."""
    s = f"{supplier} {desc}".lower()
    if cat == "land":
        return "Land"
    if cat in ("legal", "design") or re.search(r"connection|section 278|s278|s104|superintend|wessex", s):
        return "Fees & connections"
    if vat and vat > 0:
        return "Materials"
    if re.search(r"materials|supply only|panels|windows|glazing|ecohaus|internorm|appliance|kitchen units", s) and not re.search(r"fit|install|labour", s):
        return "Materials"
    if source == "tracker" or re.search(r"labour|fit|install|work|brick|plumb|carpentry|plaster|render|roof|screed|tiling|groundwork|service|joinery|landscap", s):
        return "Labour (incl. supplied materials)"
    return "Materials"


def iso(d) -> str | None:
    if isinstance(d, (dt.date, dt.datetime)):
        return d.strftime("%Y-%m-%d")
    return None


def num(v) -> float:
    try:
        return round(float(v), 2)
    except (TypeError, ValueError):
        return 0.0


# ------------------------------------------- invoices read directly (not on tracker)
# (date, supplier, description, net, vat, ref, folder, note, include)
EXTRA = [
    ("2025-11-17", "D Wood Plumbing & Heating", "1st fix plumbing: radiator circuit (70%) and bathrooms/ensuites (60%)", 5256.00, 0, "3304", "X - NON VAT/2025-11-25 Dan wood plumbing", "", True),
    ("2026-03-21", "D Wood Plumbing & Heating", "Plant room and air source heat pump pipework", 1740.00, 0, "3437", "X - NON VAT/2026-04-13 Dan wood", "", True),
    ("2026-05-18", "D Wood Plumbing & Heating", "2nd fix plumbing: radiators (20%) and bathrooms/kitchen sink (25%)", 2008.50, 0, "3490", "X - NON VAT/2026-05-19 Dan wood - to pay and add", "", True),
    ("2026-06-08", "D Wood Plumbing & Heating", "Completion of 2nd fix plumbing, test and silicone", 1165.50, 0, "3509", "X - NON VAT/2026-06-09 Dan wood final", "", True),
    ("2026-06-02", "Ashley Hill Carpentry", "Second fix carpentry: staircase, oak floor, doors, boxing in, porch cladding (19/3-2/6/26)", 14049.80, 0, "861", "X - NON VAT/2026-06-10 Ash", "", True),
    ("2026-06-08", "Donovan Joinery and Kitchens", "Fitting of kitchen, utility and larder, utility handles", 4164.65, 0, "1092", "X - NON VAT/2026-07-09 Dovovan x2 final", "", True),
    ("2026-06-26", "Donovan Joinery and Kitchens", "Moving fridge and extra plinth", 100.00, 0, "1095", "X - NON VAT/2026-07-09 Dovovan x2 final", "", True),
    ("2026-07-10", "Walter Wall Carpets", "Supply and fit carpets (New England Chicopee, Pure Elegance, Primo Textures) and coir matting", 7887.50, 1577.50, "5094", "X - NON VAT/2026-07-10 Walter wall carpets", "Supersedes estimate 5014 (£9,320). Carpets are not reclaimable on VAT431NB.", True),
    ("2026-07-17", "MVHR Commissioning (Nick Gill)", "MVHR commissioning, Part F certificate and air permeability test", 340.00, 0, "3718.02", "X - NON VAT/2026-07-17 Nick Gill MVHR Air tightness test", "", True),
    ("2026-06-23", "EWS Power", "12kW in-roof solar PV and 10kWh battery: second invoice", 7625.00, 0, "1370", "X - NON VAT/2026-08-11 EWS", "Same amount as the Aug 2025 'Solar first fix' payment. Check this is a second stage payment, not the same invoice twice.", True),
    ("2026-10-31", "James Cobden", "Rear drainage, patio stone-up, new drains from road", 1545.51, 0, "INV-0067", "X - NON VAT/2026-10-31", "", True),
    ("2026-12-16", "JW Landscaping", "Patio labour, 1-16 Dec 2026", 3175.00, 0, "203", "X - NON VAT/2026-12-17 Jack White Landscaping", "Invoice addressed to Jeremy Spence. Check how much of it is yours.", True),
    ("2026-09-29", "G A Doble (Civil Engineering)", "Statement: ref 18287 '1 Turner Cottages, Babcary'", 13742.43, 0, "18287", "X - NON VAT/2026-10-15 Doble", "A statement, not an invoice, for '1 Turner Cottages'. That is Jeremy Spence's address, and other shared-site bills (the Sandpits flue, the s278 legal fees) were sent there too, so this may be your share. Left out until you confirm.", False),
    ("2026-04-16", "Cooks Appliance Centre", "Bora hob, Quooker, Neff fridge and oven, AEG freezer, Samsung dryer, Bosch dishwasher, Caple wine cooler, Quooker scale control", 5945.84, 1189.17, "2/92813 + 2/91919-1", "Z - Invoices/2026-04-15 Appliance centre; 2026-05-11 Aplliance warehouse 2", "Paid by Visa: £1,740 + £5,210.01 + £185.", True),
    ("2025-04-07", "Marks Electrical", "Washing machine and American fridge freezer, installation", 1419.67, 283.93, "CIN-150681", "P - Reciepts/2025-04-07 Fridge washing machine", "Delivered to The Cider Press in April 2025. Untick if these were for the rental, not the house.", True),
    ("2025-08-12", "MKM B.S. (Yeovil) Ltd", "CREDIT NOTE: Kingspan Thermapitch returned to stock", -1655.92, -331.18, "0064/40008891", "Z - Invoices/MKM", "Credit note against 0064/30108652. Not yet netted off the VAT claim.", True),
    ("2025-01-15", "Tim HB Limited", "Structural engineering (VAT on a service, not reclaimable)", 2340.00, 468.00, "Tim HB", "X - NON VAT/2025-01-15 Tim HB Limited (structural)", "", True),
    ("2025-07-16", "Scaffolding (VAT invoice)", "Scaffolding hire (VAT not reclaimable)", 2100.00, 420.00, "", "Z - Invoices/2025-07-16 Scaffolding", "", True),
]

# Real dates for tracker rows the tracker left undated, read from the invoices.
# (supplier as in the tracker, total) -> (date, exact?, where it came from)
DATE_FIX = {
    ("J Ellis", 300000.0): ("2024-10-29", True, "SDLT5 effective date"),
    ("Land registry", 4500.0): ("2024-10-29", True, "SDLT5 effective date"),
    ("Land registry", 330.0): ("2024-10-29", False, "around completion"),
    ("Land registry", 906.0): ("2024-10-29", False, "around completion"),
    ("Mogers Drewett", 7372.2): ("2024-10-29", True, "completion"),
    ("Mogers Drewett", 960.0): ("2024-10-29", False, "around completion"),
    ("Mogers Drewett", 112.0): ("2024-10-29", False, "around completion"),
    ("Chorley", 945.0): ("2024-10-29", False, "around completion"),
    ("Buildstore", 695.0): ("2024-10-29", False, "around completion"),
    ("J Ellis", 7145.8): ("2024-10-29", False, "around completion"),
    ("Pete Jabbo", 614.62): ("2025-05-09", True, "Rose Cottage invoice Norm12"),
    ("Sanpits", 750.0): ("2025-07-24", True, "Sandpits flue folder"),
    ("Section 278", 7405.53): ("2025-09-03", True, "Somerset Council invoice 32003330"),
    ("TRS", 2091.51): ("2025-09-29", True, "TRS invoice 10584"),
    ("TRS", 400.0): ("2025-10-17", True, "TRS invoice 10757"),
    ("TRS", 2879.01): ("2025-10-24", True, "TRS invoice 10831"),
    ("Mogers Drewit", 2233.6): ("2025-10-22", True, "Mogers invoice 138037, a third of £6,700.80"),
    ("Somerset Council", 833.33): ("2025-10-29", True, "card receipt"),
    ("Trebble", 20460.0): ("2025-12-08", True, "Trebble Roofing invoice"),
    ("Rowe", 1340.0): ("2025-12-13", True, "Rowe invoice INV-422, garage render"),
    ("Rowe plastering", 8320.0): ("2026-02-06", True, "Rowe invoice INV-426"),
    ("Ash hill", 3900.0): ("2026-02-10", True, "Ashley Hill invoice 827, rear oak porch"),
    ("Donvan 1st payment", 12000.0): ("2026-02-02", True, "Donovan invoice 1077"),
    ("Donvan 2nd payment", 6123.09): ("2026-03-25", True, "balance of Donovan invoice 1077"),
    ("Ash", 4894.16): ("2026-03-31", True, "Ashley Hill invoice 849"),
    ("WS Insulations Limited", 301.0): ("2026-04-07", True, "WS Insulation invoice INV-22725"),
}

_FIX = {(k[0].lower(), k[1]): v for k, v in DATE_FIX.items()}

# Tracker rows that duplicate a v9 line or are superseded: skip by (supplier, total).
TRACKER_SKIP = {
    ("Ergonomic designs", 399.99), ("Howdens", 472.13),
}


def load_schedule(path: Path):
    ws = openpyxl.load_workbook(path, data_only=True)["Invoices"]
    chk = openpyxl.load_workbook(path, data_only=True)["Checks"]
    status = {}
    for r in chk.iter_rows(min_row=2, values_only=True):
        if r[0]:
            status[r[0]] = (r[6], r[8])
    out = []
    for i, r in enumerate(ws.iter_rows(min_row=2, values_only=True), 2):
        if r[0] is None and r[3] is None:
            continue
        net, vat = num(r[5]), num(r[6])
        st, ev = status.get(i, (None, None))
        out.append(dict(date=iso(r[1]), supplier=str(r[3] or "").strip(), desc=str(r[2] or "").strip(),
                        net=net, vat=vat, ref=str(r[0] or ""), source="vat-claim",
                        claim=True, claimStatus=st or "", evidence=ev or "",
                        folder="Z - Invoices (VAT431NB claim v9)", note="", include=True))
    return out


def load_tracker(path: Path):
    ws = openpyxl.load_workbook(path, data_only=True)["VAT"]
    out = []
    last = None
    for r in ws.iter_rows(min_row=2, values_only=True):
        if isinstance(r[5], (dt.date, dt.datetime)):
            last = r[5]
        vat = r[10]
        total = num(r[11])
        if not total:
            continue
        if isinstance(vat, (int, float)) and vat > 0:
            continue                      # VAT-bearing: covered by the v9 schedule
        sup = str(r[7] or "").strip()
        desc = str(r[6] or "").strip()
        if not sup and desc:
            sup = desc
        if (sup, round(total, 2)) in TRACKER_SKIP:
            continue
        d = r[5]
        if isinstance(d, str):            # "24/0725" typo in the tracker
            d = None
        fix = _FIX.get((sup.lower(), round(total, 2)))
        if fix:
            d = dt.date.fromisoformat(fix[0])
            approx = not fix[1]
        else:
            approx = d is None and last is not None
            if approx:
                d = last                  # tracker rows run in date order
        out.append(dict(date=iso(d), approx=approx, supplier=sup.title() if sup.islower() else sup, desc=desc,
                        net=total, vat=0.0, ref=str(r[4] or ""), source="tracker",
                        claim=False, claimStatus="", evidence="",
                        folder="Cost tracker (VAT - Costs APR25.xlsx)", note="", include=True))
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--schedule", required=True)
    ap.add_argument("--tracker", required=True)
    ap.add_argument("--out", default="data/items.json")
    a = ap.parse_args()

    items = load_schedule(Path(a.schedule)) + load_tracker(Path(a.tracker))
    for d, sup, desc, net, vat, ref, folder, note, inc in EXTRA:
        items.append(dict(date=d, supplier=sup, desc=desc, net=net, vat=vat, ref=ref,
                          source="invoice", claim=False, claimStatus="", evidence="",
                          folder=folder, note=note, include=inc))

    for n, it in enumerate(items, 1):
        it["id"] = f"i{n}"
        it["gross"] = round(it["net"] + it["vat"], 2)
        it["cat"] = categorise(it["supplier"], it["desc"])
        it["kind"] = kind_of(it["cat"], it["supplier"], it["desc"], it["vat"], it["source"])

    meta = dict(
        built=dt.date.today().isoformat(),
        floorArea=293,                    # EPC 0370-3645-8110-2096-1235, 15 Sep 2026
        buildExcludes=["land", "legal"],
        cats=[dict(id=c, label=l, stage=s) for c, l, s in CATS],
        stages=STAGES,
        sources=[
            "VAT431NB_Claim_Schedule_v9.xlsx (Z - Invoices/0 - HMRC Claim), 256 VAT invoices",
            "VAT - Costs APR25.xlsx (Z - Invoices/1 - Spreadsheets): land, fees and zero-rated labour",
            "Invoices read from Z - Invoices/X - NON VAT and P - Reciepts, Jun-Dec 2026",
        ],
    )
    Path(a.out).parent.mkdir(parents=True, exist_ok=True)
    Path(a.out).write_text(json.dumps(dict(meta=meta, items=items), indent=0))
    tot = sum(i["gross"] for i in items if i["include"])
    print(f"{len(items)} items, £{tot:,.2f} included")


if __name__ == "__main__":
    main()
