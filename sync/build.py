#!/usr/bin/env python3
"""
Builds the BMA West regional dashboard preview: one self-contained index.html with the data embedded.

Reads the three inventory files in Inventory/data (villages .xlsb, buildings .xlsx, RM2 Happy Block .xlsx),
keeps every row in the 8 BMA-West PBHs, and writes compact per-place records (no customer or caretaker names).
Local-only: the output carries real business data, never publish or commit it.
The page template lives in Inventory/src/template.html (no data, shared with the hosted Inventory page);
Inventory/sync/push.py reuses build_data() and render_page() from here.

    python3 "BMA Project/sync/build.py"
"""
import base64
import json
import re
import sys
from datetime import datetime
from pathlib import Path

import openpyxl
from pyxlsb import open_workbook

HERE = Path(__file__).resolve().parent
DASH = HERE.parent.parent
PREVIEW = DASH / "BMA Project" / "index.html"  # local-only preview with data embedded; never committed
DATA = DASH / "Inventory" / "data"  # the Excel files live here locally; git keeps only its README
VENDOR = HERE / "vendor"  # Anuphan (OFL) + Leaflet (BSD-2)
TEMPLATE = HERE.parent / "src" / "template.html"


def clean(v):
    """Excel error strings (#REF!, #N/A, ...) and blanks become None. Same as TOL Suggestion's aggregate_suggestion.clean."""
    if isinstance(v, str):
        v = v.strip()
        if v.startswith("#") or v == "":
            return None
    return v


def num(v):
    v = clean(v)
    if v is None:
        return None
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def col(header, index, expected):
    """Index of the column named `expected` (text, or a compiled regex). `index` is where it was last seen: the
    nearest match wins, so columns inserted or moved in a new file don't break the build. A column that is really
    gone stops it with a clear message instead of mixing up numbers."""
    def ok(c):
        s = "" if c is None else str(c).strip()
        return bool(expected.search(s)) if isinstance(expected, re.Pattern) else s == expected
    if index < len(header) and ok(header[index]):
        return index
    hits = [k for k, c in enumerate(header) if ok(c)]
    if not hits:
        want = expected.pattern if isinstance(expected, re.Pattern) else expected
        raise SystemExit(f"column {want!r} not found (it used to be column {index}) -- the source file changed; check its header row")
    return min(hits, key=lambda k: abs(k - index))


def month_cols(h, rows, pat):
    """Columns of one monthly series (header matches `pat`, e.g. "Oct FTTH ACTIVE"), oldest first, ending at the
    latest month that really has data: a new month is picked up by itself and blank future-month columns are skipped.
    The last SERIES_LEN months are returned (None in front if the file has fewer)."""
    ks = [k for k, c in enumerate(h) if isinstance(c, str) and re.search(pat, c.strip())]
    if not ks:
        raise SystemExit(f"no monthly columns matching {pat!r} -- the source file changed; check its header row")
    filled = [sum(1 for v in rows if k < len(v) and num(v[k])) for k in ks]
    last = max(n for n, f in enumerate(filled) if f >= max(filled) / 2)
    ks = ks[:last + 1][-SERIES_LEN:]
    return [None] * (SERIES_LEN - len(ks)) + ks



def newest(pattern):
    """The most recently saved file matching pattern, so next year's files (e.g. _2027, Y27) work without a code change."""
    hits = sorted(DATA.glob(pattern), key=lambda f: f.stat().st_mtime)
    if not hits:
        raise SystemExit(f"No file matching {pattern!r} in {DATA}")
    return hits[-1]


VILLAGE_XLSB = newest("BMA-West - Village Inventory_*.xlsb")
BUILDING_XLSX = newest("BMA-West TOL - Building Inventory_*.xlsx")
RM2_XLSX = newest("RM2_MASTER Happy Block_*.xlsx")

# The same PBH is spelled differently across files (district order, spaces after commas), so each is
# recognised by one district it alone contains.
PBHS = [
    ("Pak Kret", "NTB : Pak Kret, Bang Bua Thong, Sai Noi"),
    ("Bang Kruai", "NTB : Bang Kruai, Bang Yai"),
    ("Mueang Nonthaburi", "NTB : Mueang Nonthaburi"),
    ("Thanyaburi", "PTT : Thanyaburi, Nong Suea, Lam Luk Ka"),
    ("Mueang Pathum Thani", "PTT : Mueang Pathum Thani, Lat Lum Kaeo, Sam Khok, Khlong Luang"),
    ("Bang Khun Thian", "BKK : Bang Khun Thian, Chom Thong, Bang Bon"),
    ("Thon Buri", "BKK : Thon Buri, Khlong San, Rat Burana, Thung Khru"),
    ("Taling Chan", "BKK : Taling Chan, Phasi Charoen, Thawi Watthana, Nong Khaem, Bang Khae, Bangkok Yai, Bangkok Noi, Bang Phlat"),
]
PBH_ALIASES = {"Bangkok Yai": "Taling Chan", "Thawi Watthana": "Taling Chan"}
MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
SERIES_LEN = 13  # rolling window: the latest month plus the 12 before it (12 monthly changes); older months drop off by themselves
KEEP_MONTHS = 12  # share snapshots and new-connect months kept, counting back from the latest one


def pbh_index(raw):
    s = clean(raw)
    if not s:
        return None
    for key, _ in PBHS:
        if key in s:
            return next(i for i, (k, _) in enumerate(PBHS) if k == key)
    for alias, key in PBH_ALIASES.items():
        if alias in s:
            return next(i for i, (k, _) in enumerate(PBHS) if k == key)
    return None


def place(s):
    """District / subdistrict names: drop the เขต/อำเภอ/แขวง/ตำบล prefixes some files add."""
    s = clean(s)
    if not s:
        return "ไม่ระบุ"
    return re.sub(r"^(เขต|อำเภอ|อ\.|แขวง|ตำบล|ต\.)\s*", "", str(s)).strip()


def month_labels(last_name, n, year=None):
    """n consecutive month keys ending at last_name. The headers carry no year: the latest month is taken to be the most
    recent such month up to today (a Dec file opened in Jan is last year's)."""
    m = MONTHS.index(re.search("|".join(MONTHS), str(last_name)).group(0))
    if year is None:
        today = datetime.now()
        year = today.year if m + 1 <= today.month else today.year - 1
    out = []
    for k in range(n):
        mm, yy = m - k, year
        while mm < 0:
            mm, yy = mm + 12, yy - 1
        out.append(f"{MONTHS[mm]} {str(yy)[2:]}")
    return out[::-1]


def r(v, d=0):
    return None if v is None else (round(v, d) if d else int(round(v)))


def series(vals):
    return [r(num(v)) for v in vals]


def cnt(*vals):
    return sum(num(v) or 0 for v in vals)


def tech(**ports):
    """"FTTH + FTTC" etc.: every technology with at least one port (or subscriber) at the place."""
    return " + ".join(k for k, v in ports.items() if (v or 0) > 0) or None


def tech_cols(h, kind, last):
    """Columns of the monthly <kind> (FTTB / FTTC) active series, lined up with the FTTH series ending at column `last`:
    oldest first, None where the file's history is shorter. All None (with a note) if the file's months don't line up."""
    want = re.search("|".join(MONTHS), str(h[last])).group(0)
    allk = [k for k, c in enumerate(h) if isinstance(c, str) and re.search(rf"{kind} (TOTAL )?ACTIVE$", c.strip())]
    # the latest column for FTTH's month; later ones are future months the file already has headers for
    end = next((n for n in range(len(allk) - 1, max(-1, len(allk) - 13), -1) if want in str(h[allk[n]])), None)
    ks = allk[:end + 1][-SERIES_LEN:] if end is not None else []
    mon = [MONTHS.index(re.search("|".join(MONTHS), str(h[k])).group(0)) for k in ks]
    if not ks or any((b - a) % 12 != 1 for a, b in zip(mon, mon[1:])):
        print(f"  note: {kind} monthly active columns don't end at {want} or skip a month; {kind} left out")
        return [None] * SERIES_LEN
    return [None] * (SERIES_LEN - len(ks)) + ks


def tech_series(row, cols):
    s = [r(num(row[k])) if k is not None else None for k in cols]
    return s if any(s) else None  # most places have no FTTB / FTTC: keep the package small


# ---------- Happy Blocks ----------

def load_hpb():
    wb = openpyxl.load_workbook(str(RM2_XLSX), read_only=True, data_only=True)
    allrows = list(wb["RM2 Happy Block"].iter_rows(values_only=True))
    h, rows = list(allrows[0]), allrows[1:]
    i = dict(
        pbh=col(h, 2, "New PBH"), dist=col(h, 3, "District"), sub=col(h, 4, "Sub District"), id=col(h, 6, "HPB"),
        name=col(h, 7, "Main Location"), lat=col(h, 10, "Cent lat"), lng=col(h, 11, "Cent long"), focus=col(h, 13, "Focus"),
        hh=col(h, 15, "HH"), hhadj=col(h, 16, "HH Adjust"), port=col(h, 21, "Total Port"), act=col(h, 22, "Port Active"), av=col(h, 23, "Port AV"),
        wow=col(h, 33, "WOW"), mom=col(h, 34, "MOM"), m3=col(h, 35, "3-Months NetAdd"),
        # churn: the latest month with data (e.g. "Aug26_Vol"), found by name so a new month needs no edit
        vol=month_cols(h, rows, r"^[A-Z][a-z]{2}\d{2}_Vol$")[-1], invol=month_cols(h, rows, r"^[A-Z][a-z]{2}\d{2}_Invol$")[-1],
        fault=col(h, 154, "All Fault"), truck=col(h, 156, "Truckroll"), win=col(h, 163, "Win OOKLA"),
        group=col(h, 238, "*Final Group*"), end26=col(h, 299, "End Y26"),
        dlavg=col(h, 165, "Avg_DL"), dlmax=col(h, 166, "Max_DL"),
        fttb=col(h, 267, "FTTB sub"), fttc=col(h, 270, "FTTC sub"), ftth=col(h, 273, "FTTH sub"), subs=col(h, 276, "Total sub"),
    )
    col(h, 164, "TRUE OOKLA Share")  # the Avg_DL / Max_DL right after it are True's own download speed
    s_cols = month_cols(h, rows, r"^Active_[A-Z][a-z]{2}$")
    labels = month_labels(h[s_cols[-1]], SERIES_LEN)
    share_cols = [k for k, c in enumerate(h) if re.match(r"OOKLA Share [A-Z][a-z]{2}-\d{2}$", str(c))]
    # the RM2 file repeats the "Apr-25" snapshot column; keep the first of each label
    share_cols = [k for n, k in enumerate(share_cols) if str(h[k]) not in [str(h[j]) for j in share_cols[:n]]]
    share_labels = [str(h[k]).replace("OOKLA Share ", "") for k in share_cols]
    # keep the snapshots of the last KEEP_MONTHS months (labels like "Jul-26")
    mi = lambda s: int(s[-2:]) * 12 + MONTHS.index(s[:3])  # noqa: E731
    keep = [n for n, s in enumerate(share_labels) if mi(s) > mi(share_labels[-1]) - KEEP_MONTHS]
    share_cols, share_labels = [share_cols[n] for n in keep], [share_labels[n] for n in keep]
    nc_cols = [k for k, c in enumerate(h) if re.match(r"New Connect _[A-Z][a-z]{2}\d{2}$", str(c))][-KEEP_MONTHS:]
    nc_labels = [str(h[k]).replace("New Connect _", "") for k in nc_cols]
    # Tester counts per operator (speed-group buckets), so share can be summed correctly at any level.
    # four speed buckets per operator, each block starting at its "..._100" column (found by name near its old place)
    blk = lambda k, name: range(col(h, k, name), col(h, k, name) + 4)  # noqa: E731
    t_cols, c_cols = blk(167, "speed_group_100"), blk(175, "Competitor_speed_100")
    a_cols, b_cols, n_cols = blk(204, "speed_group_100"), blk(194, "speed_group_100"), blk(214, "speed_group_100")
    out = []
    for row in rows:
        p = pbh_index(row[i["pbh"]])
        if p is None or not row[i["id"]] or num(row[i["lat"]]) is None:
            continue
        g = lambda k: num(row[i[k]])  # noqa: E731
        out.append([
            str(row[i["id"]]), clean(row[i["name"]]) or str(row[i["id"]]), p, place(row[i["dist"]]), place(row[i["sub"]]),
            r(g("lat"), 5), r(g("lng"), 5), clean(row[i["focus"]]),
            # HH undercounts condos (an MDU block can show 297 HH with 439 active ports); HH Adjust is the file's own fix
            r(g("hhadj") or g("hh")), r(g("port")), r(g("av")),
            series(row[k] if k is not None else None for k in s_cols),
            r(g("wow")), r(g("mom")), r(g("m3")),
            r(cnt(row[i["vol"]], row[i["invol"]])), r(g("fault")), r(g("truck")),
            [r(cnt(*[row[k] for k in t_cols])),
             r(cnt(*[row[k] for k in a_cols])), r(cnt(*[row[k] for k in b_cols])), r(cnt(*[row[k] for k in n_cols])),
             r(cnt(*[row[k] for k in c_cols]))],
            [r(num(row[k]), 3) for k in share_cols],
            [r(num(row[k])) for k in nc_cols],
            clean(row[i["win"]]), clean(row[i["group"]]), r(g("end26")), None,
            # Happy Blocks carry subscribers per technology, not FTTC ports
            tech(FTTH=g("ftth") or g("port"), FTTC=g("fttc"), FTTB=g("fttb")), r(g("dlavg")), r(g("dlmax")), None, None, None,
            None, None,  # no monthly FTTB / FTTC history in RM2
            r(g("subs")),  # customers on every technology (FTTH + FTTC + FTTB); Active stays FTTH port active
        ])
    return out, dict(months=labels, shareMonths=share_labels, ncMonths=nc_labels)


HPB_FIELDS = ["id", "name", "pbh", "dist", "sub", "lat", "lng", "focus", "hh", "port", "av", "s", "wow", "mom", "m3",
              "churn", "fault", "truck", "ookla", "shareTrend", "nc", "win", "group", "end26", "saleGrade",
              # 25..30: technology, True's OOKLA download speed (Mbps), FTTC ports, latest active (only set when s is withheld)
              "tech", "dlAvg", "dlMax", "fttcPort", "fttcAv", "act",
              # 31..32: monthly FTTB / FTTC active, same months as s (villages and buildings only)
              "sB", "sC",
              # 33: customers on every technology (Happy Blocks only: RM2 "Total sub")
              "subs"]


# ---------- villages ----------

def load_villages():
    with open_workbook(str(VILLAGE_XLSB)) as wb:
        with wb.get_sheet("Total Village&Community") as sheet:
            rows = [[c.v for c in rw] for rw in sheet.rows()]
    h = rows[1]
    i = dict(
        hop=col(h, 1, "HOP_HOZ"), id=col(h, 5, "VILLAGEID"), name=col(h, 6, "VILLAGE"), dist=col(h, 7, "District"),
        sub=col(h, 8, "Subdistrict"), lat=col(h, 10, "LATITUDE"), lng=col(h, 11, "LONGITUDE"), hh=col(h, 19, "HOUSE_ALL"),
        port=col(h, 23, "FTTH TOTAL PORT"), av=col(h, 24, "FTTH AVAILABLE"),
        b3=col(h, 198, "3BB"), ais=col(h, 208, "AIS"), nt=col(h, 218, "NT"),
        churn3=col(h, 339, "Total Churn (3mnth)"), truck=col(h, 378, "Truck Roll"),
        status=col(h, 398, "หมู่บ้านปิด/ปิดทำกิจกรรมได้/เปิด"), action=col(h, 407, "Action Group"),
        grade=col(h, 431, "[Final Grade] ขาย-ดูแล"), sale=col(h, 423, "Grade ขาย"),
        fttcp=col(h, 112, "FTTC TOTAL PORT"), fttca=col(h, 113, "FTTC AVAILABLE"),
    )
    # The True tester-count header cell is the boolean True (Excel read the literal "TRUE"), 10 columns after NT.
    i["tr"] = col(h, 228, "True")
    # every operator has its own avg_dl / max_dl: True's are the two right after the True tester count
    i["dlavg"], i["dlmax"] = col(h, i["tr"] + 1, "avg_dl"), col(h, i["tr"] + 2, "max_dl")
    assert i["dlavg"] == i["tr"] + 1 and i["dlmax"] == i["tr"] + 2, "True's avg_dl / max_dl are no longer right after the True tester count"
    s_cols = month_cols(h, rows[2:], r"^\w+ FTTH ACTIVE$")
    last = s_cols[-1]
    labels = month_labels(h[last], SERIES_LEN)
    b_cols, c_cols = tech_cols(h, "FTTB", last), tech_cols(h, "FTTC", last)
    fault_cols = [col(h, k, n) for k, n in ((373, "Case Management"), (374, "FCR"), (375, "Network Event"), (376, "Others"), (377, "Second Tier"), (378, "Truck Roll"))]
    out = []
    for v in rows[2:]:
        if len(v) <= max(i.values()) or v[i["id"]] is None or v[i["name"]] is None:
            continue
        p = pbh_index(v[i["hop"]])
        if p is None or num(v[i["lat"]]) is None:
            continue
        g = lambda k: num(v[i[k]])  # noqa: E731
        vid = v[i["id"]]
        out.append([
            str(int(vid)) if isinstance(vid, float) else str(vid), clean(v[i["name"]]), p, place(v[i["dist"]]), place(v[i["sub"]]),
            r(g("lat"), 5), r(g("lng"), 5), clean(v[i["status"]]),
            r(g("hh")), r(g("port")), r(g("av")),
            series(v[k] if k is not None else None for k in s_cols),
            None, None, None,  # wow/mom/m3 filled client-side from the series (no current weekly village file)
            r((g("churn3") or 0) / 3, 1), r(cnt(*[v[k] for k in fault_cols])), r(g("truck")),
            [r(g("tr")), r(g("ais")), r(g("b3")), r(g("nt")), r(cnt(v[i["b3"]], v[i["ais"]], v[i["nt"]]))],
            None, None, None, clean(v[i["grade"]]), None, clean(v[i["sale"]]),
            tech(FTTH=g("port"), FTTC=g("fttcp")), r(g("dlavg")), r(g("dlmax")), r(g("fttcp")), r(g("fttca")), None,
            tech_series(v, b_cols), tech_series(v, c_cols), None,
        ])
    return out, dict(months=labels)


# ---------- buildings ----------

def load_buildings():
    wb = openpyxl.load_workbook(str(BUILDING_XLSX), read_only=True, data_only=True)
    ws = wb["Building Inventory"]
    h = list(next(ws.iter_rows(min_row=2, max_row=2, values_only=True)))
    i = dict(
        pbh=col(h, 1, "New PBH"), amp=col(h, 5, "AMP_NAMT"), tam=col(h, 6, "TAM_NAMT"), id=col(h, 13, "BUILDING_ID"),
        name=col(h, 14, "BUILDING_NAME"), lat=col(h, 15, "BUILDING_LATITUDE"), lng=col(h, 16, "BUILDING_LONGITUDE"),
        type=col(h, 9, "SUBGROUP_TYPE"), units=col(h, 214, "จำนวนห้องพักอาศัย (Unit)"),
        port=col(h, 20, "FTTH TOTAL"), av=col(h, 21, "FTTH TOTAL AVAILABLE"),
        b3=col(h, 327, "OOKLA_3BB"), ais=col(h, 335, "OOKLA_AIS Fibre"), nt=col(h, 343, "NT OOKLA"), tr=col(h, 365, "OOKLA_TRUE"),
        churn=col(h, 447, "Avg_Churn (3 Months)"), truck=col(h, 317, "Truck Roll"), grade=col(h, 482, "Final Q"), sale=col(h, 468, "Grade ขาย"),
        dlavg=col(h, 366, "TRUE Avg Speed"), dlmax=col(h, 367, "TRUE Max Speed"),
        fttcp=col(h, 115, "FTTC TOTAL TAP PORTS"), fttca=col(h, 116, "FTTC TOTAL AVAILABLE"),
    )
    brows = list(ws.iter_rows(min_row=3, values_only=True))
    s_cols = month_cols(h, brows, r"^\w+\s+FTTH TOTAL ACTIVE$")
    last = s_cols[-1]
    labels = month_labels(h[last], SERIES_LEN)
    b_cols, c_cols = tech_cols(h, "FTTB", last), tech_cols(h, "FTTC", last)
    fault_cols = [col(h, k, n) for k, n in ((313, "Case Management"), (314, "FCR"), (315, "Network Event"), (316, "Second Tier"), (317, "Truck Roll"))]
    out = []
    for row in brows:
        if row[i["id"]] is None or row[i["name"]] is None:
            continue
        p = pbh_index(row[i["pbh"]])
        if p is None or num(row[i["lat"]]) is None:
            continue
        g = lambda k: num(row[i[k]])  # noqa: E731
        out.append([
            str(int(row[i["id"]])) if isinstance(row[i["id"]], (int, float)) else str(row[i["id"]]), clean(row[i["name"]]), p,
            place(row[i["amp"]]), place(row[i["tam"]]), r(g("lat"), 5), r(g("lng"), 5), clean(row[i["type"]]),
            r(g("units")), r(g("port")), r(g("av")),
            series(row[k] if k is not None else None for k in s_cols),
            None, None, None,
            r(g("churn"), 1), r(cnt(*[row[k] for k in fault_cols])), r(g("truck")),
            [r(g("tr")), r(g("ais")), r(g("b3")), r(g("nt")), r(cnt(row[i["ais"]], row[i["b3"]], row[i["nt"]]))],
            None, None, None, clean(row[i["grade"]]), None, clean(row[i["sale"]]),
            tech(FTTH=g("port"), FTTC=g("fttcp")), r(g("dlavg")), r(g("dlmax")), r(g("fttcp")), r(g("fttca")), None,
            tech_series(row, b_cols), tech_series(row, c_cols), None,
        ])
    # Weekly sheet: FTTH WoW per building (latest week label from its header).
    ws = wb["Weekly Building Inv"]
    it = ws.iter_rows(min_row=4, values_only=True)
    wh = list(next(it))
    bid, wk = col(wh, 1, "BUILDING_ID"), col(wh, 21, re.compile(r"WoW"))
    week = str(wh[wk - 2]).strip()  # the week label sits two columns before the WoW column
    wow = {}
    for row in it:
        if row[bid] is not None and str(row[bid]) not in wow:
            wow[str(row[bid]).split(".")[0]] = num(row[wk])
    hits = 0
    for b in out:
        if b[0] in wow:
            b[12] = r(wow[b[0]]); hits += 1
    return out, dict(months=labels, week=week, weeklyMatched=hits)


def _round(g, nd=5):
    """Shapely GeoJSON mapping with coordinates rounded (tuples -> lists) to keep the page small."""
    def rc(c):
        return [round(c[0], nd), round(c[1], nd)] if isinstance(c[0], float) else [rc(x) for x in c]
    return {"type": g["type"], "coordinates": rc(g["coordinates"])}


def build_bounds(dist_pbh, rows):
    """Subdistrict polygons (sync/boundaries.json, from boundaries.py) for the districts in our PBHs, plus district and
    PBH outlines dissolved from them. Returns empty layers if the file is missing, so the page still builds."""
    src = HERE / "boundaries.json"
    if not src.exists():
        print("  (sync/boundaries.json missing: run boundaries.py first; map will have no borders)")
        return {"pbh": [], "dist": [], "sub": []}
    from shapely.geometry import mapping, shape
    from shapely.ops import unary_union

    subs = []
    for f in json.loads(src.read_text(encoding="utf-8")):
        d = place(f["d"])
        if d in dist_pbh:
            subs.append((dist_pbh[d], d, place(f["s"]), shape(f["g"])))
    missing_d = sorted(set(dist_pbh) - {d for _, d, _, _ in subs})
    have = {(d, s) for _, d, s, _ in subs}
    missing_s = sorted({(x[3], x[4]) for x in rows} - have)
    print(f"Boundaries: {len(subs)} subdistricts; districts without polygon: {missing_d}; "
          f"data subdistricts without polygon: {len(missing_s)} {missing_s[:12]}")

    def feat(g, **k):
        pt = g.representative_point()
        return {**k, "g": _round(mapping(g.buffer(0))), "c": [round(pt.y, 5), round(pt.x, 5)]}
    by_d, by_p = {}, {}
    for p, d, s, g in subs:
        by_d.setdefault((p, d), []).append(g)
        by_p.setdefault(p, []).append(g)
    # tiny buffer out/in closes the slivers simplification leaves between neighbouring polygons
    dissolve = lambda gs: unary_union([g.buffer(0.0002) for g in gs]).buffer(-0.0002).simplify(0.0001)  # noqa: E731
    return {
        "sub": [feat(g, p=p, d=d, s=s) for p, d, s, g in subs],
        "dist": [feat(dissolve(gs), p=p, d=d) for (p, d), gs in by_d.items()],
        "pbh": [feat(dissolve(gs), p=p) for p, gs in by_p.items()],
    }


def build_data():
    """Every BMA-West place from the three files, plus the area borders: (data, bounds)."""
    t0 = datetime.now()
    hpb, hpb_meta = load_hpb()
    print(f"Happy Blocks: {len(hpb)}  ({datetime.now() - t0})")
    vil, vil_meta = load_villages()
    print(f"Villages: {len(vil)}  ({datetime.now() - t0})")
    bld, bld_meta = load_buildings()
    print(f"Buildings: {len(bld)}  weekly matched {bld_meta['weeklyMatched']}  ({datetime.now() - t0})")

    # Village HOP_HOZ (and a few building PBH cells) disagree with the district; Happy Blocks put every
    # district in exactly one PBH, so that wins.
    dist_pbh = {}
    for x in hpb:
        dist_pbh.setdefault(x[3], x[2])
    moved = 0
    for x in vil + bld:
        p = dist_pbh.get(x[3], x[2])
        moved += p != x[2]
        x[2] = p
    print(f"PBH re-assigned by district: {moved}")
    # A few Happy Block rows carry a shifted value in one month (e.g. 1396 between 301s): blank it.
    for x in hpb:
        s = x[11]
        for k, v in enumerate(s):
            nb = [s[j] for j in (k - 1, k + 1) if 0 <= j < len(s) and s[j] is not None]
            if v is not None and nb and all(abs(v - n) > max(50, n) for n in nb):
                s[k] = None
    # RM2's "Active_Jan" column is a copy of Dec for (nearly) every block: treat it as missing rather than a zero month.
    hm = hpb_meta["months"]
    hpb_meta["gaps"] = []
    for jan in [k for k, m in enumerate(hm) if m.startswith("Jan") and k > 0]:
        same = sum(1 for x in hpb if x[11][jan - 1] is not None and x[11][jan - 1] == x[11][jan])
        if same > 0.95 * len(hpb):
            for x in hpb:
                x[11][jan] = None
            hpb_meta["gaps"].append(hm[jan])
        print(f"HPB {hm[jan]} equal to {hm[jan - 1]} in {same}/{len(hpb)} blocks -> gaps {hpb_meta['gaps']}")
    assert all(len(x[11]) == SERIES_LEN for x in hpb + vil + bld)
    assert all(x[13] is None or None in x[11][-2:] or x[13] == x[11][-1] - x[11][-2] for x in hpb), "HPB MOM != series diff"

    assert all(len(x) == len(HPB_FIELDS) for x in hpb + vil + bld)
    bounds = build_bounds(dist_pbh, hpb + vil + bld)

    data = {
        "builtAt": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "pbhs": [full for _, full in PBHS],
        "pbhShort": [k for k, _ in PBHS],
        "fields": HPB_FIELDS,
        "hpb": {"meta": hpb_meta, "rows": hpb},
        "village": {"meta": vil_meta, "rows": vil},
        "building": {"meta": bld_meta, "rows": bld},
        "files": [VILLAGE_XLSB.name, BUILDING_XLSX.name, RM2_XLSX.name],
    }
    return data, bounds


def render_page(data_js="", bounds_js=""):
    """The template with fonts and Leaflet inlined; data_js / bounds_js are script bodies (empty for the hosted page)."""
    tpl = TEMPLATE.read_text(encoding="utf-8")
    font = "".join(
        f"@font-face{{font-family:'Anuphan';font-weight:400 700;font-display:swap;src:url(data:font/woff2;base64,"
        f"{base64.b64encode((VENDOR / f'anuphan-{part}.woff2').read_bytes()).decode()}) format('woff2');{rng}}}\n"
        for part, rng in (("thai", "unicode-range:U+02D7,U+0303,U+0331,U+0E01-0E5B,U+200C-200D,U+25CC;"), ("latin", ""))
    )
    return (tpl.replace("/*__FONT__*/", font).replace("/*__LEAFLET_CSS__*/", (VENDOR / "leaflet.css").read_text(encoding="utf-8"))
               .replace("/*__LEAFLET_JS__*/", (VENDOR / "leaflet.js").read_text(encoding="utf-8"))
               .replace("/*__DATA__*/", data_js).replace("/*__BOUNDS__*/", bounds_js))


def main():
    data, bounds = build_data()
    js = lambda x: json.dumps(x, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")  # noqa: E731
    # the local preview talks to no server at all
    page = render_page("window.BMA=" + js(data) + ";", "window.BOUNDS=" + js(bounds) + ";").replace("connect-src REPLACE_WITH_WEB_APP_URL https://script.googleusercontent.com https://accounts.google.com/gsi/;", "connect-src 'none';")
    out = PREVIEW
    out.write_text(page, encoding="utf-8")
    print(f"Wrote {out} ({out.stat().st_size / 1e6:.1f} MB)")


if __name__ == "__main__":
    main()
