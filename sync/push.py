#!/usr/bin/env python3
"""
Inventory dashboard: reads the three BMA-West inventory files in Inventory/data and uploads them to the Google Sheet the
Apps Script backend (backend/Code.gs) serves from. Local only: never called from the hosted page.

What gets uploaded is already cut per role, so the backend only has to pick packages:
    meta       month labels, PBH names, file names (everyone signed in)
    region     per-PBH totals for ranking / "vs region" (ADMIN, RH, RO, PBH)
    full:<p>   every field of every place in PBH p (ADMIN, RH, RO; PBH for their own p)
    sale:<p>   PBH p without MKS / OOKLA share, fault, churn, trends, grades (SALE for their own p)
    bounds:<p> PBH p's district and subdistrict borders (public OCHA data, but grouped by PBH)
Each package is gzip + base64, split into cells under the Sheets 50,000-character limit.

    python3 Inventory/sync/push.py              # build + upload (Launchers/Update Inventory.command)
    python3 Inventory/sync/push.py --page       # rewrite Inventory/index.html from src/template.html (no data)
    python3 Inventory/sync/push.py --dry-run D  # build the packages into folder D instead of uploading (tests)
"""
import base64
import gzip
import json
import secrets
import sys
import urllib.error
import urllib.request
from pathlib import Path

HERE = Path(__file__).resolve().parent
REPO = HERE.parent
DASH = REPO.parent
sys.path.insert(0, str(DASH / "BMA Project" / "sync"))
from build import PBHS, build_data, render_page  # noqa: E402  same loaders as the local BMA preview

# The Apps Script web app and the Google Sign-In client. `--page` writes both into index.html (and the CSP),
# so these two lines are the only place to change them. CLIENT_ID must match OAUTH_CLIENT_ID in the script's properties.
SYNC_URL = "https://script.google.com/macros/s/AKfycbxoLKMtkJXrA4P2NtKD0PpJ9sudO0o1c08aybyEQUD_V7QB0xhvm2C4TC3v1y8MboKwKA/exec"
CLIENT_ID = "872618916891-1lf6gs38m4t3kgvea541rle2f5cuhogf.apps.googleusercontent.com"
SECRET_FILE = DASH / "Config" / "inventory_sync_secret.txt"
CELL = 45000
POST_BYTES = 400_000  # bigger POSTs come back as an opaque Google error page

# Row positions (build.HPB_FIELDS). A SALE row keeps place, ports, technology and speed only.
SALE_KEEP = list(range(0, 11)) + list(range(25, 30))
S, ACT = 11, 30


def sale_row(r):
    out = [None] * len(r)
    for k in SALE_KEEP:
        out[k] = r[k]
    out[ACT] = r[S][-1] if r[S] else None
    return out


def region_aggs(data):
    """Per dataset, per PBH: the raw sums the page's agg() makes, so a PBH head can rank against
    the other PBHs without receiving their places. Mirrors LAYERS + agg() in src/template.html,
    including "all" (villages + buildings on the months both files have)."""
    z = lambda v: v or 0  # noqa: E731

    def acc():
        return [dict(n=0, act=0, port=0, actP=0, av=0, churn=0, fault=0, ot=0, oa=0, on=0, otot=0,
                     dl=dict(wow=None, mom=None, m3=None, ytd=None)) for _ in PBHS]

    def add(a, r, s, dl):
        act = s[-1] if s else None
        ook = r[18] or [0] * 5
        a["n"] += 1
        a["act"] += z(act)
        if r[9]:
            a["port"] += r[9]
            a["actP"] += z(act)
        a["av"] += z(r[10]); a["churn"] += z(r[15]); a["fault"] += z(r[16])
        a["ot"] += z(ook[0]); a["oa"] += z(ook[1]) + z(ook[2]); a["on"] += z(ook[3]); a["otot"] += z(ook[0]) + z(ook[4])
        for k, v in dl.items():
            if v is not None:
                a["dl"][k] = (a["dl"][k] or 0) + v

    def deltas(s, dec, wow=None, mom=None, m3=None):
        last = len(s) - 1
        d = lambda x, y: s[x] - s[y] if s[x] is not None and s[y] is not None else None  # noqa: E731
        return dict(wow=wow, mom=mom if mom is not None else d(last, last - 1), m3=m3 if m3 is not None else d(last, last - 3),
                    ytd=d(last, dec) if dec >= 0 else None)

    def ytd_base(months):  # December before the latest month's year, e.g. "Sep 26" -> "Dec 25"
        lbl = f"Dec {int(months[-1][-2:]) - 1:02d}"
        return months.index(lbl) if lbl in months else -1

    out = {}
    for ds in ("hpb", "village", "building"):
        months = data[ds]["meta"]["months"]
        dec = ytd_base(months)
        out[ds] = acc()
        for r in data[ds]["rows"]:
            hpb = ds == "hpb"
            add(out[ds][r[2]], r, r[S], deltas(r[S], dec, r[12], r[13] if hpb else None, r[14] if hpb else None))
    vm, bm = data["village"]["meta"]["months"], data["building"]["meta"]["months"]
    months = [m for m in vm if m in bm]
    dec = ytd_base(months)
    out["all"] = acc()
    for ds, own in (("village", vm), ("building", bm)):
        idx = [own.index(m) for m in months]
        for r in data[ds]["rows"]:
            s = [r[S][i] for i in idx]
            add(out["all"][r[2]], r, s, deltas(s, dec))
    return out


def packages(data, bounds):
    meta = {k: v for k, v in data.items() if k not in ("hpb", "village", "building")}
    for ds in ("hpb", "village", "building"):
        meta[ds] = {"meta": data[ds]["meta"]}
    pk = {"meta": meta, "region": region_aggs(data)}
    for p in range(len(PBHS)):
        mine = {ds: [r for r in data[ds]["rows"] if r[2] == p] for ds in ("hpb", "village", "building")}
        pk[f"full:{p}"] = mine
        pk[f"sale:{p}"] = {ds: [sale_row(r) for r in rows] for ds, rows in mine.items()}
        pk[f"bounds:{p}"] = {lvl: [f for f in bounds[lvl] if f["p"] == p] for lvl in ("pbh", "dist", "sub")}
    return pk


def encode(pk):
    """[[key, part, cell], ...]; every cell starts with "b" so Sheets never reads base64's leading "+" or "=" as a formula."""
    rows = []
    for key, obj in pk.items():
        b = base64.b64encode(gzip.compress(json.dumps(obj, ensure_ascii=False, separators=(",", ":")).encode("utf-8"), mtime=0)).decode()
        for part, i in enumerate(range(0, len(b), CELL)):
            rows.append([key, part, "b" + b[i:i + CELL]])
    return rows


def post(secret, action, **fields):
    payload = json.dumps({"action": action, "secret": secret, **fields}, ensure_ascii=False).encode("utf-8")
    # A browser User-Agent is load-bearing: Google answers urllib's default agent's redirect with a 404 page.
    req = urllib.request.Request(SYNC_URL, data=payload, method="POST", headers={
        "Content-Type": "text/plain;charset=utf-8",
        "User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36"})
    try:
        with urllib.request.urlopen(req, timeout=180) as res:
            body = res.read().decode("utf-8")
    except urllib.error.HTTPError as e:
        raise SystemExit(f"{action} failed: HTTP {e.code}\n{e.read().decode('utf-8', 'replace')[:300]}")
    except urllib.error.URLError as e:
        raise SystemExit(f"{action} failed: {e.reason}")
    try:
        result = json.loads(body)
    except json.JSONDecodeError:
        raise SystemExit(f"{action} failed: the reply wasn't JSON. Redeploy the web app with \"Who has access: Anyone\".\n{body[:300]}")
    if not result.get("ok"):
        raise SystemExit(f"{action} failed: {result.get('error')}")
    return result


def read_secret():
    if not SECRET_FILE.exists():
        SECRET_FILE.parent.mkdir(exist_ok=True)
        SECRET_FILE.write_text(secrets.token_urlsafe(32), encoding="utf-8")
        raise SystemExit(
            f"Created {SECRET_FILE}.\nOpen it, copy its text into the Apps Script project's Script Properties as SYNC_SECRET, "
            "then run this again.")
    return SECRET_FILE.read_text(encoding="utf-8").strip()


def main():
    args = sys.argv[1:]
    if args[:1] == ["--page"]:
        if SYNC_URL.startswith("REPLACE_WITH") or not SYNC_URL.startswith("https://script.google.com/macros/s/"):
            print("Note: SYNC_URL not set yet, the page will not reach the backend.")
        # one source of truth: the page's SYNC_URL and its CSP connect-src both come from here
        (REPO / "index.html").write_text(render_page().replace("REPLACE_WITH_WEB_APP_URL", SYNC_URL).replace("REPLACE_WITH_CLIENT_ID", CLIENT_ID), encoding="utf-8")
        print(f"Wrote {REPO / 'index.html'} (no data)")
        return
    secret = None if args else read_secret()
    if not args and SYNC_URL.startswith("REPLACE_WITH"):
        raise SystemExit("Set SYNC_URL at the top of this file to the Apps Script web app URL first.")

    data, bounds = build_data()
    rows = encode(packages(data, bounds))
    size = sum(len(r[2]) for r in rows)
    print(f"{len(rows)} cells, {size / 1e6:.2f} MB compressed")

    if args[:1] == ["--dry-run"]:
        out = Path(args[1])
        out.mkdir(parents=True, exist_ok=True)
        (out / "rows.json").write_text(json.dumps(rows), encoding="utf-8")
        (out / "meta.json").write_text(json.dumps({"builtAt": data["builtAt"], "pbhShort": [k for k, _ in PBHS]}, ensure_ascii=False), encoding="utf-8")
        print(f"Dry run: wrote {out / 'rows.json'}")
        return

    post(secret, "pushBegin")
    batch, n = [], 0
    for r in rows + [None]:
        if r is None or (batch and sum(len(x[2]) for x in batch) + len(r[2]) > POST_BYTES):
            post(secret, "pushRows", rows=batch)
            n += len(batch)
            print(f"\r  uploaded {n}/{len(rows)} cells", end="", flush=True)
            batch = []
        if r is not None:
            batch.append(r)
    print()
    parts = {}
    for key, _, _ in rows:
        parts[key] = parts.get(key, 0) + 1
    post(secret, "pushCommit", parts=parts, meta={"builtAt": data["builtAt"], "pbhShort": [k for k, _ in PBHS]})
    print("Done. Everyone sees the new data the next time they open the page.")


if __name__ == "__main__":
    main()
