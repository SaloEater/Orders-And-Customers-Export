"""Whatnot orders -> customers spreadsheet.

  python export.py probe            # who am I + first pages + any label text
  python export.py sync             # pull new orders/shipments into customers.xlsx
  python export.py export           # recompute Customers sheet, stamp last_export_at
  python export.py run              # sync + export (what the monthly job calls)
  options: --workbook PATH  --full (ignore last_sync_at)  --dump-docs (save PDF text)

Storage is the workbook itself (sheets Customers / Orders / Shipments / Usernames / Meta).
Token: WHATNOT_API_KEY in .env.local (or the environment).
"""
from __future__ import annotations
import argparse, asyncio, io, json, os, re, shutil, sys, time
from datetime import datetime, timedelta, timezone
from decimal import Decimal
from pathlib import Path

import httpx
import pdfplumber
from dotenv import load_dotenv
from openpyxl import Workbook, load_workbook

BASE = "https://api.whatnot.com/seller-api/rest/v2"
OVERLAP = timedelta(days=3)          # re-scan this much before last_sync_at
SKIP_STATUSES = {"cancelled", "failed"}

CUSTOMER_COLS = ["buyer_id", "username", "display_name", "full_name", "email", "phone",
                 "address", "city", "state", "zip", "country", "orders_count", "total_spent",
                 "highest_purchase", "first_order_at", "last_order_at", "address_source_shipment_id"]
ORDER_COLS = ["order_id", "buyer_id", "username", "created_at", "status", "transaction_type",
              "total", "currency", "show_id", "fetched_at"]
SHIPMENT_COLS = ["shipment_id", "recipient_id", "status", "created_at", "has_documents", "fetched_at"]
USERNAME_COLS = ["buyer_id", "current_username", "chain"]   # chain = oldest -> newest, " -> " separated
DEACTIVATED_RE = re.compile(r"^\.DEACTIVATED\.", re.I)


# ----------------------------------------------------------------------------- API
class Api:
    def __init__(self, token: str):
        self.c = httpx.Client(timeout=30, headers={"Authorization": f"Bearer {token}"})

    def get(self, path: str, **params):
        params = {k: v for k, v in params.items() if v is not None}
        for attempt in range(8):
            r = self.c.get(BASE + path, params=params)
            if r.status_code == 429 or r.status_code >= 500:
                wait = float(r.headers.get("Retry-After", 2 ** attempt))
                log(f"  {r.status_code} on {path}, waiting {wait:.0f}s"); time.sleep(wait); continue
            r.raise_for_status()
            if r.headers.get("RateLimit-Remaining", "9").isdigit() and int(r.headers["RateLimit-Remaining"]) <= 2:
                time.sleep(0.5)
            return r.json()
        raise RuntimeError(f"gave up on {path}")

    def pages(self, path: str, stop_before: datetime | None):
        """Yield items newest-first; stop once an item is older than stop_before."""
        cursor, page, total = None, 0, 0
        while True:
            j = self.get(path, limit=50, cursor=cursor)
            page += 1; total += len(j["data"])
            oldest = j["data"][-1].get("created_at", "?")[:10] if j["data"] else "-"
            log(f"  {path} page {page}: {len(j['data'])} items (total {total}), oldest on page {oldest}, "
                f"more={'yes' if j.get('next_cursor') else 'no'}")
            for item in j["data"]:
                if stop_before and item.get("created_at") and parse_ts(item["created_at"]) < stop_before:
                    log(f"  {path}: reached {item['created_at'][:10]} < cutoff, stopping")
                    return
                yield item
            cursor = j.get("next_cursor")
            if not cursor:
                return


def log(msg: str):
    print(f"[{datetime.now():%H:%M:%S}] {msg}", flush=True)

class AsyncApi:
    """Same contract as Api.get, but awaitable; concurrency is capped by the caller."""
    def __init__(self, token: str):
        self.c = httpx.AsyncClient(timeout=60, headers={"Authorization": f"Bearer {token}"})
        self.plain = httpx.AsyncClient(timeout=60, follow_redirects=True)

    async def get(self, path: str, **params):
        for attempt in range(8):
            r = await self.c.get(BASE + path, params=params)
            if r.status_code == 429 or r.status_code >= 500:
                await asyncio.sleep(float(r.headers.get("Retry-After", 2 ** attempt))); continue
            r.raise_for_status(); return r.json()
        raise RuntimeError(f"gave up on {path}")

    async def download(self, url: str) -> bytes | None:
        for attempt in range(4):
            try:
                r = await self.plain.get(url)
                if r.status_code == 200: return r.content
                if r.status_code in (403, 404): return None      # presigned link expired
            except httpx.HTTPError:
                pass
            await asyncio.sleep(2 ** attempt)
        return None


def parse_ts(s: str) -> datetime:
    return datetime.strptime(s, "%Y-%m-%dT%H:%M:%S.%fZ").replace(tzinfo=timezone.utc)

def now_iso() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%S.000Z")


# ----------------------------------------------------------------------------- workbook
class Store:
    """The xlsx is the database. Each sheet = header row + dict rows keyed by first column."""
    def __init__(self, path: Path):
        self.path = path
        if path.exists():
            self.wb = load_workbook(path)
        else:
            self.wb = Workbook(); self.wb.remove(self.wb.active)
        self.customers = self._sheet("Customers", CUSTOMER_COLS)
        self.orders = self._sheet("Orders", ORDER_COLS)
        self.shipments = self._sheet("Shipments", SHIPMENT_COLS)
        self.usernames = self._sheet("Usernames", USERNAME_COLS)
        self.meta = self._sheet("Meta", ["key", "value"])

    def note_username(self, buyer_id: str, username: str | None, *, current: bool):
        """Append a username to the buyer's chain. Slip usernames are older than the API's
        current one, so they're inserted before it; deactivated placeholders are not recorded."""
        if not username or DEACTIVATED_RE.match(username): return
        row = self.usernames.setdefault(str(buyer_id), {"buyer_id": str(buyer_id), "current_username": None, "chain": None})
        chain = [x for x in (row["chain"] or "").split(" -> ") if x]
        if username not in chain:
            if current or not chain: chain.append(username)
            else: chain.insert(max(0, len(chain) - 1) if row["current_username"] in chain else len(chain), username)
        if current: row["current_username"] = username
        row["chain"] = " -> ".join(chain)

    def _sheet(self, name, cols) -> dict[str, dict]:
        if name not in self.wb.sheetnames:
            ws = self.wb.create_sheet(name); ws.append(cols)
        ws = self.wb[name]
        header = [c.value for c in ws[1]]
        rows = {}
        for r in ws.iter_rows(min_row=2, values_only=True):
            if r[0] is None: continue
            d = dict(zip(header, r))
            for c in cols: d.setdefault(c, None)
            rows[str(r[0])] = d
        return rows

    def get_meta(self, k): return (self.meta.get(k) or {}).get("value")
    def set_meta(self, k, v): self.meta[k] = {"key": k, "value": v}

    def save(self, backup: bool = True):
        if backup and self.path.exists():
            bdir = self.path.parent / "backups"; bdir.mkdir(exist_ok=True)
            shutil.copy(self.path, bdir / f"{self.path.stem}-{datetime.now():%Y-%m-%d_%H%M%S}.xlsx")
        for name, cols, rows, sort in [
            ("Customers", CUSTOMER_COLS, self.customers, lambda d: -(d["total_spent"] or 0)),
            ("Orders", ORDER_COLS, self.orders, lambda d: d["created_at"] or ""),
            ("Shipments", SHIPMENT_COLS, self.shipments, lambda d: d["created_at"] or ""),
            ("Usernames", USERNAME_COLS, self.usernames, lambda d: d["buyer_id"]),
            ("Meta", ["key", "value"], self.meta, lambda d: d["key"]),
        ]:
            ws = self.wb[name]; ws.delete_rows(1, ws.max_row); ws.append(cols)
            for d in sorted(rows.values(), key=sort, reverse=name in ("Orders", "Shipments")):
                ws.append([d.get(c) for c in cols])
            ws.freeze_panes = "A2"
            for col in ws.columns:
                width = max((len(str(c.value)) for c in col if c.value is not None), default=8)
                ws.column_dimensions[col[0].column_letter].width = min(max(10, width + 2), 45)
        self.wb.save(self.path)
        log(f"saved {self.path} ({len(self.customers)} customers, {len(self.orders)} orders)")


# ----------------------------------------------------------------------------- packing slip parsing
# Whatnot's bundled document = packing slip page(s) + an image-only label page. On the slip the
# ship-to block sits in the left column between the "To: <username>" line and the "QTY" header,
# with the show title in the right column, so we select words by x/y position, not by text.
ADDR_RE = re.compile(r"^(?P<rest>.+?),\s*(?P<state>[A-Z]{2})\.?\s+(?P<zip>\d{5}(?:-\d{4})?|[A-Z0-9][A-Z0-9 -]{2,9})\.?\s+(?P<country>[A-Z]{2})\.?$")
PHONE_RE = re.compile(r"(\+?1[\s.\-]?)?\(?\d{3}\)?[\s.\-]?\d{3}[\s.\-]\d{4}")
EMAIL_RE = re.compile(r"[\w.+\-]+@[\w\-]+\.[\w.\-]+")

def pdf_text(data: bytes) -> str:
    with pdfplumber.open(io.BytesIO(data)) as pdf:
        return "\n".join((p.extract_text() or "") for p in pdf.pages)

def parse_packing_slip(data: bytes) -> dict | None:
    with pdfplumber.open(io.BytesIO(data)) as pdf:
        for page in pdf.pages:
            if "Packing Slip" not in (page.extract_text() or ""):
                continue
            words = page.extract_words()
            left = [w for w in words if w["x0"] < page.width * 0.48]
            to = next((w for w in left if w["text"] == "To:"), None)
            qty = next((w for w in left if w["text"] == "QTY"), None)
            if not to or not qty:
                continue
            username = next((w["text"] for w in left if abs(w["top"] - to["top"]) < 3 and w["x0"] > to["x1"] and w["text"] != "NEW"), None)
            block = [w for w in left if to["top"] + 5 < w["top"] < qty["top"] - 2]
            lines: list[list] = []
            for w in sorted(block, key=lambda w: (round(w["top"]), w["x0"])):
                if lines and abs(lines[-1][0]["top"] - w["top"]) < 3: lines[-1].append(w)
                else: lines.append([w])
            text_lines = [" ".join(w["text"] for w in sorted(l, key=lambda w: w["x0"])) for l in lines]
            if len(text_lines) < 2:
                continue
            full_name, rest = text_lines[0], " ".join(text_lines[1:])
            out = {"full_name": full_name, "username_on_slip": username, "address": rest,
                   "city": None, "state": None, "zip": None, "country": None, "phone": None, "email": None}
            m = ADDR_RE.match(rest)
            if m:
                street_city = m["rest"]
                if ". " in street_city:                       # "2711 Mocking Bird Ln. Tracy"
                    street, city = street_city.rsplit(". ", 1)
                else:                                          # no separator: last word is the city
                    street, _, city = street_city.rpartition(" ")
                out.update(address=street.strip(" ."), city=city.strip(), state=m["state"], zip=m["zip"], country=m["country"])
            ph = PHONE_RE.search(rest); em = EMAIL_RE.search(rest)
            out["phone"] = ph.group(0) if ph else None; out["email"] = em.group(0) if em else None
            return out
    return None


# ----------------------------------------------------------------------------- commands
def cmd_sync(api: Api, store: Store, full: bool, dump_docs: bool, concurrency: int = 8):
    last = store.get_meta("last_sync_at")
    cutoff = None if (full or not last) else parse_ts(last) - OVERLAP
    started = now_iso()
    log(f"workbook {store.path.resolve()}: {len(store.customers)} customers, {len(store.orders)} orders, "
        f"{len(store.shipments)} shipments; last_sync_at={last or 'never'}, last_export_at={store.get_meta('last_export_at') or 'never'}")
    log(f"sync: fetching orders {'since ' + cutoff.strftime('%Y-%m-%d') + ' (last sync minus 3-day overlap)' if cutoff else 'from the beginning (full)'}; "
        f"50 per page, 10 req/s limit, newest first")

    n = 0
    for o in api.pages("/orders", cutoff):
        b = o.get("buyer") or {}
        store.orders[o["id"]] = {
            "order_id": o["id"], "buyer_id": b.get("id"), "username": b.get("username"),
            "created_at": o["created_at"], "status": o["status"], "transaction_type": o["transaction_type"],
            "total": float(Decimal(o["amounts"]["total"]["amount"])), "currency": o["amounts"]["total"]["currency"],
            "show_id": o["show_id"], "fetched_at": started}
        if b.get("id"):
            c = store.customers.setdefault(b["id"], {k: None for k in CUSTOMER_COLS} | {"buyer_id": b["id"]})
            if not (DEACTIVATED_RE.match(b.get("username") or "") and c.get("username")):
                c["username"] = b.get("username")
            c["display_name"] = b.get("display_name")
            store.note_username(b["id"], b.get("username"), current=True)
        n += 1
    log(f"  {n} orders fetched, {len(store.orders)} in workbook, {len(store.customers)} buyers")
    store.set_meta("last_sync_at", started); store.save()
    log("sync: fetching shipments")

    n = 0
    for s in api.pages("/shipments", cutoff):
        d = s.get("documents") or {}
        store.shipments[s["id"]] = {
            "shipment_id": s["id"], "recipient_id": (s.get("recipient") or {}).get("id"), "status": s["status"],
            "created_at": s["created_at"], "has_documents": bool(d.get("bundled_url") or d.get("label_url")),
            "fetched_at": started}
        n += 1
    log(f"  {n} shipments fetched, {sum(1 for x in store.shipments.values() if x['has_documents'])} with documents")
    store.save()
    log("sync: filling addresses from shipment documents")
    fill_addresses(api, store, dump_docs, concurrency)


def fill_addresses(api: Api, store: Store, dump_docs: bool, concurrency: int = 8):
    """Download + parse one packing slip per buyer that still needs one. Runs `concurrency`
    buyers at a time, saves the workbook every 500 buyers, and records the shipment it
    checked in address_source_shipment_id even on failure so a restart never redoes work."""
    by_buyer: dict[str, list[dict]] = {}
    for s in store.shipments.values():
        if s["has_documents"] and s["recipient_id"]:
            by_buyer.setdefault(str(s["recipient_id"]), []).append(s)
    todo = []
    for bid, c in store.customers.items():
        ships = sorted(by_buyer.get(bid, []), key=lambda s: s["created_at"] or "", reverse=True)
        if ships and str(c.get("address_source_shipment_id")) != str(ships[0]["shipment_id"]):
            todo.append((bid, c, ships[:3]))
    total = len(todo)
    log(f"  buyers with documents: {len(by_buyer)}; already done: {len(by_buyer) - total}; to process now: {total}")
    if not total: return
    dump_dir = store.path.parent / "doc_dumps"
    if dump_docs: dump_dir.mkdir(exist_ok=True)
    asyncio.run(_fill_async(api, store, todo, dump_dir if dump_docs else None, concurrency))


async def _fill_async(api: Api, store: Store, todo: list, dump_dir: Path | None, concurrency: int):
    aapi = AsyncApi(api.c.headers["Authorization"].split(" ", 1)[1])
    sem = asyncio.Semaphore(concurrency)
    stats = {"done": 0, "ok": 0, "nodoc": 0, "noparse": 0, "renamed": 0, "start": time.time(), "last_log": 0.0, "last_save": 0}
    total = len(todo)

    def progress(force=False):
        now = time.time()
        if not force and now - stats["last_log"] < 15: return
        stats["last_log"] = now
        rate = stats["done"] / max(now - stats["start"], 1)
        eta = (total - stats["done"]) / rate / 60 if rate else 0
        log(f"  addresses {stats['done']}/{total} ({stats['ok']} ok, {stats['noparse']} unparsed, {stats['nodoc']} no doc, "
            f"{stats['renamed']} renamed) {rate*60:.0f}/min, ~{eta:.0f} min left")

    async def one(bid: str, c: dict, ships: list):
        async with sem:
            checked = ships[0]["shipment_id"]
            for s in ships:
                detail = await aapi.get(f"/shipments/{s['shipment_id']}")
                url = (detail.get("documents") or {}).get("bundled_url")
                if not url: continue
                data = await aapi.download(url)
                if not data: continue
                if dump_dir:
                    (dump_dir / f"{s['shipment_id']}.pdf").write_bytes(data)
                parsed = await asyncio.to_thread(parse_packing_slip, data)
                if not parsed:
                    stats["noparse"] += 1; continue
                slip_user = parsed.get("username_on_slip")
                if slip_user and slip_user != c.get("username"):
                    stats["renamed"] += 1
                    store.note_username(bid, slip_user, current=False)
                    if not c.get("username") or DEACTIVATED_RE.match(c["username"]):
                        c["username"] = slip_user
                for k in ("full_name", "address", "city", "state", "zip", "country", "phone", "email"):
                    if parsed.get(k): c[k] = parsed[k]
                c["address_source_shipment_id"] = s["shipment_id"]
                stats["ok"] += 1
                return
            else:
                stats["nodoc"] += 1
            c["address_source_shipment_id"] = checked      # nothing usable; don't retry until a newer shipment

    async def runner(item):
        try:
            await one(*item)
        except Exception as e:                      # one bad buyer must not kill the batch
            log(f"  buyer {item[1].get('username')}: {type(e).__name__}: {e}")
            stats["noparse"] += 1
        stats["done"] += 1
        progress()
        if stats["done"] - stats["last_save"] >= 500:
            stats["last_save"] = stats["done"]
            await asyncio.to_thread(store.save, False)

    try:
        await asyncio.gather(*(runner(t) for t in todo))
    finally:
        progress(force=True)
        await aapi.c.aclose(); await aapi.plain.aclose()
    log(f"  addresses filled/updated: {stats['ok']}; buyers still without address: "
        f"{sum(1 for c in store.customers.values() if not c.get('address'))}")


def cmd_export(store: Store):
    agg: dict[str, dict] = {}
    for o in store.orders.values():
        if not o["buyer_id"] or o["status"] in SKIP_STATUSES: continue
        a = agg.setdefault(str(o["buyer_id"]), {"n": 0, "sum": Decimal(0), "max": Decimal(0), "first": None, "last": None})
        t = Decimal(str(o["total"] or 0))
        a["n"] += 1; a["sum"] += t; a["max"] = max(a["max"], t)
        a["first"] = min(filter(None, [a["first"], o["created_at"]])); a["last"] = max(filter(None, [a["last"], o["created_at"]]))
    for bid, c in store.customers.items():
        a = agg.get(bid)
        c["orders_count"] = a["n"] if a else 0
        c["total_spent"] = float(a["sum"]) if a else 0.0
        c["highest_purchase"] = float(a["max"]) if a else 0.0
        c["first_order_at"] = a["first"] if a else None
        c["last_order_at"] = a["last"] if a else None
    store.set_meta("last_export_at", now_iso())
    log(f"export: {len(store.customers)} customers, {len(agg)} with paid orders, "
        f"{sum(1 for c in store.customers.values() if c.get('address'))} with address")


def cmd_probe(api: Api, store: Store):
    """Write everything the API shows us into probe_out/ so the parser can be tuned offline."""
    out = store.path.parent / "probe_out"; out.mkdir(exist_ok=True)
    def dump(name, obj): (out / name).write_text(json.dumps(obj, indent=1)); log(f"  wrote {out / name}")

    me = api.get("/users/me"); dump("users_me.json", me)
    log(f"seller: {me['username']} ({me['display_name']}), currency {me['seller_currency']}")

    orders = api.get("/orders", limit=50); dump("orders_page1.json", orders)
    rows = orders["data"]
    from collections import Counter
    log(f"orders page 1: {len(rows)} rows, more={'yes' if orders.get('next_cursor') else 'no'}; "
        f"status {dict(Counter(o['status'] for o in rows))}; buyer present on {sum(1 for o in rows if o.get('buyer'))}")
    for o in rows[:5]:
        log(f"  order {o['id']} {o['created_at'][:10]} {o['status']:<19} {o['amounts']['total']['amount']:>8} {(o['buyer'] or {}).get('username')}")
    if rows:
        dump("order_items_sample.json", api.get(f"/orders/{rows[0]['id']}/items"))

    sh = api.get("/shipments", limit=50); dump("shipments_page1.json", sh)
    srows = sh["data"]
    with_docs = [x for x in srows if (x.get("documents") or {}).get("bundled_url") or (x.get("documents") or {}).get("label_url")]
    log(f"shipments page 1: {len(srows)} rows; status {dict(Counter(x['status'] for x in srows))}; with documents: {len(with_docs)}")
    if srows:
        dump("shipment_items_sample.json", api.get(f"/shipments/{srows[0]['id']}/items"))

    summary = []
    for x in with_docs[:5]:
        for kind in ("label_url", "bundled_url"):
            url = (x.get("documents") or {}).get(kind)
            if not url: continue
            r = httpx.get(url, timeout=60, follow_redirects=True)
            if r.status_code != 200:
                log(f"  shipment {x['id']} {kind}: HTTP {r.status_code}"); continue
            (out / f"{x['id']}_{kind}.pdf").write_bytes(r.content)
            text = pdf_text(r.content)
            (out / f"{x['id']}_{kind}.txt").write_text(text)
            parsed = parse_packing_slip(r.content) if kind == "bundled_url" else None
            summary.append({"shipment_id": x["id"], "kind": kind, "bytes": len(r.content),
                            "text_chars": len(text), "recipient": x.get("recipient"), "parsed": parsed})
            log(f"  shipment {x['id']} {kind}: {len(r.content)} bytes, {len(text)} chars text -> "
                f"{'parsed ' + str(parsed) if parsed else 'NO PARSE (' + ('image-only PDF' if not text.strip() else 'ship-to block not found') + ')'}")
    dump("documents_summary.json", summary)
    (out / "README.txt").write_text(
        "Files written by `export.py probe`:\n"
        "  users_me.json / orders_page1.json / shipments_page1.json  raw API pages\n"
        "  order_items_sample.json / shipment_items_sample.json      line items of the first rows\n"
        "  <shipment>_<kind>.pdf / .txt                              downloaded documents and their text layer\n"
        "  documents_summary.json                                    what parse_packing_slip extracted from each\n")
    log(f"probe done -> {out.resolve()}; workbook meta: { {k: v['value'] for k, v in store.meta.items()} }")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("command", choices=["probe", "sync", "export", "run"])
    ap.add_argument("--workbook", default="customers.xlsx")
    ap.add_argument("--full", action="store_true", help="ignore last_sync_at and refetch everything")
    ap.add_argument("--dump-docs", action="store_true", help="save downloaded PDFs to doc_dumps/")
    ap.add_argument("--concurrency", type=int, default=8, help="parallel buyers in the address phase (API limit is 10 req/s)")
    args = ap.parse_args()

    load_dotenv(Path(__file__).parent / ".env.local")
    token = os.environ.get("WHATNOT_API_KEY")
    if not token: sys.exit("WHATNOT_API_KEY is not set (.env.local)")
    api = Api(token); store = Store(Path(args.workbook))

    if args.command == "probe": cmd_probe(api, store); return
    try:
        if args.command in ("sync", "run"): cmd_sync(api, store, args.full, args.dump_docs, args.concurrency)
        if args.command in ("export", "run"): cmd_export(store)
    except KeyboardInterrupt:
        log("interrupted: saving progress so the next run continues from here")
    store.save()

if __name__ == "__main__":
    main()
