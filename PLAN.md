# Orders & Customers Export — API research and plan (2026-11-03)

## Goal
Export a spreadsheet of customers: name, email, phone, address, total $ spent,
highest single purchase. Track the last-exported date so later runs only pull new orders.

## Whatnot Seller API (REST v2) — what exists
- Base URL: `https://api.whatnot.com/seller-api/rest/v2`
- Auth: `Authorization: Bearer wn_pat_tk_...` — Personal Access Token created by the
  account owner in the developer dashboard ("Personal access tokens" tab). Pick scopes
  at creation; token shown once; expiry 7/30/60/90 days, custom, or none.
- Scopes needed: `read:orders`, `read:customers` (buyer field is null without it),
  optionally `read:shipments`.
- Rate limit: 10 req/s per seller. 429 + `Retry-After`. Honour `RateLimit-Remaining`.
- `GET /orders?limit=50&cursor=...&reverse=true` — cursor pagination, max 50/page,
  newest first by default. **No date filter.** Response: `{data: [Order], next_cursor}`.
- `GET /orders/{id}/items` — line items (title, sku, quantity, unit_price).
- `GET /shipments` — recipient (UserSummary), tracking, label/packing-slip PDF URLs.
- Webhooks `orders.created` / `orders.updated` (dashboard-configured, Standard Webhooks
  HMAC) — needs a public HTTPS endpoint; not required for a pull-based exporter.
- Reports: `POST /reports` `seller_financial_report` (async CSV) has `buyer_name`
  (username), `buyer_state`, `buyer_country`, `buyer_paid` per transaction.

### Order object (REST v2)
```
id, url, status (pending|pending_fulfillment|completed|cancelled|failed),
show_id, transaction_type (buy_it_now|auction|giveaway|other),
buyer {id, username, display_name},          # requires read:customers
amounts {subtotal, shipping, tax, applied_discount, total}  # Money {amount:"49.77", currency:"USD"}
created_at, updated_at, cancelled_at          # "YYYY-MM-DDTHH:MM:SS.sssZ"
```

## Field availability — the hard truth
| Requested field | REST v2 | Legacy GraphQL (`/seller-api/graphql`) | Financial report CSV |
|---|---|---|---|
| Name | username + display_name | `customer.username/displayName`, `shippingAddress.fullName` | `buyer_name` (username) |
| Email | **not exposed anywhere** | **not exposed** (User type has no email) | no |
| Phone | no | `shippingAddress.phoneNumber` (read:customer) | no |
| Address | only inside label/packing-slip PDF (`documents.bundled_url`) | `shippingAddress {line1,line2,city,state,postalCode,countryCode}` | state + country only |
| Total spent / max purchase | derive from `amounts.total` | derive from `total` | derive from `buyer_paid` |

- The `read:customers` scope *description* says "address, email, and phone number", but
  no REST v2 schema carries those fields. Email is not in either API.
- Legacy GraphQL has `orders(filter: {createdAt: ...})` (real date filter) and the full
  `shippingAddress`, but Whatnot says it is legacy and "not accepting new applicants".
  Unknown whether a `wn_pat_tk_` token works there — must be probed live.

## Contact data via shipment documents (decision 2026-11-03)
Phone/address come from parsing the shipment's label / packing slip PDF:
- `GET /shipments` (scope `read:shipments` + `read:customers`) → `documents.label_url`
  (hosted by label provider, validity set by them) and `documents.bundled_url`
  (label + packing slip, presigned, valid 1 hour — re-fetch the shipment for a new link).
- Join: `GET /shipments/{id}/items` → `order_id`; or `GET /orders/{id}/items` → `shipment_id`.
  One shipment may bundle several orders of the same buyer.
- Only shipments that reached `label_generated` or later have documents. Pickup orders,
  cancelled-before-label shipments and labels bought outside Whatnot have none.
- Parsing: try text extraction first (pypdf / pdfplumber). If labels are rasterised
  images, fall back to OCR (tesseract). The ship-to block gives name, line1/2, city,
  state, ZIP, and usually a phone. **Email is almost never printed on a label or packing
  slip** — treat it as best-effort and expect blanks.
- Cache: the parsed address lives on the buyer's **Customers** row; only download a
  document for buyers with no address yet, or when a newer shipment exists.
  Downloads count against the 10 req/s limit only for the API call, not the PDF fetch.

## Proposed design (Python 3.12 CLI, this repo)
Storage is one Excel workbook `customers.xlsx` (openpyxl), no database. It is both the
persistent state and the deliverable; each run reads it, updates it, writes it back
(keeping a dated backup copy `backups/customers-YYYY-MM-DD.xlsx` before overwriting).

Sheets:
- **Customers** — one row per buyer id (the sheet the owner actually uses):
  `buyer_id | username | display_name | full_name | email | phone | address | city |
  state | zip | country | orders_count | total_spent | highest_purchase |
  first_order_at | last_order_at | address_source_shipment_id`
  `address` = street line1 + line2 (everything that is not city/state/zip/country).
  `email` stays blank unless a document ever contains one.
- **Orders** — one row per order, the ledger that makes totals lifetime:
  `order_id | buyer_id | created_at | status | transaction_type | total | currency |
  show_id | shipment_id | fetched_at`. Upsert by order_id; cancelled/failed stay in the
  sheet but are excluded from totals.
- **Meta** — key/value: `last_sync_at`, `last_export_at`, `orders_cursor_hint`.

Commands:
1. `export.py probe` — `GET /users/me`, one page of `/orders`, one page of `/shipments`,
   downloads 2–3 label and bundled PDFs and dumps the extracted text so we see the exact
   layout (and whether text extraction works or OCR is needed) before writing the parser.
2. `export.py sync` — walks `/orders` and `/shipments` newest-first, stops when
   `created_at` < `last_sync_at` minus a safety overlap (3 days, to catch late
   cancellations / newly generated labels); upserts rows in **Orders**. `giveaway` orders
   have total 0 and don't affect highest purchase. Then, for buyers with an empty address
   (or a newer shipment than `address_source_shipment_id`), downloads the shipment
   document, parses the ship-to block into full_name / phone / address / city / state /
   zip / country, and fills the **Customers** row.
3. `export.py export` — recomputes the aggregate columns of **Customers** from **Orders**
   (orders_count, total_spent, highest_purchase, first/last order), sorts by total_spent
   desc, writes the workbook, sets `last_export_at`. Normally `sync` + `export` run
   together as `export.py run`.
4. Scheduling: manual first. Monthly automation is a one-line `launchd`/cron entry calling
   `export.py run`; pull-based, no server needed.

## Open questions for the owner
- Do you already have Seller API access / a personal access token? Which scopes?
- Accept that email will be blank unless Whatnot adds it to the API?

## Status 2026-11-03
- `export.py` built and run against the key in `.env.local` (seller `saloeater`, a test
  account: 80 orders, 77 cancelled, 2 buyers, 10 shipments, none with documents).
  Orders/aggregation/incremental sync verified; workbook `customers.xlsx` produced.
- Label parsing (`parse_ship_to`) is written against a generic USPS layout and tested only
  on synthetic text. First run on the real seller account should use `--dump-docs` to
  inspect `doc_dumps/*.txt` and tune the heuristics.
- API gotchas learned: omit `cursor` on the first page (empty string → 422); every order
  carried `buyer` with this token; `/shipments` returns all document URLs null for
  shipments that never had a Whatnot label.
