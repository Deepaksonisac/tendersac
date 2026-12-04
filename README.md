# SAC INDIA – AI-Powered Tender Management & Bidding ERP

**Secure Automation Consultants (SAC India), Jaipur, Rajasthan** — reference: sacindia.co.in
Dedicated government / GeM tender-only ERP. Not a general ERP.

Current live version: completely light-green theme (pale-green sidebar, leaf-green #25964a accents), all 18 tabs together in a sticky left sidebar, simple flow: PDF Upload → AI Auto-fill → Automatic Rules Decision → Tender Summary & PDF Download, all connected to one centralised database. Currency INR (₹), dates DD-MM-YYYY, timezone Asia/Kolkata (IST).

## What is in this ZIP
The actual source code of the running application delivered in Muse — not a mockup.

| Path | Contents |
|---|---|
| `client/src/App.tsx` | React frontend — all 18 modules, upload/extraction review, decision engine UI, summary actions |
| `client/src/` | `api.ts`, `theme.css` (light-green theme), `main.tsx`, `globals.d.ts` |
| `client/` | `index.html`, `build.mjs`, `tsconfig.json` |
| `server/src/schema.ts` | Drizzle schema: tenders, BOQ, costings, bids, EMD/PBG, orders, expenses, payments, documents, company profile, business rules, users, audit logs |
| `server/src/actions.ts` | All backend actions: PDF.js extraction, eligibility, 18-criteria rules engine, costing/profit, bid workflow, summary generation + Summary PDF (pdf-lib), reports, AI assistant from stored data |
| `drizzle/` | Migrations 0001–0004 + `meta/_journal.json` (0004 adds `tenders.summary`) |
| `muse-original/` | Pristine untouched copy of the live-app source |
| `docs/` | Deployment, Database, API, User Manual, Admin Manual, Testing Report |
| `package.json` / `bun.lock` | React 19, TypeScript, Drizzle/SQLite, pdfjs-dist, pdf-lib, Recharts, Zod, Tailwind 4 |

Not included: `node_modules/` (reinstall), live `app.db` (created by migrations; your live tender data stays in Muse), credentials (`.env.example` placeholders only).

## 18 tabs (left sidebar)
Dashboard, All Tenders, Decision & Rules, Eligibility, Documents, BOQ, Costing, Bids, EMD & PBG, Calendar, Results, Orders, Expenses, Finance & Profit, Reports, AI Assistant, Users, Settings & Rules.

## Key rules honoured in code
- Extraction never invents: missing fields = "Not Found" / "not stated in the document", with page + confidence where available; every field editable; REVIEW & SAVE required.
- Re-uploading an already-saved Bid Number returns "already saved" and opens that tender — no duplicate, no generic save error.
- Business Rules & Decision Engine: Super-Admin editable. Example defaults only: min value ₹1 Crore, min margin 15% / target 20% / preferred 25%, min net profit ₹15 Lakh. Below-minimum = Not Recommended, never auto-reject; override recorded with user, date/time, original recommendation and reason.
- Profit: Estimated / Quoted / Awarded / Actual Realized kept separate; GST is not revenue; recoverable ITC not double-counted.
- GeM: manual download + upload only. No GeM API, no GeM password storage, no automatic GeM submission claim.
- Every tender: auto summary (editable, saved) + Download Summary PDF at any time + original tender PDF saved and downloadable.

## Live data note (not in ZIP)
Production DB in Muse holds 1 tender: GEM/2026/B/8336600 (Iyava Gram Panchayat, CCTV, EMD ₹28,800, ePBG 5% / 6 months, deadline 16-12-2026, 3 BOQ items, summary generated). The ZIP intentionally contains no database file, so no business data is copied into this export.

## Run it
### Option A — in Muse (delivered route)
Open the SAC INDIA app in Muse; it runs as-is with its managed database.

### Option B — run source locally (developers)
Requires Bun 1.3+ (or adapt to Node 20+).
```powershell
# Windows PowerShell
Expand-Archive .\sac-india-erp-complete-zip.zip -DestinationPath .\sac
cd .\sac\SAC_INDIA_TENDER_ERP
bun install
bun run build
bun x tsc --noEmit -p client/tsconfig.json
bun x tsc --noEmit -p server/tsconfig.json
```
```bash
# macOS / Linux
unzip sac-india-erp-complete-zip.zip
cd SAC_INDIA_TENDER_ERP
bun install
bun run build
```
> Portability note: client + server are written for the Muse TypeScript-space runtime (`@hatch/space-sdk`, server actions in `server/src/actions.ts`). A standalone self-host needs a small host shim serving `client/dist/index.html` and dispatching server actions against a SQLite database created from `drizzle/`. See `docs/DEPLOYMENT.md`.

## Honest limits (also stated in-app)
- Scanned-image PDFs with no text layer cannot be read in-browser; use the paste-text path.
- Email reminders are a saved preference only — no email service is connected.
- PDF report export is via the browser printable view; CSV/Excel downloads are built in.
