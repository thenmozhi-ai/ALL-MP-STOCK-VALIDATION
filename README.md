# Stock Validation Console

A small full-stack app for reconciling Graas "Expected Stock" reports against
live marketplace inventory across Lazada, Shopee, Shopify, and TikTok, plus
an optional warehouse (MP + DTC) cross-check — all from separate, clearly
labeled upload fields instead of one generic "drop your files" box.

```
stock-validation-app/
├── streamlit_app.py    Streamlit UI — deploy this straight from GitHub, no server to host
├── validation.py        Shared reconciliation logic, used by both the Streamlit app and the API
├── requirements.txt      Root-level deps, used by Streamlit Cloud
├── backend/              FastAPI service (alternative to Streamlit — if you want a plain HTML frontend)
│   ├── app.py
│   ├── validation.py     (copy of the root one, kept alongside the API)
│   └── requirements.txt
├── frontend/             Static HTML/CSS/JS UI that talks to backend/app.py
│   ├── index.html
│   ├── style.css
│   └── script.js
└── README.md
```

There are two ways to run this — pick whichever fits:
- **Streamlit** (`streamlit_app.py`): single file, one process, deploys directly
  from a GitHub repo on Streamlit Community Cloud. No separate frontend/backend.
- **FastAPI + static HTML** (`backend/` + `frontend/`): a real API plus a
  hand-built UI, useful if you want to embed the upload flow in a bigger site
  or call the API from something other than a browser.

Both use the exact same `validation.py` logic underneath.

## What it does

For each marketplace you upload a **StockValidation CSV** (Expected Stock)
and, optionally, that marketplace's **live stock export**:

| Marketplace | StockValidation | Live stock file |
|---|---|---|
| Lazada | `Graas_Report-_stockValidation-lazada-*.csv` | `pricestock*.xlsx` |
| Shopee | `Graas_Report-_stockValidation-shopee-*.csv` | `mass_update_sales_info*.xlsx` |
| Shopify | `Graas_Report-_stockValidation-shopify-*.csv` | `inventory_export*.csv` |
| TikTok | `Graas_Report-_stockValidation-tiktok-*.csv` | `Tiktoksellercenter_batchedit*.xlsx` |

If a marketplace's StockValidation file is present but its live file isn't,
that marketplace still appears in the report with a "no live file uploaded"
note instead of being skipped.

Optionally, upload the **MP** and **DTC Inventory Report** `.xlsx` files
(pivot-style warehouse exports keyed by Product ID / JDE code) for a combined
warehouse-stock overview tab.

The backend returns a JSON summary (rendered as cards in the UI) plus a
downloadable, color-coded `.xlsx` workbook with a Summary dashboard,
per-marketplace StockVal + Mismatches tabs, and a Warehouse tab.

## Running it locally

### Streamlit (recommended if you just want the UI running fast)

```bash
python3 -m venv venv && source venv/bin/activate
pip install -r requirements.txt
streamlit run streamlit_app.py
```

Opens at `http://localhost:8501`. Upload fields are grouped the same way as
the HTML version, one lane per marketplace plus an optional warehouse lane.

### FastAPI + static HTML (alternative)

#### Backend

```bash
cd backend
python3 -m venv venv && source venv/bin/activate
pip install -r requirements.txt
uvicorn app:app --reload --port 8000
```

The API is now at `http://localhost:8000`. Health check: `GET /api/health`.

#### Frontend

The frontend is plain static files — no build step needed. Serve it with
anything, e.g.:

```bash
cd frontend
python3 -m http.server 5500
```

Open `http://localhost:5500`. By default it talks to the backend at
`http://localhost:8000`. To point it at a different backend URL (e.g. once
deployed), set it before `script.js` loads:

```html
<script>window.STOCK_VALIDATION_API_BASE = "https://your-api.example.com";</script>
<script src="script.js"></script>
```

## Pushing this to GitHub

This folder isn't connected to a remote yet. From inside `stock-validation-app/`:

```bash
git init
git add .
git commit -m "Stock validation console: FastAPI backend + upload UI"
git branch -M main
git remote add origin https://github.com/<your-username>/<your-repo>.git
git push -u origin main
```

(Replace the remote URL with a repo you've created on GitHub — Claude
doesn't have your GitHub credentials, so this last step has to run on your
machine.)

## Deploying

### Streamlit Community Cloud (fastest path)

1. Push this repo to GitHub (see above).
2. Go to [share.streamlit.io](https://share.streamlit.io), sign in, click
   **New app**.
3. Pick your repo/branch, set **Main file path** to `streamlit_app.py`, and
   deploy. Streamlit Cloud installs from the root `requirements.txt`
   automatically — nothing else to configure.

### FastAPI + static HTML

- **Backend**: any host that runs a Python ASGI app (Render, Fly.io, Railway,
  a plain VM with `uvicorn`/`gunicorn`). Generated reports are written to
  `backend/generated_reports/` — wipe or rotate that directory periodically
  in production, since it isn't done automatically.
- **Frontend**: any static host (GitHub Pages, Netlify, Vercel, S3). Just make
  sure `STOCK_VALIDATION_API_BASE` points at wherever the backend ends up.

## Notes / known limits

- The Shopee mass-update `.xlsx` sometimes ships with an invalid `activePane`
  value that openpyxl rejects outright — the backend patches this in memory
  before reading it, so you don't need to touch the file.
- "Expected Stock" comparisons follow: `UPDATE 0` (marketplace has stock but
  expected is 0), `UPDATE STOCK` (expected stock but marketplace shows 0),
  `Stock Mismatch` (both non-zero but different), `TRUE` (match).
- An `ALL-*.csv` order-transaction export is a separate, order-level report,
  not a stock file — it isn't part of this reconciliation.
