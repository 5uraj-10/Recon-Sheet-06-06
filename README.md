# BiteSpeed Recon Agent

Auto-generates brand reconciliations from raw Excel data.

## Repository Structure

```
bitespeed-recon/
├── api/                    ← Deploy to Railway
│   ├── main.py             FastAPI app
│   ├── recon_engine.py     Reconciliation logic (FIFO + Excel builder)
│   ├── requirements.txt    Python dependencies
│   └── Procfile            Railway start command
└── frontend/               ← Deploy to Vercel
    ├── index.html          Web UI
    └── vercel.json         Vercel routing config
```

## Deploy in 3 Steps

### Step 1 — Push to GitHub
```bash
git init
git add .
git commit -m "BiteSpeed Recon Agent v2"
git remote add origin https://github.com/YOUR_USERNAME/bitespeed-recon.git
git push -u origin main
```

### Step 2 — Railway (Backend)
1. Go to https://railway.app → New Project → Deploy from GitHub
2. Select your repo
3. Set **Root Directory** to `api`
4. Railway auto-reads Procfile and starts the server
5. Copy your Railway URL → e.g. `https://bitespeed-recon.up.railway.app`

### Step 3 — Vercel (Frontend)
1. Go to https://vercel.com → Add New Project → Import from GitHub
2. Select your repo
3. Set **Root Directory** to `frontend`
4. Deploy → get your Vercel URL

## API Endpoints

| Method | Path | Description |
|--------|------|-------------|
| GET | /health | Health check + version |
| POST | /brands | List all shopUrls in uploaded Excel |
| POST | /recon | Single brand → .xlsx |
| POST | /recon/batch | Multiple brands → .zip |

### POST /recon — form fields
| Field | Required | Default |
|-------|----------|---------|
| file | ✓ | — |
| shop_url | ✓ | — |
| author | | Suraj Sahoo |
| recon_date | | today |

### POST /recon/batch — form fields
| Field | Required | Default |
|-------|----------|---------|
| file | ✓ | — |
| shop_urls | ✓ | comma-separated |
| author | | Suraj Sahoo |
| recon_date | | today |

## FIFO Logic
1. Tagged RZP payments (invoiceNumbers field) matched directly to invoice
2. Remaining untagged pool allocated to oldest unpaid invoice first
3. Invoice marked ✓ Settled when balance ≤ ₹0.01 after FIFO
   (regardless of raw `status` field in source data)

## Output Format (4 sheets)
- **Summary** — KPI blocks (navy/grey), channel breakdown table, notes
- **Invoices** — all invoice rows + Billing Breakdown column (clickable link)
- **Payments** — all receipts by channel with allocation notes
- **Recon** — invoice-by-invoice FIFO matching, green=settled, red=open
