"""
BiteSpeed Recon API — FastAPI backend for Railway
POST /recon          → single brand .xlsx
POST /recon/batch    → comma-separated brands → .zip
GET  /health         → status check
GET  /brands         → list all unique shopUrls in uploaded file
"""
import io, zipfile, datetime
from fastapi import FastAPI, File, UploadFile, Form, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import StreamingResponse, JSONResponse
import pandas as pd
from recon_engine import load_brand, build_workbook

app = FastAPI(title="BiteSpeed Recon Agent", version="2.0")

app.add_middleware(CORSMiddleware, allow_origins=["*"],
                   allow_methods=["*"], allow_headers=["*"])

def _today():
    d = datetime.datetime.now()
    return d.strftime("%d-") + ["Jan","Feb","Mar","Apr","May","Jun",
        "Jul","Aug","Sep","Oct","Nov","Dec"][d.month-1] + d.strftime("-%Y")

@app.get("/health")
def health():
    return {"status": "ok", "version": "2.0"}

@app.post("/brands")
async def list_brands(file: UploadFile = File(...)):
    """Return list of all unique shopUrls in the raw Excel."""
    try:
        xl = pd.read_excel(io.BytesIO(await file.read()), sheet_name=None)
        inv = xl.get('all-invoices_billing-bitespeed.', pd.DataFrame())
        if inv.empty or 'shopUrl' not in inv.columns:
            return JSONResponse({"brands": []})
        brands = sorted(inv['shopUrl'].dropna().unique().tolist())
        return JSONResponse({"brands": brands, "count": len(brands)})
    except Exception as e:
        raise HTTPException(500, str(e))

@app.post("/recon")
async def recon_single(
    file:       UploadFile = File(...),
    shop_url:   str        = Form(...),
    author:     str        = Form("Suraj Sahoo"),
    recon_date: str        = Form(""),
):
    excel_bytes = await file.read()
    date_str    = recon_date.strip() or _today()
    try:
        data = load_brand(excel_bytes, shop_url.strip())
        if data['invoices'].empty:
            raise HTTPException(400, f"No invoices found for '{shop_url}'")
        wb_bytes = build_workbook(data, author.strip(), date_str)
    except HTTPException: raise
    except Exception as e:
        raise HTTPException(500, f"Engine error: {e}")
    slug     = shop_url.split('.')[0]
    filename = f"{slug}_Reconciliation_{date_str.replace('-','')}.xlsx"
    return StreamingResponse(
        io.BytesIO(wb_bytes),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"',
                 "Access-Control-Expose-Headers": "Content-Disposition"}
    )

@app.post("/recon/batch")
async def recon_batch(
    file:       UploadFile = File(...),
    shop_urls:  str        = Form(...),
    author:     str        = Form("Suraj Sahoo"),
    recon_date: str        = Form(""),
):
    excel_bytes = await file.read()
    date_str    = recon_date.strip() or _today()
    urls        = [u.strip() for u in shop_urls.split(',') if u.strip()]

    zip_buf = io.BytesIO()
    results = []
    with zipfile.ZipFile(zip_buf, 'w', zipfile.ZIP_DEFLATED) as zf:
        for url in urls:
            try:
                data     = load_brand(excel_bytes, url)
                if data['invoices'].empty:
                    results.append({"brand": url, "status": "error", "msg": "No invoices found"})
                    continue
                wb_bytes = build_workbook(data, author.strip(), date_str)
                slug     = url.split('.')[0]
                fname    = f"{slug}_Reconciliation_{date_str.replace('-','')}.xlsx"
                zf.writestr(fname, wb_bytes)
                results.append({"brand": url, "status": "ok", "file": fname})
            except Exception as e:
                results.append({"brand": url, "status": "error", "msg": str(e)})

    zip_buf.seek(0)
    import json
    return StreamingResponse(
        zip_buf,
        media_type="application/zip",
        headers={
            "Content-Disposition": f'attachment; filename="BiteSpeed_Recons_{date_str}.zip"',
            "X-Results": json.dumps(results),
            "Access-Control-Expose-Headers": "X-Results, Content-Disposition"
        }
    )
