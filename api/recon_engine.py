import io, datetime
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

NAVY="FF1F4E78"; WHITE="FFFFFFFF"; GBGC="FFF2F2F2"; GTXT="FF595959"
BLUE="FF0563C1"; GREEN="FF2E7D32"; RED="FFC62828"; ORANGE="FFEF6C00"
TOTBG="FFD9E1F2"; GRYROW="FF9E9E9E"
TG=Side(border_style="thin",color="FFBFBFBF")
BRD=Border(left=TG,right=TG,top=TG,bottom=TG)
INR='₹#,##0.00'; INR0='₹#,##0'; PCT='0%'; PCT1='0.0%'

def _f(bold=False,sz=10,color=None,uline=False):
    return Font(name='Calibri',bold=bold,size=sz,color=color or "FF000000",underline='single' if uline else None)
def _b(ws,r,c,**kw):
    cell=ws.cell(row=r,column=c,value=kw.get('v'))
    if 'f'  in kw: cell.font=kw['f']
    if 'bg' in kw: cell.fill=PatternFill('solid',fgColor=kw['bg'])
    if 'a'  in kw: cell.alignment=kw['a']
    if 'n'  in kw: cell.number_format=kw['n']
    if kw.get('brd',False): cell.border=BRD
    if 'hl' in kw and kw['hl']: cell.hyperlink=kw['hl']
    return cell
def _safe(v,d=0.0):
    try: return float(v) if pd.notna(v) else d
    except: return d
def _to_dt(v):
    if v is None: return None
    if isinstance(v,datetime.datetime): return v
    if isinstance(v,datetime.date): return datetime.datetime(v.year,v.month,v.day)
    try: return pd.to_datetime(v).to_pydatetime()
    except: return None

AC=Alignment(horizontal='center',vertical='center')
ACW=Alignment(horizontal='center',vertical='center',wrap_text=True)
AL=Alignment(horizontal='left',vertical='center')
ALW=Alignment(horizontal='left',vertical='center',wrap_text=True)
fT=_f(bold=True,sz=20,color=NAVY); fS=_f(sz=11,color=GTXT)
fKL=_f(bold=True,sz=10,color=GTXT); fKV=_f(bold=True,sz=18,color=NAVY)
fH=_f(bold=True,sz=11,color=WHITE); fD=_f(sz=10)
fB=_f(bold=True,sz=10); fB11=_f(bold=True,sz=11); fB12=_f(bold=True,sz=12)
fBL=_f(bold=True,sz=10,color=BLUE,uline=True)
fGR=_f(bold=True,sz=10,color=GREEN); fRD=_f(bold=True,sz=10,color=RED)
fOR=_f(bold=True,sz=11,color=ORANGE); fSC=_f(bold=True,sz=13,color=NAVY)
fCR=_f(bold=True,sz=10,color=RED)

def load_brand(excel_bytes:bytes, shop_url:str)->dict:
    xl=pd.read_excel(io.BytesIO(excel_bytes),sheet_name=None)
    slug=shop_url.lower().split('.')[0]
    def _f2(df):
        if df is None or df.empty: return pd.DataFrame()
        return df[df.apply(lambda r:any(slug in str(v).lower() for v in r.values),axis=1)].copy()
    inv_df=_f2(xl.get('all-invoices_billing-bitespeed.'))
    if 'deletedAt' in inv_df.columns: inv_df=inv_df[inv_df['deletedAt'].isna()]
    inv_df=inv_df.sort_values('invoiceDate').reset_index(drop=True)
    rzp_df=_f2(xl.get('all-rzp-transactions_billing-bi'))
    ap_df=_f2(xl.get('all-rzp-autopay-transactions_bi'))
    bank_raw=xl.get('Bank Statement',pd.DataFrame())
    bank_df=_f2(bank_raw)
    if bank_df.empty and not inv_df.empty:
        for col in ['companyName','company','brandName','shopName']:
            if col in inv_df.columns:
                co=str(inv_df[col].iloc[0]).upper()[:6]
                if co: bank_df=bank_raw[bank_raw.apply(lambda r:any(co in str(v).upper() for v in r.values),axis=1)]
                break
    return {'invoices':inv_df,'rzp':rzp_df,'autopay':ap_df,'bank':bank_df,'shop_url':shop_url}

def _payments(data:dict)->list:
    pmts=[]
    for _,row in data['rzp'].iterrows():
        inv_nos=str(row.get('invoiceNumbers','') or '')
        tag=inv_nos.split(',')[0].strip() if inv_nos not in ('','nan','None') else None
        parts=[]
        if row.get('referenceId'): parts.append(f"refId: {row['referenceId']}")
        if tag: parts.append(f"invNos: [{inv_nos}]")
        pmts.append({'channel':'Razorpay','date':_to_dt(row.get('paymentDate') or row.get('createdAt')),
                     'ref':str(row.get('paymentId','')),'desc':'  '.join(parts),
                     'amount':_safe(row.get('amountINR')),'tag':tag})
    for _,row in data['autopay'].iterrows():
        pmts.append({'channel':'Razorpay Autopay','date':_to_dt(row.get('paymentDate') or row.get('createdAt')),
                     'ref':str(row.get('paymentId','')),'desc':f"email: {row.get('email','')}  token: {row.get('tokenId','')}",
                     'amount':_safe(row.get('amountINR')),'tag':None})
    for _,row in data['bank'].iterrows():
        keys=list(row.index)
        rk=next((k for k in keys if any(x in k.lower() for x in ['ref','utr','txn'])),None)
        ak=next((k for k in keys if any(x in k.lower() for x in ['credit','amount','deposit'])),None)
        dk=next((k for k in keys if 'date' in k.lower()),None)
        dsk=next((k for k in keys if any(x in k.lower() for x in ['narr','desc','remark','detail'])),None)
        ik=next((k for k in keys if 'invoice' in k.lower()),None)
        amt=_safe(row[ak]) if ak else 0
        if amt<=0: continue
        pmts.append({'channel':'Bank (NEFT)','date':_to_dt(row[dk]) if dk else None,
                     'ref':str(row[rk]) if rk else '','desc':str(row[dsk]) if dsk else '',
                     'amount':amt,'tag':str(row[ik]).strip() if ik and pd.notna(row.get(ik)) else None})
    pmts.sort(key=lambda p:(p['date'] or datetime.datetime.min))
    return pmts

def _fifo(inv_df,payments):
    invs=[]
    for _,row in inv_df.iterrows():
        total=_safe(row.get('usageAmount'))+_safe(row.get('platformAmountINR'))+_safe(row.get('taxAmount'))-_safe(row.get('discounts'))
        invs.append({'id':str(row['id']),'date':_to_dt(row.get('invoiceDate')),'total':total,'allocated':0.0,
                     'url':str(row.get('invoiceUrl','') or ''),'bburl':str(row.get('billingBreakupUrl','') or row.get('billingBreakupURL','') or '')})
    inv_map={i['id']:i for i in invs}; pool=0.0
    for p in payments:
        tag=str(p.get('tag') or '').strip()
        if tag and tag!='nan' and tag in inv_map: inv_map[tag]['allocated']+=p['amount']
        else: pool+=p['amount']
    for inv in invs:
        rem=inv['total']-inv['allocated']
        if rem<=0 or pool<=0: continue
        give=min(rem,pool); inv['allocated']+=give; pool-=give
    for inv in invs:
        inv['balance']=round(max(0,inv['total']-inv['allocated']),4)
        inv['settled']=inv['balance']<=0.01
    return invs,pool

def build_workbook(data:dict,author:str,recon_date:str)->bytes:
    inv_df=data['invoices']; shop_url=data['shop_url']
    payments=_payments(data); invs,adv_pool=_fifo(inv_df,payments)
    n_inv=len(invs)
    total_inv=round(sum(i['total'] for i in invs),2)
    total_rec=round(sum(p['amount'] for p in payments),2)
    net_recv=round(total_inv-total_rec,2)
    recv_pct=round(net_recv/total_inv,4) if total_inv else 0
    settled_cnt=sum(1 for i in invs if i['settled'])
    open_cnt=n_inv-settled_cnt
    open_bal=round(sum(i['balance'] for i in invs if not i['settled']),2)
    CHANS=['Razorpay','Razorpay Autopay','Juspay','Bank (NEFT)','Shopify']
    ch_cnt={c:0 for c in CHANS}; ch_amt={c:0.0 for c in CHANS}
    for p in payments:
        if p['channel'] in ch_cnt: ch_cnt[p['channel']]+=1; ch_amt[p['channel']]+=p['amount']

    wb=Workbook()

    # ── SUMMARY ──────────────────────────────────────────────────────────────
    ws=wb.active; ws.title="Summary"
    for col,w in [('A',2),('B',20),('C',14),('D',14),('E',14),('F',14),('G',14),('H',14)]:
        ws.column_dimensions[col].width=w
    for r,h in [(2,28),(6,22),(7,38),(9,22),(10,38)]: ws.row_dimensions[r].height=h
    for m in ['B2:H2','B3:H3','B4:H4','B13:G13','B23:G23','B24:G24','B25:G25','B26:G26','B27:G27','B28:G28']:
        ws.merge_cells(m)
    _b(ws,2,2,v=f"{shop_url} — Brand Reconciliation",f=fT)
    _b(ws,3,2,v=f"shopUrl: {shop_url} · Recon date: {recon_date} · Per Methodology v21-Apr-2026",f=fS)
    _b(ws,4,2,v=f"Author: {author}",f=fS)
    for i,(lbl,val,fmt) in enumerate(zip(['Invoices Raised','Total Invoiced (₹)','Receipts Count','Total Received (₹)','Net Receivable (₹)','Receivable %'],
                                          [n_inv,total_inv,len(payments),total_rec,net_recv,recv_pct],['0',INR0,'0',INR0,INR0,PCT])):
        _b(ws,6,i+2,v=lbl,f=fKL,bg=GBGC,a=AC,brd=True); _b(ws,7,i+2,v=val,f=fKV,bg=GBGC,a=AC,n=fmt,brd=True)
    for i,(lbl,val,fmt) in enumerate(zip(['Invoices Settled','Invoices Open','Open Balance (₹)','Advance Pool (₹)','Cash Refunds','Cash Refunds (₹)'],
                                          [settled_cnt,open_cnt,open_bal,round(adv_pool,2) if adv_pool>0 else 0,0,0.0],['0','0',INR0,INR0,INR0,INR0])):
        _b(ws,9,i+2,v=lbl,f=fKL,bg=GBGC,a=AC,brd=True); _b(ws,10,i+2,v=val,f=fKV,bg=GBGC,a=AC,n=fmt,brd=True)
    _b(ws,13,2,v='Channel Breakdown',f=fSC)
    for c,h in [(2,'Channel'),(3,'# Receipts'),(4,'Gross (₹)'),(5,'% of Total Received')]:
        _b(ws,14,c,v=h,f=fH,bg=NAVY,a=ACW,brd=True)
    for row,ch in enumerate(CHANS,15):
        pct=round(ch_amt[ch]/total_rec,4) if total_rec and ch_amt[ch] else 0
        _b(ws,row,2,v=ch,f=fB,brd=True); _b(ws,row,3,v=ch_cnt[ch],f=fD,a=AC,brd=True)
        _b(ws,row,4,v=round(ch_amt[ch],2),f=fB,n=INR,brd=True); _b(ws,row,5,v=pct,f=fD,n=PCT1,brd=True)
    _b(ws,20,2,v='Cash Refunds',f=fCR,brd=True); _b(ws,20,3,v=0,f=fD,a=AC,brd=True)
    _b(ws,20,4,v=0.0,f=fD,n=INR,brd=True); _b(ws,20,5,v=0.0,f=fD,n=PCT1,brd=True)
    _b(ws,21,2,v='TOTAL',f=fB11,bg=TOTBG,a=AC,brd=True); _b(ws,21,3,v=len(payments),f=fB11,bg=TOTBG,a=AC,brd=True)
    _b(ws,21,4,v=total_rec,f=fB12,bg=TOTBG,n=INR,brd=True); _b(ws,21,5,v=1.0,f=fB11,bg=TOTBG,n=PCT1,brd=True)
    _b(ws,23,2,v='Notes',f=fSC)
    for i,n in enumerate(['Invoice Total = Usage + Platform + Tax − Discounts. Invoice IDs hyperlinked → PDF.',
                           'FIFO: tagged RZP payments allocated first (by invoiceNumbers), then untagged pool oldest-first.',
                           'Invoice marked ✓ Settled when FIFO balance = 0 (regardless of raw status field).',
                           'Billing Breakdown column in Invoices sheet links to Google Sheet where available.',
                           'Channels: Razorpay · Razorpay Autopay · Juspay · Bank (NEFT) · Shopify · Cash Refunds']):
        c=ws.cell(row=24+i,column=2,value=n); c.font=_f(sz=10); c.alignment=ALW

    # ── INVOICES ─────────────────────────────────────────────────────────────
    ws2=wb.create_sheet("Invoices"); ws2.freeze_panes="D5"
    for col,w in [('A',5),('B',13),('C',13),('D',13),('E',13),('F',22),('G',8),('H',10),('I',16),('J',15),('K',12),('L',13),('M',17),('N',22)]:
        ws2.column_dimensions[col].width=w
    ws2.row_dimensions[4].height=32
    ws2.merge_cells('A1:N1'); ws2.merge_cells('A2:N2')
    _b(ws2,1,1,v=f"{shop_url} — Invoices",f=fT)
    _b(ws2,2,1,v=f'{n_inv} invoices · Invoice ID → PDF · Billing Breakdown → Google Sheet · Total = Usage + Platform + Tax − Discounts',f=fS)
    for c,h in enumerate(['#','Invoice ID','Billing Month','Invoice Date','Due Date','Collection Method','Currency','FX (vs INR)','Usage Amt (₹)','Platform Fee (₹)','Tax (₹)','Discounts (₹)','Invoice Total (₹)','Billing Breakdown'],1):
        _b(ws2,4,c,v=h,f=fH,bg=NAVY,a=ACW,brd=True)
    for idx,(_,row) in enumerate(inv_df.iterrows(),1):
        r=4+idx; inv=invs[idx-1]
        bm=row.get('billingMonth') or row.get('billing_month')
        try: bm_dt=pd.to_datetime(bm).to_pydatetime() if pd.notna(bm) else None
        except: bm_dt=None
        url=str(row.get('invoiceUrl','') or ''); bburl=str(row.get('billingBreakupUrl','') or '')
        _b(ws2,r,1,v=idx,f=fD,a=AC,brd=True)
        _b(ws2,r,2,v=str(row['id']),f=fBL,a=AC,brd=True,hl=url or None)
        if bm_dt: c3=ws2.cell(row=r,column=3,value=bm_dt); c3.font=fD; c3.number_format='mmm-yyyy'; c3.border=BRD
        else: ws2.cell(row=r,column=3).border=BRD
        c4=ws2.cell(row=r,column=4,value=_to_dt(row.get('invoiceDate'))); c4.font=fD; c4.number_format='dd-mmm-yyyy'; c4.border=BRD
        c5=ws2.cell(row=r,column=5,value=_to_dt(row.get('dueDate'))); c5.font=fD; c5.number_format='dd-mmm-yyyy'; c5.border=BRD
        _b(ws2,r,6,v=str(row.get('collectionMethod','')),f=fD,brd=True)
        _b(ws2,r,7,v=str(row.get('currency','INR')),f=fD,a=AC,brd=True)
        _b(ws2,r,8,v=round(_safe(row.get('exchangeRateAgainstINR')),4),f=fD,brd=True)
        _b(ws2,r,9,v=_safe(row.get('usageAmount')),f=fD,n=INR,brd=True)
        _b(ws2,r,10,v=_safe(row.get('platformAmountINR')),f=fD,n=INR,brd=True)
        _b(ws2,r,11,v=_safe(row.get('taxAmount')),f=fD,n=INR,brd=True)
        _b(ws2,r,12,v=_safe(row.get('discounts')),f=fD,n=INR,brd=True)
        _b(ws2,r,13,v=round(inv['total'],4),f=fB,n=INR,brd=True)
        if bburl and bburl not in ('nan','None',''): _b(ws2,r,14,v='View Breakdown',f=fBL,a=AC,brd=True,hl=bburl)
        else: _b(ws2,r,14,v='—',f=_f(sz=10,color=GTXT),a=AC,brd=True)
    tot_r=n_inv+5; _b(ws2,tot_r,1,v='TOTAL',f=fB11,bg=TOTBG,a=AC,brd=True)
    for i,src in enumerate(['usageAmount','platformAmountINR','taxAmount','discounts']):
        _b(ws2,tot_r,9+i,v=round(sum(_safe(r.get(src)) for _,r in inv_df.iterrows()),2),f=fB11,bg=TOTBG,n=INR,brd=True)
    _b(ws2,tot_r,13,v=total_inv,f=fB11,bg=TOTBG,n=INR,brd=True)
    ws2.auto_filter.ref=f"A4:N{n_inv+4}"

    # ── PAYMENTS ─────────────────────────────────────────────────────────────
    ws3=wb.create_sheet("Payments"); ws3.freeze_panes="C5"
    for col,w in [('A',5),('B',18),('C',15),('D',30),('E',52),('F',16),('G',8),('H',16)]:
        ws3.column_dimensions[col].width=w
    ws3.row_dimensions[4].height=32
    cr_row=5+len(payments); ws3.row_dimensions[cr_row].height=12
    ws3.merge_cells('A1:H1'); ws3.merge_cells('A2:H2'); ws3.merge_cells(f'A{cr_row}:H{cr_row}')
    _b(ws3,1,1,v=f"{shop_url} — Payments & Refunds",f=fT)
    _b(ws3,2,1,v="Channel-wise receipts. Tagged=Razorpay invoiceNumbers; untagged=FIFO.",f=fS,a=ALW)
    for c,h in enumerate(['#','Channel','Date','Reference','Description','Partner Sale (USD)','FX','Amount (₹)'],1):
        _b(ws3,4,c,v=h,f=fH,bg=NAVY,a=ACW,brd=True)
    for i,p in enumerate(payments,1):
        r=4+i; _b(ws3,r,1,v=i,f=fD,a=AC,brd=True); _b(ws3,r,2,v=p['channel'],f=fD,a=AC,brd=True)
        c3=ws3.cell(row=r,column=3,value=p['date']); c3.font=fD; c3.number_format='dd-mmm-yyyy hh:mm'; c3.border=BRD
        _b(ws3,r,4,v=p['ref'],f=fD,a=AL,brd=True); _b(ws3,r,5,v=p['desc'],f=fD,a=AL,brd=True)
        ws3.cell(row=r,column=6).border=BRD; ws3.cell(row=r,column=7).border=BRD
        _b(ws3,r,8,v=p['amount'],f=fB,n=INR,brd=True)
    cr=ws3.cell(row=cr_row,column=1,value='CASH REFUNDS — none for this brand')
    cr.font=Font(name='Calibri',bold=True,size=10,color=WHITE)
    cr.fill=PatternFill('solid',fgColor=GRYROW); cr.alignment=AL; cr.border=BRD
    tr=cr_row+1; _b(ws3,tr,1,v='TOTAL',f=fB11,bg=TOTBG,a=AC,brd=True)
    _b(ws3,tr,8,v=total_rec,f=fB12,bg=TOTBG,n=INR,brd=True)
    ws3.auto_filter.ref=f"A4:H{cr_row-1}"

    # ── RECON ────────────────────────────────────────────────────────────────
    ws4=wb.create_sheet("Recon"); ws4.freeze_panes="C5"
    for col,w in [('A',5),('B',13),('C',13),('D',18),('E',20),('F',16),('G',13)]:
        ws4.column_dimensions[col].width=w
    ws4.row_dimensions[4].height=32; adv_row=n_inv+7
    ws4.merge_cells('A1:G1'); ws4.merge_cells('A2:G2')
    try: ws4.merge_cells(f'B{adv_row}:D{adv_row}')
    except: pass
    _b(ws4,1,1,v=f"{shop_url} — Invoice-by-Invoice Reconciliation",f=fT)
    _b(ws4,2,1,v='Each invoice matched to payments. Invoice ID → PDF. FIFO: tagged first, then oldest unpaid.',f=fS)
    for c,h in enumerate(['#','Invoice ID','Invoice Date','Invoice Total (₹)','Amount Allocated (₹)','Balance (₹)','Status'],1):
        _b(ws4,4,c,v=h,f=fH,bg=NAVY,a=ACW,brd=True)
    for i,inv in enumerate(invs,1):
        r=4+i; sf=fGR if inv['settled'] else fRD; st='✓ Settled' if inv['settled'] else '○ Open'
        _b(ws4,r,1,v=i,f=fD,a=AC,brd=True)
        _b(ws4,r,2,v=inv['id'],f=fBL,a=AC,brd=True,hl=inv['url'] or None)
        c3=ws4.cell(row=r,column=3,value=inv['date']); c3.font=fD; c3.number_format='dd-mmm-yyyy'; c3.border=BRD
        _b(ws4,r,4,v=round(inv['total'],2),f=fB,n=INR,brd=True)
        _b(ws4,r,5,v=round(inv['allocated'],2),f=fD,n=INR,brd=True)
        _b(ws4,r,6,v=inv['balance'],f=sf,n=INR,brd=True)
        _b(ws4,r,7,v=st,f=sf,a=AC,brd=True)
    tot_r=n_inv+5; _b(ws4,tot_r,1,v='TOTAL',f=fB11,bg=TOTBG,a=AC,brd=True)
    _b(ws4,tot_r,4,v=total_inv,f=fB12,bg=TOTBG,n=INR,brd=True)
    _b(ws4,tot_r,5,v=total_rec,f=fB12,bg=TOTBG,n=INR,brd=True)
    _b(ws4,tot_r,6,v=open_bal,f=fB12,bg=TOTBG,n=INR,brd=True)
    _b(ws4,adv_row,2,v='Unallocated payments (advance / over-collection):',f=fOR)
    _b(ws4,adv_row,5,v=round(adv_pool,2) if adv_pool>0 else 0.0,f=fOR,n=INR)
    ws4.auto_filter.ref=f"A4:G{n_inv+4}"

    wb.properties.creator=author; wb.properties.lastModifiedBy=author
    buf=io.BytesIO(); wb.save(buf); return buf.getvalue()
