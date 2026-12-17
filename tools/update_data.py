#!/usr/bin/env python3
"""Update dashboard SEA dari SEA Cash Management Report (xlsx).
Pakai:  python3 -I tools/update_data.py <sea.xlsx> index.html
Blok yang diupdate: omzetRaw, saldoRaw, cashProjRaw, cfDetailRaw.
Blok lain (budget, P&L, LPK, schedule, AR, AP, SO, inventory) TIDAK disentuh di sini
(schedule: sheet data_schedule1 sering '#ERROR!' -> dipertahankan; AR/SO butuh CSV, belum diotomasi).
"""
import sys,re,json,datetime,openpyxl
def num(v):
    if v is None: return None
    if isinstance(v,(int,float)): return float(v)
    v=str(v).strip()
    if v in('','-'): return None
    neg=v.startswith('(') and v.endswith(')')
    try: f=float(v.strip('()').replace(' ',''))
    except: return None
    return -f if neg else f
def n0(v):
    f=num(v); return 0 if f is None else int(round(f))
def n0s(v):
    f=num(v)
    if f is None: return 0
    return round(f,2) if (abs(f)<1000 and f!=int(f)) else int(round(f))
def ds(v):
    if isinstance(v,(datetime.datetime,datetime.date)): return v.strftime('%Y-%m-%d')
    v=str(v or '').strip(); return v if re.match(r'\d{4}-\d\d-\d\d',v) else None
def sheet(wb,n):
    rs=[list(r) for r in wb[n].iter_rows(values_only=True)]
    while rs and all(v in (None,'') for v in rs[-1]): rs.pop()
    return rs
def omzet(rs):
    return [dict(date=d,entitas=r[4],bruto=n0(r[1]),diskon=n0(r[2]),netto=n0(r[3]),cost=n0(r[6]),gp=n0(r[7])) for r in rs for d in [ds(r[0])] if d]
def saldo(rs):
    return [dict(date=d,entitas=r[5],saldoAwal=n0s(r[1]),debit=n0s(r[2]),kredit=n0s(r[3]),saldoAkhir=n0s(r[4]),saldoTersedia=n0s(r[6])) for r in rs for d in [ds(r[0])] if d]
def cash(rs):
    return [dict(date=d,budgetCashIn=n0(r[1]),realCashIn=n0(r[2]),budgetCashOut=n0(r[7]),realCashOut=n0(r[8])) for r in rs for d in [ds(r[0])] if d and d>='2026-01-02']
def cf(rs):
    out=[]
    for r in rs:
        r=(r+['']*71)[:71]; o=[]
        for v in r:
            d=ds(v)
            if d: o.append(d)
            elif isinstance(v,(int,float)): o.append(str(int(round(v))))
            else:
                f=num(v); o.append(str(int(round(f))) if (f is not None and str(v).strip()!='') else ('' if v is None else str(v)))
        out.append(o)
    return out
def main(x,html):
    wb=openpyxl.load_workbook(x,data_only=True)
    new={'omzetRaw':omzet(sheet(wb,'data_omset')),'saldoRaw':saldo(sheet(wb,'data_saldo')),
         'cashProjRaw':cash(sheet(wb,'data_cash')),'cfDetailRaw':cf(sheet(wb,'link_cash_flow26'))}
    h=open(html,encoding='utf-8').read()
    for k,v in new.items():
        m=re.search(r'__D__\.'+k+r'\s*=\s*',h); old,end=json.JSONDecoder().raw_decode(h,m.end())
        seg=h[m.end():end]; sep=(', ',': ') if ', "' in seg else (',',':')
        if len(v)<len(old)*0.9: sys.exit(f'ABORT {k}: baris turun {len(old)}->{len(v)}')
        h=h[:m.end()]+json.dumps(v,ensure_ascii=False,separators=sep)+h[end:]
        print(k,len(old),'->',len(v),'berubah' if old!=v else 'sama')
    o=new['omzetRaw']; s=new['saldoRaw']; c=new['cashProjRaw']
    print('omzet terakhir netto>0:',max(r['date'] for r in o if r['netto']>0),'| bruto YTD',sum(r['bruto'] for r in o))
    la=max(r['date'] for r in s if r['debit'] or r['kredit']); print('saldo terakhir:',la,[r['saldoAkhir'] for r in s if r['date']==la])
    print('cash real terakhir:',max(r['date'] for r in c if r['realCashIn'] or r['realCashOut']))
    open(html,'w',encoding='utf-8').write(h)
if __name__=='__main__': main(sys.argv[1],sys.argv[2])
