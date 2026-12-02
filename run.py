"""Rebuild a matched national fuel, commuting fare and food-price pulse."""
from argparse import ArgumentParser
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor
from csv import DictWriter
from datetime import datetime
from hashlib import sha256
from html import escape
from io import BytesIO
from math import isclose
from pathlib import Path
from statistics import correlation
from urllib.request import urlopen
from zipfile import ZipFile
import json,re
from openpyxl import load_workbook

ROOT=Path(__file__).resolve().parent
CAT="https://microdata.nigerianstat.gov.ng/index.php/catalog"
ARCHIVES={"157":[1314,1328,1345,1358,1374,1398,1410,1424],"161":[1330,1344,1377,1378,1403,1414,1429],"154":[1441]}
START,END="2025-09","2026-05"
FIELDS={"petrol":"Petrol NGN per litre","urban_bus":"Local bus NGN per trip","intercity_bus":"Intercity bus NGN per trip","food_cpi":"Food CPI (2024=100)"}
def get(pair,cache=None):
    kind,idx=pair
    url=f"{CAT}/{kind}/download/{idx}"
    candidate=cache / f"{kind}-{idx}.zip" if cache else None
    if candidate and candidate.exists(): b=candidate.read_bytes()
    else:
        with urlopen(url,timeout=65) as f: b=f.read()
    return pair,b,{"url":url,"sha256":sha256(b).hexdigest()}
def xlsx(raw):
    with ZipFile(BytesIO(raw)) as z:
        for name in z.namelist():
            if name.lower().endswith(".xlsx"):
                yield name,load_workbook(BytesIO(z.read(name)),read_only=True,data_only=True)
def exact(rows,pattern):
    matched=[r for r in rows if re.fullmatch(pattern,str(r[0]).strip(),flags=re.I)]
    if len(matched)!=1: raise ValueError(f"Expected one {pattern} row, got {len(matched)}")
    return matched[0]
def month(s):
    if isinstance(s,datetime): return s.strftime("%Y-%m")
    return datetime.strptime(str(s).split()[-1].replace("Sept-","Sep-"),"%b-%y").strftime("%Y-%m")
def collect(items):
    points=defaultdict(dict)
    sources=[]
    def add(field,period,value,source):
        if not START<=period<=END:return
        if not isinstance(value,(int,float)) or value<=0: raise ValueError(f"Invalid {period} {field}")
        current=points[period].get(field)
        if current is not None and not isclose(current,value,rel_tol=1e-5):raise ValueError(f"Source mismatch {period} {field}: {current} {value}")
        points[period][field]=round(value,6)
        src_lists[period][field].append(source)
    src_lists=defaultdict(lambda:defaultdict(list))
    for (kind,idx),raw,ref in items:
        files=[]
        for name,book in xlsx(raw):
            files.append(name)
            if kind=="154":
                s=book["Table1"]
                if "Base: 2024 = 100" not in s["A1"].value or s["M2"].value.strip()!="Food":
                    raise ValueError("Unexpected base period or food index")
                for r in s.iter_rows(min_row=5,values_only=True):
                    if isinstance(r[22],datetime): add("food_cpi",month(r[22]),r[12],idx)
                continue
            sheet=book.worksheets[0]
            rows=list(sheet.values)
            if kind=="157":
                header=exact(rows,"State")
                avg=exact(rows,"AVERAGE")
                for dt,v in zip(header[1:4],avg[1:4],strict=True):add("petrol",month(dt),v,idx)
            else:
                header=exact(rows,"Zone")
                city=exact(rows,r"Bus journey within\s+city.*")
                inter=exact(rows,r"Bus journey intercity.*")
                for dt,c,i in zip(header[1:4],city[1:4],inter[1:4],strict=True):
                    add("urban_bus",month(dt),c,idx);add("intercity_bus",month(dt),i,idx)
        if not files: raise ValueError("No workbooks")
        sources.append({**ref,"archive":idx,"workbooks":files})
    rows=[];prev=None
    for period,p in sorted(points.items()):
        if set(p)!=set(FIELDS): raise ValueError(f"Unmatched month {period}")
        row={"month":period,**{k:p[k] for k in FIELDS}}
        for k in FIELDS: row[k+"_mom_pct"]=None if prev is None else round(100*(p[k]/prev[k]-1),5)
        rows.append(row);prev=p
    months=[f"2025-{m:02}" for m in range(9,13)]+[f"2026-{m:02}" for m in range(1,6)]
    if [r["month"] for r in rows]!=months:raise ValueError("Missing target months")
    c={k:round(correlation([r["petrol_mom_pct"] for r in rows[1:]],[r[k+"_mom_pct"] for r in rows[1:]]),4) for k in FIELDS if k!="petrol"}
    return {"rows":rows,"pearson_mom_descriptive_n":len(rows)-1,"pearson_petrol_vs":c,"sources":sources,"source_ids_by_month":src_lists}
def chart(rows,series,title):
    colors=("#167557","#1b539d","#a43732","#873fa1")
    values={k:[(i,r[k]) for i,r in enumerate(rows) if r[k] is not None] for k in series}
    data=[v for pairs in values.values() for _,v in pairs]
    lo=min(0,min(data)); hi=max(0,max(data)); span=hi-lo or 1
    x=lambda i:50+580*i/max(1,len(rows)-1)
    y=lambda v:174-(v-lo)*145/span
    guides="".join(f'<line x1="50" x2="630" y1="{y(v):.2f}" y2="{y(v):.2f}" stroke="#d6e2da"/><text x="6" y="{y(v)+5:.2f}" font-size="12">{v:+.1f}%</text>' for v in (lo,(lo+hi)/2,hi))
    lines="".join('<polyline fill="none" stroke="'+c+'" stroke-width="3" points="'+" ".join(f"{x(i):.2f},{y(v):.2f}" for i,v in values[k])+'"/>' for k,c in zip(series,colors))
    labels=" · ".join(f'<b style="color:{c}">{escape(lbl)}</b>' for lbl,c in zip(series.values(),colors))
    return f'<section><h2>{escape(title)}</h2><p>{labels}</p><svg role="img" aria-label="{escape(title)}; exact values are in the following table" viewBox="0 0 650 200" style="width:100%;max-width:770px" xmlns="http://www.w3.org/2000/svg">{guides}{lines}<text x="50" y="194" font-size="12">{rows[1]["month"]}</text><text x="580" y="194" font-size="12">{rows[-1]["month"]}</text></svg></section>'
def render(d):
    monthly=d["rows"]
    cols=list(monthly[0])
    headers="".join(f"<th>{escape(c.replace('_',' '))}</th>" for c in cols)
    rows="".join("<tr>"+"".join(f"<td>{'—' if row[c] is None else escape(str(row[c])) if isinstance(row[c],str) else format(row[c],',.2f')}</td>" for c in cols)+"</tr>" for row in monthly)
    maxrow=max(monthly[1:],key=lambda r:r["petrol_mom_pct"])
    points=", ".join(f"{FIELDS[k]}: {v:+.2f}" for k,v in d["pearson_petrol_vs"].items())
    return f"""<!doctype html><html lang=en><meta charset=utf-8><meta name=viewport content="width=device-width,initial-scale=1"><title>Nigeria fuel shock tracker</title><style>body{{background:#edf4ef;color:#173128;font:16px system-ui;margin:0}}main{{max-width:1080px;margin:auto;padding:18px}}section{{background:#fff;border-radius:12px;padding:16px;margin:14px 0}}.scroll{{overflow:auto}}th,td{{border-bottom:1px solid #dbe7e0;padding:8px;text-align:left}}th{{min-width:94px}}</style><main><a href="../../index.html">Portfolio</a><h1>Nigeria fuel shock tracker</h1><p>National Bureau of Statistics · September 2025 to May 2026 · descriptive, not causal</p><section><h2>{maxrow["month"]}: largest monthly petrol increase</h2><p>Petrol {maxrow["petrol_mom_pct"]:+.2f}%; urban bus {maxrow["urban_bus_mom_pct"]:+.2f}%; intercity bus {maxrow["intercity_bus_mom_pct"]:+.2f}%; food CPI {maxrow["food_cpi_mom_pct"]:+.2f}%.</p><p>Month-to-month correlations, {d["pearson_mom_descriptive_n"]} changes: {points}. This brief sample cannot identify fuel pass-through or isolate other causes.</p></section>{chart(monthly,{k+'_mom_pct':v for k,v in FIELDS.items()},'Monthly change in petrol, fares and food CPI')}<section class=scroll><h2>Matched monthly evidence</h2><table><thead><tr>{headers}</tr></thead><tbody>{rows}</tbody></table></section><section><a href="observations.csv">Download matched CSV</a> · <a href="report.json">Reproducibility and source checksums</a></section></main></html>"""
def main():
    p=ArgumentParser();p.add_argument("--cache",type=Path,help="Optional directory of unmodified official ZIPs.");a=p.parse_args()
    with ThreadPoolExecutor(8) as pool:
        d=collect(pool.map(lambda pair:get(pair,a.cache),[(k,i) for k,ids in ARCHIVES.items() for i in ids]))
    (ROOT/"report.json").write_text(json.dumps(d,indent=2)+"\n")
    (ROOT/"index.html").write_text(render(d))
    with (ROOT/"observations.csv").open("w",newline="") as f:
        w=DictWriter(f,list(d["rows"][0]));w.writeheader();w.writerows(d["rows"])
if __name__=="__main__":main()
