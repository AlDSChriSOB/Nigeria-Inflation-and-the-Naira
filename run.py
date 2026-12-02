"""Monthly Nigerian inflation and official NFEM exchange-rate descriptive monitor."""
import json,re
from argparse import ArgumentParser
from collections import defaultdict
from csv import DictWriter
from datetime import datetime,date
from hashlib import sha256
from html import escape
from io import BytesIO
from pathlib import Path
from statistics import correlation, mean
from urllib.request import urlopen
from zipfile import ZipFile
from openpyxl import load_workbook
ROOT=Path(__file__).resolve().parent
CPI_URL="https://microdata.nigerianstat.gov.ng/index.php/catalog/154/download/1441"
CPI_CATALOG="https://microdata.nigerianstat.gov.ng/index.php/catalog/154/related-materials"
CPI_VINTAGE="2026-11-16"
FX_SITE="https://www.cbn.gov.ng/rates/exchratebycurrency.html"
FX_URL="https://www.cbn.gov.ng/api/GetAllNFEM_Rates"
START="2025-01"; END="2026-10"
def source(url,local):
    if local: return local.read_bytes()
    with urlopen(url,timeout=60) as f: return f.read()
def parse_cpi(raw):
    with ZipFile(BytesIO(raw)) as z:
        worksheets=[n for n in z.namelist() if n.endswith(".xlsx")]
        if len(worksheets)!=1:raise ValueError("expected one CPI workbook")
        sheet=load_workbook(BytesIO(z.read(worksheets[0])),data_only=True,read_only=True)["Table1"]
        if "Base: 2024 = 100" not in sheet["A1"].value or sheet["C2"].value!="All Items Index":raise ValueError("unexpected CPI basket")
        rows={}
        for r in sheet.iter_rows(min_row=5,values_only=True):
            dt=r[22]
            if isinstance(dt,datetime) and dt.date() >= date(2023,1,1):
                key=dt.strftime("%Y-%m")
                if key in rows or not isinstance(r[2],(float,int)) or r[2]<=0:raise ValueError("invalid CPI row")
                rows[key]={"index":r[2],"mom":r[4],"yoy":r[5],"food_yoy":r[15]}
        return rows,worksheets[0]
def parse_fx(raw):
    day_seen={}; groups=defaultdict(list)
    for row in json.loads(raw):
        day=datetime.strptime(row["ratedate"],"%B-%d-%Y").date()
        month=day.strftime("%Y-%m")
        if not START<=month<=END:continue
        value=float(row["weightedAvgRate"])
        if value<=0:raise ValueError("invalid negative NFEM")
        if day in day_seen:
            if day_seen[day]!=value:raise ValueError("conflicting same-day official rates")
            continue
        day_seen[day]=value
        groups[month].append(value)
    return {month:{"mean":mean(values),"daily_count":len(values)} for month,values in groups.items() if len(values)>=15}
def analyse(cpi,fx):
    target=[f"2025-{i:02d}" for i in range(1,13)]+[f"2026-{i:02d}" for i in range(1,11)]
    rows=[];previous=None
    for m in target:
        prices=cpi[m]
        rates=fx.get(m)
        fx_mom=(rates["mean"]/previous["mean"]-1)*100 if rates and previous else None
        row={"month":m,"headline_index_2024eq100":round(prices["index"],6),"headline_yoy_pct":round(prices["yoy"],6),
             "headline_mom_pct":round(prices["mom"],6),"food_yoy_pct":round(prices["food_yoy"],6),
             "nfem_ngn_per_usd":round(rates["mean"],6) if rates else None,"nfem_daily_count":rates["daily_count"] if rates else None,
             "nfem_mom_pct":round(fx_mom,6) if fx_mom is not None else None}
        rows.append(row);previous=rates
    a=[r for r in rows if r["nfem_mom_pct"] is not None]
    return rows,{"matched_months":sum(r["nfem_ngn_per_usd"] is not None for r in rows),"months_with_mom_changes":len(a),
                 "pearson_mom_descriptive":round(correlation([r["nfem_mom_pct"] for r in a],[r["headline_mom_pct"] for r in a]),4)}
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
    rows=d["rows"];cols=list(rows[0]);last=rows[-1];meta=d["analysis"]
    headers="".join(f"<th>{escape(k.replace('_',' '))}</th>" for k in cols)
    body="".join("<tr>"+"".join(f"<td>{escape(v) if isinstance(v,str) else ('—' if v is None else format(v, ',.2f') if isinstance(v,float) else v)}</td>" for v in r.values())+"</tr>" for r in rows)
    return f"""<!doctype html><html lang=en><meta charset=utf-8><meta name=viewport content="width=device-width,initial-scale=1"><title>Nigeria inflation and naira</title>
<style>body{{background:#edf4ef;color:#173128;font:16px system-ui;margin:0}}main{{max-width:1050px;margin:auto;padding:18px}}section{{background:white;border-radius:12px;padding:16px;margin:14px 0}}.scroll{{overflow:auto}}th,td{{border-bottom:1px solid #dbe7e0;padding:8px;text-align:left}}th{{min-width:92px}}</style>
<main><a href="../../index.html">Portfolio</a><h1>Nigeria inflation and naira</h1><p>NBS rebased CPI · CBN daily official NFEM rates · retrospective analysis</p>
<section><h2>{last["month"]}: {last["headline_yoy_pct"]:.2f}% headline inflation</h2><p>Official-market monthly mean: ₦{last["nfem_ngn_per_usd"]:,.2f} per US$ ({last["nfem_daily_count"]} published daily observations). A higher rate means a weaker naira relative to the dollar.</p><p>Month-to-month CPI/FX change correlation: {meta["pearson_mom_descriptive"]:+.2f} across {meta["months_with_mom_changes"]} matched pairs. It is not causal, not a forecast and not a trading signal.</p></section>
{chart(rows,{'headline_mom_pct':'Headline CPI','nfem_mom_pct':'Official exchange rate'},'Monthly change in prices and the naira')}<section class=scroll><h2>Monthly results</h2><table><thead><tr>{headers}</tr></thead><tbody>{body}</tbody></table></section>
<section><h2>Publication timing</h2><p>CPI values are from the October 2026 release bundle dated {CPI_VINTAGE}. Earlier observations are not necessarily the versions available in their own months. Do not use this snapshot for an as-of backtest. FX levels are an unweighted monthly mean of daily official rates, not a market-volume-weighted monthly rate.</p><p><a href="{CPI_CATALOG}">NBS catalogue</a> · <a href="{FX_SITE}">CBN series</a> · <a href="observations.csv">CSV</a> · <a href="report.json">JSON and sources</a></p></section></main></html>"""
def main():
    p=ArgumentParser();p.add_argument("--cpi-zip",type=Path);p.add_argument("--fx-json",type=Path);a=p.parse_args()
    cpi_raw=source(CPI_URL,a.cpi_zip);fx_raw=source(FX_URL,a.fx_json)
    cpi,workbook=parse_cpi(cpi_raw)
    rows,stat=analyse(cpi,parse_fx(fx_raw))
    d={"sources":{"cpi":{"url":CPI_URL,"sha256":sha256(cpi_raw).hexdigest(),"workbook":workbook,"sheet":"Table1","catalogued_release_date":CPI_VINTAGE},
                  "fx":{"url":FX_URL,"sha256":sha256(fx_raw).hexdigest(),"display_page":FX_SITE,"column":"weightedAvgRate","minimum_daily_records_per_month":15}},
       "analysis":stat,"rows":rows}
    (ROOT/"report.json").write_text(json.dumps(d,indent=2)+"\n")
    (ROOT/"index.html").write_text(render(d))
    with (ROOT/"observations.csv").open("w",newline="") as f:
        w=DictWriter(f,list(rows[0]));w.writeheader();w.writerows(rows)
if __name__=="__main__":main()
