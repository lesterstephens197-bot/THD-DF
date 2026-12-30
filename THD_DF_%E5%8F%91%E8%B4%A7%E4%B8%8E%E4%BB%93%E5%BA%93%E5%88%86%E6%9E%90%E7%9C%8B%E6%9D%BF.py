# -*- coding: utf-8 -*-
"""THD DF 采购与发货产品数据看板
兼容版：不依赖 Plotly 或 XlsxWriter，采用 Streamlit 原生图表及内置 HTML 图表。
"""
from __future__ import annotations
import io
import re
from html import escape
from datetime import date
from pathlib import Path
import numpy as np
import pandas as pd
import streamlit as st

st.set_page_config(page_title="THD DF | 发货与仓库分析",page_icon="📦",layout="wide")
st.markdown("""<style>
.block-container{max-width:1600px;padding-top:1.4rem;padding-bottom:3rem}
[data-testid="stMetric"]{border:1px solid rgba(125,140,155,.25);border-radius:12px;padding:14px 15px;background:rgba(125,140,155,.055);min-height:100px}
[data-testid="stMetricValue"]{font-variant-numeric:tabular-nums;font-weight:650}
[data-testid="stSidebar"]{border-right:1px solid rgba(125,140,155,.19)}
</style>""",unsafe_allow_html=True)

COLS=["订单号","财务导入月份","订单创建日期","订单状态","SOQ #","供应商ID","发货截止日期","配送截止日期",
      "HD目的地仓代码","产品SKU","产品描述","产品编码","产品状态","下单数量","若未在此日期前送达则取消",
      "发货产品","供货价","总供货价","运营","下单数量合计","UPC Code","承运商选择","地址详情","DC Phone"]
CANCEL_DATE="若未在此日期前送达则取消"
DATES=["订单创建日期","发货截止日期","配送截止日期",CANCEL_DATE]
IDS=["订单号","供应商ID","SOQ #","HD目的地仓代码","产品SKU","产品编码","发货产品","UPC Code","DC Phone"]
MISSING="（未填写）"
GROUPS=["待履约","已发货/运输中","已送达","已关闭","已取消","其他/待核实"]
RISKS=["取消截止已过","配送截止已过","发货截止已过","今日或明日到期","3天内到期","时限正常","缺少适用截止日期","状态待核实","结束状态"]
ACTION=RISKS[:5]
PALETTE=["#e97524","#325c83","#25877a","#ad9048","#8b76aa","#c66064","#72925b","#6f8299","#d49b4a","#769cb4"]
RISK_COLORS=dict(zip(RISKS,["#ac2437","#d34b45","#df7341","#e99f31","#d5b951","#278a79","#8290a0","#8290a0","#6783a4"]))
METRICS=["下单数量","总供货金额","PO数"]

def txt(s):
    s=s.astype("string").str.strip()
    return s.mask(s.str.casefold().isin(["","nan","none","null","<na>","nat"]),pd.NA)

def ident(s):
    return txt(s).str.replace(r"^(\d+)\.0+$",r"\1",regex=True)

def num(s):
    return pd.to_numeric(txt(s).str.replace(r"^\((.*)\)$",r"-\1",regex=True).str.replace(r"[$,￥¥€£\s]","",regex=True),errors="coerce").astype(float)

def parse_date(s):
    raw=txt(s)
    val=pd.to_numeric(raw,errors="coerce")
    out=pd.Series(pd.NaT,index=s.index,dtype="datetime64[ns]")
    serial=raw.str.fullmatch(r"\d{5}(?:\.\d+)?",na=False)&val.between(20000,90000)
    compact=raw.str.fullmatch(r"\d{8}(?:\.0+)?",na=False)
    out.loc[serial]=pd.to_datetime(val.loc[serial],unit="D",origin="1899-12-30",errors="coerce")
    out.loc[compact]=pd.to_datetime(raw.loc[compact].str.replace(r"\.0+$","",regex=True),format="%Y%m%d",errors="coerce")
    other=~(serial|compact)
    norm=raw.loc[other].str.replace("年","-",regex=False).str.replace("月","-",regex=False).str.replace("日","",regex=False).str.rstrip("-")
    out.loc[other]=pd.to_datetime(norm,format="mixed",utc=True,errors="coerce").dt.tz_convert(None)
    return out.dt.normalize()

def parse_month(s):
    raw=txt(s)
    norm=raw.str.replace("年","-",regex=False).str.replace("月","",regex=False).str.replace("/","-",regex=False)
    norm=norm.str.replace(r"^(\d{4})\.(\d{1,2})$",r"\1-\2",regex=True)
    norm=norm.str.replace(r"^(\d{4})(\d{2})(?:\.0+)?$",r"\1-\2",regex=True)
    norm=norm.str.replace(r"^(\d{4})-(\d)$",r"\1-0\2",regex=True)
    good=norm.str.fullmatch(r"\d{4}-(0[1-9]|1[0-2])",na=False)
    o=pd.Series(pd.NA,index=s.index,dtype="string")
    o.loc[good]=norm.loc[good]
    o.loc[~good]=parse_date(norm.loc[~good]).dt.strftime("%Y-%m").astype("string")
    return o

def status_group(s):
    v=str(s).strip().casefold()
    mapping={
      "待履约":["open","new","pending","ordered","accepted","released","confirmed","processing","待处理","待发货","未发货","已下单","处理中","开放","待履约"],
      "已发货/运输中":["shipped","in transit","in-transit","已发货","运输中","已出库","dispatched"],
      "已送达":["delivered","received","已送达","已签收","签收","已收货"],
      "已关闭":["closed","complete","completed","关闭","已关闭","完成","已完成"],
      "已取消":["cancelled","canceled","cancel","void","voided","取消","已取消"]}
    return next((k for k,values in mapping.items() if v in values),"其他/待核实")

@st.cache_data(show_spinner=False)
def sheet_names(b,ext):
    with pd.ExcelFile(io.BytesIO(b),engine="xlrd" if ext==".xls" else "openpyxl") as x:
        return x.sheet_names

@st.cache_data(show_spinner=False)
def load_file(b,ext,sheet=None,header=0):
    if ext==".csv":
        e=None
        for enc in ("utf-8-sig","gb18030","utf-16","cp1252"):
            try:
                return pd.read_csv(io.BytesIO(b),dtype=str,encoding=enc,keep_default_na=False,sep=None,engine="python",header=header)
            except (UnicodeError,pd.errors.ParserError) as err:
                e=err
        raise ValueError(f"CSV 读取失败：{e}")
    return pd.read_excel(io.BytesIO(b),dtype=str,sheet_name=sheet if sheet is not None else 0,header=header,
                         keep_default_na=False,engine="xlrd" if ext==".xls" else "openpyxl")

def header_key(x):
    return re.sub(r"\s+","",str(x).replace("\ufeff","").strip()).casefold()

def standardize(raw,source):
    match={header_key(c):c for c in COLS}
    d=raw.rename(columns={c:match.get(header_key(c),str(c).strip()) for c in raw.columns})
    if d.columns.duplicated().any():
        raise ValueError("表头存在重复列名。")
    missing=[c for c in COLS if c not in d]
    if "订单号" in missing: raise ValueError("找不到「订单号」列，请核对表头所在行。")
    d=d.reindex(columns=COLS).copy()
    for c in COLS: d[c]=ident(d[c]) if c in IDS else txt(d[c])
    d=d.loc[d.notna().any(axis=1)].copy()
    d["来源"]=source
    return d,missing

def enrich(raw,mapping,asof):
    d=raw.copy().reset_index(drop=True)
    for c in DATES: d[c+"_解析"]=parse_date(d[c])
    d["财务月份"]=parse_month(d["财务导入月份"])
    d["创建月份"]=d["订单创建日期_解析"].dt.strftime("%Y-%m").astype("string")
    d["发货截止月份"]=d["发货截止日期_解析"].dt.strftime("%Y-%m").astype("string")
    d["数量"]=num(d["下单数量"])
    d["数值单价"]=num(d["供货价"])
    d["原始总供货额"]=num(d["总供货价"])
    d["推算供货额"]=d["数量"]*d["数值单价"]
    d["金额"]=d["原始总供货额"].combine_first(d["推算供货额"])
    d["金额来源"]=np.select([d["原始总供货额"].notna(),d["推算供货额"].notna()],["原始总供货价","数量×供货价"],default="缺失")
    d["金额差异"]=d["原始总供货额"].notna()&d["推算供货额"].notna()&(d["原始总供货额"]-d["推算供货额"]).abs().gt(.01)
    d["状态分组"]=d["订单状态"].fillna(MISSING).map(mapping).fillna("其他/待核实")
    d.loc[d["产品状态"].map(status_group).eq("已取消"),"状态分组"]="已取消"
    d["完全重复行"]=d.duplicated(subset=COLS,keep=False)
    today=pd.Timestamp(asof)
    for name,col in [("发货",DATES[1]),("配送",DATES[2]),("取消",CANCEL_DATE)]:
        d[f"距{name}截止(天)"]=(d[col+"_解析"]-today).dt.days
    d["计划发货天数"]=(d["发货截止日期_解析"]-d["订单创建日期_解析"]).dt.days
    d["计划配送天数"]=(d["配送截止日期_解析"]-d["订单创建日期_解析"]).dt.days
    d["计划运输天数"]=(d["配送截止日期_解析"]-d["发货截止日期_解析"]).dt.days
    active=d["状态分组"].isin(["待履约","已发货/运输中"])
    pending=d["状态分组"].eq("待履约")
    terminal=d["状态分组"].isin(["已送达","已关闭","已取消"])
    ship=d["距发货截止(天)"].where(pending)
    deliver=d["距配送截止(天)"]
    cancel=d["距取消截止(天)"]
    d["最近适用截止(天)"]=pd.concat([ship,deliver,cancel],axis=1).min(axis=1)
    close=d["最近适用截止(天)"]
    d["履约风险"]=np.select([terminal,~active,active&cancel.lt(0),active&deliver.lt(0),pending&ship.lt(0),
        active&close.between(0,1),active&close.between(2,3),active&close.isna()],
        ["结束状态","状态待核实","取消截止已过","配送截止已过","发货截止已过","今日或明日到期","3天内到期","缺少适用截止日期"],default="时限正常")
    return d

def sample():
    rng=np.random.default_rng(2027)
    today=pd.Timestamp(date.today())
    ship_products=["80A CHWA","120B CTH","150PB CHWA","30C CTH","2.0DPM AFY"]
    skus=["HDCX-80A-CHWA","HDCX-120B-CTH","HDCX-150PB-CHWA","HDCX-30C-CTH","HDCX-2.0DPM-AFY"]
    prices=[128.36,178.45,215.28,75.12,298.32]
    rows=[]
    for i in range(205):
        created=today-pd.Timedelta(days=int(rng.integers(0,365)))
        finance=created+pd.Timedelta(days=int(rng.integers(0,25)))
        pc=rng.choice(5,size=int(rng.integers(1,4)),replace=False)
        status=str(rng.choice(["Open","Shipped","Delivered","Closed","Cancelled"],p=[.18,.18,.32,.25,.07]))
        dc=str(rng.choice(["8615","5855","5640","5022","5840","5622"],p=[.22,.21,.18,.17,.12,.10]))
        carrier=str(rng.choice(["LTL","UPS Ground","TL"]))
        qs=rng.integers(6,95,size=len(pc))
        for j,q in zip(pc,qs):
            sd=created+pd.Timedelta(days=int(rng.integers(5,12)))
            dd=sd+pd.Timedelta(days=int(rng.integers(2,9)))
            row=dict.fromkeys(COLS,pd.NA)
            row.update({"订单号":f"DEMO-{i+100001}","财务导入月份":finance.strftime("%Y-%m"),"订单创建日期":created.strftime("%Y-%m-%d"),
                "订单状态":status,"供应商ID":"DEMO","发货截止日期":sd.strftime("%Y-%m-%d"),"配送截止日期":dd.strftime("%Y-%m-%d"),
                "HD目的地仓代码":dc,"产品SKU":skus[j],"产品描述":"演示产品","产品状态":"Active","下单数量":str(q),
                CANCEL_DATE:(dd+pd.Timedelta(days=3)).strftime("%Y-%m-%d"),"发货产品":ship_products[j],
                "供货价":str(prices[j]),"总供货价":str(round(q*prices[j],2)),"运营":str(rng.choice(["运营A","运营B","运营C"])),
                "下单数量合计":str(qs.sum()),"承运商选择":carrier})
            rows.append(row)
    return pd.DataFrame(rows)

def sumna(s): return s.sum(min_count=1)
def money(v): return "—" if pd.isna(v) else f"${v:,.2f}"
def count(v): return "—" if pd.isna(v) else f"{v:,.0f}" if float(v).is_integer() else f"{v:,.2f}"
def share(s,total):
    return s/total if pd.notna(total) and total!=0 else np.nan

def agg(d,keys):
    keys=list(keys) if isinstance(keys,(tuple,list)) else [keys]
    t=d.copy()
    for c in keys: t[c]=t[c].astype("string").fillna(MISSING)
    t["_风险PO"]=t["订单号"].where(t["履约风险"].isin(ACTION))
    t["_风险金额"]=t["金额"].where(t["履约风险"].isin(ACTION))
    out=t.groupby(keys,dropna=False,sort=False).agg(PO数=("订单号","nunique"),订单行数=("订单号","size"),
       下单数量=("数量",sumna),总供货金额=("金额",sumna),SKU数=("产品SKU","nunique"),
       发货产品数=("发货产品","nunique"),涉及DC数=("HD目的地仓代码","nunique"),
       风险PO数=("_风险PO","nunique"),风险金额=("_风险金额",sumna)).reset_index()
    out["下单量占比"]=share(out["下单数量"],sumna(d["数量"]))
    out["金额占比"]=share(out["总供货金额"],sumna(d["金额"]))
    out["平均单位供货额"]=out["总供货金额"].div(out["下单数量"].replace(0,np.nan))
    return out.sort_values("总供货金额",ascending=False,na_position="last")

def month_compare(d,month_col):
    out=agg(d,month_col)
    unknown=out[out[month_col]==MISSING].copy()
    known=out[out[month_col]!=MISSING].sort_values(month_col).copy()
    if not known.empty:
        period=pd.PeriodIndex(known[month_col],freq="M")
        for metric in ["下单数量","总供货金额"]:
            ref=known.set_index(month_col)[metric]
            for lag,label in [(1,"环比"),(12,"同比")]:
                prior=pd.Series(ref.reindex((period-lag).astype(str)).to_numpy(),index=known.index)
                known[metric+label]=known[metric].div(prior.replace(0,np.nan))-1
    return pd.concat([known,unknown],ignore_index=True)

def monthly_matrix(d,dimension,month_col,metric):
    # 月份列：只使用有效月份，并保留未知月份；年度总计直接用原始行聚合，
    # 防止 PO 数因跨月/跨产品重复计数。
    if d.empty: return pd.DataFrame(columns=[dimension,"合计"])
    a=agg(d,[dimension,month_col])
    matrix=a.pivot(index=dimension,columns=month_col,values=metric)
    months=sorted([c for c in matrix.columns if c!=MISSING])
    if MISSING in matrix: months.append(MISSING)
    matrix=matrix.reindex(columns=months)
    totals=agg(d,dimension).set_index(dimension)[metric]
    matrix["合计"]=totals.reindex(matrix.index)
    matrix=matrix.sort_values("合计",ascending=False,na_position="last").reset_index()
    # 总计行按月份直接聚合，PO 数在每月及全周期分别去重。
    monthly_total=agg(d,month_col).set_index(month_col)[metric]
    overall=d["订单号"].nunique() if metric=="PO数" else sumna(d["数量"] if metric=="下单数量" else d["金额"])
    total_row={dimension:"全部合计",**{m:monthly_total.get(m,np.nan) for m in months},"合计":overall}
    return pd.concat([matrix,pd.DataFrame([total_row])],ignore_index=True)

def po_summary(d):
    x=d[d["订单号"].notna()].copy()
    if x.empty:
        return pd.DataFrame(columns=["订单号","状态","下单数量","总供货金额"])
    x["_risk"]=x["履约风险"].map({k:i for i,k in enumerate(RISKS)})
    combine=lambda s:" / ".join(sorted(set(s.dropna().astype(str)))) or MISSING
    a=x.groupby("订单号",sort=False).agg(状态=("状态分组",lambda s:s.iloc[0] if s.nunique()==1 else "混合状态"),
       创建日期=("订单创建日期_解析","min"),财务月份=("财务月份",combine),
       DC仓=("HD目的地仓代码",combine),发货产品=("发货产品",combine),SKU数=("产品SKU","nunique"),
       下单数量=("数量",sumna),总供货金额=("金额",sumna),运营=("运营",combine),
       发货截止=("发货截止日期_解析","min"),配送截止=("配送截止日期_解析","min"),_risk=("_risk","min")).reset_index()
    a["履约风险"]=a["_risk"].map(dict(enumerate(RISKS)))
    return a.sort_values(["_risk","发货截止","总供货金额"],ascending=[True,True,False],na_position="last").drop(columns="_risk")

def display(df,height=380,metric=None):
    view=df.copy()
    cfg={}
    for c in view.columns:
        if c.endswith("占比") or c.endswith("环比") or c.endswith("同比"):
            cfg[c]=st.column_config.TextColumn(c)
            view[c]=view[c].map(lambda v:f"{v:.2%}" if pd.notna(v) and np.isfinite(v) else "—")
        elif c in ["总供货金额","平均单位供货额","数值单价","金额","原始总供货额","推算供货额","风险金额","最低供货价","最高供货价","价格差"]:
            cfg[c]=st.column_config.NumberColumn(c,format="$%.2f")
        elif metric=="总供货金额" and (re.fullmatch(r"\d{4}-\d{2}",str(c)) or c in ["合计",MISSING]):
            cfg[c]=st.column_config.NumberColumn(c,format="$%.2f")
        elif c in ["下单数量","数量","PO数","订单行数","SKU数","发货产品数","涉及DC数","风险PO数"]:
            if pd.api.types.is_numeric_dtype(view[c]):
                cfg[c]=st.column_config.NumberColumn(c,format="%g")
    st.dataframe(view,use_container_width=True,hide_index=True,column_config=cfg,height=height)

def bar_rows(df, dimension, metric, colors=None, show_share=False):
    """安全的 HTML 横向条形图，不依赖第三方绘图库。"""
    a=df[[dimension,metric]].dropna(subset=[metric]).copy()
    a=a[np.isfinite(a[metric].astype(float))]
    if a.empty:
        st.info("暂无数据。");return
    max_abs=float(a[metric].abs().max())
    denom=float(a.loc[a[metric]>0,metric].sum())
    rows=[]
    for i,(_,r) in enumerate(a.iterrows()):
        label=escape(str(r[dimension]))
        value=float(r[metric])
        pct=100*abs(value)/max_abs if max_abs else 0
        color=(colors or {}).get(str(r[dimension]),PALETTE[i%len(PALETTE)] if show_share else PALETTE[0])
        if value<0: color="#ac2437"
        number=money(value) if "金额" in metric else count(value)
        if show_share and denom>0:number+=f" · {value/denom:.1%}"
        rows.append(f'<div style="display:grid;grid-template-columns:minmax(95px,1.2fr) minmax(60px,2fr) minmax(78px,auto);gap:12px;align-items:center;margin:10px 0">'
           f'<span title="{label}" style="font-size:13px;overflow-wrap:anywhere">{label}</span>'
           f'<div style="height:17px;border-radius:4px;background:rgba(125,140,155,.13);overflow:hidden"><div style="height:100%;width:{pct:.2f}%;background:{color};border-radius:4px"></div></div>'
           f'<span style="text-align:right;font-size:12px;font-variant-numeric:tabular-nums;white-space:nowrap">{escape(number)}</span></div>')
    st.markdown('<div style="max-height:620px;overflow-y:auto;padding:3px 6px 12px 0">'+''.join(rows)+'</div>',unsafe_allow_html=True)

def rank(a,dimension,metric,n,title):
    st.markdown(f"**{title}**")
    top=a.dropna(subset=[metric]).nlargest(n,metric)
    bar_rows(top,dimension,metric)

def native_line(df,x,y):
    try:
        st.line_chart(df.set_index(x)[[y]],height=315,use_container_width=True)
    except Exception:
        # 某些极简环境无法加载 Streamlit 的图表组件，仍保留可核对数据。
        display(df[[x,y]],300)

def trend(a,month_col,metric,title,dimension=None):
    st.markdown(f"**{title}**")
    x=a[a[month_col]!=MISSING].sort_values(month_col)
    if x.empty or not x[metric].notna().any():
        st.info("暂无有效月份数据。");return
    try:
        if dimension:
            matrix=x.pivot(index=month_col,columns=dimension,values=metric).sort_index()
            st.line_chart(matrix,height=350,use_container_width=True)
        else:
            st.bar_chart(x.set_index(month_col)[[metric]],height=340,use_container_width=True)
    except Exception:
        if dimension:display(x[[month_col,dimension,metric]],350)
        else:display(x[[month_col,metric]],350)

def heatmap(matrix,metric):
    """自绘交叉分析热力图，空白保留，不需要 matplotlib 或 Plotly。"""
    if matrix.empty or not matrix.notna().any().any():
        st.info("暂无交叉数据。");return
    numeric=matrix.astype(float).to_numpy()
    finite=numeric[np.isfinite(numeric)]
    peak=float(max(abs(finite))) if finite.size else 0.0
    head=''.join(f'<th style="padding:9px 12px;white-space:nowrap;border-bottom:1px solid #a1a1aa">{escape(str(c))}</th>' for c in matrix.columns)
    rows=[]
    for idx,row in matrix.iterrows():
        cells=[]
        for val in row:
            if pd.isna(val) or not np.isfinite(float(val)):
                color="rgba(125,140,155,.09)";fg="inherit";label="—"
            else:
                v=float(val);ratio=min(1.0,abs(v)/peak) if peak else 0.0
                if v<0:
                    color=f"rgba(171,36,55,{0.12+ratio*.8:.3f})"
                else:
                    color=f"rgba(221,100,29,{0.10+ratio*.86:.3f})"
                fg="#fff" if ratio>.67 else "inherit"
                label=money(v) if "金额" in metric else count(v)
            cells.append(f'<td style="padding:10px 9px;text-align:right;white-space:nowrap;color:{fg};background:{color};border:2px solid transparent">{escape(label)}</td>')
        rows.append(f'<tr><th style="padding:8px;text-align:left;white-space:nowrap">{escape(str(idx))}</th>'+''.join(cells)+'</tr>')
    st.markdown('<div style="overflow:auto;max-height:650px"><table style="border-collapse:separate;border-spacing:3px;width:100%;font-size:12px"><thead><tr><th>产品 / DC</th>'+head+'</tr></thead><tbody>'+''.join(rows)+'</tbody></table></div>',unsafe_allow_html=True)

def safe_csv(df):
    x=df.copy()
    for c in x.select_dtypes(include=["string","object"]):
        x[c]=x[c].map(lambda v:"'"+v if isinstance(v,str) and v.startswith(("=","+","-","@")) else v)
    return x.to_csv(index=False).encode("utf-8-sig")

def excel_bytes(sheets):
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    b=io.BytesIO()
    with pd.ExcelWriter(b,engine="openpyxl") as writer:
        for sheet,df in sheets.items():
            # 防止用户源数据中的公式文本在 Excel 导出时被执行。
            safe=df.copy()
            for col in safe.select_dtypes(include=["string","object"]):
                safe[col]=safe[col].map(lambda v:"'"+v if isinstance(v,str) and v.startswith(("=","+","-","@")) else v)
            safe.to_excel(writer,index=False,sheet_name=sheet[:31])
            ws=writer.sheets[sheet[:31]]
            ws.freeze_panes="B2"
            if len(df.columns):ws.auto_filter.ref=ws.dimensions
            for cell in ws[1]:
                cell.font=Font(color="FFFFFF",bold=True)
                cell.fill=PatternFill("solid",fgColor="30516E")
                cell.alignment=Alignment(vertical="center")
            for i,c in enumerate(df.columns,1):
                width=min(42,max(13,len(str(c))*1.6,df[c].head(150).astype(str).str.len().max()+2 if len(df) else 0))
                ws.column_dimensions[get_column_letter(i)].width=width
                fmt=None
                if c.endswith("占比") or c.endswith("环比") or c.endswith("同比"):
                    fmt="0.00%"
                elif c in ["总供货金额","金额","风险金额","平均单位供货额","原始总供货额","推算供货额","最低供货价","最高供货价","价格差"] or ("金额" in sheet and (re.fullmatch(r"\d{4}-\d{2}",str(c)) or c in ["合计",MISSING])):
                    fmt="$#,##0.00"
                if fmt:
                    for col_cells in ws.iter_cols(min_col=i,max_col=i,min_row=2,max_row=ws.max_row):
                        for cell in col_cells:cell.number_format=fmt
    return b.getvalue()

st.title("THD DF｜采购与发货产品分析")
st.caption("兼容版 · 发货产品月度分析 · DFC 仓库订单分布 · PO 履约风险")
with st.sidebar:
    st.header("数据导入")
    files=st.file_uploader("上传 Excel / CSV（支持多个文件）",type=["xlsx","xls","csv"],accept_multiple_files=True)
    header_num=st.number_input("表头所在行",min_value=1,max_value=50,value=1,step=1)
    use_demo=st.checkbox("使用演示数据",False)

frames=[];missing_info=[]
if files:
    for i,file in enumerate(files):
        try:
            ext=Path(file.name).suffix.lower()
            b=file.getvalue()
            sheet=None if ext==".csv" else st.sidebar.selectbox(f"{file.name} · 工作表",sheet_names(b,ext),key=f"sheet_{i}")
            x,missing=standardize(load_file(b,ext,sheet,int(header_num)-1),file.name+(f" / {sheet}" if sheet is not None else ""))
            frames.append(x)
            if missing:missing_info.append(f"{file.name}：{', '.join(missing)}")
        except Exception as e:st.error(f"{file.name} 读取失败：{e}")
elif use_demo:
    x,_=standardize(sample(),"演示数据")
    frames=[x]
    st.warning("当前为模拟数据，并非真实采购记录。")
else:
    st.info("请在左侧上传原始 PO 报表，也可以勾选「使用演示数据」查看看板。")
    st.markdown("**需要的表头**")
    st.dataframe(pd.DataFrame(columns=COLS),use_container_width=True,hide_index=True)
    st.stop()
if not frames:
    st.error("没有可读取的订单数据。");st.stop()
raw=pd.concat(frames,ignore_index=True)
if raw.empty:st.warning("无有效订单行。");st.stop()
if missing_info:
    with st.expander("源文件缺失字段"):
        for item in missing_info:st.write(item)
with st.sidebar:
    st.header("统计口径")
    dedupe=st.checkbox("删除原始字段完全相同的行",False,help="仅对重复导入使用；默认保留全部订单行。")
    if dedupe:
        n=int(raw.duplicated(COLS).sum())
        raw=raw.drop_duplicates(COLS).reset_index(drop=True)
        st.caption(f"已移除 {n:,} 行")
    month_name=st.radio("月份口径",["财务导入月份","订单创建月份","计划发货截止月份"],index=0)
    month_col={"财务导入月份":"财务月份","订单创建月份":"创建月份","计划发货截止月份":"发货截止月份"}[month_name]
    asof=st.date_input("风险判断日期",value=date.today())
    status_map={}
    with st.expander("自定义订单状态映射"):
        st.caption("Closed 只表示关闭，不推定已经送达。")
        for i,s in enumerate(sorted(raw["订单状态"].fillna(MISSING).unique().tolist())):
            status_map[s]=st.selectbox(str(s),GROUPS,index=GROUPS.index(status_group(s)),key=f"status_{i}_{s}")
data=enrich(raw,status_map,asof)

with st.sidebar:
    st.header("全局筛选")
    filter_items=[(month_col,"月份"),("发货产品","发货产品"),("产品SKU","产品 SKU"),
        ("HD目的地仓代码","HD 目的地仓"),("状态分组","订单状态分组"),("订单状态","原始订单状态"),
        ("运营","运营负责人"),("供应商ID","供应商 ID"),("承运商选择","承运商"),("产品状态","产品状态"),("来源","文件来源")]
    selected={}
    for col,label in filter_items:
        opts=sorted(data[col].fillna(MISSING).astype(str).unique().tolist())
        selected[col]=st.multiselect(label,opts,default=[],key="filter_"+col,help="不选=全部")
    query=st.text_input("搜索订单号 / SKU / 发货产品 / SOQ / UPC")
    top_n=st.slider("排行榜显示数量",5,30,15,5)
    exclude_cancel=st.checkbox("全局排除明确取消订单行",False)
d=data.copy()
for col,opts in selected.items():
    if opts:d=d[d[col].fillna(MISSING).astype(str).isin(opts)]
if query.strip():
    mask=pd.Series(False,index=d.index)
    for col in ["订单号","产品SKU","发货产品","SOQ #","UPC Code","产品编码","产品描述"]:
        mask|=d[col].str.contains(query.strip(),case=False,regex=False,na=False)
    d=d[mask]
if exclude_cancel:d=d[~d["状态分组"].eq("已取消")]
if d.empty:st.warning("筛选后无数据，请调整筛选。");st.stop()

risk=d[d["履约风险"].isin(ACTION)]
valid=d[~d["状态分组"].eq("已取消")]
shipped_named=valid[valid["发货产品"].notna()]
st.caption(f"导入 {len(data):,} 行 ｜ 筛选 {len(d):,} 行 ｜ 月份口径：{month_name} ｜ 预警基准日：{asof}")
k=st.columns(5)
for c,label,val in zip(k,["采购 PO 数","下单数量","采购总供货金额","发货产品数","目的地 DC 数"],
    [count(d["订单号"].nunique()),count(sumna(d["数量"])),money(sumna(d["金额"])),count(d["发货产品"].nunique()),count(d["HD目的地仓代码"].nunique())]):
    c.metric(label,val)
k=st.columns(5)
for c,label,val in zip(k,["剔除取消后总供货额","已填发货产品数量*","已填发货产品金额*","活跃 PO","风险 PO"],
    [money(sumna(valid["金额"])),count(sumna(shipped_named["数量"])),money(sumna(shipped_named["金额"])),
     count(d[d["状态分组"].isin(["待履约","已发货/运输中"])]["订单号"].nunique()),count(risk["订单号"].nunique())]):
    c.metric(label,val)
st.caption("*按照非取消、发货产品已填写的订单行统计；数量用下单数量，不代表仓库实际出库或签收数量。")

tabs=st.tabs(["采购总览","发货产品月度分析","DFC 仓库下单分布","SKU 与价格","PO 履约预警","运营与物流","明细与导出","数据质量"])
monthly=month_compare(d,month_col)
dc=agg(d,"HD目的地仓代码")
dc["PO计数占比"]=share(dc["PO数"],dc["PO数"].sum())
sku=agg(d,"产品SKU")
operators=agg(d,"运营")
carrier=agg(d,"承运商选择")
po=po_summary(d)
detail_cols=COLS+["来源","财务月份","创建月份","发货截止月份","状态分组","数量","数值单价","原始总供货额","金额","金额来源",
      "距发货截止(天)","距配送截止(天)","距取消截止(天)","履约风险","完全重复行","金额差异"]

with tabs[0]:
    st.subheader("月度采购经营趋势")
    a,b=st.columns(2)
    with a:trend(monthly,month_col,"下单数量","月度采购下单量")
    with b:trend(monthly,month_col,"总供货金额","月度总供货价")
    display(monthly,360)
    c1,c2=st.columns(2)
    with c1:rank(dc,"HD目的地仓代码","总供货金额",top_n,"DFC 采购金额排名")
    with c2:
        st.markdown("**PO 状态分布（去重）**")
        p=po["状态"].value_counts().rename_axis("状态").reset_index(name="PO数")
        if not p.empty:bar_rows(p,"状态","PO数",show_share=True)
    st.markdown("**每天创建订单的金额与数量**")
    daily=d[d["订单创建日期_解析"].notna()].groupby("订单创建日期_解析").agg(下单数量=("数量",sumna),总供货金额=("金额",sumna),PO数=("订单号","nunique")).reset_index()
    if not daily.empty:
        m=st.radio("日趋势指标",METRICS,horizontal=True,key="daily_metric")
        native_line(daily,"订单创建日期_解析",m)

with tabs[1]:
    st.subheader("发货产品 · 每月发货量及总供货价")
    st.caption("以「发货产品」字段分组，默认财务导入月份。发货量为下单数量代理；没有实际发货日期和实发数量，不能认定实际出库。")
    left,right=st.columns([2,1])
    with left:
        mode=st.radio("发货统计范围",["发货产品已填写（排除取消）","已发货 / 运输中 / 已送达","自定义订单状态","全部已填写发货产品（含取消）"],index=0,key="ship_scope")
    with right:
        dimension=st.selectbox("分组维度",["发货产品","产品SKU"],key="ship_dim")
    sh=d[d[dimension].notna()].copy()
    if mode=="发货产品已填写（排除取消）":sh=sh[~sh["状态分组"].eq("已取消")&sh["发货产品"].notna()]
    elif mode=="已发货 / 运输中 / 已送达":sh=sh[sh["状态分组"].isin(["已发货/运输中","已送达"])&sh["发货产品"].notna()]
    elif mode=="自定义订单状态":
        choose=st.multiselect("选择订单状态分组",GROUPS,default=["已发货/运输中","已送达"],key="custom_ship_status")
        sh=sh[sh["状态分组"].isin(choose)&sh["发货产品"].notna()]
    else:sh=sh[sh["发货产品"].notna()]
    sa=agg(sh,dimension)
    sm=month_compare(sh,month_col)
    ship_qty=monthly_matrix(sh,dimension,month_col,"下单数量")
    ship_amt=monthly_matrix(sh,dimension,month_col,"总供货金额")
    ship_po=monthly_matrix(sh,dimension,month_col,"PO数")
    ship_long=agg(sh,[dimension,month_col])
    k=st.columns(4)
    for c,label,val in zip(k,["涉及发货产品","发货量（下单量）","总供货价","涉及 PO 数"],[count(sh["发货产品"].nunique()),count(sumna(sh["数量"])),money(sumna(sh["金额"])),count(sh["订单号"].nunique())]):c.metric(label,val)
    if sh.empty:st.info("该口径下暂无符合条件的发货产品记录。")
    a,b=st.columns(2)
    with a:trend(sm,month_col,"下单数量","发货产品月度数量趋势")
    with b:trend(sm,month_col,"总供货金额","发货产品月度金额趋势")
    st.markdown("**各发货产品月度发货量（横向汇总）**")
    st.caption("行末与底部为合计。空白表示该产品月份没有记录或数值缺失，而非确认发货为零。")
    display(ship_qty,410,metric="下单数量")
    st.download_button("导出产品月度发货量 CSV",safe_csv(ship_qty),"发货产品_月度发货数量.csv","text/csv",key="shipqty")
    st.markdown("**各发货产品月度总供货价（USD）**")
    display(ship_amt,410,metric="总供货金额")
    st.download_button("导出产品月度总供货价 CSV",safe_csv(ship_amt),"发货产品_月度总供货价.csv","text/csv",key="shipamt")
    a,b=st.columns(2)
    with a:rank(sa,dimension,"下单数量",top_n,"发货产品数量排名")
    with b:rank(sa,dimension,"总供货金额",top_n,"发货产品金额排名")
    st.markdown("**单个/多个发货产品月度对比**")
    choices=sa[dimension].tolist()
    choose=st.multiselect("选择产品",choices,default=choices[:min(5,len(choices))],key="ship_compare")
    metric=st.radio("对比指标",METRICS,horizontal=True,key="ship_metric")
    trend(ship_long[ship_long[dimension].isin(choose)],month_col,metric,"按产品分组的月度趋势",dimension=dimension)
    st.markdown("**发货产品 × 月份详细汇总**")
    display(ship_long.sort_values([month_col,"总供货金额"],ascending=[True,False]),440)
    st.markdown("**发货产品与原始采购 SKU 对应关系**")
    mapping=agg(sh,["发货产品","产品SKU"])
    display(mapping,330)
    st.caption("PO 数在分组内去重；同一 PO 涉及多个产品时，各产品 PO 数加总可能大于整体 PO 数。")

with tabs[2]:
    st.subheader("HD 目的地仓代码 · 下单分布")
    metric=st.radio("仓库分析指标",METRICS,horizontal=True,key="dc_metric")
    a,b=st.columns([1.25,1])
    with a:rank(dc,"HD目的地仓代码",metric,top_n,"DC 下单分布排行榜")
    with b:
        st.markdown("**DC 分布占比**")
        positive=dc[dc[metric]>0].nlargest(top_n,metric).copy()
        if not positive.empty:
            rest=dc[dc[metric]>0][~dc["HD目的地仓代码"].isin(positive["HD目的地仓代码"])]
            if not rest.empty:
                positive=pd.concat([positive,pd.DataFrame({"HD目的地仓代码":["其他DC"],metric:[rest[metric].sum()]})],ignore_index=True)
            bar_rows(positive,"HD目的地仓代码",metric,show_share=True)
    st.caption("PO 数分布是各 DC 涉及的去重 PO 数，占比为分仓计数口径；同一 PO 跨 DC 时各仓 PO 数不能相加当作全局 PO 数。分布占比图只显示正值。")
    st.markdown("**DFC 仓库综合分析**")
    display(dc,420)
    dc_qty=monthly_matrix(d,"HD目的地仓代码",month_col,"下单数量")
    dc_amt=monthly_matrix(d,"HD目的地仓代码",month_col,"总供货金额")
    dc_po=monthly_matrix(d,"HD目的地仓代码",month_col,"PO数")
    st.markdown("**各 DC 每月下单数量**")
    display(dc_qty,390,metric="下单数量")
    st.markdown("**各 DC 每月总供货价（USD）**")
    display(dc_amt,390,metric="总供货金额")
    with st.expander("各 DC 每月 PO 数"):
        display(dc_po,350)
    st.markdown("**DC 月度采购趋势**")
    dcs=dc["HD目的地仓代码"].tolist()
    dc_select=st.multiselect("选择目的地仓代码",dcs,default=dcs[:min(5,len(dcs))],key="dc_select")
    dc_long=agg(d,["HD目的地仓代码",month_col])
    trend(dc_long[dc_long["HD目的地仓代码"].isin(dc_select)],month_col,metric,"仓库月度下单对比",dimension="HD目的地仓代码")
    st.markdown("**发货产品 × DFC 仓库交叉分析**")
    st.caption("可以快速看出每个发货产品被哪些 DFC 仓库采购。按当前全局筛选的 PO 订单行统计。")
    cross_product=st.selectbox("产品交叉维度",["发货产品","产品SKU"],key="cross_dim")
    cross_metric=st.radio("交叉指标",METRICS,horizontal=True,key="cross_metric")
    cross=agg(d,[cross_product,"HD目的地仓代码"])
    top_products=agg(d,cross_product).nlargest(top_n,cross_metric)[cross_product]
    top_dcs=dc.nlargest(top_n,cross_metric)["HD目的地仓代码"]
    cross_pivot=cross.pivot(index=cross_product,columns="HD目的地仓代码",values=cross_metric)
    heatmap(cross_pivot.reindex(index=top_products.tolist(),columns=top_dcs.tolist()),cross_metric)
    display(cross_pivot.reset_index(),420,metric=cross_metric)
    st.download_button("下载产品 × DC 分布 CSV",safe_csv(cross_pivot.reset_index()),"产品_DC_分布.csv","text/csv",key="cross_export")
    with st.expander("DC 联系方式及地址"):
        display(d[["HD目的地仓代码","地址详情","DC Phone"]].drop_duplicates(),300)

with tabs[3]:
    st.subheader("SKU 采购贡献与价格差异")
    a,b=st.columns(2)
    with a:rank(sku,"产品SKU","下单数量",top_n,"SKU 下单量排名")
    with b:rank(sku,"产品SKU","总供货金额",top_n,"SKU 总供货价排名")
    abc=sku.copy()
    good=abc["总供货金额"].notna()&abc["总供货金额"].ge(0)&abc["产品SKU"].ne(MISSING)
    denom=abc.loc[good,"总供货金额"].sum()
    abc["累计金额占比"]=np.nan;abc["ABC等级"]="未分类"
    if denom>0:
        w=abc.loc[good,"总供货金额"]/denom
        abc.loc[good,"累计金额占比"]=w.cumsum()
        abc.loc[good,"ABC等级"]=np.select([(w.cumsum()-w).lt(.8),(w.cumsum()-w).lt(.95)],["A","B"],default="C")
    display(abc,410)
    st.caption("ABC 以采购供货金额为口径：累计约 80% 为 A、约 95% 为 B、其余 C；跨阈值 SKU 归前一类。")
    st.markdown("**SKU 月度数量**")
    sku_qty=monthly_matrix(d,"产品SKU",month_col,"下单数量")
    sku_amt=monthly_matrix(d,"产品SKU",month_col,"总供货金额")
    display(sku_qty,350)
    st.markdown("**SKU 月度总供货价**")
    display(sku_amt,350,metric="总供货金额")
    st.markdown("**同 SKU 供货价差异**")
    p=d[d["产品SKU"].notna()&d["数值单价"].notna()].groupby("产品SKU").agg(
        最低供货价=("数值单价","min"),最高供货价=("数值单价","max"),供货价种类=("数值单价","nunique"),PO数=("订单号","nunique")).reset_index()
    p["价格差"]=p["最高供货价"]-p["最低供货价"]
    display(p.sort_values("价格差",ascending=False),350)

with tabs[4]:
    st.subheader("PO 履约预警")
    st.caption("依照订单状态 × 计划截止日期判断风险，不代表实际迟交或 Fill Rate / OTIF。")
    k=st.columns(5)
    for c,r in zip(k,ACTION):
        x=d[d["履约风险"].eq(r)]
        c.metric(r,count(x["订单号"].nunique()),help=f"涉及金额 {money(sumna(x['金额']))}")
    ragg=agg(d,"履约风险")
    a,b=st.columns([1,1])
    with a:
        rs=ragg.assign(_sort=ragg["履约风险"].map({k:i for i,k in enumerate(RISKS)})).sort_values("_sort")
        bar_rows(rs,"履约风险","订单行数",colors=RISK_COLORS)
    with b:display(ragg,370)
    types=st.multiselect("选择预警类型",RISKS,default=ACTION,key="risk_select")
    risk_work=d[d["履约风险"].isin(types)].copy()
    risk_work["_rank"]=risk_work["履约风险"].map({k:i for i,k in enumerate(RISKS)})
    risk_work=risk_work.sort_values(["_rank","最近适用截止(天)","金额"],ascending=[True,True,False])
    rcols=["订单号","订单状态","发货产品","产品SKU","HD目的地仓代码","数量","金额","运营","发货截止日期","配送截止日期",CANCEL_DATE,
          "距发货截止(天)","距配送截止(天)","距取消截止(天)","履约风险"]
    display(risk_work[rcols],500)
    st.download_button("导出预警 PO 明细",safe_csv(risk_work[rcols]),"PO_履约预警.csv","text/csv")
    k=st.columns(3)
    for c,r in zip(k,["计划发货天数","计划配送天数","计划运输天数"]):
        x=d[r].where(d[r]>=0).median()
        c.metric(r,"—" if pd.isna(x) else f"{x:.1f} 天",help="计划时长中位数，不是实际运输时间")

with tabs[5]:
    st.subheader("运营负责人及承运商")
    a,b=st.columns(2)
    with a:rank(operators,"运营","总供货金额",top_n,"运营负责采购金额")
    with b:rank(operators,"运营","风险PO数",top_n,"运营负责风险 PO")
    display(operators,390)
    op_month=agg(d,["运营",month_col])
    trend(op_month,month_col,"总供货金额","运营月度采购额",dimension="运营")
    st.markdown("**承运商下单分布**")
    a,b=st.columns([1,1.2])
    with a:rank(carrier,"承运商选择","下单数量",top_n,"运输方式/承运商数量")
    with b:display(carrier,370)

with tabs[6]:
    st.subheader("PO 订单汇总及明细")
    display(po,430)
    show=st.multiselect("选择明细展示列",detail_cols,default=["订单号","财务导入月份","订单创建日期","订单状态","发货产品",
       "产品SKU","HD目的地仓代码","下单数量","供货价","总供货价","金额","运营","履约风险"],key="detail_cols")
    if show:display(d[show],500)
    a,b=st.columns(2)
    with a:st.download_button("导出筛选明细 CSV",safe_csv(d[detail_cols]),"THD_DF_PO_订单明细.csv","text/csv",use_container_width=True)
    with b:st.download_button("导出 PO 汇总 CSV",safe_csv(po),"THD_DF_PO_汇总.csv","text/csv",use_container_width=True)
    st.markdown("**综合 Excel 分析报告**")
    st.caption("包含发货产品数量/金额月度矩阵、产品月度明细、DC 数量/金额/PO 分布、交叉分布、SKU 分析、PO 汇总与预警。发货产品报告遵循第二个标签页内的独立统计范围。")
    if st.button("生成 Excel 综合报告",type="primary"):
        try:
            export=excel_bytes({"原始订单明细":d[detail_cols],"PO汇总":po,"月度采购分析":monthly,
              "发货产品汇总":sa,"发货产品数量":ship_qty,"发货产品金额":ship_amt,"发货产品PO数":ship_po,
              "发货产品月度明细":ship_long,"DC汇总":dc,"DC月度数量":dc_qty,"DC月度金额":dc_amt,"DC月度PO数":dc_po,
              "产品DC交叉分布":cross_pivot.reset_index(),"产品DC长表":cross,"SKU分析":abc,"SKU月度数量":sku_qty,
              "SKU月度金额":sku_amt,"SKU供货价差异":p,"运营分析":operators,"承运商分析":carrier,"履约风险":risk[detail_cols]})
            st.download_button("下载综合 Excel 报告",export,"THD_DF_综合分析报告.xlsx","application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        except Exception as e:st.error(f"Excel 生成失败：{e}。如超过 Excel 单表行数上限，可使用 CSV 导出。")

with tabs[7]:
    st.subheader("数据质量与统计规则")
    rules=[
      ("订单号为空",d["订单号"].isna(),"不计入 PO 数，但其有效数量、金额仍计入。"),
      ("发货产品为空",d["发货产品"].isna(),"发货产品专页不计入，其他分析仍保留。"),
      ("产品SKU为空",d["产品SKU"].isna(),"核对 SKU 字段。"),
      ("目的地仓为空",d["HD目的地仓代码"].isna(),"分配至未填写分类。"),
      ("数量缺失/异常",d["数量"].isna()|d["数量"].lt(0)|d["数量"].mod(1).abs().gt(1e-8),"数量应为非负整数；保留原始数据供检查。"),
      ("总供货价缺失",d["原始总供货额"].isna(),"可计算时，使用下单数量 × 供货价。"),
      ("供货额无法计算",d["金额"].isna(),"金额缺失不当作 0。"),
      ("总额与数量×单价差异",d["金额差异"],"差异超过 $0.01 时保留原始总供货价，并显示异常。"),
      ("财务月份无法解析",d["财务月份"].isna(),"检查是否包含完整年份和月份。"),
      ("创建日期无法解析",d["订单创建日期_解析"].isna(),"用于创建月份和日期趋势。"),
      ("完全重复行",d["完全重复行"],"默认不删除，确认重复导入后才在侧栏勾选去重。"),
      ("订单状态待核实",d["状态分组"].eq("其他/待核实"),"侧栏支持自定义状态映射。"),
      ("截止日期逻辑异常",d[["计划发货天数","计划配送天数","计划运输天数"]].lt(0).any(axis=1),"截止日期早于创建日或发货截止晚于配送截止。")]
    quality=pd.DataFrame([{"检查项":n,"涉及行数":int(mask.sum()),"说明":note} for n,mask,note in rules])
    display(quality,470)
    item=st.selectbox("查看异常明细",[r[0] for r in rules],key="quality_item")
    mask=next(m for n,m,_ in rules if n==item)
    display(d.loc[mask,detail_cols],410)
    st.download_button("导出异常明细",safe_csv(d.loc[mask,detail_cols]),"THD_DF_数据异常.csv","text/csv")
    st.markdown("""
**统计规则**
- PO 数按订单号去重；数量汇总使用下单数量，不累加可能每行重复的下单数量合计。
- 总供货金额优先采用原始总供货价；缺失时才以数量 × 供货价推算。
- 发货产品是分组维度；其发货量为下单数量代理，月度默认为财务导入月份。计划发货截止月份并非实际发货月份。
- 默认发货产品分析排除明确取消。看板提供独立状态筛选，Closed 仅表示已关闭。
- DC、SKU、运营之间的 PO 数分组加总可能重复；矩阵「合计」为该维度重新聚合所得。
- 上传多个文件时，请避免重叠全量快照。仅可选删除所有原始字段完全一致的行。
- 金额为 USD 采购供货金额，不是终端 GMV、回款或毛利。原始源表不存在实际出库数量、实际发货与签收日期，无法直接计算实际实发量、OTIF 和实际迟交率。
""")
