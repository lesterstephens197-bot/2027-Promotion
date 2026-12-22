import io
import numpy as np
import pandas as pd
import streamlit as st

st.set_page_config(page_title="THD Promotion Pricing Workbench", layout="wide")
st.title("THD Promotion Pricing Workbench")
st.caption("可编辑核价｜SSKU价格组分析｜同款多链接价格比较｜13%毛利率控制")

# Exact headers from the uploaded workbook
C = {
 "listing":"链接","brand":"Brand","sku":"公司SKU","dc":"DC SKU","product":"产品名称",
 "owner":"运营人员","model":"MFG Model #","vendor":"Vendor SKU","omsid":"OMSID",
 "url":"前台链接","imu_price":"目标IMU对应促销前台价\n公式：促销前台价=促销供货价/(1-目标IMU)",
 "imu":"目标\nIMU%","retail":"提报前台售价","off":"售价OFF","ssku":"SSKU","upc":"UPC",
 "unit_cost":"产品成本价\nUSD","freight":"头程运费\nUSD","ddp":"DDP\nUSD",
 "initial_cost":"初始Cost\nUSD","initial_retail":"初始Retail Price\nUSD",
 "promo_cost":"促销Cost\nUSD","discount":"Cost折扣","units":"销售数",
 "sales_rmb":"销售收入RMB","unit_cost_rmb":"产品成本价\nRMB","freight_rmb":"头程运费\nRMB",
 "commission_rate":"平台佣金率","commission":"平台佣金\nRMB","return_rate":"退货率",
 "return_cost":"退货成本\nRMB","ad_rate":"广告费率","ad_cost":"广告费成本\nRMB",
 "service_rate":"售后率","service_cost":"售后成本\nRMB","total_cost":"成本小计",
 "profit":"利润额","margin":"利润率"
}
NUM = ["imu","retail","off","unit_cost","freight","ddp","initial_cost","initial_retail",
       "promo_cost","discount","units","sales_rmb","unit_cost_rmb","freight_rmb",
       "commission_rate","commission","return_rate","return_cost","ad_rate","ad_cost",
       "service_rate","service_cost","total_cost","profit","margin","imu_price"]

def read_xlsx(f):
    d=pd.read_excel(f, sheet_name=0)
    missing=[v for v in C.values() if v not in d.columns]
    if missing: raise ValueError("缺少必要列："+", ".join(missing))
    for c in NUM: d[C[c]]=pd.to_numeric(d[C[c]],errors="coerce")
    for c in ["listing","brand","sku","product","owner","model","vendor","omsid","url","ssku","upc","dc"]:
        d[C[c]]=d[C[c]].fillna("").astype(str).str.strip()
    d["核价行ID"]=np.arange(1,len(d)+1)
    return d

def calc(d, fx, target, funding, funding_base):
    x=d.copy()
    # Editable cost and discount fields drive promo cost. Promo Cost can also be edited directly.
    x["计算Promo Cost USD"]=x[C["initial_cost"]]*(1-x[C["discount"]])
    x["计算Promo Cost USD"]=x["计算Promo Cost USD"].where(x[C["discount"]].notna(),x[C["promo_cost"]])
    # If the user edits promo cost directly in the editor, it is used as the final input.
    x["计算Promo Cost USD"]=x[C["promo_cost"]].where(x[C["promo_cost"]].notna(),x["计算Promo Cost USD"])
    x["销售收入RMB"]=x["计算Promo Cost USD"]*fx*x[C["units"]].fillna(1)
    x["产品成本RMB"]=x[C["unit_cost"]]*fx*x[C["units"]].fillna(1)
    x["头程RMB"]=x[C["freight"]]*fx*x[C["units"]].fillna(1)
    x["佣金RMB"]=x["计算Promo Cost USD"]*fx*x[C["units"]].fillna(1)*x[C["commission_rate"]]
    x["退货成本RMB"]=x["销售收入RMB"]*x[C["return_rate"]]
    x["广告费RMB"]=x["销售收入RMB"]*x[C["ad_rate"]]
    x["售后成本RMB"]=x["销售收入RMB"]*x[C["service_rate"]]
    base=x[C["initial_cost"]] if funding_base=="Initial Cost" else x["计算Promo Cost USD"]
    x["Promo Funding RMB"]=base*funding*fx*x[C["units"]].fillna(1)
    x["总成本RMB"]=x["产品成本RMB"]+x["头程RMB"]+x["佣金RMB"]+x["退货成本RMB"]+x["广告费RMB"]+x["售后成本RMB"]+x["Promo Funding RMB"]
    x["利润RMB"]=x["销售收入RMB"]-x["总成本RMB"]
    x["实时毛利率"]=np.where(x["销售收入RMB"]>0,x["利润RMB"]/x["销售收入RMB"],np.nan)
    x["毛利差距"]=x["实时毛利率"]-target
    x["核价状态"]=np.select([x["实时毛利率"]>=target,x["实时毛利率"]>=target-.02],["达标","临界（低于目标0-2pct）"],default="不达标")
    # Min promo cost under target margin; variable expenses apply to revenue.
    var=x[C["commission_rate"]]+x[C["return_rate"]]+x[C["ad_rate"]]+x[C["service_rate"]]
    fixed=x[C["unit_cost"]]+x[C["freight"]]+(x[C["initial_cost"]] if funding_base=="Initial Cost" else 0)*funding
    denom=1-var-target
    if funding_base=="Promo Cost": denom=denom-funding
    x["达标最低Promo Cost USD"]=np.where(denom>0,fixed/denom,np.nan)
    x["最大Cost折扣"]=1-x["达标最低Promo Cost USD"]/x[C["initial_cost"]]
    x["建议最低前台价USD"]=np.where((1-x[C["imu"]])>0,x["达标最低Promo Cost USD"]/(1-x[C["imu"]]),np.nan)
    return x

def price_group_key(row, mode):
    if mode=="SSKU":
        return row[C["ssku"]] if row[C["ssku"]] else "未填写SSKU"
    return " | ".join([row[C["brand"]],row[C["sku"]]])

def export_xlsx(df, groups, pairs):
    b=io.BytesIO()
    with pd.ExcelWriter(b,engine="openpyxl") as w:
        df.to_excel(w,index=False,sheet_name="逐链接核价")
        groups.to_excel(w,index=False,sheet_name="SSKU价格组")
        pairs.to_excel(w,index=False,sheet_name="同款链接对比")
    return b.getvalue()

with st.sidebar:
    st.header("全局核价参数")
    file=st.file_uploader("上传THD原始核价表",type=["xlsx"])
    fx=st.number_input("汇率 RMB/USD",min_value=.01,value=6.70,step=.01,format="%.4f")
    target=st.number_input("毛利率底线",min_value=0.0,max_value=.95,value=.13,step=.01,format="%.2%")
    st.divider()
    st.subheader("Promo Funding情景")
    funding=st.number_input("Funding比例",min_value=0.0,max_value=1.0,value=0.0,step=.01,format="%.2%")
    funding_base=st.selectbox("Funding计提基数",["Initial Cost","Promo Cost"])
    st.caption("请按公司实际活动规则设置。原表未单独列Promo Funding，默认0%。")

if file is None:
    st.info("上传原始Excel后进入可编辑工作台。")
    st.markdown("**工作台能力**：直接编辑SSKU、提报售价、初始Cost、Promo Cost、Cost折扣、佣金/退货/广告/售后费率；系统自动重算毛利，并分析SSKU价格组及同款不同链接价差。")
    st.stop()
try: source=read_xlsx(file)
except Exception as e:
    st.error(str(e)); st.stop()

st.success(f"成功读取 {len(source)} 条链接记录")
# Initial filtering
with st.expander("筛选",expanded=True):
    f1,f2,f3=st.columns(3)
    brands=sorted(source[C["brand"]].unique())
    owners=sorted(source[C["owner"]].unique())
    prods=sorted(source[C["product"]].unique())
    bsel=f1.multiselect("Brand",brands,default=brands)
    osel=f2.multiselect("运营人员",owners,default=owners)
    psel=f3.multiselect("产品名称",prods,default=prods)
d=source[source[C["brand"]].isin(bsel)&source[C["owner"]].isin(osel)&source[C["product"]].isin(psel)].copy()

st.subheader("1. 逐链接可编辑核价表")
st.caption("浅色字段可编辑。建议先检查/补齐SSKU，再调整前台售价、Promo Cost、折扣和各项费率。编辑后点击表格外区域即可触发重算。")
edit_cols=["核价行ID",C["listing"],C["brand"],C["sku"],C["product"],C["model"],C["omsid"],C["url"],C["ssku"],
 C["retail"],C["initial_cost"],C["initial_retail"],C["promo_cost"],C["discount"],C["imu"],
 C["commission_rate"],C["return_rate"],C["ad_rate"],C["service_rate"],C["units"]]
editable=d[edit_cols].copy()
edited=st.data_editor(editable,use_container_width=True,hide_index=True,num_rows="fixed",
 disabled=["核价行ID",C["listing"],C["brand"],C["sku"],C["product"],C["model"],C["omsid"],C["url"]],
 column_config={
 C["ssku"]:st.column_config.TextColumn("SSKU（可调整分组）"),
 C["retail"]:st.column_config.NumberColumn("提报前台售价($)",format="$%.2f"),
 C["initial_cost"]:st.column_config.NumberColumn("Initial Cost($)",format="$%.2f"),
 C["initial_retail"]:st.column_config.NumberColumn("Initial Retail($)",format="$%.2f"),
 C["promo_cost"]:st.column_config.NumberColumn("Promo Cost($)",format="$%.2f"),
 C["discount"]:st.column_config.NumberColumn("Cost折扣",format="%.2%"),
 C["imu"]:st.column_config.NumberColumn("目标IMU",format="%.2%"),
 C["commission_rate"]:st.column_config.NumberColumn("佣金率",format="%.2%"),
 C["return_rate"]:st.column_config.NumberColumn("退货率",format="%.2%"),
 C["ad_rate"]:st.column_config.NumberColumn("广告费率",format="%.2%"),
 C["service_rate"]:st.column_config.NumberColumn("售后率",format="%.2%"),
 C["units"]:st.column_config.NumberColumn("销售数",min_value=1,step=1)
})
# Preserve edited values by row ID
for col in edit_cols:
    if col in edited.columns and col not in ["核价行ID"]:
        d[col]=edited[col].values
for col in [C["retail"],C["initial_cost"],C["initial_retail"],C["promo_cost"],C["discount"],C["imu"],C["commission_rate"],C["return_rate"],C["ad_rate"],C["service_rate"],C["units"]]:
    d[col]=pd.to_numeric(d[col],errors="coerce")
r=calc(d,fx,target,funding,funding_base)

# KPIs
n=len(r); passn=int((r["实时毛利率"]>=target).sum()); failn=int((r["实时毛利率"]<target).sum())
k1,k2,k3,k4,k5=st.columns(5)
k1.metric("链接数",n); k2.metric("毛利达标",passn); k3.metric("未达标",failn)
k4.metric("达标率",f"{passn/n:.1%}" if n else "—")
k5.metric("平均毛利率",f"{r['实时毛利率'].mean():.2%}" if n else "—")

st.subheader("2. SSKU价格组合理性分析")
st.caption("按SSKU归组；空白SSKU单独列为未填写，不会擅自合并。系统比较同组前台售价、促销Cost、毛利率及链接数量。")
g=r.copy()
g["分析分组"]=g.apply(lambda z:price_group_key(z,"SSKU"),axis=1)
g["SSKU为空"]=g[C["ssku"]].eq("")
grp=g.groupby("分析分组",dropna=False).agg(
 链接数=(C["omsid"],"count"),
 产品=("产品名称","first"),
 公司SKU=(C["sku"],"first"),
 SSKU=(C["ssku"],"first"),
 最低前台价=(C["retail"],"min"),
 最高前台价=(C["retail"],"max"),
 平均前台价=(C["retail"],"mean"),
 最低PromoCost=("计算Promo Cost USD","min"),
 最高PromoCost=("计算Promo Cost USD","max"),
 平均毛利率=("实时毛利率","mean"),
 最低毛利率=("实时毛利率","min")
).reset_index()
grp["前台价差"]=grp["最高前台价"]-grp["最低前台价"]
grp["前台价差比例"]=np.where(grp["最低前台价"]>0,grp["前台价差"]/grp["最低前台价"],np.nan)
grp["组内价格判断"]=np.select(
 [grp["链接数"]<2,grp["前台价差比例"]<=.03,grp["前台价差比例"]<=.10],
 ["单链接组/无法横向判断","价差≤3%：价格接近","价差3%-10%：建议检查定位"],
 default="价差>10%：重点复核"
)
grp["毛利判断"]=np.where(grp["最低毛利率"]<target,"组内存在低于毛利底线链接","组内毛利均达标")
st.dataframe(grp[["分析分组","链接数","产品","公司SKU","SSKU","最低前台价","最高前台价","前台价差","前台价差比例","最低PromoCost","最高PromoCost","平均毛利率","最低毛利率","组内价格判断","毛利判断"]].style.format({
 "最低前台价":"${:.2f}","最高前台价":"${:.2f}","前台价差":"${:.2f}","前台价差比例":"{:.1%}",
 "最低PromoCost":"${:.2f}","最高PromoCost":"${:.2f}","平均毛利率":"{:.2%}","最低毛利率":"{:.2%}"
}),use_container_width=True,hide_index=True)

st.subheader("3. 同款产品不同链接价格差异")
st.caption("默认以 Brand + 公司SKU 识别同款产品；如果同一公司SKU实际包含不同型号，请先检查型号字段。可通过编辑SSKU将确属同组的链接归入同一价格组。")
p=r.copy()
p["同款分组"]=p[C["brand"]].astype(str)+" | "+p[C["sku"]].astype(str)
pair_rows=[]
for key,sub in p.groupby("同款分组"):
    if len(sub)<2: continue
    sub=sub.sort_values(C["retail"])
    lo=sub.iloc[0]; hi=sub.iloc[-1]
    prices=sub[C["retail"]].dropna()
    pair_rows.append({
      "同款产品":key,"链接数量":len(sub),"最低价OMSID":lo[C["omsid"]],"最低前台价":lo[C["retail"]],
      "最高价OMSID":hi[C["omsid"]],"最高前台价":hi[C["retail"]],
      "价格差":hi[C["retail"]]-lo[C["retail"]],
      "价差比例":(hi[C["retail"]]-lo[C["retail"]])/lo[C["retail"]] if lo[C["retail"]]>0 else np.nan,
      "平均售价":prices.mean(),"最低毛利率":sub["实时毛利率"].min(),"最高毛利率":sub["实时毛利率"].max(),
      "SSKU数量":sub[C["ssku"]].replace("",np.nan).nunique()
    })
pairs=pd.DataFrame(pair_rows)
if len(pairs):
    st.dataframe(pairs.style.format({"最低前台价":"${:.2f}","最高前台价":"${:.2f}","价格差":"${:.2f}","价差比例":"{:.1%}","平均售价":"${:.2f}","最低毛利率":"{:.2%}","最高毛利率":"{:.2%}"}),use_container_width=True,hide_index=True)
else: st.info("当前筛选范围内没有识别到包含至少两条链接的同款组。")

st.subheader("4. 逐链接毛利风险与价格建议")
risk=r[r["实时毛利率"]<target].sort_values("实时毛利率")
risk_cols=[C["brand"],C["sku"],C["omsid"],C["ssku"],C["retail"],"计算Promo Cost USD","实时毛利率","达标最低Promo Cost USD","最大Cost折扣","建议最低前台价USD","核价状态"]
st.dataframe(risk[risk_cols].rename(columns={C["brand"]:"Brand",C["sku"]:"公司SKU",C["omsid"]:"OMSID",C["ssku"]:"SSKU",C["retail"]:"提报售价", "计算Promo Cost USD":"计算Promo Cost"}).style.format({
 "提报售价":"${:.2f}","计算Promo Cost":"${:.2f}","实时毛利率":"{:.2%}","达标最低Promo Cost USD":"${:.2f}","最大Cost折扣":"{:.2%}","建议最低前台价USD":"${:.2f}"
}),use_container_width=True,hide_index=True)

st.subheader("5. 导出")
st.download_button("下载完整分析Excel（逐链接核价 / SSKU价格组 / 同款链接对比）",
 data=export_xlsx(r,grp,pairs),file_name="THD_Promotion_Workbench_Analysis.xlsx",
 mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
st.caption("价格判断阈值为工作台的初始分析规则：组内价差≤3%视为接近，3%-10%建议检查定位，>10%重点复核。该阈值可根据THD品类定价策略调整。利润计算为情景测算，Promo Funding计提口径须按财务政策确认。")
