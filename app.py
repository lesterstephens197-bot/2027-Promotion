import io
import numpy as np
import pandas as pd
import streamlit as st

# =========================================================
# 1. 页面配置
# =========================================================

st.set_page_config(
    page_title="THD Promotion Pricing Workbench",
    page_icon="📊",
    layout="wide"
)

st.title("THD Promotion Pricing Workbench")
st.caption(
    "THD促销核价管理系统 | 可编辑核价 | SSKU价格组分析 | "
    "同款多链接价格对比 | 13%毛利率控制"
)

# =========================================================
# 2. 原始Excel字段
# =========================================================

C = {
    "listing": "链接",
    "brand": "Brand",
    "sku": "公司SKU",
    "dc": "DC SKU",
    "product": "产品名称",
    "owner": "运营人员",
    "model": "MFG Model #",
    "vendor": "Vendor SKU",
    "omsid": "OMSID",
    "url": "前台链接",
    "imu_price": "目标IMU对应促销前台价\n公式：促销前台价=促销供货价/(1-目标IMU)",
    "imu": "目标\nIMU%",
    "retail": "提报前台售价",
    "off": "售价OFF",
    "ssku": "SSKU",
    "upc": "UPC",
    "unit_cost": "产品成本价\nUSD",
    "freight": "头程运费\nUSD",
    "ddp": "DDP\nUSD",
    "initial_cost": "初始Cost\nUSD",
    "initial_retail": "初始Retail Price\nUSD",
    "promo_cost": "促销Cost\nUSD",
    "discount": "Cost折扣",
    "units": "销售数",
    "commission_rate": "平台佣金率",
    "return_rate": "退货率",
    "ad_rate": "广告费率",
    "service_rate": "售后率"
}

NUMERIC_FIELDS = [
    "imu", "retail", "off", "unit_cost", "freight", "ddp",
    "initial_cost", "initial_retail", "promo_cost", "discount",
    "units", "commission_rate", "return_rate", "ad_rate",
    "service_rate"
]

# =========================================================
# 3. 数据读取
# =========================================================

def load_excel(file):

    df = pd.read_excel(file, sheet_name=0)

    required = list(C.values())
    missing = [col for col in required if col not in df.columns]

    if missing:
        raise ValueError(
            "Excel缺少以下必要字段：\n" + "\n".join(missing)
        )

    for field in NUMERIC_FIELDS:
        col = C[field]
        df[col] = pd.to_numeric(df[col], errors="coerce")

    text_fields = [
        "listing", "brand", "sku", "dc", "product",
        "owner", "model", "vendor", "omsid",
        "url", "ssku", "upc"
    ]

    for field in text_fields:
        df[C[field]] = (
            df[C[field]]
            .fillna("")
            .astype(str)
            .str.strip()
        )

    df["核价行ID"] = range(1, len(df) + 1)

    return df.reset_index(drop=True)


# =========================================================
# 4. 毛利计算
# =========================================================

def calculate(df, fx, target):

    x = df.copy()

    # 佣金模式
    x["佣金模式"] = x["佣金模式"].fillna("Custom")

    x.loc[x["佣金模式"] == "VDF", C["commission_rate"]] = 0.0325
    x.loc[x["佣金模式"] == "DF", C["commission_rate"]] = 0.0925

    # 销售数量
    units = x[C["units"]].fillna(1).clip(lower=0)

    # 促销Cost
    x["计算Promo Cost USD"] = (
        x[C["initial_cost"]] * (1 - x[C["discount"]])
    )

    # 销售收入
    x["销售收入RMB"] = (
        x["计算Promo Cost USD"] * fx * units
    )

    # 产品成本
    x["产品成本RMB"] = (
        x[C["unit_cost"]] * fx * units
    )

    # 头程
    x["头程RMB"] = (
        x[C["freight"]] * fx * units
    )

    # THD佣金
    x["佣金RMB"] = (
        x["销售收入RMB"] * x[C["commission_rate"]]
    )

    # 退货成本
    x["退货成本RMB"] = (
        x["销售收入RMB"] * x[C["return_rate"]]
    )

    # 广告成本
    x["广告费RMB"] = (
        x["销售收入RMB"] * x[C["ad_rate"]]
    )

    # 售后成本
    x["售后成本RMB"] = (
        x["销售收入RMB"] * x[C["service_rate"]]
    )

    # 总成本
    x["总成本RMB"] = (
        x["产品成本RMB"]
        + x["头程RMB"]
        + x["佣金RMB"]
        + x["退货成本RMB"]
        + x["广告费RMB"]
        + x["售后成本RMB"]
    )

    # 利润
    x["利润RMB"] = (
        x["销售收入RMB"] - x["总成本RMB"]
    )

    # 毛利率
    x["实时毛利率"] = np.where(
        x["销售收入RMB"] > 0,
        x["利润RMB"] / x["销售收入RMB"],
        np.nan
    )

    x["毛利差距"] = x["实时毛利率"] - target

    # 毛利状态
    x["核价状态"] = np.select(
        [
            x["实时毛利率"] >= target,
            x["实时毛利率"] >= target - 0.02
        ],
        [
            "达标",
            "临界"
        ],
        default="不达标"
    )

    # 反推最低Promo Cost
    variable_rate = (
        x[C["commission_rate"]]
        + x[C["return_rate"]]
        + x[C["ad_rate"]]
        + x[C["service_rate"]]
    )

    fixed_cost = (
        x[C["unit_cost"]] + x[C["freight"]]
    )

    denominator = 1 - variable_rate - target

    x["达标最低Promo Cost USD"] = np.where(
        denominator > 0,
        fixed_cost / denominator,
        np.nan
    )

    # 最大可承受Cost折扣
    x["最大Cost折扣"] = np.where(
        x[C["initial_cost"]] > 0,
        1 - (
            x["达标最低Promo Cost USD"]
            / x[C["initial_cost"]]
        ),
        np.nan
    )

    # 建议最低前台售价
    x["建议最低前台价USD"] = np.where(
        (1 - x[C["imu"]]) > 0,
        x["达标最低Promo Cost USD"]
        / (1 - x[C["imu"]]),
        np.nan
    )

    # 根据前台售价反推对应Promo Cost
    x["前台售价对应Promo Cost USD"] = (
        x[C["retail"]] * (1 - x[C["imu"]])
    )

    # 当前Promo Cost与前台售价隐含Cost的差异
    x["前台价格Cost差异USD"] = (
        x["计算Promo Cost USD"]
        - x["前台售价对应Promo Cost USD"]
    )

    return x


# =========================================================
# 5. Excel导出
# =========================================================

def export_excel(detail, ssku_group, product_group):

    output = io.BytesIO()

    with pd.ExcelWriter(
        output,
        engine="openpyxl"
    ) as writer:

        detail.to_excel(
            writer,
            index=False,
            sheet_name="逐链接核价"
        )

        ssku_group.to_excel(
            writer,
            index=False,
            sheet_name="SSKU价格组"
        )

        product_group.to_excel(
            writer,
            index=False,
            sheet_name="同款链接对比"
        )

    return output.getvalue()


# =========================================================
# 6. 左侧全局参数
# =========================================================

with st.sidebar:

    st.header("全局核价参数")

    uploaded_file = st.file_uploader(
        "上传THD原始核价表",
        type=["xlsx"]
    )

    fx = st.number_input(
        "汇率 RMB/USD",
        min_value=0.01,
        value=6.70,
        step=0.01,
        format="%.4f"
    )

    target_percent = st.number_input(
        "公司毛利率底线（%）",
        min_value=0.0,
        max_value=95.0,
        value=13.0,
        step=0.5,
        format="%.1f"
    )

    target = target_percent / 100

    st.divider()

    st.markdown("**佣金模式**")
    st.caption("VDF：3.25% | DF：9.25% | Custom：自定义佣金率")

    st.caption(
        "所有百分比费率在数据表中使用小数录入，例如13%输入0.13。"
    )


if uploaded_file is None:

    st.info("请在左侧上传THD促销核价Excel文件。")

    st.markdown("""
    ### 工作台功能

    1. 逐Listing修改核价参数
    2. 自动计算毛利率
    3. SSKU价格组合理性分析
    4. 同款多链接价格差异分析
    5. VDF / DF佣金模式切换
    6. 单SKU促销价格模拟
    7. 自动反推达标价格
    8. 下载完整分析Excel
    """)

    st.stop()


# =========================================================
# 7. 读取文件
# =========================================================

try:

    source = load_excel(uploaded_file)

except Exception as error:

    st.error(f"Excel读取失败：{error}")
    st.stop()


st.success(f"成功读取 {len(source)} 条Listing记录。")


# =========================================================
# 8. 筛选
# =========================================================

st.subheader("一、Listing筛选")

f1, f2, f3 = st.columns(3)

brands = sorted(source[C["brand"]].unique())
owners = sorted(source[C["owner"]].unique())
products = sorted(source[C["product"]].unique())

selected_brands = f1.multiselect(
    "Brand",
    brands,
    default=brands
)

selected_owners = f2.multiselect(
    "运营人员",
    owners,
    default=owners
)

selected_products = f3.multiselect(
    "产品名称",
    products,
    default=products
)

df = source[
    source[C["brand"]].isin(selected_brands)
    & source[C["owner"]].isin(selected_owners)
    & source[C["product"]].isin(selected_products)
].copy().reset_index(drop=True)


# =========================================================
# 9. 初始化佣金模式
# =========================================================

def identify_mode(rate):

    if pd.isna(rate):
        return "Custom"

    if abs(rate - 0.0325) < 0.0001:
        return "VDF"

    if abs(rate - 0.0925) < 0.0001:
        return "DF"

    return "Custom"


df["佣金模式"] = df[C["commission_rate"]].apply(identify_mode)


# =========================================================
# 10. 可编辑核价表
# =========================================================

st.divider()
st.subheader("二、逐Listing可编辑核价中心")

st.caption(
    "直接修改表格中的参数。VDF和DF会自动应用对应佣金率；"
    "选择Custom则使用自定义佣金率。"
)

edit_columns = [
    "核价行ID",
    C["listing"],
    C["brand"],
    C["sku"],
    C["product"],
    C["model"],
    C["omsid"],
    C["url"],
    C["ssku"],
    C["retail"],
    C["initial_cost"],
    C["discount"],
    C["imu"],
    "佣金模式",
    C["commission_rate"],
    C["return_rate"],
    C["ad_rate"],
    C["service_rate"],
    C["units"]
]

edit_df = df[edit_columns].copy()

edited = st.data_editor(
    edit_df,
    use_container_width=True,
    hide_index=True,
    num_rows="fixed",

    disabled=[
        "核价行ID",
        C["listing"],
        C["brand"],
        C["sku"],
        C["product"],
        C["model"],
        C["omsid"],
        C["url"]
    ],

    column_config={

        C["ssku"]: st.column_config.TextColumn(
            "SSKU"
        ),

        C["retail"]: st.column_config.NumberColumn(
            "提报前台售价($)",
            min_value=0.0,
            format="%.2f"
        ),

        C["initial_cost"]: st.column_config.NumberColumn(
            "Initial Cost($)",
            min_value=0.0,
            format="%.2f"
        ),

        C["discount"]: st.column_config.NumberColumn(
            "Cost折扣（小数）",
            min_value=0.0,
            max_value=0.99,
            format="%.4f"
        ),

        C["imu"]: st.column_config.NumberColumn(
            "目标IMU（小数）",
            min_value=0.0,
            max_value=0.99,
            format="%.4f"
        ),

        "佣金模式": st.column_config.SelectboxColumn(
            "佣金模式",
            options=["VDF", "DF", "Custom"],
            required=True
        ),

        C["commission_rate"]: st.column_config.NumberColumn(
            "佣金率（小数）",
            min_value=0.0,
            max_value=0.99,
            format="%.4f"
        ),

        C["return_rate"]: st.column_config.NumberColumn(
            "退货率（小数）",
            min_value=0.0,
            max_value=0.99,
            format="%.4f"
        ),

        C["ad_rate"]: st.column_config.NumberColumn(
            "广告费率（小数）",
            min_value=0.0,
            max_value=0.99,
            format="%.4f"
        ),

        C["service_rate"]: st.column_config.NumberColumn(
            "售后率（小数）",
            min_value=0.0,
            max_value=0.99,
            format="%.4f"
        ),

        C["units"]: st.column_config.NumberColumn(
            "销售数",
            min_value=0,
            step=1
        )
    }
)


# =========================================================
# 11. 保存编辑结果并重新计算
# =========================================================

for col in edit_columns:

    if col in edited.columns and col != "核价行ID":

        df[col] = edited[col].values


for field in [
    "retail",
    "initial_cost",
    "discount",
    "imu",
    "commission_rate",
    "return_rate",
    "ad_rate",
    "service_rate",
    "units"
]:

    df[C[field]] = pd.to_numeric(
        df[C[field]],
        errors="coerce"
    )

df["佣金模式"] = df["佣金模式"].fillna("Custom")

result = calculate(
    df,
    fx,
    target
)


# =========================================================
# 12. 总览指标
# =========================================================

st.divider()
st.subheader("三、核价数据总览")

total = len(result)

passed = int(
    (result["实时毛利率"] >= target).sum()
)

failed = int(
    (result["实时毛利率"] < target).sum()
)

critical = int(
    (
        (result["实时毛利率"] < target)
        & (result["实时毛利率"] >= target - 0.02)
    ).sum()
)

average_margin = result["实时毛利率"].mean()

k1, k2, k3, k4, k5 = st.columns(5)

k1.metric("Listing总数", total)

k2.metric("毛利达标", passed)

k3.metric("低于底线", failed)

k4.metric(
    "达标率",
    f"{passed / total:.1%}" if total else "—"
)

k5.metric(
    "平均毛利率",
    f"{average_margin:.2%}" if pd.notna(average_margin) else "—"
)


# =========================================================
# 13. 毛利风险分析
# =========================================================

st.subheader("四、毛利风险分析")

status_counts = (
    result["核价状态"]
    .value_counts()
    .reindex(["达标", "临界", "不达标"])
    .fillna(0)
)

st.bar_chart(status_counts)

risk = result[
    result["实时毛利率"] < target
].sort_values("实时毛利率")

st.markdown("**低于毛利率底线的Listing**")

risk_columns = [
    C["brand"],
    C["sku"],
    C["omsid"],
    C["ssku"],
    C["retail"],
    "计算Promo Cost USD",
    "实时毛利率",
    "达标最低Promo Cost USD",
    "最大Cost折扣",
    "建议最低前台价USD",
    "核价状态"
]

st.dataframe(
    risk[risk_columns],
    use_container_width=True,
    hide_index=True
)


# =========================================================
# 14. SSKU价格组分析
# =========================================================

st.divider()
st.subheader("五、SSKU价格组合理性分析")

st.caption(
    "按SSKU统计价格组；空白SSKU按独立Listing处理。"
    "同时比较组内售价、Cost和利润情况。"
)

group_df = result.copy()

group_df["分析SSKU"] = group_df.apply(
    lambda row:
        row[C["ssku"]]
        if row[C["ssku"]]
        else f"未填写SSKU-{row[C['omsid']]}",
    axis=1
)

ssku_summary = group_df.groupby(
    "分析SSKU",
    dropna=False
).agg(

    链接数量=(C["omsid"], "count"),

    Brand=(C["brand"], "first"),

    公司SKU=(C["sku"], "first"),

    产品名称=(C["product"], "first"),

    最低售价=(C["retail"], "min"),

    最高售价=(C["retail"], "max"),

    平均售价=(C["retail"], "mean"),

    最低PromoCost=("计算Promo Cost USD", "min"),

    最高PromoCost=("计算Promo Cost USD", "max"),

    平均毛利率=("实时毛利率", "mean"),

    最低毛利率=("实时毛利率", "min")

).reset_index()

ssku_summary["售价差异"] = (
    ssku_summary["最高售价"]
    - ssku_summary["最低售价"]
)

ssku_summary["售价差异比例"] = np.where(
    ssku_summary["最低售价"] > 0,
    ssku_summary["售价差异"]
    / ssku_summary["最低售价"],
    np.nan
)

ssku_summary["价格组判断"] = np.select(

    [
        ssku_summary["链接数量"] < 2,
        ssku_summary["售价差异比例"] <= 0.03,
        ssku_summary["售价差异比例"] <= 0.10
    ],

    [
        "单链接，无法比较",
        "价格接近",
        "建议检查价格定位"
    ],

    default="价格差异较大，重点复核"
)

ssku_summary["毛利判断"] = np.where(
    ssku_summary["最低毛利率"] < target,
    "存在低于13%毛利的链接",
    "毛利全部达标"
)

st.dataframe(
    ssku_summary,
    use_container_width=True,
    hide_index=True
)


# =========================================================
# 15. 同款产品多Listing价格比较
# =========================================================

st.divider()
st.subheader("六、同款产品不同Listing价格差异")

st.caption(
    "默认使用Brand + 公司SKU识别同款产品，"
    "比较该产品所有Listing的前台售价及毛利情况。"
)

product_df = result.copy()

product_df["同款产品分组"] = (
    product_df[C["brand"]].astype(str)
    + " | "
    + product_df[C["sku"]].astype(str)
)

pair_results = []

for name, sub in product_df.groupby("同款产品分组"):

    if len(sub) < 2:
        continue

    sub = sub.sort_values(C["retail"])

    lowest = sub.iloc[0]
    highest = sub.iloc[-1]

    low_price = lowest[C["retail"]]
    high_price = highest[C["retail"]]

    price_gap = high_price - low_price

    gap_rate = (
        price_gap / low_price
        if pd.notna(low_price) and low_price > 0
        else np.nan
    )

    pair_results.append({

        "同款产品": name,

        "Listing数量": len(sub),

        "最低价OMSID": lowest[C["omsid"]],

        "最低前台售价": low_price,

        "最高价OMSID": highest[C["omsid"]],

        "最高前台售价": high_price,

        "前台价差": price_gap,

        "价差比例": gap_rate,

        "平均售价": sub[C["retail"]].mean(),

        "最低毛利率": sub["实时毛利率"].min(),

        "最高毛利率": sub["实时毛利率"].max(),

        "SSKU数量": sub[C["ssku"]].replace("", np.nan).nunique()

    })

pair_table = pd.DataFrame(pair_results)

if not pair_table.empty:

    pair_table["价格差异判断"] = np.select(

        [
            pair_table["价差比例"] <= 0.03,
            pair_table["价差比例"] <= 0.10
        ],

        [
            "价格接近",
            "建议检查定位"
        ],

        default="价格差异较大"
    )

    st.dataframe(
        pair_table,
        use_container_width=True,
        hide_index=True
    )

else:

    st.info("当前筛选范围内没有识别到多链接同款产品。")


# =========================================================
# 16. 单SKU促销模拟器
# =========================================================

st.divider()
st.subheader("七、单Listing促销价格模拟器")

if not result.empty:

    options = result.apply(
        lambda row:
            f"{row[C['brand']]} | {row[C['sku']]} | OMSID {row[C['omsid']]}",
        axis=1
    ).tolist()

    selected = st.selectbox(
        "选择需要模拟的Listing",
        options
    )

    idx = options.index(selected)

    current = result.iloc[idx].copy()

    mode = st.radio(
        "模拟方式",
        [
            "按Cost折扣模拟",
            "按前台售价模拟"
        ],
        horizontal=True
    )

    if mode == "按Cost折扣模拟":

        discount_percent = st.slider(
            "模拟Cost折扣（%）",
            min_value=0.0,
            max_value=90.0,
            value=float(current[C["discount"]] * 100),
            step=1.0
        )

        simulated_cost = (
            current[C["initial_cost"]]
            * (1 - discount_percent / 100)
        )

    else:

        simulated_retail = st.number_input(
            "模拟前台售价（USD）",
            min_value=0.01,
            value=float(current[C["retail"]]),
            step=1.0
        )

        simulated_cost = (
            simulated_retail
            * (1 - current[C["imu"]])
        )

        discount_percent = (
            1 - simulated_cost / current[C["initial_cost"]]
        ) * 100 if current[C["initial_cost"]] > 0 else np.nan

    variable_rate = (
        current[C["commission_rate"]]
        + current[C["return_rate"]]
        + current[C["ad_rate"]]
        + current[C["service_rate"]]
    )

    fixed_cost = (
        current[C["unit_cost"]]
        + current[C["freight"]]
    )

    simulated_margin = (
        1
        - variable_rate
        - fixed_cost / simulated_cost
        if simulated_cost > 0
        else np.nan
    )

    a, b, c, d = st.columns(4)

    a.metric(
        "模拟Promo Cost",
        f"${simulated_cost:,.2f}"
    )

    b.metric(
        "模拟Cost折扣",
        f"{discount_percent:.2f}%"
        if pd.notna(discount_percent) else "—"
    )

    c.metric(
        "模拟毛利率",
        f"{simulated_margin:.2%}"
        if pd.notna(simulated_margin) else "—"
    )

    d.metric(
        "当前毛利率",
        f"{current['实时毛利率']:.2%}"
    )

    if pd.notna(simulated_margin):

        if simulated_margin >= target:

            st.success("模拟方案达到公司毛利率要求。")

        else:

            st.warning(
                f"模拟方案低于毛利率底线 "
                f"{(target - simulated_margin):.2%}。"
            )

    st.write(
        "达标最低Promo Cost：",
        f"${current['达标最低Promo Cost USD']:,.2f}"
    )

    st.write(
        "建议最低前台售价：",
        f"${current['建议最低前台价USD']:,.2f}"
    )


# =========================================================
# 17. 完整核价明细
# =========================================================

st.divider()
st.subheader("八、完整核价明细")

display_columns = [
    C["brand"],
    C["sku"],
    C["listing"],
    C["omsid"],
    C["ssku"],
    C["retail"],
    C["initial_cost"],
    C["discount"],
    "计算Promo Cost USD",
    "佣金模式",
    C["commission_rate"],
    C["return_rate"],
    C["ad_rate"],
    C["service_rate"],
    "销售收入RMB",
    "总成本RMB",
    "利润RMB",
    "实时毛利率",
    "核价状态",
    "达标最低Promo Cost USD",
    "最大Cost折扣",
    "建议最低前台价USD"
]

st.dataframe(
    result[display_columns],
    use_container_width=True,
    hide_index=True
)


# =========================================================
# 18. Excel导出
# =========================================================

st.divider()
st.subheader("九、下载核价分析结果")

download_data = export_excel(
    result,
    ssku_summary,
    pair_table
)

st.download_button(
    label="下载完整核价分析Excel",
    data=download_data,
    file_name="THD_Promotion_Pricing_Analysis.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)

st.caption(
    "注意：本工具按单件成本及销售收入测算，销售数用于汇总金额。"
    "价格组3%和10%的差异区间属于内部分析参考阈值，并非THD官方规则。"
)
