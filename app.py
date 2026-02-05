# -*- coding: utf-8 -*-
import streamlit as st
import pandas as pd
import plotly.express as px

# ================= 配置区 =================
EXCEL_FILE = "口腔-实验室检验单数据库.xlsx"
# ========================================

st.set_page_config(page_title="口腔癌多模态数据库", layout="wide", page_icon="🧬")


# 1. 数据加载与缓存
@st.cache_data
def load_data():
    try:
        df = pd.read_excel(EXCEL_FILE)
        # 确保日期格式正确
        df['报告日期'] = pd.to_datetime(df['报告日期'], errors='coerce')
        # 确保数值格式正确
        df['结果数值'] = pd.to_numeric(df['结果数值'], errors='coerce')

        # 🔥 关键步骤：创建一个隐藏的“搜索文本”列
        # 把每一行的所有内容拼成一个长字符串，方便搜索
        # 例如： "张威 2023-12-29 血液分析 白细胞 11.86 ..."
        df['搜索文本'] = df.astype(str).apply(lambda x: ' '.join(x), axis=1)

        return df
    except Exception as e:
        st.error(f"❌ 数据读取失败: {e}")
        return pd.DataFrame()


df_raw = load_data()

if df_raw.empty:
    st.stop()

# ================= 顶部：全局关键词搜索 (智能版) =================
col_title, col_search = st.columns([2, 1])

with col_title:
    st.title("🧬 口腔癌多模态数据库")

with col_search:
    st.write(" ")  # 占位对齐
    # 🔍 自主查询：支持空格分词
    search_input = st.text_input("🔍 全局搜索 (智能匹配)", placeholder="例如：张威 血液 白细胞")

# ================= 侧边栏：多维组合筛选 =================
st.sidebar.header("🔬 组合筛选面板")

# --- 1. 时间筛选 ---
if not df_raw.empty and df_raw['报告日期'].notnull().any():
    min_date = df_raw['报告日期'].min().date()
    max_date = df_raw['报告日期'].max().date()
    date_range = st.sidebar.date_input("📅 时间范围", (min_date, max_date))
else:
    date_range = []

# --- 2. 姓名筛选 ---
all_names = df_raw['姓名'].unique().tolist()
selected_names = st.sidebar.multiselect("👤 患者姓名", all_names)

# --- 3. 类别筛选 ---
all_cats = df_raw['检查大类'].unique().tolist()
selected_cats = st.sidebar.multiselect("📂 检查大类", all_cats)

# --- 4. 指标筛选 (联动) ---
# 只有在选中的大类里出现的指标，才会显示在这里
temp_df = df_raw.copy()
if selected_cats:
    temp_df = temp_df[temp_df['检查大类'].isin(selected_cats)]
available_items = temp_df['指标名称'].unique().tolist()

selected_items = st.sidebar.multiselect("🧪 具体指标", available_items)

# ================= 核心逻辑：执行筛选 =================

df_filtered = df_raw.copy()

# 1. 侧边栏硬性筛选
# ----------------------------
if len(date_range) == 2:
    start_d, end_d = date_range
    df_filtered = df_filtered[
        (df_filtered['报告日期'].dt.date >= start_d) &
        (df_filtered['报告日期'].dt.date <= end_d)
        ]

if selected_names:
    df_filtered = df_filtered[df_filtered['姓名'].isin(selected_names)]

if selected_cats:
    df_filtered = df_filtered[df_filtered['检查大类'].isin(selected_cats)]

if selected_items:
    df_filtered = df_filtered[df_filtered['指标名称'].isin(selected_items)]

# 2. 顶部搜索框智能筛选 (Fix!)
# ----------------------------
if search_input:
    # 🔥 核心修改：把 "张威 血液" 拆分成 ["张威", "血液"]
    keywords = search_input.strip().split()

    # 循环过滤：每一个关键词都必须存在 (AND 关系)
    for key in keywords:
        # case=False 表示不区分大小写
        df_filtered = df_filtered[df_filtered['搜索文本'].str.contains(key, case=False, na=False)]

# ================= 结果展示区 =================

# 统计信息栏
c1, c2, c3 = st.columns(3)
c1.metric("当前匹配记录数", f"{len(df_filtered)} 条")
c2.metric("涉及患者数", f"{df_filtered['姓名'].nunique()} 人")
c3.metric("时间跨度", f"{len(date_range)} 天" if len(date_range) == 2 else "--")

st.divider()

# 选项卡布局
tab1, tab2 = st.tabs(["📋 数据明细表", "📈 多维趋势对比"])

with tab1:
    # 展示时把辅助列去掉，不仅好看，还防露馅
    show_df = df_filtered.drop(columns=['搜索文本'])

    st.dataframe(
        show_df.sort_values("报告日期", ascending=False),
        use_container_width=True,
        column_config={
            "报告日期": st.column_config.DateColumn("报告日期", format="YYYY-MM-DD")
        }
    )

with tab2:
    if df_filtered.empty:
        st.warning("⚠️ 当前筛选条件下没有数据，无法绘图。")
    else:
        # 智能绘图：如果用户没选具体指标，图表会很乱，提示用户
        if not selected_items and len(df_filtered['指标名称'].unique()) > 5:
            st.info("💡 当前显示的指标过多，图表可能比较杂乱。建议在左侧【具体指标】中选择 1-3 个关注项。")

        fig = px.line(
            df_filtered,
            x='报告日期',
            y='结果数值',
            color='姓名',
            symbol='指标名称',  # 用不同形状区分不同指标
            markers=True,
            title="临床指标时序变化图",
            hover_data=["原始文件"]
        )
        st.plotly_chart(fig, use_container_width=True)