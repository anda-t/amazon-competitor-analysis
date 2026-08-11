# -*- coding: utf-8 -*-
"""
亚马逊竞品月度波动分析 - Streamlit 网页应用
主入口文件: app.py

依赖模块:
    - analysis: 数据清洗、环比计算、Price Hidden识别、异动汇总、导出

功能:
    1. Excel/CSV文件上传与格式验证
    2. 调用analysis模块完成数据处理
    3. ASIN多选筛选
    4. 4个Plotly交互式图表(销量/价格/排名/环比)
    5. 智能中文运营解读
    6. 数据表格(排序/搜索/分页/条件筛选)
    7. 导出Excel结果
"""
import io
import pandas as pd
import numpy as np
import streamlit as st
import plotly.graph_objects as go
import plotly.express as px

# 导入analysis模块的处理函数(完整复用数据分析逻辑)
from analysis import (
    load_data,
    preprocess_data,
    identify_price_hidden,
    calculate_fluctuations,
    format_output,
    get_anomaly_summaries,
    export_results,
    generate_summary_stats,
)

# ============================================================
# 页面配置
# ============================================================
st.set_page_config(
    page_title="亚马逊竞品月度波动分析",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# 自定义CSS
st.markdown("""
<style>
    .main-header {
        font-size: 2.2rem;
        font-weight: 700;
        color: #1f77b4;
        margin-bottom: 0.3rem;
    }
    .sub-header {
        font-size: 1.1rem;
        color: #666;
        margin-bottom: 1.5rem;
    }
    .metric-card {
        background: #f0f6ff;
        padding: 1rem;
        border-radius: 0.5rem;
        border-left: 4px solid #1f77b4;
    }
    .chart-title {
        font-size: 1.15rem;
        font-weight: 600;
        color: #333;
        margin-bottom: 0.5rem;
    }
    .insight-box {
        background: #fffbe6;
        border: 1px solid #ffe58f;
        border-radius: 0.5rem;
        padding: 1rem 1.2rem;
        margin: 0.5rem 0;
    }
    .anomaly-up { color: #e63846; font-weight: 600; }
    .anomaly-down { color: #2ba471; font-weight: 600; }
    .price-hidden-tag {
        background: #ff4d4f;
        color: white;
        padding: 2px 8px;
        border-radius: 3px;
        font-size: 0.8rem;
    }
</style>
""", unsafe_allow_html=True)

st.markdown('<div class="main-header">📊 亚马逊竞品月度波动分析</div>', unsafe_allow_html=True)
st.markdown('<div class="sub-header">按ASIN追踪月度销量波动 · 环比异动识别 · 价格与排名关联分析</div>', unsafe_allow_html=True)

# 必需字段校验
REQUIRED_COLUMNS = [
    '年月', '日期', '排名', '标题', 'ASIN',
    '最低价', '最高价', '近30天销量', '品牌'
]


# ============================================================
# 数据处理(带缓存)
# ============================================================
@st.cache_data(show_spinner="正在处理数据...")
def process_data(uploaded_file_bytes, file_name):
    """
    调用analysis模块完成完整数据处理流程

    Returns:
        dict: 包含所有处理结果的字典
    """
    # 将字节还原为文件对象
    file_obj = io.BytesIO(uploaded_file_bytes)

    # 1. 加载数据
    df = load_data(file_obj)

    # 2. 预处理
    df, snapshot = preprocess_data(df)

    # 3. Price Hidden识别
    snapshot = identify_price_hidden(snapshot)

    # 4. 核心计算
    all_months = sorted(df['年月'].unique())
    result_df = calculate_fluctuations(snapshot, all_months)

    # 5. 格式化输出
    output_df = format_output(result_df)

    # 6. 异动汇总
    top_up, top_down, anomaly_df, pct_df = get_anomaly_summaries(output_df)

    # 7. 统计摘要
    stats = generate_summary_stats(output_df, pct_df)

    return {
        'df': df,
        'snapshot': snapshot,
        'result_df': result_df,
        'output_df': output_df,
        'top_up': top_up,
        'top_down': top_down,
        'anomaly_df': anomaly_df,
        'pct_df': pct_df,
        'stats': stats,
        'all_months': all_months,
    }


# ============================================================
# 图表生成函数
# ============================================================
def create_sales_chart(snapshot, selected_asins):
    """① 销量月度波动折线图"""
    fig = go.Figure()
    for asin in selected_asins:
        sub = snapshot[snapshot['ASIN'] == asin].sort_values('年月_dt')
        if sub.empty:
            continue
        brand = sub['品牌'].iloc[0]
        fig.add_trace(go.Scatter(
            x=sub['年月'],
            y=sub['近30天销量'],
            mode='lines+markers',
            name=f"{asin} ({brand})",
            hovertemplate='<b>%{text}</b><br>年月: %{x}<br>销量: %{y:.0f}<extra></extra>',
            text=[f"{asin} ({brand})"] * len(sub),
            line=dict(width=2),
            marker=dict(size=7),
        ))

    fig.update_layout(
        title="销量月度波动趋势",
        xaxis_title="年月",
        yaxis_title="近30天销量",
        hovermode='x unified',
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        height=420,
        template='plotly_white',
    )
    return fig


def create_price_chart(snapshot, selected_asins):
    """② 价格走势折线图 (Price Hidden红色标记)"""
    fig = go.Figure()
    for asin in selected_asins:
        sub = snapshot[snapshot['ASIN'] == asin].sort_values('年月_dt')
        if sub.empty:
            continue
        brand = sub['品牌'].iloc[0]
        label = f"{asin} ({brand})"

        # 主价格线 (Price Hidden处自动断开)
        fig.add_trace(go.Scatter(
            x=sub['年月'],
            y=sub['最低价'],
            mode='lines+markers',
            name=label,
            hovertemplate='<b>%{text}</b><br>年月: %{x}<br>最低价: $%{y:.2f}<extra></extra>',
            text=[label] * len(sub),
            line=dict(width=2),
            marker=dict(size=7),
            connectgaps=False,
        ))

        # Price Hidden红色标记点
        hidden = sub[sub['价格状态'] == 'Price Hidden']
        if not hidden.empty:
            # 用前向填充的价格作为Y值, 便于在图上定位
            hidden_prices = hidden['最低价'].copy()
            for idx in hidden_prices.index:
                val = sub.loc[:idx, '最低价'].dropna()
                hidden_prices.loc[idx] = val.iloc[-1] if not val.empty else 0

            fig.add_trace(go.Scatter(
                x=hidden['年月'],
                y=hidden_prices,
                mode='markers',
                name=f"{label} - Price Hidden",
                marker=dict(
                    symbol='x',
                    size=14,
                    color='red',
                    line=dict(width=2, color='darkred'),
                ),
                hovertemplate='<b>%{text}</b><br>年月: %{x}<br>⚠️ Price Hidden<extra></extra>',
                text=[f"{asin}"] * len(hidden),
                showlegend=False,
            ))

    fig.update_layout(
        title="价格走势 (红色✕ = Price Hidden)",
        xaxis_title="年月",
        yaxis_title="最低价 ($)",
        hovermode='x unified',
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        height=420,
        template='plotly_white',
    )
    return fig


def create_ranking_chart(snapshot, selected_asins):
    """③ 类目排名趋势图 (反向Y轴: 排名越小越靠上)"""
    fig = go.Figure()
    for asin in selected_asins:
        sub = snapshot[snapshot['ASIN'] == asin].sort_values('年月_dt')
        if sub.empty:
            continue
        brand = sub['品牌'].iloc[0]
        fig.add_trace(go.Scatter(
            x=sub['年月'],
            y=sub['排名'],
            mode='lines+markers',
            name=f"{asin} ({brand})",
            hovertemplate='<b>%{text}</b><br>年月: %{x}<br>排名: #%{y}<extra></extra>',
            text=[f"{asin} ({brand})"] * len(sub),
            line=dict(width=2),
            marker=dict(size=7),
        ))

    fig.update_layout(
        title="类目排名趋势 (Y轴反向: 上方=排名靠前)",
        xaxis_title="年月",
        yaxis_title="类目排名",
        yaxis=dict(autorange='reversed'),  # 反向Y轴
        hovermode='x unified',
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        height=420,
        template='plotly_white',
    )
    return fig


def create_fluctuation_chart(pct_df, selected_asins):
    """④ 环比涨跌柱状图 (±25%高亮)"""
    filtered = pct_df[pct_df['ASIN'].isin(selected_asins)].copy()
    if filtered.empty:
        fig = go.Figure()
        fig.update_layout(title="环比涨跌柱状图 (无数据)", height=420)
        return fig

    fig = go.Figure()

    for asin in selected_asins:
        sub = filtered[filtered['ASIN'] == asin].sort_values('统计年月')
        if sub.empty:
            continue
        brand = sub['品牌'].iloc[0]
        label = f"{asin} ({brand})"

        # 柱状颜色: 上涨绿色, 下跌红色, ±25%加深
        colors = []
        for val in sub['环比数值']:
            if val >= 25:
                colors.append('#e63846')  # 深红 - 重点上涨异动
            elif val > 0:
                colors.append('#67c23a')  # 绿色 - 上涨
            elif val <= -25:
                colors.append('#c0392b')  # 深红 - 重点下跌异动
            else:
                colors.append('#95d475')  # 浅绿 - 小幅下跌

        fig.add_trace(go.Bar(
            x=sub['统计年月'],
            y=sub['环比数值'],
            name=label,
            marker_color=colors,
            hovertemplate='<b>%{text}</b><br>年月: %{x}<br>环比: %{y:.2f}%<extra></extra>',
            text=[label] * len(sub),
        ))

    # ±25%阈值参考线
    fig.add_hline(y=25, line_dash="dash", line_color="red",
                  annotation_text="+25% 异动阈值", annotation_position="top right")
    fig.add_hline(y=-25, line_dash="dash", line_color="red",
                  annotation_text="-25% 异动阈值", annotation_position="bottom right")

    fig.update_layout(
        title="环比涨跌柱状图 (深色 = ±25%重点异动)",
        xaxis_title="年月",
        yaxis_title="环比波动百分比 (%)",
        barmode='group',
        hovermode='x unified',
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        height=420,
        template='plotly_white',
    )
    return fig


# ============================================================
# 智能分析解读生成
# ============================================================
def generate_insights(output_df, snapshot, pct_df, selected_asins):
    """生成基于数据的中文运营解读"""
    insights = []

    filtered = output_df[output_df['ASIN'].isin(selected_asins)]
    filtered_pct = pct_df[pct_df['ASIN'].isin(selected_asins)]
    filtered_snap = snapshot[snapshot['ASIN'].isin(selected_asins)]

    if filtered.empty:
        return "暂无可分析数据。"

    # 1. 总体趋势分析
    total_records = len(filtered)
    asin_count = filtered['ASIN'].nunique()
    months = sorted(filtered['统计年月'].unique())
    insights.append(f"### 📈 总体趋势分析\n")
    insights.append(f"当前筛选 **{asin_count}** 个ASIN，覆盖 **{len(months)}** 个月份"
                    f"（{months[0]} ~ {months[-1]}），共 **{total_records}** 条ASIN-月记录。\n")

    # 2. 销量趋势分析
    if not filtered_snap.empty:
        sales_by_month = filtered_snap.groupby('年月')['近30天销量'].agg(['mean', 'sum']).reset_index()
        if len(sales_by_month) >= 2:
            first_month_sales = sales_by_month['sum'].iloc[0]
            last_month_sales = sales_by_month['sum'].iloc[-1]
            if first_month_sales > 0:
                overall_change = (last_month_sales - first_month_sales) / first_month_sales * 100
                direction = "上涨" if overall_change >= 0 else "下跌"
                insights.append(f"### 📊 销量趋势\n")
                insights.append(f"所选ASIN整体销量从 {sales_by_month['年月'].iloc[0]} 的 "
                                f"**{int(first_month_sales)}** 单变化至 {sales_by_month['年月'].iloc[-1]} 的 "
                                f"**{int(last_month_sales)}** 单，整体{direction} **{abs(overall_change):.1f}%**。\n")

    # 3. 异动点分析
    anomalies = filtered_pct[filtered_pct['环比数值'].abs() >= 25]
    if not anomalies.empty:
        insights.append(f"### ⚠️ 异常波动分析\n")
        insights.append(f"在所选ASIN中，共发现 **{len(anomalies)}** 条重点异动记录（环比±25%以上）：\n")

        up_anomalies = anomalies[anomalies['环比数值'] > 0].nlargest(5, '环比数值')
        down_anomalies = anomalies[anomalies['环比数值'] < 0].nsmallest(5, '环比数值')

        if not up_anomalies.empty:
            insights.append(f"\n**🔼 上涨异动 TOP：**\n")
            for _, row in up_anomalies.iterrows():
                rank_change = row.get('排名变动', np.nan)
                rank_note = ""
                if pd.notna(rank_change):
                    if rank_change < 0:
                        rank_note = f"，排名上升{abs(int(rank_change))}位"
                    elif rank_change > 0:
                        rank_note = f"，排名下降{int(rank_change)}位"
                insights.append(
                    f"- **{row['ASIN']}** ({row['品牌']}) {row['统计年月']}："
                    f"销量 {int(row['上期销量'])}→{int(row['当期销量'])}，"
                    f"环比 **+{row['环比数值']:.2f}%**{rank_note}\n"
                )

        if not down_anomalies.empty:
            insights.append(f"\n**🔽 下跌异动 TOP：**\n")
            for _, row in down_anomalies.iterrows():
                rank_change = row.get('排名变动', np.nan)
                rank_note = ""
                if pd.notna(rank_change):
                    if rank_change < 0:
                        rank_note = f"，排名上升{abs(int(rank_change))}位"
                    elif rank_change > 0:
                        rank_note = f"，排名下降{int(rank_change)}位"
                insights.append(
                    f"- **{row['ASIN']}** ({row['品牌']}) {row['统计年月']}："
                    f"销量 {int(row['上期销量'])}→{int(row['当期销量'])}，"
                    f"环比 **{row['环比数值']:.2f}%**{rank_note}\n"
                )

    # 4. Price Hidden分析
    price_hidden = filtered_snap[filtered_snap['价格状态'] == 'Price Hidden']
    if not price_hidden.empty:
        insights.append(f"\n### 🔴 Price Hidden 分析\n")
        insights.append(f"所选ASIN中有 **{len(price_hidden)}** 条记录出现价格隐藏"
                        f"（涉及 {price_hidden['ASIN'].nunique()} 个ASIN）。"
                        f"价格隐藏可能由于卖方临时调价、促销活动隐藏原价、或数据采集限制所致，"
                        f"建议结合销量趋势判断是否存在降价冲量行为。\n")

    # 5. 排名变动分析
    rank_changes = filtered[filtered['排名变动'].notna()]
    if not rank_changes.empty:
        avg_rank_change = rank_changes['排名变动'].mean()
        insights.append(f"\n### 🏆 排名变动分析\n")
        if avg_rank_change < 0:
            insights.append(f"所选ASIN平均排名变动为 **{avg_rank_change:.1f}**，整体排名呈**上升趋势**"
                            f"（数值变小=排名靠前），表明所选竞品竞争力增强。\n")
        elif avg_rank_change > 0:
            insights.append(f"所选ASIN平均排名变动为 **{avg_rank_change:.1f}**，整体排名呈**下滑趋势**，"
                            f"需关注竞品冲击和类目竞争格局变化。\n")
        else:
            insights.append(f"所选ASIN平均排名变动为 **0**，排名整体保持稳定。\n")

    # 6. 业务建议
    insights.append(f"\n### 💡 业务建议\n")
    if not anomalies.empty:
        up_count = (anomalies['环比数值'] > 0).sum()
        down_count = (anomalies['环比数值'] < 0).sum()
        if up_count > down_count:
            insights.append(f"- 所选ASIN上涨异动（{up_count}条）多于下跌（{down_count}条），"
                            f"建议重点关注上涨ASIN的运营策略（价格调整、促销节奏），借鉴其增长动能。\n")
        else:
            insights.append(f"- 所选ASIN下跌异动（{down_count}条）多于上涨（{up_count}条），"
                            f"建议排查下跌原因（老品衰退、竞品冲击、价格劣势），及时调整策略。\n")

    if not price_hidden.empty:
        insights.append(f"- 存在Price Hidden月份的ASIN，建议手动核查亚马逊前台实际价格，"
                        f"确认是否存在隐蔽降价或促销活动。\n")

    return "".join(insights)


# ============================================================
# 主应用逻辑
# ============================================================

# --- 文件上传 ---
with st.container():
    st.markdown("### 📁 步骤1: 上传数据文件")
    uploaded_file = st.file_uploader(
        "选择Excel(.xlsx)或CSV文件",
        type=['xlsx', 'xls', 'csv'],
        help="文件需包含: 年月、日期、排名、标题、ASIN、最低价、最高价、近30天销量、品牌 等字段"
    )

if uploaded_file is not None:
    # 读取文件字节(用于缓存)
    file_bytes = uploaded_file.read()

    # 格式验证
    try:
        preview_df = load_data(io.BytesIO(file_bytes))
    except Exception as e:
        st.error(f"❌ 文件读取失败: {e}")
        st.stop()

    missing_cols = [col for col in REQUIRED_COLUMNS if col not in preview_df.columns]
    if missing_cols:
        st.error(f"❌ 文件缺少必需字段: **{', '.join(missing_cols)}**")
        st.info(f"当前文件字段: {', '.join(preview_df.columns.tolist())}")
        st.stop()

    st.success(f"✅ 文件验证通过: {len(preview_df)} 行 × {len(preview_df.columns)} 列")

    # --- 数据处理 ---
    try:
        data = process_data(file_bytes, uploaded_file.name)
    except Exception as e:
        st.error(f"❌ 数据处理失败: {e}")
        st.stop()

    output_df = data['output_df']
    snapshot = data['snapshot']
    result_df = data['result_df']
    pct_df = data['pct_df']
    stats = data['stats']

    st.divider()

    # --- 统计概览 ---
    st.markdown("### 📋 数据概览")
    col1, col2, col3, col4, col5 = st.columns(5)
    with col1:
        st.metric("ASIN-月记录", f"{stats['total_records']:,}")
    with col2:
        st.metric("唯一ASIN", f"{stats['unique_asins']:,}")
    with col3:
        st.metric("可计算环比", f"{stats['calc_count']:,}")
    with col4:
        st.metric("重点异动", f"{stats['anomaly_total']:,}",
                   delta=f"↑{stats['anomaly_up']} ↓{stats['anomaly_down']}")
    with col5:
        st.metric("Price Hidden", f"{len(snapshot[snapshot['价格状态']=='Price Hidden']):,}")

    st.divider()

    # --- ASIN选择 ---
    st.markdown("### 🔍 步骤2: 选择目标ASIN")
    all_asins = sorted(output_df['ASIN'].unique())

    # 品牌筛选辅助
    col_a, col_b = st.columns([1, 3])
    with col_a:
        all_brands = sorted(output_df['品牌'].unique())
        selected_brands = st.multiselect("按品牌筛选(可选)", all_brands)
    with col_b:
        if selected_brands:
            available_asins = output_df[output_df['品牌'].isin(selected_brands)]['ASIN'].unique()
            available_asins = sorted(available_asins)
        else:
            available_asins = all_asins

        # 默认选择异动最多的前5个ASIN
        default_asins = []
        if len(available_asins) > 0:
            anomaly_asins = pct_df[pct_df['ASIN'].isin(available_asins)]
            if not anomaly_asins.empty:
                default_asins = anomaly_asins.nlargest(5, '环比数值')['ASIN'].tolist()

        selected_asins = st.multiselect(
            "选择ASIN进行对比分析",
            available_asins,
            default=default_asins[:5],
            help=f"共{len(available_asins)}个ASIN可选"
        )

    if not selected_asins:
        st.warning("⚠️ 请至少选择一个ASIN")
        st.stop()

    st.divider()

    # --- 可视化图表 ---
    st.markdown("### 📊 步骤3: 交互式可视化分析")

    tab1, tab2, tab3, tab4 = st.tabs(["📈 销量波动", "💰 价格走势", "🏆 排名趋势", "📊 环比涨跌"])

    with tab1:
        st.markdown('<div class="chart-title">销量月度波动趋势</div>', unsafe_allow_html=True)
        st.plotly_chart(create_sales_chart(snapshot, selected_asins), use_container_width=True)
        st.caption("💡 悬停查看具体数值，点击图例可切换显示/隐藏单个ASIN")

    with tab2:
        st.markdown('<div class="chart-title">价格走势 (Price Hidden 红色✕标记)</div>', unsafe_allow_html=True)
        st.plotly_chart(create_price_chart(snapshot, selected_asins), use_container_width=True)
        st.caption("💡 红色✕标记表示该月价格被隐藏(最低价数据缺失)，可能存在隐蔽调价行为")

    with tab3:
        st.markdown('<div class="chart-title">类目排名趋势 (Y轴反向: 上方=排名靠前)</div>', unsafe_allow_html=True)
        st.plotly_chart(create_ranking_chart(snapshot, selected_asins), use_container_width=True)
        st.caption("💡 Y轴反向设计，曲线向上=排名提升，向下=排名下滑")

    with tab4:
        st.markdown('<div class="chart-title">环比涨跌柱状图 (±25%重点异动高亮)</div>', unsafe_allow_html=True)
        st.plotly_chart(create_fluctuation_chart(pct_df, selected_asins), use_container_width=True)
        st.caption("💡 深色柱表示±25%以上的重点异动，红色虚线为异动阈值参考线")

    st.divider()

    # --- 智能分析解读 ---
    st.markdown("### 🧠 步骤4: 智能运营解读")
    with st.container():
        st.markdown('<div class="insight-box">', unsafe_allow_html=True)
        insights_text = generate_insights(output_df, snapshot, pct_df, selected_asins)
        st.markdown(insights_text)
        st.markdown('</div>', unsafe_allow_html=True)

    st.divider()

    # --- 数据表格 ---
    st.markdown("### 📋 步骤5: 明细数据表")

    # 条件筛选
    filter_col1, filter_col2, filter_col3 = st.columns(3)
    with filter_col1:
        filter_type = st.radio(
            "筛选条件",
            ["全部", "环比上涨", "环比下跌", "Price Hidden", "重点异动"],
            horizontal=True
        )
    with filter_col2:
        page_size = st.selectbox("每页显示", [20, 50, 100, 200], index=1)
    with filter_col3:
        search_keyword = st.text_input("搜索(ASIN/品牌/标题)", "")

    # 应用筛选
    display_df = output_df[output_df['ASIN'].isin(selected_asins)].copy()

    if filter_type == "环比上涨":
        display_df = display_df[display_df['环比波动百分比'].astype(str).str.startswith('+')]
    elif filter_type == "环比下跌":
        display_df = display_df[display_df['环比波动百分比'].astype(str).str.startswith('-')]
    elif filter_type == "Price Hidden":
        hidden_asins = snapshot[snapshot['价格状态'] == 'Price Hidden']['ASIN'].unique()
        display_df = display_df[display_df['ASIN'].isin(hidden_asins)]
    elif filter_type == "重点异动":
        display_df = display_df[display_df['异动标记'].astype(str).str.contains('重点异动')]

    # 关键词搜索
    if search_keyword:
        mask = (
            display_df['ASIN'].str.contains(search_keyword, case=False, na=False) |
            display_df['品牌'].str.contains(search_keyword, case=False, na=False) |
            display_df['标题'].str.contains(search_keyword, case=False, na=False)
        )
        display_df = display_df[mask]

    # 分页
    total_rows = len(display_df)
    if total_rows == 0:
        st.info("当前筛选条件下无数据")
    else:
        total_pages = max(1, (total_rows + page_size - 1) // page_size)
        page = st.number_input("页码", 1, total_pages, 1, key="page")
        start_idx = (page - 1) * page_size
        end_idx = min(start_idx + page_size, total_rows)

        st.info(f"显示第 {start_idx + 1} ~ {end_idx} 条 / 共 {total_rows} 条 (第 {page}/{total_pages} 页)")

        # 格式化显示
        page_df = display_df.iloc[start_idx:end_idx].copy()
        page_df = page_df.reset_index(drop=True)

        st.dataframe(
            page_df,
            use_container_width=True,
            hide_index=True,
            column_config={
                'ASIN': st.column_config.TextColumn('ASIN', width='small'),
                '标题': st.column_config.TextColumn('标题', width='large'),
                '品牌': st.column_config.TextColumn('品牌', width='small'),
                '统计年月': st.column_config.TextColumn('统计年月', width='small'),
                '当期销量': st.column_config.NumberColumn('当期销量', format='%d'),
                '上期销量': st.column_config.NumberColumn('上期销量', format='%d'),
                '销量波动': st.column_config.NumberColumn('销量波动', format='%d'),
                '环比波动百分比': st.column_config.TextColumn('环比%', width='small'),
                '当期排名': st.column_config.NumberColumn('当期排名', format='%d'),
                '上期排名': st.column_config.NumberColumn('上期排名', format='%d'),
                '排名变动': st.column_config.NumberColumn('排名变动', format='%d'),
                '价格区间': st.column_config.TextColumn('价格区间', width='small'),
                '异动标记': st.column_config.TextColumn('异动标记', width='medium'),
            },
        )

    st.divider()

    # --- 导出功能 ---
    st.markdown("### 📥 步骤6: 导出分析结果")

    col_exp1, col_exp2 = st.columns([1, 3])
    with col_exp1:
        export_btn = st.button("📥 导出Excel", type="primary", use_container_width=True)
    with col_exp2:
        st.info("导出文件包含: 明细汇总表 | 环比上涨TOP10 | 环比下跌TOP10 | 全部重点异动")

    if export_btn:
        try:
            # 导出到内存中的BytesIO
            buffer = io.BytesIO()
            top_up = data['top_up']
            top_down = data['top_down']
            anomaly_df = data['anomaly_df']
            export_results(output_df, pct_df, top_up, top_down, anomaly_df, buffer)

            buffer.seek(0)
            st.download_button(
                label="💾 下载 竞品月度波动分析结果.xlsx",
                data=buffer.getvalue(),
                file_name="竞品月度波动分析结果.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
            st.success("✅ 导出成功！点击上方按钮下载文件。")
        except Exception as e:
            st.error(f"❌ 导出失败: {e}")

else:
    # 未上传文件时的引导
    st.info("👆 请上传Excel或CSV格式的竞品数据文件以开始分析")

    with st.expander("📖 数据字段要求"):
        st.markdown("""
        文件需包含以下字段:

        | 字段名 | 说明 | 是否必需 |
        |--------|------|----------|
        | 年月 | YYYY-MM格式 | ✅ |
        | 日期 | 具体采集日期 | ✅ |
        | 排名 | 类目排名 | ✅ |
        | 标题 | 商品标题 | ✅ |
        | ASIN | 亚马逊标准识别码 | ✅ |
        | 最低价 | 当期最低价格 | ✅ |
        | 最高价 | 当期最高价格 | ✅ |
        | 近30天销量 | 滚动30天销量 | ✅ |
        | 品牌 | 品牌名称 | ✅ |
        | 星级 | 商品评分 | 可选 |
        | 评论数 | 评论数量 | 可选 |
        | 上架时间 | 商品上架日期 | 可选 |
        | 卖家国家 | 卖家所在国家 | 可选 |
        | 卖家 | 卖家名称 | 可选 |
        | 主图地址 | 商品主图URL | 可选 |
        | 商品链接 | 商品详情页URL | 可选 |
        """)

    with st.expander("🔧 功能说明"):
        st.markdown("""
        **核心功能:**
        - 📊 **销量月度波动折线图**: 展示选定ASIN的销量变化趋势
        - 💰 **价格走势图**: 价格变化曲线，Price Hidden月份红色标注
        - 🏆 **排名趋势图**: 反向Y轴设计，直观展示排名变化
        - 📈 **环比涨跌柱状图**: ±25%异动高亮显示
        - 🧠 **智能运营解读**: 自动生成中文分析报告
        - 📋 **数据表格**: 支持筛选、搜索、分页
        - 📥 **结果导出**: 一键导出完整Excel分析报告

        **分析逻辑:**
        - 按ASIN分组，取每月最新快照构建时序序列
        - 环比计算: (当期销量 - 上期销量) / 上期销量
        - 异动阈值: ±25%
        - 边界处理: 首月无历史、上期为0、月份断层自动标注
        """)
