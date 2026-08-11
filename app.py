# -*- coding: utf-8 -*-
"""
亚马逊竞品月度波动分析 - Streamlit 网页应用
主入口文件: app.py

依赖模块:
    - analysis: 数据清洗、环比计算、Price Hidden识别、异动汇总、导出

功能:
    1. Excel/CSV文件上传与格式验证
    2. 调用analysis模块完成数据处理
    3. 追踪ASIN配置与临时ASIN添加
    4. 最新月份对比表、单ASIN时序查询
    5. 最新Top10销量柱状图、Top10价格趋势线图
    6. 数据表格(排序/搜索/分页/条件筛选)
    7. 导出Excel结果
"""
import io
import re
import pandas as pd
import numpy as np
import streamlit as st
import plotly.graph_objects as go
import plotly.express as px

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
    .config-panel {
        background: linear-gradient(135deg, #e6f7ff 0%, #f0f6ff 100%);
        border: 2px solid #1890ff;
        border-radius: 12px;
        padding: 1.5rem 2rem;
        margin: 1rem 0 1.5rem 0;
        box-shadow: 0 2px 8px rgba(24, 144, 255, 0.1);
    }
    .config-panel-title {
        font-size: 1.25rem;
        font-weight: 700;
        color: #1890ff;
        margin-bottom: 0.8rem;
    }
    .config-panel-hint {
        font-size: 0.8rem;
        color: #999;
        margin-top: 0.5rem;
        font-style: italic;
    }
    .config-panel-stat {
        display: inline-block;
        background: #1890ff;
        color: white;
        padding: 2px 10px;
        border-radius: 10px;
        font-size: 0.8rem;
        margin-left: 8px;
    }
    .panel-header {
        font-size: 1.3rem;
        font-weight: 700;
        color: #1f77b4;
        margin: 1.5rem 0 0.8rem 0;
        padding-bottom: 0.5rem;
        border-bottom: 2px solid #1f77b4;
    }
</style>
""", unsafe_allow_html=True)

st.markdown('<div class="main-header">📊 亚马逊竞品月度波动分析</div>', unsafe_allow_html=True)
st.markdown('<div class="sub-header">按ASIN追踪月度销量波动 · 环比异动识别 · 价格与排名关联分析</div>', unsafe_allow_html=True)

REQUIRED_COLUMNS = [
    '年月', '日期', '排名', '标题', 'ASIN',
    '最低价', '最高价', '近30天销量', '品牌'
]


# ============================================================
# 精简名称提取函数
# ============================================================
def extract_simplified_title(title):
    """Extract simplified name from product title.
    Rules: 1st English word + max number + '件套'
    Examples: 'Riccle 88 pcs Cake Decorating Kit' → 'Riccle 88件套'
    """
    if pd.isna(title) or not str(title).strip():
        return '名称识别异常'
    title = str(title).strip()
    words = title.split()
    first_word = ''
    for w in words:
        if re.match(r'^[a-zA-Z]+$', w):
            first_word = w
            break
    if not first_word:
        first_word = words[0] if words else '名称识别异常'
    numbers = re.findall(r'\d+', title)
    if numbers:
        max_num = max(int(n) for n in numbers)
        return f"{first_word} {max_num}件套"
    else:
        return first_word


# ============================================================
# 数据处理(带缓存)
# ============================================================
@st.cache_data(show_spinner="正在处理数据...")
def process_data(uploaded_file_bytes, file_name):
    file_obj = io.BytesIO(uploaded_file_bytes)
    df = load_data(file_obj)
    df, snapshot = preprocess_data(df)
    snapshot = identify_price_hidden(snapshot)
    all_months = sorted(df['年月'].unique())
    result_df = calculate_fluctuations(snapshot, all_months)
    output_df = format_output(result_df)
    top_up, top_down, anomaly_df, pct_df = get_anomaly_summaries(output_df)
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
# 图表生成函数(更新: hover显示精简名称)
# ============================================================
def create_sales_chart(snapshot, selected_asins):
    fig = go.Figure()
    for asin in selected_asins:
        sub = snapshot[snapshot['ASIN'] == asin].sort_values('年月_dt')
        if sub.empty:
            continue
        brand = sub['品牌'].iloc[0]
        simplified = sub['精简名称'].iloc[0] if '精简名称' in sub.columns else asin
        label = f"{simplified} ({brand})"
        fig.add_trace(go.Scatter(
            x=sub['年月'],
            y=sub['近30天销量'],
            mode='lines+markers',
            name=label,
            hovertemplate='<b>%{text}</b><br>年月: %{x}<br>销量: %{y:.0f}<extra></extra>',
            text=[f"{simplified} | {asin}"] * len(sub),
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
    fig = go.Figure()
    for asin in selected_asins:
        sub = snapshot[snapshot['ASIN'] == asin].sort_values('年月_dt')
        if sub.empty:
            continue
        brand = sub['品牌'].iloc[0]
        simplified = sub['精简名称'].iloc[0] if '精简名称' in sub.columns else asin
        label = f"{simplified} ({brand})"

        fig.add_trace(go.Scatter(
            x=sub['年月'],
            y=sub['最低价'],
            mode='lines+markers',
            name=label,
            hovertemplate='<b>%{text}</b><br>年月: %{x}<br>最低价: $%{y:.2f}<extra></extra>',
            text=[f"{simplified} | {asin}"] * len(sub),
            line=dict(width=2),
            marker=dict(size=7),
            connectgaps=False,
        ))

        hidden = sub[sub['价格状态'] == 'Price Hidden']
        if not hidden.empty:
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
                text=[f"{simplified} | {asin}"] * len(hidden),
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
    fig = go.Figure()
    for asin in selected_asins:
        sub = snapshot[snapshot['ASIN'] == asin].sort_values('年月_dt')
        if sub.empty:
            continue
        brand = sub['品牌'].iloc[0]
        simplified = sub['精简名称'].iloc[0] if '精简名称' in sub.columns else asin
        label = f"{simplified} ({brand})"
        fig.add_trace(go.Scatter(
            x=sub['年月'],
            y=sub['排名'],
            mode='lines+markers',
            name=label,
            hovertemplate='<b>%{text}</b><br>年月: %{x}<br>排名: #%{y}<extra></extra>',
            text=[f"{simplified} | {asin}"] * len(sub),
            line=dict(width=2),
            marker=dict(size=7),
        ))
    fig.update_layout(
        title="类目排名趋势 (Y轴反向: 上方=排名靠前)",
        xaxis_title="年月",
        yaxis_title="类目排名",
        yaxis=dict(autorange='reversed'),
        hovermode='x unified',
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        height=420,
        template='plotly_white',
    )
    return fig


def create_fluctuation_chart(pct_df, selected_asins):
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
        simplified = sub['精简名称'].iloc[0] if '精简名称' in sub.columns else asin
        label = f"{simplified} ({brand})"

        colors = []
        for val in sub['环比数值']:
            if val >= 25:
                colors.append('#e63846')
            elif val > 0:
                colors.append('#67c23a')
            elif val <= -25:
                colors.append('#c0392b')
            else:
                colors.append('#95d475')

        fig.add_trace(go.Bar(
            x=sub['统计年月'],
            y=sub['环比数值'],
            name=label,
            marker_color=colors,
            hovertemplate='<b>%{text}</b><br>年月: %{x}<br>环比: %{y:.2f}%<extra></extra>',
            text=[f"{simplified} | {asin}"] * len(sub),
        ))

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
# 新增图表: Panel ③ Top10销量柱状图
# ============================================================
def create_top10_sales_bar_chart(snapshot, max_month):
    max_month_data = snapshot[snapshot['年月'] == max_month].copy()
    if max_month_data.empty:
        return None, []

    top10 = max_month_data.nlargest(10, '近30天销量').copy()
    top10_asins = top10['ASIN'].tolist()

    fig = go.Figure()
    fig.add_trace(go.Bar(
        y=top10['精简名称'],
        x=top10['近30天销量'],
        orientation='h',
        hovertemplate=(
            '<b>%{text}</b><br>'
            'ASIN: %{customdata[0]}<br>'
            '品牌: %{customdata[1]}<br>'
            '类目排名: %{customdata[2]}<br>'
            '最低价: $%{customdata[3]:.2f}<extra></extra>'
        ),
        text=top10['精简名称'],
        customdata=list(zip(
            top10['ASIN'],
            top10['品牌'],
            top10['排名'],
            top10['最低价']
        )),
        marker_color='#1f77b4',
    ))

    fig.update_layout(
        title=f"{max_month} 最新月份 Top10 销量排行",
        xaxis_title="近30天销量",
        yaxis_title="精简名称",
        height=500,
        template='plotly_white',
        margin=dict(l=200),
    )

    return fig, top10_asins


# ============================================================
# 新增图表: Panel ④ Top10价格趋势折线图
# ============================================================
def create_top10_price_trend_chart(snapshot, top10_asins):
    if not top10_asins:
        return None

    top10_data = snapshot[snapshot['ASIN'].isin(top10_asins)].copy()
    if top10_data.empty:
        return None

    fig = go.Figure()
    colors = px.colors.qualitative.Set2

    for i, asin in enumerate(top10_asins):
        sub = top10_data[top10_data['ASIN'] == asin].sort_values('年月_dt')
        if sub.empty:
            continue
        simplified = sub['精简名称'].iloc[0] if '精简名称' in sub.columns else asin
        brand = sub['品牌'].iloc[0]
        label = f"{simplified}"

        fig.add_trace(go.Scatter(
            x=sub['年月'],
            y=sub['最低价'],
            mode='lines+markers',
            name=label,
            hovertemplate=(
                '<b>%{text}</b><br>'
                'ASIN: %{customdata[0]}<br>'
                '品牌: %{customdata[1]}<br>'
                '类目排名: %{customdata[2]}<br>'
                '最低价: $%{y:.2f}<extra></extra>'
            ),
            text=[f"{simplified} | {asin}"] * len(sub),
            customdata=list(zip(
                sub['ASIN'],
                sub['品牌'],
                sub['排名']
            )),
            line=dict(width=2, color=colors[i % len(colors)]),
            marker=dict(size=6),
            connectgaps=False,
        ))

    fig.update_layout(
        title="Top10 最低价月度走势",
        xaxis_title="年月",
        yaxis_title="最低价 ($)",
        hovermode='x unified',
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        height=500,
        template='plotly_white',
    )
    return fig


# ============================================================
# 新增图表: Panel ② 单ASIN销量/价格双图表
# ============================================================
def create_single_asin_charts(snapshot, asin):
    sub = snapshot[snapshot['ASIN'] == asin].sort_values('年月_dt')
    if sub.empty:
        return None, None

    simplified = sub['精简名称'].iloc[0] if '精简名称' in sub.columns else asin
    brand = sub['品牌'].iloc[0]

    # 销量折线图
    fig_sales = go.Figure()
    fig_sales.add_trace(go.Scatter(
        x=sub['年月'],
        y=sub['近30天销量'],
        mode='lines+markers',
        name=simplified,
        hovertemplate='<b>%{text}</b><br>年月: %{x}<br>销量: %{y:.0f}<extra></extra>',
        text=[f"{simplified} | {asin}"] * len(sub),
        line=dict(width=2.5, color='#1f77b4'),
        marker=dict(size=8),
    ))
    fig_sales.update_layout(
        title=f"近30天销量趋势 — {simplified}",
        xaxis_title="年月",
        yaxis_title="近30天销量",
        height=380,
        template='plotly_white',
        hovermode='x unified',
    )

    # 价格折线图
    fig_price = go.Figure()
    fig_price.add_trace(go.Scatter(
        x=sub['年月'],
        y=sub['最低价'],
        mode='lines+markers',
        name=simplified,
        hovertemplate='<b>%{text}</b><br>年月: %{x}<br>最低价: $%{y:.2f}<extra></extra>',
        text=[f"{simplified} | {asin}"] * len(sub),
        line=dict(width=2.5, color='#ff7f0e'),
        marker=dict(size=8),
        connectgaps=False,
    ))
    # Price Hidden标记
    hidden = sub[sub['价格状态'] == 'Price Hidden']
    if not hidden.empty:
        hidden_prices = hidden['最低价'].copy()
        for idx in hidden_prices.index:
            val = sub.loc[:idx, '最低价'].dropna()
            hidden_prices.loc[idx] = val.iloc[-1] if not val.empty else 0
        fig_price.add_trace(go.Scatter(
            x=hidden['年月'],
            y=hidden_prices,
            mode='markers',
            name='Price Hidden',
            marker=dict(symbol='x', size=14, color='red',
                        line=dict(width=2, color='darkred')),
            hovertemplate='<b>%{text}</b><br>年月: %{x}<br>⚠️ Price Hidden<extra></extra>',
            text=[f"{simplified} | {asin}"] * len(hidden),
            showlegend=False,
        ))
    fig_price.update_layout(
        title=f"最低价月度走势 — {simplified}",
        xaxis_title="年月",
        yaxis_title="最低价 ($)",
        height=380,
        template='plotly_white',
        hovermode='x unified',
    )

    return fig_sales, fig_price


# ============================================================
# 智能分析解读生成
# ============================================================
def generate_insights(output_df, snapshot, pct_df, selected_asins):
    insights = []

    filtered = output_df[output_df['ASIN'].isin(selected_asins)]
    filtered_pct = pct_df[pct_df['ASIN'].isin(selected_asins)]
    filtered_snap = snapshot[snapshot['ASIN'].isin(selected_asins)]

    if filtered.empty:
        return "暂无可分析数据。"

    total_records = len(filtered)
    asin_count = filtered['ASIN'].nunique()
    months = sorted(filtered['统计年月'].unique())
    insights.append(f"### 📈 总体趋势分析\n")
    insights.append(f"当前筛选 **{asin_count}** 个ASIN，覆盖 **{len(months)}** 个月份"
                    f"（{months[0]} ~ {months[-1]}），共 **{total_records}** 条ASIN-月记录。\n")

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
                simplified = row.get('精简名称', row['ASIN'])
                insights.append(
                    f"- **{simplified}** ({row['品牌']}) {row['统计年月']}："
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
                simplified = row.get('精简名称', row['ASIN'])
                insights.append(
                    f"- **{simplified}** ({row['品牌']}) {row['统计年月']}："
                    f"销量 {int(row['上期销量'])}→{int(row['当期销量'])}，"
                    f"环比 **{row['环比数值']:.2f}%**{rank_note}\n"
                )

    price_hidden = filtered_snap[filtered_snap['价格状态'] == 'Price Hidden']
    if not price_hidden.empty:
        insights.append(f"\n### 🔴 Price Hidden 分析\n")
        insights.append(f"所选ASIN中有 **{len(price_hidden)}** 条记录出现价格隐藏"
                        f"（涉及 {price_hidden['ASIN'].nunique()} 个ASIN）。"
                        f"价格隐藏可能由于卖方临时调价、促销活动隐藏原价、或数据采集限制所致，"
                        f"建议结合销量趋势判断是否存在降价冲量行为。\n")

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

# === 数据缓存机制 ===
CACHE_KEY_DF = 'cached_df_raw'
CACHE_KEY_FILENAME = 'cached_filename'
CACHE_KEY_PROCESSED = 'cached_processed_data'

if CACHE_KEY_DF not in st.session_state:
    st.session_state[CACHE_KEY_DF] = None
if CACHE_KEY_FILENAME not in st.session_state:
    st.session_state[CACHE_KEY_FILENAME] = None
if CACHE_KEY_PROCESSED not in st.session_state:
    st.session_state[CACHE_KEY_PROCESSED] = None

has_cached_data = st.session_state[CACHE_KEY_DF] is not None
has_data = has_cached_data

# --- 文件上传与缓存管理 ---
with st.container():
    col_upload, col_clear = st.columns([4, 1])

    with col_upload:
        st.markdown("### 📁 步骤1: 上传数据文件")

        if has_cached_data:
            cached_rows = len(st.session_state[CACHE_KEY_DF])
            st.info(f"📌 已缓存数据: **{st.session_state[CACHE_KEY_FILENAME]}** "
                    f"({cached_rows:,} 行) — 数据已自动加载，可直接进行分析")
        else:
            st.info("👋 欢迎使用！请上传爬虫生成的Excel或CSV数据文件以开始分析")

        uploaded_file = st.file_uploader(
            "选择Excel(.xlsx)或CSV文件",
            type=['xlsx', 'xls', 'csv'],
            help="文件需包含: 年月、日期、排名、标题、ASIN、最低价、最高价、近30天销量、品牌 等字段",
            key="file_uploader_main"
        )

    with col_clear:
        st.markdown("<div style='height: 28px'></div>", unsafe_allow_html=True)
        if has_cached_data:
            if st.button("🗑️ 清空缓存", use_container_width=True, type="secondary"):
                st.session_state[CACHE_KEY_DF] = None
                st.session_state[CACHE_KEY_FILENAME] = None
                st.session_state[CACHE_KEY_PROCESSED] = None
                st.success("✅ 缓存已清空，请上传新数据文件")
                st.rerun()
        else:
            st.button("🗑️ 清空缓存", use_container_width=True, type="secondary", disabled=True)

# --- 数据加载逻辑 ---
if not has_cached_data:
    if uploaded_file is None:
        has_data = False
    else:
        file_bytes = uploaded_file.read()

        if len(file_bytes) == 0:
            st.error("❌ 上传的文件为空，请检查文件内容后重新上传")
            st.stop()

        try:
            preview_df = load_data(io.BytesIO(file_bytes))
        except Exception as e:
            st.error(f"❌ 文件读取失败: {e}")
            st.info("请确认文件格式正确且未损坏")
            st.stop()

        if len(preview_df) == 0:
            st.error("❌ 文件内无有效数据，请检查文件内容后重新上传")
            st.stop()

        missing_cols = [col for col in REQUIRED_COLUMNS if col not in preview_df.columns]
        if missing_cols:
            st.error(f"❌ 文件缺少必需字段: **{', '.join(missing_cols)}**")
            st.info(f"当前文件字段: {', '.join(preview_df.columns.tolist())}")
            st.info("请修正表头后重新上传，必需字段列表请参考下方「数据字段要求」")
            st.stop()

        st.success(f"✅ 文件验证通过: {len(preview_df)} 行 × {len(preview_df.columns)} 列")

        with st.spinner("⏳ 数据加载中，请稍候..."):
            try:
                data = process_data(file_bytes, uploaded_file.name)
            except Exception as e:
                st.error(f"❌ 数据处理失败: {e}")
                st.stop()

        st.session_state[CACHE_KEY_DF] = preview_df
        st.session_state[CACHE_KEY_FILENAME] = uploaded_file.name
        st.session_state[CACHE_KEY_PROCESSED] = data

        output_df = data['output_df']
        snapshot = data['snapshot']
        result_df = data['result_df']
        pct_df = data['pct_df']
        stats = data['stats']
        has_data = True

else:
    data = st.session_state[CACHE_KEY_PROCESSED]
    output_df = data['output_df']
    snapshot = data['snapshot']
    result_df = data['result_df']
    pct_df = data['pct_df']
    stats = data['stats']
    has_data = True

if not has_data:
    st.markdown("---")
    st.markdown("### 📭 暂无数据")
    st.info("**暂无数据，请上传Excel文件以进行分析**")
    st.stop()

# === 数据量检查 ===
total_rows_in_data = len(snapshot)
if total_rows_in_data < 10:
    st.warning(f"⚠️ 当前数据仅 **{total_rows_in_data}** 条记录，数据量较少，部分分析功能可能受限。建议上传更完整的数据文件。")

# === 为所有数据框添加 精简名称 列 ===
snapshot['精简名称'] = snapshot['标题'].apply(extract_simplified_title)
output_df['精简名称'] = output_df['标题'].apply(extract_simplified_title)
result_df['精简名称'] = result_df['标题'].apply(extract_simplified_title)
if not pct_df.empty:
    pct_df['精简名称'] = pct_df['标题'].apply(extract_simplified_title)

# ============================================================
# 追踪ASIN配置面板
# ============================================================
DEFAULT_TRACKING_ASINS = """B07CTH3722
B0CSK4TB45
B08JXQ64GL
B0D129SWSX
B0F9PD5LP4
B0B41WY8QS"""


def clean_asin_list(text):
    lines = text.strip().split('\n')
    cleaned = []
    seen = set()
    for line in lines:
        asin = line.strip()
        asin = ''.join(c for c in asin if c.isalnum())
        if asin and asin not in seen:
            seen.add(asin)
            cleaned.append(asin)
    return cleaned


st.markdown('<div class="config-panel">', unsafe_allow_html=True)
st.markdown('<div class="config-panel-title">🎯 追踪ASIN设置</div>', unsafe_allow_html=True)

col_config1, col_config2 = st.columns([3, 2])

with col_config1:
    tracking_text = st.text_area(
        "追踪ASIN清单 (每行一个)",
        value=DEFAULT_TRACKING_ASINS,
        height=150,
        help="粘贴多个ASIN，系统自动按行识别。支持空行、前后空格自动清理。",
        key="tracking_asin_text"
    )

    tracking_asins = clean_asin_list(tracking_text)

    st.markdown(
        '<div class="config-panel-hint">💡 如需新增追踪竞品，直接在上方文本框换行添加ASIN，'
        '无需修改代码，刷新即可生效</div>',
        unsafe_allow_html=True
    )

with col_config2:
    tracking_mode = st.radio(
        "分析范围",
        ["仅分析追踪清单内ASIN", "展示全部竞品ASIN"],
        index=0,
        help="选择仅分析您配置的追踪清单，还是展示全部竞品数据",
        key="tracking_mode"
    )

st.markdown('</div>', unsafe_allow_html=True)

# --- 临时ASIN添加 (用于Panel ①②) ---
st.markdown("#### 🔎 临时添加ASIN (仅本次分析会话有效)")
temp_asin_input = st.text_input(
    "输入单个ASIN进行临时添加",
    value="",
    help="输入后自动合并到追踪清单中，本次会话有效",
    key="temp_asin_input"
)

temp_asins = []
if temp_asin_input.strip():
    temp_clean = ''.join(c for c in temp_asin_input.strip() if c.isalnum())
    if temp_clean:
        temp_asins = [temp_clean]
        st.caption(f"✅ 临时ASIN已添加: **{temp_clean}**")

# 合并追踪清单 + 临时ASIN (去重)
all_tracking_asins = list(dict.fromkeys(tracking_asins + temp_asins))

# 统计信息将在数据加载后显示
st.caption(f"📋 追踪清单: {len(tracking_asins)} 个ASIN"
           + (f" (临时追加: {len(temp_asins)})" if temp_asins else ""))

# ============================================================
# 数据加载逻辑 (缓存复用 / 新上传)
# ============================================================
CACHE_KEY_DF = 'cached_df_raw'
CACHE_KEY_FILENAME = 'cached_filename'
CACHE_KEY_PROCESSED = 'cached_processed_data'

if CACHE_KEY_DF not in st.session_state:
    st.session_state[CACHE_KEY_DF] = None
if CACHE_KEY_FILENAME not in st.session_state:
    st.session_state[CACHE_KEY_FILENAME] = None
if CACHE_KEY_PROCESSED not in st.session_state:
    st.session_state[CACHE_KEY_PROCESSED] = None

has_cached_data = st.session_state[CACHE_KEY_DF] is not None

# --- 文件上传区 ---
st.markdown("---")
st.markdown('<div class="panel-header">📁 步骤1: 上传数据文件</div>', unsafe_allow_html=True)

uploaded_file = st.file_uploader(
    "选择Excel(.xlsx)或CSV文件",
    type=['xlsx', 'csv'],
    help="上传爬虫生成的原始数据文件，系统将自动缓存处理结果"
)

# --- 缓存状态指示 ---
if has_cached_data:
    cached_name = st.session_state[CACHE_KEY_FILENAME]
    cached_df = st.session_state[CACHE_KEY_DF]
    st.success(f"💾 **已缓存数据**: {cached_name} ({len(cached_df)}行) — 数据已自动复用，无需重新上传")

    if st.button("🗑️ 清空缓存，上传新数据", use_container_width=True, type="secondary"):
        st.session_state[CACHE_KEY_DF] = None
        st.session_state[CACHE_KEY_FILENAME] = None
        st.session_state[CACHE_KEY_PROCESSED] = None
        st.rerun()
else:
    st.button("🗑️ 清空缓存", use_container_width=True, type="secondary", disabled=True)

# --- 数据加载逻辑 ---
if not has_cached_data:
    if uploaded_file is None:
        has_data = False
    else:
        file_bytes = uploaded_file.read()
        if len(file_bytes) == 0:
            st.error("❌ 上传的文件为空，请检查文件内容后重新上传")
            has_data = False
        else:
            try:
                file_obj = io.BytesIO(file_bytes)
                with st.spinner("⏳ 数据加载中，请稍候..."):
                    df = load_data(file_obj)

                if len(df) == 0:
                    st.error("❌ 文件内无有效数据，请检查文件内容后重新上传")
                    has_data = False
                else:
                    # 表头验证
                    REQUIRED_COLUMNS = ['年月', '日期', '排名', '标题', 'ASIN',
                                        '最低价', '最高价', '近30天销量', '品牌']
                    existing_cols = set(df.columns)
                    missing_cols = [c for c in REQUIRED_COLUMNS if c not in existing_cols]
                    if missing_cols:
                        st.error(f"❌ 文件缺少必需字段: **{', '.join(missing_cols)}**")
                        st.caption(f"当前文件包含字段: {', '.join(list(df.columns)[:10])}...")
                        st.info("💡 请检查文件格式，确保包含所有必需列后重新上传")
                        has_data = False
                    else:
                        # 处理数据
                        with st.spinner("⏳ 正在分析数据，请稍候..."):
                            result = process_data(df)

                        # 写入缓存
                        st.session_state[CACHE_KEY_DF] = df
                        st.session_state[CACHE_KEY_FILENAME] = uploaded_file.name
                        st.session_state[CACHE_KEY_PROCESSED] = result

                        has_data = True
                        st.success(f"✅ 数据加载成功！共 {len(df):,} 行数据")
            except Exception as e:
                st.error(f"❌ 文件读取失败: {str(e)}")
                has_data = False
else:
    # 从缓存复用
    result = st.session_state[CACHE_KEY_PROCESSED]
    df = st.session_state[CACHE_KEY_DF]
    has_data = True

# --- 提取处理结果 ---
if has_data:
    output_df = result['output_df']
    snapshot = result['snapshot']
    result_df = result['result_df']
    pct_df = result['pct_df']
    stats = result['stats']
    all_months_list = result['all_months']

    # 追加精简名称列到所有DataFrame
    for d in [snapshot, output_df, result_df, pct_df]:
        if d is not None and not d.empty and '标题' in d.columns and '精简名称' not in d.columns:
            d['精简名称'] = d['标题'].apply(extract_simplified_title)
    # snapshot用'标题'，output_df也用'标题'，统一处理
    if '标题' in snapshot.columns and '精简名称' not in snapshot.columns:
        snapshot['精简名称'] = snapshot['标题'].apply(extract_simplified_title)
    if '标题' in output_df.columns and '精简名称' not in output_df.columns:
        output_df['精简名称'] = output_df['标题'].apply(extract_simplified_title)

    # 更新追踪ASIN统计
    if tracking_mode == "仅分析追踪清单内ASIN":
        tracked_in_data = [a for a in tracking_asins if a in output_df['ASIN'].values]
        st.caption(f"📊 追踪清单中 **{len(tracked_in_data)}** 个ASIN存在于当前数据集中"
                   + (f"（含{len(temp_asins)}个临时添加）" if temp_asins else ""))
    else:
        st.caption(f"📊 当前数据集共 **{stats['unique_asins']}** 个ASIN"
                   + (f"（追踪清单{len(tracking_asins)}个）" if tracking_asins else ""))
else:
    st.markdown("---")
    st.markdown("### 📭 暂无数据")
    st.info("**暂无数据，请上传Excel文件以进行分析**")
    st.stop()

# === 数据过滤逻辑 (Panel ①②受追踪开关控制, Panel ③④用全量数据) ===
if tracking_mode == "仅分析追踪清单内ASIN" and tracking_asins:
    tracked_set = set(all_tracking_asins)
    source_output_df = output_df[output_df['ASIN'].isin(tracked_set)].copy()
    source_snapshot = snapshot[snapshot['ASIN'].isin(tracked_set)].copy()
    source_result_df = result_df[result_df['ASIN'].isin(tracked_set)].copy()
    source_pct_df = pct_df[pct_df['ASIN'].isin(tracked_set)].copy()
    source_all_asins = sorted(source_output_df['ASIN'].unique())
    is_filtered_mode = True
else:
    source_output_df = output_df.copy()
    source_snapshot = snapshot.copy()
    source_result_df = result_df.copy()
    source_pct_df = pct_df.copy()
    source_all_asins = sorted(output_df['ASIN'].unique())
    is_filtered_mode = False

if is_filtered_mode and source_output_df.empty:
    st.warning("⚠️ 追踪清单中没有匹配的ASIN，已自动切换为展示全部竞品")
    source_output_df = output_df.copy()
    source_snapshot = snapshot.copy()
    source_result_df = result_df.copy()
    source_pct_df = pct_df.copy()
    source_all_asins = sorted(output_df['ASIN'].unique())
    is_filtered_mode = False

# === Panel ③④使用全量数据 ===
full_output_df = output_df.copy()
full_snapshot = snapshot.copy()

# === 自动检测最新月份 ===
all_months_sorted = sorted(snapshot['年月'].unique())
max_month = all_months_sorted[-1] if all_months_sorted else None
prev_month = all_months_sorted[-2] if len(all_months_sorted) >= 2 else None

# === 数据概览统计 ===
source_total = len(source_output_df)
source_unique = source_output_df['ASIN'].nunique()
source_pct_count = source_pct_df.shape[0]
source_anomaly = source_output_df['异动标记'].astype(str).str.contains('重点异动').sum()
source_anomaly_up = int((source_pct_df['环比数值'] >= 25).sum()) if not source_pct_df.empty else 0
source_anomaly_down = int((source_pct_df['环比数值'] <= -25).sum()) if not source_pct_df.empty else 0
source_ph = len(source_snapshot[source_snapshot['价格状态'] == 'Price Hidden'])

st.divider()

mode_label = "追踪清单" if is_filtered_mode else "全部竞品"
st.markdown(f"### 📋 数据概览 <span class='config-panel-stat'>{mode_label}</span>", unsafe_allow_html=True)
col1, col2, col3, col4, col5 = st.columns(5)
with col1:
    st.metric("ASIN-月记录", f"{source_total:,}")
with col2:
    st.metric("唯一ASIN", f"{source_unique:,}")
with col3:
    st.metric("可计算环比", f"{source_pct_count:,}")
with col4:
    st.metric("重点异动", f"{source_anomaly:,}",
               delta=f"↑{source_anomaly_up} ↓{source_anomaly_down}")
with col5:
    st.metric("Price Hidden", f"{source_ph:,}")

st.divider()

# ============================================================
# Panel ①: 最新月份对比表
# ============================================================
st.markdown('<div class="panel-header">📊 ① 最新月份销量对比表</div>', unsafe_allow_html=True)

if max_month is None:
    st.warning("⚠️ 数据不足，无法进行月份对比分析")
else:
    st.markdown(f"**最新月份: {max_month}**"
                + (f" | 对比月份: {prev_month}" if prev_month else " (无上月对比数据)"))

    # 构建对比表数据
    panel1_rows = []
    tracking_in_source = [a for a in all_tracking_asins if a in source_snapshot['ASIN'].values]

    if not tracking_in_source:
        if is_filtered_mode:
            st.warning("⚠️ 追踪清单中的ASIN均不在当前数据中")
        else:
            st.info("暂无ASIN数据")
    else:
        for asin in tracking_in_source:
            curr_row = source_snapshot[source_snapshot['ASIN'] == asin]
            curr_row = curr_row[curr_row['年月'] == max_month]

            if curr_row.empty:
                panel1_rows.append({
                    '精简名称': '-',
                    'ASIN': asin,
                    '商品标题': '-',
                    '最新月份销量': '-',
                    '上月销量': '-',
                    '销量环比增减量': '-',
                    '销量环比变动百分比': '-',
                    '当月最低价': '-',
                    '上月最低价': '-',
                    '价格环比变动': '-',
                })
                continue

            curr = curr_row.iloc[0]
            simplified = curr['精简名称']
            title = curr['标题'] if '标题' in curr.index else '-'
            curr_sales = curr['近30天销量'] if pd.notna(curr['近30天销量']) else 0
            curr_price = curr['最低价'] if pd.notna(curr['最低价']) else None

            # 获取上月数据
            prev_sales = None
            prev_price = None
            if prev_month:
                prev_row = source_snapshot[
                    (source_snapshot['ASIN'] == asin) &
                    (source_snapshot['年月'] == prev_month)
                ]
                if not prev_row.empty:
                    prev = prev_row.iloc[0]
                    prev_sales = prev['近30天销量'] if pd.notna(prev['近30天销量']) else None
                    prev_price = prev['最低价'] if pd.notna(prev['最低价']) else None

            # 计算环比
            if prev_sales is not None and curr_sales is not None and prev_sales != 0:
                sales_change = curr_sales - prev_sales
                sales_pct = (curr_sales - prev_sales) / prev_sales * 100
                sales_pct_str = f"{sales_pct:+.2f}%"
                sales_change_str = f"{sales_change:+d}"
            elif prev_sales is not None and prev_sales == 0 and curr_sales > 0:
                sales_change = curr_sales - prev_sales
                sales_pct_str = "上月为0，无法计算"
                sales_change_str = f"+{sales_change}"
            elif prev_sales is None:
                sales_change_str = "无历史数据"
                sales_pct_str = "无历史数据"
            else:
                sales_change_str = f"{curr_sales - prev_sales:+d}" if prev_sales is not None else "无历史数据"
                sales_pct_str = "数据异常"

            # 价格环比
            if curr_price is not None and prev_price is not None and prev_price != 0:
                price_change = curr_price - prev_price
                price_change_pct = (curr_price - prev_price) / prev_price * 100
                price_change_str = f"${price_change:+.2f} ({price_change_pct:+.2f}%)"
            elif curr_price is not None and prev_price is None:
                price_change_str = f"${curr_price:.2f} (无上月数据)"
            elif curr_price is None and prev_price is not None:
                price_change_str = f"(无当月数据) 上月${prev_price:.2f}"
            elif curr_price is not None:
                price_change_str = f"${curr_price:.2f}"
            else:
                price_change_str = "无价格数据"

            panel1_rows.append({
                '精简名称': simplified,
                'ASIN': asin,
                '商品标题': title,
                '最新月份销量': int(curr_sales) if pd.notna(curr_sales) else '-',
                '上月销量': int(prev_sales) if prev_sales is not None else '无历史数据',
                '销量环比增减量': sales_change_str,
                '销量环比变动百分比': sales_pct_str,
                '当月最低价': f"${curr_price:.2f}" if curr_price is not None else 'Price Hidden',
                '上月最低价': f"${prev_price:.2f}" if prev_price is not None else 'Price Hidden',
                '价格环比变动': price_change_str,
            })

        if panel1_rows:
            panel1_df = pd.DataFrame(panel1_rows)
            st.dataframe(
                panel1_df,
                use_container_width=True,
                hide_index=True,
                column_config={
                    '精简名称': st.column_config.TextColumn('精简名称', width='medium'),
                    'ASIN': st.column_config.TextColumn('ASIN', width='small'),
                    '商品标题': st.column_config.TextColumn('商品标题', width='large'),
                    '最新月份销量': st.column_config.NumberColumn(f'{max_month}销量', format='%d'),
                    '上月销量': st.column_config.TextColumn(f'{prev_month or "上月"}销量', width='small'),
                    '销量环比增减量': st.column_config.TextColumn('销量环比增减量', width='small'),
                    '销量环比变动百分比': st.column_config.TextColumn('销量环比变动%', width='small'),
                    '当月最低价': st.column_config.TextColumn(f'{max_month}最低价', width='small'),
                    '上月最低价': st.column_config.TextColumn(f'{prev_month or "上月"}最低价', width='small'),
                    '价格环比变动': st.column_config.TextColumn('价格环比变动', width='medium'),
                },
            )
            st.caption("💡 红色=销量/价格下跌，绿色=销量/价格上涨（通过+/-符号区分方向）")

st.divider()

# ============================================================
# Panel ②: 单ASIN时序查询
# ============================================================
st.markdown('<div class="panel-header">🔍 ② 单ASIN时序查询</div>', unsafe_allow_html=True)

# 构建下拉选项 (格式: 精简名称 (ASIN))
if is_filtered_mode:
    panel2_candidates = [a for a in all_tracking_asins if a in source_snapshot['ASIN'].values]
else:
    panel2_candidates = sorted(source_snapshot['ASIN'].unique())

if not panel2_candidates:
    st.info("⚠️ 当前无可用的ASIN，请先在上方配置追踪ASIN")
else:
    # 构建 label -> ASIN 映射
    panel2_options = []
    panel2_label_map = {}
    for asin in panel2_candidates:
        match_row = source_snapshot[source_snapshot['ASIN'] == asin]
        if not match_row.empty:
            simplified = match_row['精简名称'].iloc[0]
            brand = match_row['品牌'].iloc[0]
            label = f"{simplified} ({asin})"
        else:
            label = f"{asin}"
            simplified = asin
        panel2_options.append(label)
        panel2_label_map[label] = asin

    selected_label = st.selectbox(
        "选择ASIN",
        panel2_options,
        index=0,
        key="panel2_select",
        help="选择一个ASIN查看其完整时序数据"
    )
    selected_asin = panel2_label_map.get(selected_label, panel2_candidates[0])

    fig_sales, fig_price = create_single_asin_charts(source_snapshot, selected_asin)

    if fig_sales is not None and fig_price is not None:
        col_chart1, col_chart2 = st.columns(2)
        with col_chart1:
            st.plotly_chart(fig_sales, use_container_width=True)
        with col_chart2:
            st.plotly_chart(fig_price, use_container_width=True)
    else:
        st.warning("⚠️ 该ASIN暂无足够数据生成图表")

st.divider()

# ============================================================
# Panel ③: 最新月份 Top10 销量柱状图
# (使用全量数据, 不受追踪清单筛选影响)
# ============================================================
st.markdown('<div class="panel-header">🏆 ③ 最新月份 Top10 销量排行</div>', unsafe_allow_html=True)

if max_month:
    fig_top10, top10_asins = create_top10_sales_bar_chart(snapshot, max_month)

    if fig_top10 is None:
        st.warning("⚠️ 最新月份无数据")
    else:
        st.plotly_chart(fig_top10, use_container_width=True)

        # Top10详情表
        st.markdown("#### Top10 详情数据")
        top10_detail = snapshot[snapshot['ASIN'].isin(top10_asins) & (snapshot['年月'] == max_month)].copy()
        top10_detail = top10_detail.sort_values('近30天销量', ascending=False)

        if not top10_detail.empty:
            top10_table = top10_detail[['精简名称', 'ASIN', '品牌', '排名', '近30天销量', '最低价']].copy()
            top10_table.columns = ['精简名称', 'ASIN', '品牌', '类目排名', '近30天销量', '最低价']
            top10_table['最低价'] = top10_table['最低价'].apply(
                lambda x: f"${x:.2f}" if pd.notna(x) else 'Price Hidden'
            )
            st.dataframe(
                top10_table,
                use_container_width=True,
                hide_index=True,
                column_config={
                    '精简名称': st.column_config.TextColumn('精简名称', width='medium'),
                    'ASIN': st.column_config.TextColumn('ASIN', width='small'),
                    '品牌': st.column_config.TextColumn('品牌', width='small'),
                    '类目排名': st.column_config.NumberColumn('类目排名', format='%d'),
                    '近30天销量': st.column_config.NumberColumn('近30天销量', format='%d'),
                    '最低价': st.column_config.TextColumn('最低价', width='small'),
                },
            )
else:
    st.warning("⚠️ 无法识别最新月份")

st.divider()

# ============================================================
# Panel ④: Top10 价格趋势折线图
# (使用Panel ③的Top10 ASIN, 全量数据)
# ============================================================
st.markdown('<div class="panel-header">💰 ④ Top10 价格趋势</div>', unsafe_allow_html=True)

if max_month and top10_asins:
    fig_price_trend = create_top10_price_trend_chart(snapshot, top10_asins)

    if fig_price_trend is None:
        st.warning("⚠️ 价格趋势图生成失败")
    else:
        st.plotly_chart(fig_price_trend, use_container_width=True)
        st.caption("💡 悬停查看各ASIN的精简名称、品牌、类目排名等信息")
else:
    st.info("⚠️ 请先查看Panel ③的Top10销量数据")

st.divider()

# ============================================================
# 明细数据表 (保留原有功能, 增加精简名称列)
# ============================================================
st.markdown('<div class="panel-header">📋 明细数据表</div>', unsafe_allow_html=True)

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
    search_keyword = st.text_input("搜索(ASIN/品牌/标题/精简名称)", "")

# 构建可选ASIN列表 (用于明细表筛选)
if is_filtered_mode:
    detail_candidates = source_all_asins
else:
    detail_candidates = sorted(output_df['ASIN'].unique())

display_df = source_output_df[source_output_df['ASIN'].isin(detail_candidates)].copy()

if filter_type == "环比上涨":
    display_df = display_df[display_df['环比波动百分比'].astype(str).str.startswith('+')]
elif filter_type == "环比下跌":
    display_df = display_df[display_df['环比波动百分比'].astype(str).str.startswith('-')]
elif filter_type == "Price Hidden":
    hidden_asins = source_snapshot[source_snapshot['价格状态'] == 'Price Hidden']['ASIN'].unique()
    display_df = display_df[display_df['ASIN'].isin(hidden_asins)]
elif filter_type == "重点异动":
    display_df = display_df[display_df['异动标记'].astype(str).str.contains('重点异动')]

if search_keyword:
    mask = (
        display_df['ASIN'].str.contains(search_keyword, case=False, na=False) |
        display_df['品牌'].str.contains(search_keyword, case=False, na=False) |
        display_df['标题'].str.contains(search_keyword, case=False, na=False) |
        display_df['精简名称'].str.contains(search_keyword, case=False, na=False)
    )
    display_df = display_df[mask]

total_rows = len(display_df)
if total_rows == 0:
    st.info("当前筛选条件下无数据")
else:
    total_pages = max(1, (total_rows + page_size - 1) // page_size)
    page = st.number_input("页码", 1, total_pages, 1, key="page")
    start_idx = (page - 1) * page_size
    end_idx = min(start_idx + page_size, total_rows)

    st.info(f"显示第 {start_idx + 1} ~ {end_idx} 条 / 共 {total_rows} 条 (第 {page}/{total_pages} 页)")

    page_df = display_df.iloc[start_idx:end_idx].copy()
    page_df = page_df.reset_index(drop=True)

    # 调整列顺序: 精简名称放在最前
    cols = page_df.columns.tolist()
    if '精简名称' in cols:
        cols.remove('精简名称')
        cols = ['精简名称'] + cols
        page_df = page_df[cols]

    st.dataframe(
        page_df,
        use_container_width=True,
        hide_index=True,
        column_config={
            '精简名称': st.column_config.TextColumn('精简名称', width='medium'),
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

# ============================================================
# 智能分析解读
# ============================================================
st.markdown('<div class="panel-header">🧠 智能运营解读</div>', unsafe_allow_html=True)
with st.container():
    st.markdown('<div class="insight-box">', unsafe_allow_html=True)

    if is_filtered_mode and source_all_asins:
        insights_text = generate_insights(source_output_df, source_snapshot, source_pct_df, source_all_asins)
    elif not is_filtered_mode and source_all_asins:
        insights_text = generate_insights(source_output_df, source_snapshot, source_pct_df, source_all_asins)
    else:
        insights_text = "暂无可分析数据。"

    st.markdown(insights_text)
    st.markdown('</div>', unsafe_allow_html=True)

st.divider()

# ============================================================
# 导出功能
# ============================================================
st.markdown('<div class="panel-header">📥 导出分析结果</div>', unsafe_allow_html=True)

col_exp1, col_exp2 = st.columns([1, 3])
with col_exp1:
    export_btn = st.button("📥 导出Excel", type="primary", use_container_width=True)
with col_exp2:
    st.info("导出文件包含: 明细汇总表 | 环比上涨TOP10 | 环比下跌TOP10 | 全部重点异动")

if export_btn:
    try:
        from analysis import get_anomaly_summaries as _get_summaries
        exp_top_up, exp_top_down, exp_anomaly_df, exp_pct = _get_summaries(source_output_df)

        buffer = io.BytesIO()
        export_results(source_output_df, source_pct_df, exp_top_up, exp_top_down, exp_anomaly_df, buffer)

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

# ============================================================
# 数据字段要求说明 (expander)
# ============================================================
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
    - ① **最新月份对比表**: 对比追踪清单ASIN的最新月份与上月销量/价格变动
    - ② **单ASIN时序查询**: 查看单个ASIN的销量和价格时序走势图
    - ③ **Top10销量排行**: 全量数据中最新月份销量Top10的柱状图
    - ④ **Top10价格趋势**: Top10 ASIN的最低价月度走势折线图
    - 📋 **明细数据表**: 支持筛选、搜索、分页
    - 🧠 **智能运营解读**: 自动生成中文分析报告
    - 📥 **结果导出**: 一键导出完整Excel分析报告
    - 🎯 **追踪ASIN配置**: 自定义追踪清单 + 临时添加

    **缓存机制:**
    - 首次使用需上传数据文件
    - 之后刷新页面自动复用缓存，无需重复上传
    - 点击「清空缓存」可重置并上传新数据

    **分析逻辑:**
    - 按ASIN分组，取每月最新快照构建时序序列
    - 环比计算: (当期销量 - 上期销量) / 上期销量
    - 异动阈值: ±25%
    - 边界处理: 首月无历史、上期为0、月份断层自动标注
    """)