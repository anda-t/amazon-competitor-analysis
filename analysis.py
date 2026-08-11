# -*- coding: utf-8 -*-
"""
亚马逊竞品月度波动分析模块
数据源: 202601-07 Competitor.xlsx
分析维度: ASIN唯一键, 月度时序

模块功能:
    - load_data:              加载Excel/CSV原始数据
    - preprocess_data:        数据预处理(日期转换, ASIN-月快照, 缺失品牌填充)
    - identify_price_hidden:  Price Hidden识别(最低价缺失标记)
    - calculate_fluctuations: 核心计算(环比波动/排名变动/价格区间/异动标记)
    - format_output:          输出表格式化(字段顺序, 标题截断)
    - get_anomaly_summaries:  异动汇总(上涨TOP10/下跌TOP10/全部重点异动)
    - export_results:         导出Excel(4个工作表)
    - generate_summary_stats: 生成统计摘要字典
"""
import pandas as pd
import numpy as np
import warnings
warnings.filterwarnings('ignore')


# ============================================================
# 第一部分: 数据加载
# ============================================================
def load_data(file_path):
    """
    加载Excel/CSV原始数据

    Args:
        file_path: 文件路径(str)或文件对象(BytesIO)

    Returns:
        pd.DataFrame: 原始数据
    """
    if isinstance(file_path, str):
        if file_path.endswith('.csv'):
            df = pd.read_csv(file_path)
        else:
            df = pd.read_excel(file_path, sheet_name=0)
    else:
        # 文件对象(Streamlit BytesIO)
        try:
            df = pd.read_excel(file_path, sheet_name=0)
        except Exception:
            file_path.seek(0)
            df = pd.read_csv(file_path)
    return df


# ============================================================
# 第二部分: 数据预处理
# ============================================================
def preprocess_data(df):
    """
    数据预处理: 日期转换, 按ASIN-月取最新快照, 缺失品牌填充

    Args:
        df: 原始DataFrame

    Returns:
        tuple: (df_with_dates, snapshot)
            - df_with_dates: 含日期转换列的完整DataFrame
            - snapshot: ASIN-月度快照DataFrame
    """
    df = df.copy()

    # 转换日期字段用于排序
    df['日期_dt'] = pd.to_datetime(df['日期'], errors='coerce')
    df['年月_dt'] = pd.to_datetime(df['年月'].astype(str) + '-01', errors='coerce')

    # 按ASIN+年月分组, 取每月最新一条记录(最大日期)作为当月快照
    snapshot = df.sort_values('日期_dt').groupby(['ASIN', '年月']).last().reset_index()

    # 按ASIN+年月排序, 构建时序序列
    snapshot = snapshot.sort_values(['ASIN', '年月_dt']).reset_index(drop=True)

    # 填充缺失品牌
    snapshot['品牌'] = snapshot['品牌'].fillna('未知品牌')

    return df, snapshot


# ============================================================
# 第三部分: Price Hidden 识别
# ============================================================
def identify_price_hidden(snapshot):
    """
    识别Price Hidden(价格隐藏)的月份
    规则: 最低价为NaN的记录标记为 'Price Hidden', 其余为 'Normal'

    Args:
        snapshot: ASIN-月度快照DataFrame

    Returns:
        pd.DataFrame: 含 '价格状态' 列的快照
    """
    snapshot = snapshot.copy()
    snapshot['价格状态'] = snapshot['最低价'].apply(
        lambda x: 'Price Hidden' if pd.isna(x) else 'Normal'
    )
    return snapshot


# ============================================================
# 第四部分: 核心计算 - 环比销量波动 / 排名变动 / 价格区间
# ============================================================
def calculate_fluctuations(snapshot, all_months=None):
    """
    计算环比波动指标(核心分析逻辑)

    计算规则:
        - 销量波动绝对值 = 当期销量 - 上期销量
        - 环比波动百分比 = (当期销量 - 上期销量) / 上期销量
        - 排名变动 = 当期排名 - 上期排名(数值变小=排名上升)
        - 异动阈值: ±25%
        - 百分比格式: 保留2位小数, 正值前加+, 负值前加-

    边界条件:
        - 首月记录: 标注 '缺少历史月份数据，无法计算波动'
        - 上期销量为0: 标注 '上月无数据，环比无法计算'
        - 月份断层: 标注 '中间月份数据缺失(跳过N个月)'

    Args:
        snapshot: ASIN-月度快照DataFrame
        all_months: 全局月份序列(用于断层检测), None时自动推断

    Returns:
        pd.DataFrame: 含全部计算指标的结果表
    """
    if all_months is None:
        all_months = sorted(snapshot['年月'].unique())
    month_to_idx = {m: i for i, m in enumerate(all_months)}

    # 为每个ASIN构建时序, 计算环比
    results = []

    for asin, group in snapshot.groupby('ASIN'):
        group = group.sort_values('年月_dt').reset_index(drop=True)
        n = len(group)

        for i in range(n):
            row = group.iloc[i]
            record = {
                'ASIN': asin,
                '标题': row['标题'],
                '品牌': row['品牌'],
                '统计年月': row['年月'],
                '当期销量': row['近30天销量'],
                '当期排名': row['排名'],
                '当期最低价': row['最低价'],
                '当期最高价': row['最高价'],
                '星级': row['星级'],
                '评论数': row['评论数'],
            }

            # Price Hidden 状态传递
            if '价格状态' in row.index:
                record['价格状态'] = row['价格状态']
            else:
                record['价格状态'] = 'Price Hidden' if pd.isna(row['最低价']) else 'Normal'

            current_month_idx = month_to_idx[row['年月']]

            if i == 0:
                # 该ASIN的第一条记录, 无上期数据
                record['上期销量'] = np.nan
                record['销量波动'] = np.nan
                record['环比波动百分比'] = '缺少历史月份数据，无法计算波动'
                record['上期排名'] = np.nan
                record['排名变动'] = np.nan
                record['异动标记'] = ''
            else:
                prev_row = group.iloc[i - 1]
                prev_month = prev_row['年月']
                prev_month_idx = month_to_idx[prev_month]

                record['上期销量'] = prev_row['近30天销量']
                record['上期排名'] = prev_row['排名']

                # 销量波动绝对值
                if pd.isna(row['近30天销量']) or pd.isna(prev_row['近30天销量']):
                    record['销量波动'] = np.nan
                    record['环比波动百分比'] = '销量数据缺失，无法计算'
                else:
                    vol_change = int(row['近30天销量']) - int(prev_row['近30天销量'])
                    record['销量波动'] = vol_change

                    if prev_row['近30天销量'] == 0:
                        record['环比波动百分比'] = '上月无数据，环比无法计算'
                    else:
                        pct = (row['近30天销量'] - prev_row['近30天销量']) / prev_row['近30天销量']
                        # 格式化: 保留2位小数, 正值加+, 负值加-
                        if pct >= 0:
                            record['环比波动百分比'] = f"+{pct * 100:.2f}%"
                        else:
                            record['环比波动百分比'] = f"{pct * 100:.2f}%"

                # 排名变动 (数值变小=排名上升)
                if pd.isna(row['排名']) or pd.isna(prev_row['排名']):
                    record['排名变动'] = np.nan
                else:
                    record['排名变动'] = int(row['排名']) - int(prev_row['排名'])

                # 月份断层检测
                month_gap = current_month_idx - prev_month_idx
                if month_gap > 1:
                    gap_note = f'中间月份数据缺失(跳过{month_gap - 1}个月)'
                else:
                    gap_note = ''

                # 异动标记 (±25%阈值)
                anomaly_flag = ''
                if isinstance(record['环比波动百分比'], str) and record['环比波动百分比'].endswith('%'):
                    pct_val = float(record['环比波动百分比'].replace('%', '').replace('+', ''))
                    if abs(pct_val) >= 25:
                        anomaly_flag = '重点异动'

                # 合并月份断层标注到异动标记
                if gap_note and anomaly_flag:
                    record['异动标记'] = f'{anomaly_flag}; {gap_note}'
                elif gap_note:
                    record['异动标记'] = gap_note
                else:
                    record['异动标记'] = anomaly_flag

            # 价格区间格式化
            min_price = row['最低价']
            max_price = row['最高价']
            if pd.isna(min_price) and pd.isna(max_price):
                record['价格区间'] = '无价格数据'
            elif pd.isna(max_price):
                record['价格区间'] = f"${min_price:.2f}"
            elif pd.isna(min_price):
                record['价格区间'] = f"${max_price:.2f}"
            else:
                record['价格区间'] = f"${min_price:.2f}~${max_price:.2f}"

            results.append(record)

    # 构建结果DataFrame
    result_df = pd.DataFrame(results)
    return result_df


# ============================================================
# 第五部分: 输出表格式化
# ============================================================
def format_output(result_df):
    """
    按输出要求整理字段顺序, 截断标题

    Args:
        result_df: calculate_fluctuations 返回的结果表

    Returns:
        pd.DataFrame: 格式化后的输出表
    """
    output_df = result_df[[
        'ASIN', '标题', '品牌', '统计年月',
        '当期销量', '上期销量', '销量波动', '环比波动百分比',
        '当期排名', '上期排名', '排名变动',
        '价格区间', '异动标记'
    ]].copy()

    # 标题截断(避免Excel单元格过长)
    output_df['标题'] = output_df['标题'].astype(str).str[:80]

    return output_df


# ============================================================
# 第六部分: 异动汇总
# ============================================================
def get_anomaly_summaries(output_df):
    """
    生成异动汇总清单

    Args:
        output_df: format_output 返回的输出表

    Returns:
        tuple: (top_up, top_down, anomaly_df, pct_df)
            - top_up:     环比上涨TOP10
            - top_down:   环比下跌TOP10
            - anomaly_df: 全部重点异动(±25%)
            - pct_df:     含环比数值列的可计算子集
    """
    # 提取可排序的环比百分比(数值型)
    pct_mask = output_df['环比波动百分比'].astype(str).str.endswith('%')
    pct_df = output_df[pct_mask].copy()
    pct_df['环比数值'] = pct_df['环比波动百分比'].str.replace('%', '').str.replace('+', '').astype(float)

    # 环比上涨TOP10 (降序)
    top_up = pct_df.nlargest(10, '环比数值')[
        ['ASIN', '品牌', '统计年月', '当期销量', '上期销量', '环比波动百分比',
         '销量波动', '当期排名', '排名变动', '价格区间']
    ].copy()

    # 环比下跌TOP10 (升序)
    top_down = pct_df.nsmallest(10, '环比数值')[
        ['ASIN', '品牌', '统计年月', '当期销量', '上期销量', '环比波动百分比',
         '销量波动', '当期排名', '排名变动', '价格区间']
    ].copy()

    # 全部重点异动清单
    anomaly_df = pct_df[pct_df['环比数值'].abs() >= 25].copy()
    anomaly_df = anomaly_df.sort_values('环比数值', ascending=False)

    return top_up, top_down, anomaly_df, pct_df


# ============================================================
# 第七部分: 导出Excel
# ============================================================
def export_results(output_df, pct_df, top_up, top_down, anomaly_df, output_path):
    """
    导出分析结果到Excel(4个工作表)

    Args:
        output_df:   格式化输出表
        pct_df:      含环比数值列的子集
        top_up:      上涨TOP10
        top_down:    下跌TOP10
        anomaly_df:  全部重点异动
        output_path: 导出文件路径
    """
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        output_df.to_excel(writer, sheet_name='明细汇总表', index=False)
        top_up.to_excel(writer, sheet_name='环比上涨TOP10', index=False)
        top_down.to_excel(writer, sheet_name='环比下跌TOP10', index=False)

        anomaly_export_cols = [
            'ASIN', '品牌', '标题', '统计年月', '当期销量', '上期销量',
            '环比波动百分比', '销量波动', '当期排名', '上期排名', '排名变动',
            '价格区间', '异动标记'
        ]
        available_cols = [c for c in anomaly_export_cols if c in anomaly_df.columns]
        anomaly_df[available_cols].to_excel(writer, sheet_name='全部重点异动', index=False)


# ============================================================
# 第八部分: 统计摘要
# ============================================================
def generate_summary_stats(output_df, pct_df):
    """
    生成分析统计摘要

    Args:
        output_df: 格式化输出表
        pct_df:    含环比数值列的子集

    Returns:
        dict: 统计指标字典
    """
    calc_mask = output_df['环比波动百分比'].astype(str).str.endswith('%')
    no_hist = output_df['环比波动百分比'].astype(str).str.contains('缺少历史月份数据')
    no_data = output_df['环比波动百分比'].astype(str).str.contains('上月无数据')
    gap_count = output_df['异动标记'].astype(str).str.contains('中间月份数据缺失').sum()
    anomaly_mask = output_df['异动标记'].astype(str).str.contains('重点异动')

    stats = {
        'total_records': len(output_df),
        'unique_asins': output_df['ASIN'].nunique(),
        'months_covered': sorted(output_df['统计年月'].unique()),
        'calc_count': int(calc_mask.sum()),
        'no_hist_count': int(no_hist.sum()),
        'no_data_count': int(no_data.sum()),
        'gap_count': int(gap_count),
        'anomaly_total': int(anomaly_mask.sum()),
        'anomaly_up': int((pct_df['环比数值'] >= 25).sum()),
        'anomaly_down': int((pct_df['环比数值'] <= -25).sum()),
    }
    return stats


# ============================================================
# 主程序入口 (保持原有脚本执行流程不变)
# ============================================================
if __name__ == '__main__':
    file_path = r'd:/Trae CN/项目放置/Competitor Asin Ana/202601-07 Competitor.xlsx'
    print("正在加载数据...")
    df = load_data(file_path)
    print(f"原始数据: {len(df)} 行, {len(df.columns)} 列")

    print("按ASIN-月取最新快照...")
    df, snapshot = preprocess_data(df)
    print(f"ASIN-月快照数: {len(snapshot)} (涉及 {snapshot['ASIN'].nunique()} 个ASIN)")

    snapshot = identify_price_hidden(snapshot)

    print("计算环比指标...")
    all_months = sorted(df['年月'].unique())
    month_to_idx = {m: i for i, m in enumerate(all_months)}
    print(f"月份范围: {all_months[0]} ~ {all_months[-1]} (共{len(all_months)}个月)")

    result_df = calculate_fluctuations(snapshot, all_months)
    print(f"分析结果: {len(result_df)} 条ASIN-月记录")

    output_df = format_output(result_df)

    output_path = r'd:/Trae CN/项目放置/Competitor Asin Ana/竞品月度波动分析结果.xlsx'
    print(f"导出明细表到: {output_path}")

    top_up, top_down, anomaly_df, pct_df = get_anomaly_summaries(output_df)
    export_results(output_df, pct_df, top_up, top_down, anomaly_df, output_path)
    print(f"Excel导出完成: 4个工作表")

    # 控制台输出统计摘要
    print("\n" + "=" * 80)
    print("分析摘要")
    print("=" * 80)

    stats = generate_summary_stats(output_df, pct_df)
    print(f"总记录数: {stats['total_records']}")
    print(f"唯一ASIN数: {stats['unique_asins']}")
    print(f"覆盖月份: {'、'.join(stats['months_covered'])}")
    print(f"\n环比计算统计:")
    print(f"  可计算环比: {stats['calc_count']} 条")
    print(f"  缺少历史月份(首月): {stats['no_hist_count']} 条")
    print(f"  上月无数据(上期销量为0): {stats['no_data_count']} 条")
    print(f"  存在月份断层: {stats['gap_count']} 条")
    print(f"\n异动统计 (±25%阈值):")
    print(f"  重点异动总数: {stats['anomaly_total']} 条")
    print(f"  其中上涨异动: {stats['anomaly_up']} 条")
    print(f"  其中下跌异动: {stats['anomaly_down']} 条")

    print("\n" + "=" * 80)
    print("环比上涨TOP10")
    print("=" * 80)
    print(top_up.to_string(index=False))

    print("\n" + "=" * 80)
    print("环比下跌TOP10")
    print("=" * 80)
    print(top_down.to_string(index=False))

    print("\n" + "=" * 80)
    print("重点异动TOP20 (用于文字分析)")
    print("=" * 80)
    top_anomaly = pct_df[pct_df['环比数值'].abs() >= 25].nlargest(20, '环比数值')[
        ['ASIN', '品牌', '统计年月', '当期销量', '上期销量', '环比波动百分比',
         '销量波动', '当期排名', '上期排名', '排名变动', '价格区间', '异动标记']
    ]
    print(top_anomaly.to_string(index=False))

    print("\n" + "=" * 80)
    print("重点异动BOTTOM20 (用于文字分析)")
    print("=" * 80)
    bottom_anomaly = pct_df[pct_df['环比数值'].abs() >= 25].nsmallest(20, '环比数值')[
        ['ASIN', '品牌', '统计年月', '当期销量', '上期销量', '环比波动百分比',
         '销量波动', '当期排名', '上期排名', '排名变动', '价格区间', '异动标记']
    ]
    print(bottom_anomaly.to_string(index=False))
