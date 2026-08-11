# -*- coding: utf-8 -*-
"""补充分析: 重点异动商品的价格变动与完整时序"""
import pandas as pd
import numpy as np
import warnings
warnings.filterwarnings('ignore')

file_path = r'd:/Trae CN/项目放置/Competitor Asin Ana/202601-07 Competitor.xlsx'
df = pd.read_excel(file_path, sheet_name=0)
df['日期_dt'] = pd.to_datetime(df['日期'], errors='coerce')
df['年月_dt'] = pd.to_datetime(df['年月'] + '-01', errors='coerce')

# 按ASIN-月取最新快照
snapshot = df.sort_values('日期_dt').groupby(['ASIN', '年月']).last().reset_index()
snapshot = snapshot.sort_values(['ASIN', '年月_dt']).reset_index(drop=True)

# 重点关注ASIN列表
focus_asins_up = ['B094FVP3D4', 'B0F38FHNC4', 'B0F7XKFRN9', 'B0F7X4FKZX',
                   'B0F6V1PJPW', 'B0B64WTJDZ', 'B0GX9XL3KN', 'B0DNSF7DDG',
                   'B0BYVSHWJB']
focus_asins_down = ['B000XAXIWO', 'B004JUUYY4', 'B00FPR8FLY', 'B015EXVLJQ',
                     'B06XNSMFLT', 'B003CMU1RU', 'B06X3V8CR4']

print("=" * 100)
print("重点上涨异动商品完整时序")
print("=" * 100)
for asin in focus_asins_up:
    sub = snapshot[snapshot['ASIN'] == asin][['年月', '排名', '近30天销量', '最低价', '品牌', '标题']]
    if len(sub) > 0:
        title = sub['标题'].iloc[0][:60]
        brand = sub['品牌'].iloc[0]
        print(f"\n>>> ASIN: {asin} | 品牌: {brand} | 标题: {title}")
        print(sub[['年月', '排名', '近30天销量', '最低价']].to_string(index=False))

print("\n" + "=" * 100)
print("重点下跌异动商品完整时序")
print("=" * 100)
for asin in focus_asins_down:
    sub = snapshot[snapshot['ASIN'] == asin][['年月', '排名', '近30天销量', '最低价', '品牌', '标题']]
    if len(sub) > 0:
        title = sub['标题'].iloc[0][:60]
        brand = sub['品牌'].iloc[0]
        print(f"\n>>> ASIN: {asin} | 品牌: {brand} | 标题: {title}")
        print(sub[['年月', '排名', '近30天销量', '最低价']].to_string(index=False))

# 统计2026-07月销量为0的商品特征
print("\n" + "=" * 100)
print("2026-07月销量为0的商品统计")
print("=" * 100)
jul_zero = snapshot[(snapshot['年月'] == '2026-07') & (snapshot['近30天销量'] == 0)]
print(f"2026-07销量为0的ASIN数: {len(jul_zero)}")
print(f"其中品牌分布Top10:")
print(jul_zero['品牌'].value_counts().head(10))
print(f"\n价格分布:")
print(jul_zero['最低价'].describe())

# 对比: 2026-06 vs 2026-07 销量为0的变化
jun_zero = snapshot[(snapshot['年月'] == '2026-06') & (snapshot['近30天销量'] == 0)]
print(f"\n2026-06销量为0的ASIN数: {len(jun_zero)}")
may_zero = snapshot[(snapshot['年月'] == '2026-05') & (snapshot['近30天销量'] == 0)]
print(f"2026-05销量为0的ASIN数: {len(may_zero)}")

# LIEVIM品牌完整时序
print("\n" + "=" * 100)
print("LIEVIM品牌所有ASIN时序 (该品牌多次出现在上涨异动)")
print("=" * 100)
lievim = snapshot[snapshot['品牌'] == 'LIEVIM'][['年月', 'ASIN', '排名', '近30天销量', '最低价']].sort_values(['ASIN', '年月'])
print(lievim.to_string(index=False))
