import pandas as pd
import warnings
warnings.filterwarnings('ignore')

file_path = r'd:/Trae CN/项目放置/Competitor Asin Ana/202601-07 Competitor.xlsx'
df = pd.read_excel(file_path, sheet_name=0)

print('=== 年月分布 ===')
print(df['年月'].value_counts().sort_index())
print()

asin_count = df['ASIN'].nunique()
print(f'=== 唯一ASIN数: {asin_count} ===')
print()

print('=== 每ASIN的月份数分布 ===')
month_counts = df.groupby('ASIN')['年月'].nunique()
print(month_counts.value_counts().sort_index())
print()

print('=== 关键字段缺失值统计 ===')
for col in ['近30天销量', '排名', '最低价', '最高价', '品牌', '星级', '评论数']:
    na_count = df[col].isna().sum()
    na_pct = df[col].isna().mean() * 100
    print(f'{col}: 缺失 {na_count} 条 ({na_pct:.2f}%)')
print()

print('=== 近30天销量 统计 ===')
print(df['近30天销量'].describe())
print()

print('=== 排名 范围 ===')
print(f'Min: {df["排名"].min()}, Max: {df["排名"].max()}')
print()

print('=== 品牌数 ===')
brand_count = df['品牌'].nunique()
print(f'唯一品牌数: {brand_count}')
print('Top 10 品牌:')
print(df['品牌'].value_counts().head(10))
