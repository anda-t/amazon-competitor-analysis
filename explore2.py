import pandas as pd
import warnings
warnings.filterwarnings('ignore')

file_path = r'd:/Trae CN/项目放置/Competitor Asin Ana/202601-07 Competitor.xlsx'
df = pd.read_excel(file_path, sheet_name=0)

# Check records per ASIN per month
asin_month = df.groupby(['ASIN', '年月']).size()
print('=== 每ASIN每月记录数分布 ===')
print(asin_month.value_counts().sort_index().head(10))
print()

# Look at a specific ASIN with multiple records per month
multi = asin_month[asin_month > 1]
print(f'=== ASIN-月组合有多条记录的数量: {len(multi)} ===')
print()

# Sample one ASIN with multiple records
if len(multi) > 0:
    sample_asin, sample_month = multi.index[0]
    print(f'=== 示例: ASIN={sample_asin}, 年月={sample_month} 的所有记录 ===')
    sample_df = df[(df['ASIN'] == sample_asin) & (df['年月'] == sample_month)][
        ['年月', '日期', '排名', 'ASIN', '标题', '最低价', '近30天销量', '品牌']
    ]
    print(sample_df.to_string())
    print()

# Check unique dates per month
print('=== 每月的唯一日期数 ===')
for ym in sorted(df['年月'].unique()):
    dates = df[df['年月'] == ym]['日期'].nunique()
    print(f'{ym}: {dates} 个不同日期')

# Check 日期 format
print()
print('=== 日期样例 ===')
print(df['日期'].unique()[:10])
