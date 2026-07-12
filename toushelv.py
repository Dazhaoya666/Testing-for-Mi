import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import seaborn as sns
from matplotlib.colors import Normalize

# 读取两个Excel文件
file_before = '40x40网格前.xlsx'
file_after = '40x40网格后.xlsx'

# 读取两个文件中名为"40x40网格数据"的sheet
df_before = pd.read_excel(file_before, sheet_name='40x40网格数据', index_col=0)
df_after = pd.read_excel(file_after, sheet_name='40x40网格数据', index_col=0)

print("前值数据形状:", df_before.shape)
print("后值数据形状:", df_after.shape)
print("\n前值数据预览:")
print(df_before.head())
print("\n后值数据预览:")
print(df_after.head())

# 确保两个DataFrame的索引和列名一致
if not (df_before.index.equals(df_after.index) and df_before.columns.equals(df_after.columns)):
    print("警告: 两个文件的索引或列名不完全一致，正在对齐...")
    # 重新索引使它们对齐
    common_index = df_before.index.intersection(df_after.index)
    common_columns = df_before.columns.intersection(df_after.columns)
    df_before = df_before.loc[common_index, common_columns]
    df_after = df_after.loc[common_index, common_columns]

# 计算比值：后的值 / 前的值
# 注意：需要处理除零情况
ratio_df = df_after / df_before

# 检查是否有除零情况
if (df_before == 0).any().any():
    print("警告: 存在零值，将替换为NaN")
    ratio_df = df_after / df_before.replace(0, np.nan)

print("\n比值数据形状:", ratio_df.shape)
print("\n比值统计描述:")
print(ratio_df.describe())

# 保存比值数据到新Excel文件
ratio_df.to_excel('比值结果_40x40网格.xlsx', sheet_name='比值')
print("\n比值数据已保存到 '比值结果_40x40网格.xlsx'")

# 绘制热力图
plt.figure(figsize=(14, 12))

# 使用对称的颜色映射，中心在1.0（表示无变化）
# 或使用自定义颜色映射
# 设置vmin和vmax，使颜色分布更合理
vmin = min(ratio_df.min().min(), 0.5)
vmax = max(ratio_df.max().max(), 1.5)

# 如果数据范围太大，可以使用百分位数来设置范围
if vmax / vmin > 5:
    # 使用1%和99%百分位数
    vmin = np.percentile(ratio_df.values.flatten(), 1)
    vmax = np.percentile(ratio_df.values.flatten(), 99)

# 创建热力图
ax = sns.heatmap(
    ratio_df,
    cmap='RdBu_r',  # 红蓝反转：红色表示比值>1（增加），蓝色表示比值<1（减少）
    center=1.0,
    vmin=vmin,
    vmax=vmax,
    square=True,
    cbar_kws={
        'label': '比值 (后/前)',
        'shrink': 0.8,
        'extend': 'both'
    },
    xticklabels=False,  # 如果列太多可以隐藏标签
    yticklabels=False
)

plt.title('40x40网格比值热力图 (后值 / 前值)', fontsize=16)
plt.xlabel('列', fontsize=12)
plt.ylabel('行', fontsize=12)

# 调整布局
plt.tight_layout()

# 保存图片
plt.savefig('比值热力图_40x40网格.png', dpi=300, bbox_inches='tight')
plt.show()

print("\n热力图已保存到 '比值热力图_40x40网格.png'")

# 额外分析：绘制直方图查看比值分布
plt.figure(figsize=(10, 6))
ratio_values = ratio_df.values.flatten()
ratio_values = ratio_values[~np.isnan(ratio_values)]  # 去除NaN

plt.hist(ratio_values, bins=50, edgecolor='black', alpha=0.7)
plt.axvline(x=1.0, color='red', linestyle='--', linewidth=2, label='比值=1 (无变化)')
plt.xlabel('比值 (后/前)', fontsize=12)
plt.ylabel('频数', fontsize=12)
plt.title('比值分布直方图', fontsize=14)
plt.legend()
plt.grid(True, alpha=0.3)
plt.tight_layout()
plt.savefig('比值分布直方图.png', dpi=300, bbox_inches='tight')
plt.show()
print("\n直方图已保存到 '比值分布直方图.png'")

# 输出一些关键统计信息
print("\n" + "="*50)
print("关键统计信息:")
print("="*50)
print(f"比值范围: {ratio_values.min():.4f} ~ {ratio_values.max():.4f}")
print(f"比值均值: {ratio_values.mean():.4f}")
print(f"比值中位数: {np.median(ratio_values):.4f}")
print(f"比值标准差: {ratio_values.std():.4f}")

# 计算增加和减少的比例
increase_ratio = np.sum(ratio_values > 1.0) / len(ratio_values) * 100
decrease_ratio = np.sum(ratio_values < 1.0) / len(ratio_values) * 100
equal_ratio = np.sum(ratio_values == 1.0) / len(ratio_values) * 100

print(f"比值 > 1 (增加) 的比例: {increase_ratio:.2f}%")
print(f"比值 < 1 (减少) 的比例: {decrease_ratio:.2f}%")
print(f"比值 = 1 (不变) 的比例: {equal_ratio:.2f}%")