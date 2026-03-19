import pandas as pd
import numpy as np
from sklearn.preprocessing import StandardScaler
from sklearn.decomposition import PCA
import matplotlib.pyplot as plt
import matplotlib
matplotlib.use('Agg')
plt.rcParams['font.sans-serif'] = ['SimHei', 'DejaVu Sans']
plt.rcParams['axes.unicode_minus'] = False

# 读取数据
df = pd.read_excel('d:/cursor练习/guqin/111/data.xlsx')
print("=" * 60)
print("原始数据概览")
print("=" * 60)
print(f"原始数据形状: {df.shape}")
print(f"\n列名: {df.columns.tolist()}")
print(f"\n前5行数据:\n{df.head()}")

# 数据字段映射
field_mapping = {
    'B001101000': '营业收入',
    'B001300000': '营业利润',
    'B001000000': '利润总额',
    'B002000000': '净利润',
    'A001000000': '资产总计',
    'A001212000': '固定资产净额',
    'F050501B': '净资产收益率',
    'F091301A': '每股净资产',
    'F091001A': '每股资本公积',
    'F090101B': '每股收益'
}

# Step 1: 提取2016年度的数据
df['Accper'] = pd.to_datetime(df['Accper'])
df_2016 = df[df['Accper'].dt.year == 2016].copy()
print("\n" + "=" * 60)
print("Step 1: 提取2016年度数据")
print("=" * 60)
print(f"2016年数据量: {len(df_2016)} 条")

# Step 2: 筛选指标值大于0的数据
indicator_cols = list(field_mapping.keys())
df_positive = df_2016[df_2016[indicator_cols].gt(0).all(axis=1)].copy()
print("\n" + "=" * 60)
print("Step 2: 筛选指标值大于0的数据")
print("=" * 60)
print(f"筛选后数据量: {len(df_positive)} 条")

# Step 3: 去掉NAN值
df_clean = df_positive.dropna(subset=indicator_cols).copy()
print("\n" + "=" * 60)
print("Step 3: 去掉NAN值")
print("=" * 60)
print(f"去NaN后数据量: {len(df_clean)} 条")

# 保存预处理后的数据
df_clean.to_excel('d:/cursor练习/guqin/111/预处理后数据.xlsx', index=False)
print("\n预处理后数据已保存至: 预处理后数据.xlsx")

# Step 4: 数据标准化
# 去掉前两列（股票代码和时间）
X = df_clean[indicator_cols].values
scaler = StandardScaler()
X_scaled = scaler.fit_transform(X)

df_scaled = pd.DataFrame(X_scaled, columns=indicator_cols)
df_scaled.insert(0, 'Stkcd', df_clean['Stkcd'].values)
df_scaled.insert(1, 'Accper', df_clean['Accper'].values)

print("\n" + "=" * 60)
print("Step 4: 数据标准化")
print("=" * 60)
print(f"标准化后数据形状: {X_scaled.shape}")
print(f"\n标准化后数据统计:")
print(pd.DataFrame(X_scaled, columns=indicator_cols).describe())

# 保存标准化数据
df_scaled.to_excel('d:/cursor练习/guqin/111/标准化数据.xlsx', index=False)
print("\n标准化数据已保存至: 标准化数据.xlsx")

# Step 5: 主成分分析
print("\n" + "=" * 60)
print("Step 5: 主成分分析")
print("=" * 60)

# 进行PCA（保留所有主成分）
pca_full = PCA()
pca_full.fit(X_scaled)

# 输出各主成分的方差贡献率
explained_variance_ratio = pca_full.explained_variance_ratio_
cumulative_variance_ratio = np.cumsum(explained_variance_ratio)

print("\n各主成分方差贡献率:")
for i, (var, cum_var) in enumerate(zip(explained_variance_ratio, cumulative_variance_ratio)):
    print(f"PC{i+1}: 方差贡献率 = {var:.4f}, 累计贡献率 = {cum_var:.4f}")

# 绘制碎石图
fig, axes = plt.subplots(1, 2, figsize=(14, 5))

# 图1: 方差贡献率
axes[0].bar(range(1, len(explained_variance_ratio)+1), explained_variance_ratio, alpha=0.7, label='Individual')
axes[0].plot(range(1, len(explained_variance_ratio)+1), explained_variance_ratio, 'ro-', markersize=6)
axes[0].set_xlabel('Principal Component')
axes[0].set_ylabel('Variance Ratio')
axes[0].set_title('Scree Plot - Individual Variance Ratio')
axes[0].set_xticks(range(1, len(explained_variance_ratio)+1))
axes[0].grid(True, alpha=0.3)

# 图2: 累计方差贡献率
axes[1].plot(range(1, len(cumulative_variance_ratio)+1), cumulative_variance_ratio, 'bo-', markersize=8)
axes[1].axhline(y=0.95, color='r', linestyle='--', label='95%')
axes[1].axhline(y=0.90, color='g', linestyle='--', label='90%')
axes[1].axhline(y=0.85, color='orange', linestyle='--', label='85%')
axes[1].set_xlabel('Number of Principal Components')
axes[1].set_ylabel('Cumulative Variance Ratio')
axes[1].set_title('Cumulative Variance Ratio')
axes[1].set_xticks(range(1, len(cumulative_variance_ratio)+1))
axes[1].legend()
axes[1].grid(True, alpha=0.3)

plt.tight_layout()
plt.savefig('d:/cursor练习/guqin/111/碎石图.png', dpi=300, bbox_inches='tight')
plt.close()
print("\n碎石图已保存至: 碎石图.png")

# 分析不同累计贡献率下的主成分数量
thresholds = [0.95, 0.90, 0.85]
results = {}

for threshold in thresholds:
    n_components = np.argmax(cumulative_variance_ratio >= threshold) + 1
    results[threshold] = n_components
    
    print(f"\n累计贡献率 {int(threshold*100)}% 时，需要提取 {n_components} 个主成分")
    
    # 提取主成分
    pca = PCA(n_components=n_components)
    X_pca = pca.fit_transform(X_scaled)
    
    # 输出主成分载荷矩阵
    loadings = pd.DataFrame(
        pca.components_.T,
        columns=[f'PC{i+1}' for i in range(n_components)],
        index=indicator_cols
    )
    
    # 添加中文列名
    loadings_cn = loadings.copy()
    loadings_cn.index = [field_mapping.get(col, col) for col in loadings_cn.index]
    
    print(f"\n主成分载荷矩阵 (累计{int(threshold*100)}%):")
    print(loadings_cn.round(4))
    
    # 保存载荷矩阵
    loadings_cn.to_excel(f'd:/cursor练习/guqin/111/主成分载荷矩阵_{int(threshold*100)}percent.xlsx')

# 绘制主成分载荷热力图（以95%为例）
n_comp_95 = results[0.95]
pca_95 = PCA(n_components=n_comp_95)
pca_95.fit(X_scaled)

loadings_95 = pd.DataFrame(
    pca_95.components_.T,
    columns=[f'PC{i+1}' for i in range(n_comp_95)],
    index=[field_mapping.get(col, col) for col in indicator_cols]
)

fig, ax = plt.subplots(figsize=(10, 8))
im = ax.imshow(loadings_95.values, cmap='RdBu_r', aspect='auto', vmin=-1, vmax=1)

ax.set_xticks(range(n_comp_95))
ax.set_xticklabels([f'PC{i+1}' for i in range(n_comp_95)])
ax.set_yticks(range(len(indicator_cols)))
ax.set_yticklabels(loadings_95.index)

for i in range(len(indicator_cols)):
    for j in range(n_comp_95):
        text = ax.text(j, i, f'{loadings_95.values[i, j]:.2f}',
                       ha='center', va='center', color='black', fontsize=10)

plt.colorbar(im, label='Loading Value')
ax.set_xlabel('Principal Components')
ax.set_ylabel('Indicators')
ax.set_title('Principal Component Loadings Heatmap (95%)')

plt.tight_layout()
plt.savefig('d:/cursor练习/guqin/111/主成分载荷热力图.png', dpi=300, bbox_inches='tight')
plt.close()
print("\n主成分载荷热力图已保存至: 主成分载荷热力图.png")

# 绘制各主成分的解释方差比例
fig, ax = plt.subplots(figsize=(10, 6))
x = np.arange(1, len(explained_variance_ratio) + 1)
bars = ax.bar(x, explained_variance_ratio, alpha=0.7, color='steelblue', label='Individual')

for i, (bar, val) in enumerate(zip(bars, explained_variance_ratio)):
    ax.text(bar.get_x() + bar.get_width()/2, bar.get_height() + 0.01, 
            f'{val:.2%}', ha='center', va='bottom', fontsize=9)

ax.set_xlabel('Principal Component', fontsize=12)
ax.set_ylabel('Variance Explained Ratio', fontsize=12)
ax.set_title('Variance Explained by Each Principal Component', fontsize=14)
ax.set_xticks(x)
ax.set_xticklabels([f'PC{i}' for i in x])
ax.grid(axis='y', alpha=0.3)

plt.tight_layout()
plt.savefig('d:/cursor练习/guqin/111/各主成分方差贡献.png', dpi=300, bbox_inches='tight')
plt.close()
print("各主成分方差贡献图已保存至: 各主成分方差贡献.png")

# 保存分析结果汇总
results_summary = pd.DataFrame({
    '主成分': [f'PC{i+1}' for i in range(len(explained_variance_ratio))],
    '方差贡献率': explained_variance_ratio,
    '累计贡献率': cumulative_variance_ratio
})
results_summary.to_excel('d:/cursor练习/guqin/111/主成分分析结果汇总.xlsx', index=False)
print("\n主成分分析结果汇总已保存至: 主成分分析结果汇总.xlsx")

print("\n" + "=" * 60)
print("分析完成！所有结果已保存。")
print("=" * 60)
