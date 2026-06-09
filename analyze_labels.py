import sys, io, collections, warnings
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
warnings.filterwarnings('ignore')

import openpyxl
import pandas as pd
import numpy as np
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.ticker as ticker
from matplotlib import rcParams
from scipy.stats import chi2_contingency

rcParams['font.family'] = 'Microsoft YaHei'
rcParams['axes.unicode_minus'] = False

# ── 读取数据 ──────────────────────────────────────────────────────────────────
wb = openpyxl.load_workbook('data/老年人数据(1)_分类.xlsx')
ws = wb.active
headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]

col_season = headers.index('season') + 1
col_e      = headers.index('E类标签') + 1
col_r      = headers.index('R类标签') + 1

SEASON_MAP = {1: '春季', 2: '夏季', 3: '秋季', 4: '冬季'}
E_LABELS   = [f'E{i}' for i in range(1, 6)]
R_LABELS   = [f'R{i}' for i in range(1, 7)]

E_NAMES = {
    'E1': 'E1 治疗相关医学知识缺乏',
    'E2': 'E2 一级预防知识缺失',
    'E3': 'E3 三级预防知识缺乏',
    'E4': 'E4 卫生健康福利政策知识缺乏',
    'E5': 'E5 医院规则及信息知识缺乏',
}
R_NAMES = {
    'R1': 'R1 医疗人员沟通能力低下',
    'R2': 'R2 医生诊断质量低下',
    'R3': 'R3 上门医疗服务缺失',
    'R4': 'R4 一级预防缺失',
    'R5': 'R5 三级医院资源紧缺',
    'R6': 'R6 一级医院资源短缺',
}

def parse_labels(cell_val):
    if not cell_val:
        return []
    return [x.strip() for x in str(cell_val).split(',') if x.strip()]

# ── 构建记录列表 ──────────────────────────────────────────────────────────────
records = []
for row in range(2, ws.max_row + 1):
    season  = ws.cell(row, col_season).value
    e_tags  = parse_labels(ws.cell(row, col_e).value)
    r_tags  = parse_labels(ws.cell(row, col_r).value)
    if season not in SEASON_MAP:
        continue
    records.append({'season': season, 'e_tags': e_tags, 'r_tags': r_tags})

total_records = len(records)
print(f'有效记录数：{total_records}')

# ── 1. 全量频率统计 ───────────────────────────────────────────────────────────
e_count = collections.Counter()
r_count = collections.Counter()
for rec in records:
    for t in rec['e_tags']:
        if t in E_LABELS:
            e_count[t] += 1
    for t in rec['r_tags']:
        if t in R_LABELS:
            r_count[t] += 1

print('\nE类标签频次:')
for k in E_LABELS:
    print(f'  {k}: {e_count[k]}')
print('\nR类标签频次:')
for k in R_LABELS:
    print(f'  {k}: {r_count[k]}')

# ── 2. 季节 × 标签 列联表 ─────────────────────────────────────────────────────
seasons_ordered = [1, 2, 3, 4]

def build_contingency(labels, tag_key):
    """每个标签在每个季节的出现次数"""
    table = pd.DataFrame(0, index=seasons_ordered, columns=labels)
    for rec in records:
        s = rec['season']
        for t in rec[tag_key]:
            if t in labels:
                table.at[s, t] += 1
    table.index = [SEASON_MAP[s] for s in seasons_ordered]
    return table

ct_e = build_contingency(E_LABELS, 'e_tags')
ct_r = build_contingency(R_LABELS, 'r_tags')

print('\nE类季节列联表:')
print(ct_e)
print('\nR类季节列联表:')
print(ct_r)

# ── 3. 卡方检验 ───────────────────────────────────────────────────────────────
def chi2_test(contingency_df, name):
    chi2, p, dof, expected = chi2_contingency(contingency_df.values)
    sig = '***' if p < 0.001 else ('**' if p < 0.01 else ('*' if p < 0.05 else 'ns'))
    print(f'\n{name} 卡方检验: χ²={chi2:.3f}, df={dof}, p={p:.4f} {sig}')
    return chi2, p, dof

chi2_e, p_e, dof_e = chi2_test(ct_e, 'E类（健康教育视角）')
chi2_r, p_r, dof_r = chi2_test(ct_r, 'R类（卫生资源提供视角）')

# ── 4. 绘图 ───────────────────────────────────────────────────────────────────
COLORS_E = ['#4472C4', '#ED7D31', '#A9D18E', '#FF0000', '#7030A0']
COLORS_R = ['#4472C4', '#ED7D31', '#A9D18E', '#FF0000', '#7030A0', '#00B0F0']
SEASON_COLORS = ['#66B3FF', '#FFB366', '#FF9999', '#99FF99']

fig, axes = plt.subplots(2, 2, figsize=(16, 13))
fig.suptitle('12320卫生热线老年人来电诉求分类分析', fontsize=16, fontweight='bold', y=0.98)

# 图1：E类总频次条形图
ax1 = axes[0, 0]
e_vals  = [e_count[k] for k in E_LABELS]
e_pcts  = [v / total_records * 100 for v in e_vals]
bars = ax1.bar([E_NAMES[k] for k in E_LABELS], e_vals, color=COLORS_E, edgecolor='white', width=0.6)
for bar, pct in zip(bars, e_pcts):
    ax1.text(bar.get_x() + bar.get_width()/2, bar.get_height() + 8,
             f'{pct:.1f}%', ha='center', va='bottom', fontsize=9)
ax1.set_title('E类标签频次（健康教育视角）', fontsize=12, fontweight='bold')
ax1.set_ylabel('出现次数')
ax1.set_ylim(0, max(e_vals) * 1.18)
ax1.tick_params(axis='x', labelsize=8)
plt.setp(ax1.get_xticklabels(), rotation=15, ha='right')

# 图2：R类总频次条形图
ax2 = axes[0, 1]
r_vals = [r_count[k] for k in R_LABELS]
r_pcts = [v / total_records * 100 for v in r_vals]
bars2 = ax2.bar([R_NAMES[k] for k in R_LABELS], r_vals, color=COLORS_R, edgecolor='white', width=0.6)
for bar, pct in zip(bars2, r_pcts):
    ax2.text(bar.get_x() + bar.get_width()/2, bar.get_height() + 3,
             f'{pct:.1f}%', ha='center', va='bottom', fontsize=9)
ax2.set_title('R类标签频次（卫生资源提供视角）', fontsize=12, fontweight='bold')
ax2.set_ylabel('出现次数')
ax2.set_ylim(0, max(r_vals) * 1.18)
ax2.tick_params(axis='x', labelsize=8)
plt.setp(ax2.get_xticklabels(), rotation=15, ha='right')

# 图3：E类季节分布堆叠条形图
ax3 = axes[1, 0]
season_labels = [SEASON_MAP[s] for s in seasons_ordered]
bottom = np.zeros(4)
for i, label in enumerate(E_LABELS):
    vals = ct_e[label].values
    ax3.bar(season_labels, vals, bottom=bottom, label=E_NAMES[label],
            color=COLORS_E[i], edgecolor='white')
    bottom += vals
p_text_e = f'p={p_e:.4f}{"***" if p_e<0.001 else "**" if p_e<0.01 else "*" if p_e<0.05 else " ns"}'
ax3.set_title(f'E类标签季节分布  (χ²={chi2_e:.1f}, {p_text_e})', fontsize=11, fontweight='bold')
ax3.set_ylabel('出现次数')
ax3.legend(fontsize=7, loc='upper right')

# 图4：R类季节分布堆叠条形图
ax4 = axes[1, 1]
bottom = np.zeros(4)
for i, label in enumerate(R_LABELS):
    vals = ct_r[label].values
    ax4.bar(season_labels, vals, bottom=bottom, label=R_NAMES[label],
            color=COLORS_R[i], edgecolor='white')
    bottom += vals
p_text_r = f'p={p_r:.4f}{"***" if p_r<0.001 else "**" if p_r<0.01 else "*" if p_r<0.05 else " ns"}'
ax4.set_title(f'R类标签季节分布  (χ²={chi2_r:.1f}, {p_text_r})', fontsize=11, fontweight='bold')
ax4.set_ylabel('出现次数')
ax4.legend(fontsize=7, loc='upper right')

plt.tight_layout(rect=[0, 0, 1, 0.97])
plt.savefig('data/分类分析图表.png', dpi=150, bbox_inches='tight')
plt.close()
print('\n图表已保存：data/分类分析图表.png')

# ── 5. 导出汇总 Excel ─────────────────────────────────────────────────────────
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

owb = openpyxl.Workbook()

# 表1：频率汇总
ws1 = owb.active
ws1.title = '频率汇总'
header_fill = PatternFill('solid', fgColor='2F5496')
hfont = Font(bold=True, color='FFFFFF', size=10)
center = Alignment(horizontal='center', vertical='center')
thin = Side(style='thin', color='BBBBBB')
border = Border(left=thin, right=thin, top=thin, bottom=thin)

def write_header(ws, row, cols, texts):
    for c, text in zip(cols, texts):
        cell = ws.cell(row, c, text)
        cell.font = hfont; cell.fill = header_fill
        cell.alignment = center; cell.border = border

# E类
ws1.merge_cells('A1:D1')
ws1['A1'] = 'E类标签频率统计（健康教育视角）'
ws1['A1'].font = Font(bold=True, size=12)
ws1['A1'].alignment = center
write_header(ws1, 2, range(1, 5), ['编号', '类目名称', '出现次数', '占总记录比例(%)'])
for i, k in enumerate(E_LABELS, 3):
    ws1.cell(i, 1, k).border = border
    ws1.cell(i, 2, E_NAMES[k]).border = border
    ws1.cell(i, 3, e_count[k]).border = border
    ws1.cell(i, 4, round(e_count[k]/total_records*100, 2)).border = border
ws1.column_dimensions['B'].width = 30
ws1.column_dimensions['C'].width = 12
ws1.column_dimensions['D'].width = 18

# R类（从第10行开始）
ws1.merge_cells('A10:D10')
ws1['A10'] = 'R类标签频率统计（卫生资源提供视角）'
ws1['A10'].font = Font(bold=True, size=12)
ws1['A10'].alignment = center
write_header(ws1, 11, range(1, 5), ['编号', '类目名称', '出现次数', '占总记录比例(%)'])
for i, k in enumerate(R_LABELS, 12):
    ws1.cell(i, 1, k).border = border
    ws1.cell(i, 2, R_NAMES[k]).border = border
    ws1.cell(i, 3, r_count[k]).border = border
    ws1.cell(i, 4, round(r_count[k]/total_records*100, 2)).border = border

# 表2：季节列联表
ws2 = owb.create_sheet('季节列联表')
ws2.merge_cells('A1:F1')
ws2['A1'] = 'E类标签 × 季节 列联表（出现次数）'
ws2['A1'].font = Font(bold=True, size=12)
write_header(ws2, 2, range(1, 7), ['季节'] + E_LABELS)
for i, (season_name, row_data) in enumerate(ct_e.iterrows(), 3):
    ws2.cell(i, 1, season_name).border = border
    for j, v in enumerate(row_data, 2):
        ws2.cell(i, j, int(v)).border = border

ws2.merge_cells('A9:H9')
ws2['A9'] = 'R类标签 × 季节 列联表（出现次数）'
ws2['A9'].font = Font(bold=True, size=12)
write_header(ws2, 10, range(1, 9), ['季节'] + R_LABELS)
for i, (season_name, row_data) in enumerate(ct_r.iterrows(), 11):
    ws2.cell(i, 1, season_name).border = border
    for j, v in enumerate(row_data, 2):
        ws2.cell(i, j, int(v)).border = border

# 表3：卡方检验结果
ws3 = owb.create_sheet('卡方检验结果')
write_header(ws3, 1, range(1, 7), ['分类维度', 'χ²统计量', '自由度(df)', 'p值', '显著性', '结论'])
ws3.column_dimensions['A'].width = 22
ws3.column_dimensions['E'].width = 12
ws3.column_dimensions['F'].width = 35

def sig_label(p):
    if p < 0.001: return '*** (p<0.001)'
    if p < 0.01:  return '** (p<0.01)'
    if p < 0.05:  return '* (p<0.05)'
    return 'ns (p≥0.05)'

def conclusion(p, dim):
    if p < 0.05:
        return f'不同季节{dim}分布存在统计学显著差异'
    return f'不同季节{dim}分布无统计学显著差异'

for i, (dim, chi2, p, dof) in enumerate([
    ('E类（健康教育视角）', chi2_e, p_e, dof_e),
    ('R类（卫生资源提供视角）', chi2_r, p_r, dof_r),
], 2):
    ws3.cell(i, 1, dim).border = border
    ws3.cell(i, 2, round(chi2, 3)).border = border
    ws3.cell(i, 3, dof).border = border
    ws3.cell(i, 4, round(p, 4)).border = border
    ws3.cell(i, 5, sig_label(p)).border = border
    ws3.cell(i, 6, conclusion(p, dim)).border = border

# 嵌入图表
from openpyxl.drawing.image import Image as XLImage
ws3.merge_cells('A6:P30')
img = XLImage('data/分类分析图表.png')
img.anchor = 'A6'
ws3.add_image(img)

owb.save('data/分类分析结果.xlsx')
print('Excel已保存：data/分类分析结果.xlsx')
print('\n全部完成。')
