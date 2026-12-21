# -*- coding: utf-8 -*-
"""框架技能可视化图表：两周期阶段对照时间线 / 回撤分层 / 信号矩阵热力图"""
import os
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
import numpy as np

plt.rcParams['font.sans-serif'] = ['Microsoft YaHei', 'SimHei']
plt.rcParams['axes.unicode_minus'] = False

OUT = r'C:\Users\Lenovo\Desktop\专题研究\投资模式识别研究\03_模式识别框架技能\assets'
os.makedirs(OUT, exist_ok=True)

STAGE_COLORS = {'导入期': '#2e7d32', '主升期': '#c62828', '见顶/分化': '#ef6c00', '出清期': '#616161', '接力/新叙事': '#1565c0'}

# ---------------- 图1：两周期阶段对照时间线 ----------------
fig, ax = plt.subplots(figsize=(16.5, 7.5))
rows = [
    ('移动互联网\n(2009-2019)', 2009, 2019.99, [
        (2009.0, 2012.95, '导入期', '3G发牌·四万亿·加息受挫'),
        (2012.95, 2015.45, '主升期', '4G·并购牛·降息杠杆牛'),
        (2015.45, 2016.5, '见顶/分化', '股灾·配资清理'),
        (2016.5, 2019.0, '出清期', '商誉暴雷·去杠杆'),
        (2019.0, 2019.99, '接力/新叙事', '5G接棒'),
    ]),
    ('新能源\n(2019-2026)', 2019, 2026.99, [
        (2019.0, 2020.5, '导入期', '特斯拉国产'),
        (2020.5, 2021.9, '主升期', '碳中和·渗透率5→20%'),
        (2021.9, 2022.95, '见顶/分化', '中游顶→锂价顶'),
        (2022.95, 2025.7, '出清期', '全链亏损·反内卷'),
        (2025.7, 2026.99, '接力/新叙事', '储能/AI电力'),
    ]),
]
for i, (name, x0, x1, stages) in enumerate(rows):
    y = len(rows) - 1 - i
    for (s, e, stage, label) in stages:
        width = e - s
        ax.broken_barh([(s, width)], (y - 0.30, 0.60), facecolors=STAGE_COLORS[stage], alpha=0.88, edgecolor='white')
        # 阶段名放色带上方，描述放色带内部；窄条(2025.7+)的阶段名与描述都放上方避免挤压
        if width < 1.6:
            ax.text((s + e) / 2, y + 0.62, stage, ha='center', va='bottom', fontsize=8.5, fontweight='bold', color=STAGE_COLORS[stage])
            ax.text((s + e) / 2, y + 0.34, label, ha='center', va='bottom', fontsize=7.2, color='#444')
        else:
            ax.text((s + e) / 2, y + 0.34, stage, ha='center', va='bottom', fontsize=9.5, fontweight='bold', color=STAGE_COLORS[stage])
            ax.text((s + e) / 2, y - 0.10, label, ha='center', va='center', fontsize=8.0, color='white')
    ax.text(x0 - 0.15, y, name, ha='right', va='center', fontsize=11, fontweight='bold')

# 关键顶部锚点：分层错开，避免与色带/刻度碰撞
anchors = [
    (2015.45, 1, -0.62, '创业板137x·两融2.27万亿(2015.6)'),
    (2021.92, 0, 0.72, '2021.11 中游集体顶(隆基天量阴线)'),
    (2022.92, 0, -0.66, '2022.11 锂价60万/吨商品顶'),
    (2024.72, 0, 0.72, '2024.9 "924"组合拳'),
    (2018.75, 1, 0.72, '2018年报商誉暴雷'),
]
for (x, row, dy, label) in anchors:
    ytext = row + dy
    ax.annotate(label, xy=(x, row + (0.30 if dy > 0 else -0.30)), xytext=(x, ytext),
                fontsize=8.2, ha='center', color='#222',
                arrowprops=dict(arrowstyle='->', color='#555', lw=0.9, shrinkA=0, shrinkB=2))

ax.set_xlim(2006.2, 2027.8); ax.set_ylim(-1.35, 2.35)
ax.set_yticks([]); ax.set_xticks(range(2009, 2027, 2))
ax.tick_params(axis='x', pad=6)
ax.spines[['top', 'right', 'left']].set_visible(False)
ax.set_title('图1｜两大产业周期阶段对照时间线（双周期验证的四阶段+接力结构）', fontsize=13.5, fontweight='bold', pad=16)
fig.text(0.99, 0.01, '数据来源：两份深度复盘报告（万得月K口径，2026-10-02）', ha='right', fontsize=7.5, color='#777')
plt.tight_layout(); plt.savefig(os.path.join(OUT, 'f1_阶段对照时间线.png'), dpi=150, bbox_inches='tight'); plt.close()

# ---------------- 图2：回撤分层（双周期合并样本） ----------------
groups = ['题材/失败标本', '周期/制造龙头', '真成长/盈利后置']
mi_drawdown = [(-97, -89, '暴风-97%·全通/乐视/-90%+'), (-75, -66, '网宿-73%·掌趣-87%\n(弹性并购归此层)'), (-42, -36, '立讯-39.5%')]
ne_drawdown = [(-88, -80, '江特/德方等10倍组\n平均-84%'), (-70, -60, '宁德-62.7%·隆基/通威\n板块-67%'), (-54, -50, '比亚迪-52%\n(盈利后置唯一例外)')]

fig, ax = plt.subplots(figsize=(11, 6))
x = np.arange(len(groups)); w = 0.35
for j, (data, cyc, color) in enumerate([(mi_drawdown, '移动互联网(2009-2019)', '#5c6bc0'), (ne_drawdown, '新能源(2019-2026)', '#26a69a')]):
    lows = [d[1] for d in data]; highs = [d[0] for d in data]
    bars = ax.bar(x + (j - 0.5) * w, [h - l for l, h in zip(lows, highs)], w, bottom=lows, color=color, alpha=0.85, label=cyc)
    for k, d in enumerate(data):
        ax.text(x[k] + (j - 0.5) * w, d[0] + 1.5, d[2], ha='center', va='bottom', fontsize=7.8, rotation=0)
ax.axhline(-80, color='#c62828', ls='--', lw=1, alpha=0.7); ax.text(2.42, -79, '10倍股回撤-80%±10%对称线', fontsize=8, color='#c62828', ha='right')
ax.set_xticks(x); ax.set_xticklabels(groups, fontsize=11)
ax.set_ylabel('顶部至底部最大回撤（%）'); ax.set_ylim(-100, -25)
ax.legend(loc='lower left', fontsize=9)
ax.set_title('图2｜回撤分层律：标的类型决定顶后回撤层级（双周期25案例无一例外）', fontsize=13, fontweight='bold', pad=12)
ax.spines[['top', 'right']].set_visible(False)
fig.text(0.99, 0.01, '数据来源：两报告前复权月K测算[测算]', ha='right', fontsize=7.5, color='#777')
plt.tight_layout(); plt.savefig(os.path.join(OUT, 'f2_回撤分层律.png'), dpi=150, bbox_inches='tight'); plt.close()

# ---------------- 图3：信号矩阵热力图（阶段×维度信号数，标注领先性构成） ----------------
# 依据 01_信号库总表.md 统计（导入14/主升14/见顶26/出清24 + 跨阶段8），领先/同步/滞后按各条标注归类
dims = ['基本面', '技术面', '资金面', '宏观/政策', '估值', '结构规律']
stages = ['导入期', '主升期', '见顶期', '出清期']
counts = np.array([
    [5, 3, 3, 2, 0, 0],   # 导入
    [5, 4, 2, 0, 1, 0],   # 主升
    [8, 7, 5, 4, 2, 0],   # 见顶
    [8, 4, 4, 6, 0, 0],   # 出清
])
lead_notes = [
    ['4领/1同', '3领', '3领', '1同/1领', '', ''],
    ['2领/3同', '1同/3确', '2同', '', '1同', ''],
    ['3领/3同/2滞', '2领/2同/3确', '1领/4同', '1领/3同', '2领', ''],
    ['4领/4同', '1领/2同/1确', '1领/2同/1确', '2领/3同/1滞', '', ''],
]
fig, ax = plt.subplots(figsize=(12.5, 5.5))
im = ax.imshow(counts, cmap='YlOrRd', aspect='auto')
ax.set_xticks(range(len(dims))); ax.set_xticklabels(dims, fontsize=10)
ax.set_yticks(range(len(stages))); ax.set_yticklabels(stages, fontsize=10)
for i in range(len(stages)):
    for j in range(len(dims)):
        if counts[i, j] > 0:
            ax.text(j, i - 0.13, str(counts[i, j]), ha='center', va='center', fontsize=13, fontweight='bold', color='#1a1a1a')
            ax.text(j, i + 0.24, lead_notes[i][j], ha='center', va='center', fontsize=7.2, color='#333')
ax.set_title('图3｜跨周期信号库分布：阶段×维度信号条数与领先性构成（合并去重后约80条）', fontsize=12.5, fontweight='bold', pad=12)
cbar = fig.colorbar(im, ax=ax, shrink=0.8); cbar.set_label('信号条数', fontsize=9)
fig.text(0.99, 0.01, '统计口径：03_模式识别框架技能/01_信号库总表.md（★双周期/○单周期混合计数）', ha='right', fontsize=7.5, color='#777')
plt.tight_layout(); plt.savefig(os.path.join(OUT, 'f3_信号矩阵热力图.png'), dpi=150, bbox_inches='tight'); plt.close()

print('DONE:', os.listdir(OUT))
