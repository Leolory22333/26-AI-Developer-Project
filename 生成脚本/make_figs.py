# -*- coding: utf-8 -*-
"""生成报告插图：系统架构图、AI 决策流程图、棋型示例图。"""
import os
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch, Polygon, Rectangle, Circle

plt.rcParams['font.sans-serif'] = ['Microsoft YaHei', 'SimHei']
plt.rcParams['axes.unicode_minus'] = False

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'figs')
os.makedirs(OUT, exist_ok=True)

C_L1 = '#E8DCC8'
C_L2 = '#D9E2EC'
C_L3 = '#F3DCD4'
C_L4 = '#DDE8DA'
EDGE = '#4A4A4A'


def box(ax, x, y, w, h, text, fc, fs=11, weight='normal'):
    p = FancyBboxPatch((x, y), w, h, boxstyle='round,pad=0.02,rounding_size=0.06',
                       linewidth=1.2, edgecolor=EDGE, facecolor=fc)
    ax.add_patch(p)
    ax.text(x + w / 2, y + h / 2, text, ha='center', va='center', fontsize=fs, weight=weight)


def arrow(ax, p1, p2, style='-|>', color='#555555', lw=1.4, ls='-'):
    a = FancyArrowPatch(p1, p2, arrowstyle=style, mutation_scale=14,
                        color=color, linewidth=lw, linestyle=ls,
                        shrinkA=0, shrinkB=0)
    ax.add_patch(a)


# ---------------------------------------------------------------- 图：系统架构
def draw_arch():
    fig, ax = plt.subplots(figsize=(9.4, 6.8))
    ax.set_xlim(0, 10); ax.set_ylim(0, 7.4); ax.axis('off')

    bands = [
        (5.55, 1.55, '表现层（tkinter 界面）', C_L1),
        (3.95, 1.45, '控制层（对局调度）', C_L2),
        (2.05, 1.55, '算法层（搜索与评估）', C_L3),
        (0.30, 1.40, '数据层（模型与配置）', C_L4),
    ]
    for y, h, label, color in bands:
        ax.add_patch(Rectangle((0.25, y), 9.5, h, facecolor=color, edgecolor='none', alpha=0.55))
        ax.text(0.40, y + h - 0.07, label, fontsize=10.5, color='#333333', va='top')

    # 表现层
    box(ax, 0.55, 5.68, 2.65, 0.78, '棋盘画布\n绘制与点击落子', '#FFFFFF', 9.5)
    box(ax, 3.45, 5.68, 2.65, 0.78, '控制面板\n难度 / 新局 / 悔棋 / 提示', '#FFFFFF', 9.5)
    box(ax, 6.35, 5.68, 3.15, 0.78, '状态栏\n局面提示、搜索深度、结点数', '#FFFFFF', 9.5)

    # 控制层
    box(ax, 0.55, 4.10, 2.15, 0.78, '对局控制\n回合与胜负', '#FFFFFF', 9.5)
    box(ax, 2.95, 4.10, 2.15, 0.78, '规则判定\n连五 / 和棋', '#FFFFFF', 9.5)
    box(ax, 5.35, 4.10, 2.05, 0.78, '交互功能\n悔棋撤销', '#FFFFFF', 9.5)
    box(ax, 7.65, 4.10, 1.85, 0.78, '后台线程\n异步思考', '#FFFFFF', 9.5)

    # 算法层
    box(ax, 0.55, 2.22, 2.05, 0.82, '候选点生成\n邻域权重排序', '#FFFFFF', 9.5)
    box(ax, 2.80, 2.22, 2.05, 0.82, '棋型评估\n增量棋线计分', '#FFFFFF', 9.5)
    box(ax, 5.05, 2.22, 2.30, 0.82, 'Alpha-Beta 搜索\n迭代加深 + 剪枝', '#FFFFFF', 9.5)
    box(ax, 7.55, 2.22, 1.95, 0.82, '难度配置\n深度 / 宽度 / 时限', '#FFFFFF', 9.5)

    # 数据层
    box(ax, 0.55, 0.45, 3.05, 0.80, '对手档案 gomoku_profile.json\n棋风统计与防守权重', '#FFFFFF', 9.5)
    box(ax, 3.85, 0.45, 2.55, 0.80, '棋型评分表\nSHAPE_TABLE', '#FFFFFF', 9.5)
    box(ax, 6.75, 0.45, 2.60, 0.80, '棋盘状态与落子历史\nBoard 对象', '#FFFFFF', 9.5)

    # 层间调用关系
    arrow(ax, (1.85, 5.66), (1.65, 4.90))
    arrow(ax, (4.75, 5.66), (4.00, 4.90))
    arrow(ax, (7.90, 5.66), (8.55, 4.90))
    arrow(ax, (1.65, 4.08), (1.55, 3.06))
    arrow(ax, (4.00, 4.08), (3.80, 3.06))
    arrow(ax, (6.35, 4.08), (6.20, 3.06))
    arrow(ax, (8.55, 4.08), (8.55, 3.06))
    arrow(ax, (1.60, 2.20), (1.60, 1.27), ls='--')
    arrow(ax, (5.20, 2.20), (5.15, 1.27), ls='--')
    arrow(ax, (8.55, 2.20), (8.55, 1.27), ls='--')

    plt.tight_layout()
    fig.savefig(os.path.join(OUT, 'fig_arch.png'), dpi=220, bbox_inches='tight')
    plt.close(fig)


# ---------------------------------------------------------------- 图：决策流程
def draw_flow():
    fig, ax = plt.subplots(figsize=(7.4, 9.2))
    ax.set_xlim(0, 10); ax.set_ylim(0, 14.2); ax.axis('off')

    def rect(x, y, w, h, text, fc='#FFFFFF', fs=10):
        box(ax, x, y, w, h, text, fc, fs)

    def diamond(cx, cy, w, h, text, fs=9.5):
        pts = [(cx, cy + h / 2), (cx + w / 2, cy), (cx, cy - h / 2), (cx - w / 2, cy)]
        ax.add_patch(Polygon(pts, closed=True, facecolor='#FBE9D0', edgecolor=EDGE, linewidth=1.2))
        ax.text(cx, cy, text, ha='center', va='center', fontsize=fs)

    rect(3.30, 13.30, 3.40, 0.70, '收到落子请求', '#DFEAF3', 10.5)
    diamond(5.0, 12.05, 4.20, 1.10, '棋盘为空？')
    rect(7.75, 11.72, 1.95, 0.66, '下天元', '#FFFFFF', 9.5)

    diamond(5.0, 10.35, 5.40, 1.15, '自己能否一手连五？')
    rect(7.90, 10.02, 1.80, 0.66, '直接取胜', '#FFFFFF', 9.5)

    diamond(5.0, 8.60, 5.40, 1.15, '对手能否一手连五？')
    rect(0.30, 8.28, 1.75, 0.64, '封堵该点', '#FFFFFF', 9.5)

    rect(3.50, 6.82, 3.00, 0.80, '生成候选点\n邻域权重排序', '#FFFFFF', 10)
    rect(3.30, 5.70, 3.40, 0.75, '迭代加深：深度 2、4、6', '#FFFFFF', 10)
    rect(3.30, 4.58, 3.40, 0.75, 'Alpha-Beta 负极大值搜索', '#FFFFFF', 10)

    diamond(5.0, 3.45, 3.40, 1.00, '超出时限？')
    rect(7.95, 3.12, 1.80, 0.66, '保留上层结果', '#FFFFFF', 9.5)

    rect(3.35, 1.80, 3.30, 0.75, '输出最佳着法', '#CFE3CF', 10.5)

    arrow(ax, (5.0, 13.28), (5.0, 12.62))
    arrow(ax, (7.10, 12.05), (7.73, 12.05)); ax.text(7.35, 12.20, '是', fontsize=9, color='#38618C')
    arrow(ax, (5.0, 11.48), (5.0, 10.94)); ax.text(5.15, 11.20, '否', fontsize=9, color='#38618C')

    arrow(ax, (7.70, 10.35), (7.88, 10.35)); ax.text(7.40, 10.50, '是', fontsize=9, color='#38618C')
    arrow(ax, (5.0, 9.76), (5.0, 9.19)); ax.text(5.15, 9.47, '否', fontsize=9, color='#38618C')

    arrow(ax, (2.28, 8.72), (2.07, 8.66)); ax.text(2.10, 8.95, '是', fontsize=9, color='#38618C')
    arrow(ax, (5.0, 8.01), (5.0, 7.65)); ax.text(5.15, 7.80, '否', fontsize=9, color='#38618C')

    arrow(ax, (5.0, 6.80), (5.0, 6.47))
    arrow(ax, (5.0, 5.68), (5.0, 5.35))
    arrow(ax, (5.0, 4.56), (5.0, 3.97))

    arrow(ax, (6.72, 3.45), (7.93, 3.45)); ax.text(7.10, 3.60, '是', fontsize=9, color='#38618C')
    arrow(ax, (5.0, 2.94), (5.0, 2.58)); ax.text(5.15, 2.72, '否', fontsize=9, color='#38618C')

    arrow(ax, (8.85, 3.10), (8.85, 2.20), ls='--')
    arrow(ax, (7.93, 2.20), (6.67, 2.18), ls='--')

    plt.tight_layout()
    fig.savefig(os.path.join(OUT, 'fig_flow.png'), dpi=220, bbox_inches='tight')
    plt.close(fig)


# ---------------------------------------------------------------- 图：棋型示例
def draw_shapes():
    """用 9×9 小棋盘示意四种典型棋型。"""
    shapes = [
        ('连五', [(4, 2), (4, 3), (4, 4), (4, 5), (4, 6)], []),
        ('活四', [(4, 3), (4, 4), (4, 5), (4, 6)], []),
        ('冲四', [(4, 3), (4, 4), (4, 5), (4, 6)], [(4, 2)]),
        ('活三', [(4, 4), (4, 5), (4, 6)], []),
    ]
    fig, axes = plt.subplots(1, 4, figsize=(10, 3.1))
    for ax, (name, black, white) in zip(axes, shapes):
        ax.set_xlim(-0.6, 8.6); ax.set_ylim(-0.6, 8.6)
        ax.set_aspect('equal'); ax.axis('off')
        for i in range(9):
            ax.plot([0, 8], [i, i], color='#8A6A45', lw=0.8)
            ax.plot([i, i], [0, 8], color='#8A6A45', lw=0.8)
        for (r, c) in black:
            ax.add_patch(Circle((c, 8 - r), 0.42, facecolor='#1A1A1A', edgecolor='black'))
        for (r, c) in white:
            ax.add_patch(Circle((c, 8 - r), 0.42, facecolor='#FAFAF7', edgecolor='#999999'))
        ax.set_title(name, fontsize=12)
    plt.tight_layout()
    fig.savefig(os.path.join(OUT, 'fig_shapes.png'), dpi=220, bbox_inches='tight')
    plt.close(fig)


if __name__ == '__main__':
    draw_arch()
    draw_flow()
    draw_shapes()
    print('figures saved to', OUT)

