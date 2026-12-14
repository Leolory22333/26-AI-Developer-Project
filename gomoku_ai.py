# -*- coding: utf-8 -*-
"""
五子棋人机对弈系统
==================
课程：人工智能（5COM2003）课程大作业
选题：选题1 人机在线五子棋游戏
成员：徐书泽（24030631）、顾雨辰（24030612）

运行环境：Python 3.10 及以上，只依赖标准库（tkinter / threading / json / functools / time / random）
运行方式：python gomoku_ai.py

程序结构：
    Board       棋盘状态、落子与撤销、连五判定、棋型总分增量维护
    AIEngine    候选点生成、启发式评估、Alpha-Beta 搜索、难度分级、提示
    PlayerModel 对手棋风统计，用于调整 AI 的攻防权重（自适应）
    GomokuApp   tkinter 图形界面与交互逻辑
"""

import json
import os
import random
import threading
import time
import tkinter as tk
from functools import lru_cache
from tkinter import messagebox, ttk

# ---------------------------------------------------------------- 常量定义
BOARD_SIZE = 15                     # 标准五子棋棋盘为 15×15 个交叉点
EMPTY, BLACK, WHITE = 0, 1, 2       # 三种格子状态：空点、黑子、白子
DIRECTIONS = ((1, 0), (0, 1), (1, 1), (1, -1))   # 横、竖、两条斜线
WIN_SCORE = 10 ** 9                 # 连五的分数，必须大于任何棋型分之和
INF = 10 ** 8                       # 搜索的初始上下界

# 棋型评分表：(棋型串, 分值)。串中 '1' 表示本方棋子，'2' 表示对方棋子或棋盘边界，'0' 表示空点。
# 分值按“成形难度 + 威胁程度”人工设定，五连远大于活四，活四大于冲四，依此类推。
SHAPE_TABLE = (
    ('11111', 10000000),                                        # 连五
    ('011110', 1000000),                                        # 活四（两端都空）
    ('011112', 100000), ('211110', 100000),                     # 冲四（一端被封）
    ('11011', 100000), ('10111', 100000), ('11101', 100000),    # 中间带空点的冲四
    ('01110', 80000),                                           # 活三
    ('010110', 70000), ('011010', 70000),                       # 跳活三
    ('001112', 8000), ('211100', 8000),                         # 眠三
    ('010112', 8000), ('211010', 8000),
    ('011012', 8000), ('210110', 8000),
    ('10011', 8000), ('11001', 8000), ('10101', 8000),
    ('001100', 1200), ('011000', 1200),                         # 活二
    ('010100', 1000), ('001010', 1000),
    ('000112', 120), ('211000', 120),                           # 眠二
    ('010012', 120), ('210010', 120),
    ('10001', 120),
)

_SWAP = str.maketrans('12', '21')   # 交换 1 和 2，用于把一条棋线从黑方视角转成白方视角


def _score_line(text: str) -> int:
    """统计一条棋线中本方所有棋型的分值之和。

    参数 text 形如 '2001110200'，已在本行两端补 '2' 作为边界。
    使用 str.count 逐个棋型计数，重叠棋型会被重复计分，这对启发式评估是可以接受的：
    重叠只会进一步放大强势棋型的权重，不会改变“活四优于冲四”这一相对次序。
    """
    total = 0
    for pattern, value in SHAPE_TABLE:
        total += text.count(pattern) * value
    return total


@lru_cache(maxsize=1 << 18)
def line_scores(text: str):
    """返回一条棋线 (黑方得分, 白方得分)。

    搜索过程中大量棋线会重复出现，用 lru_cache 缓存后，
    每扩展一个结点只需要 4 次字典查询，而不必重新做几十次字符串匹配。
    """
    black = _score_line(text)
    white = _score_line(text.translate(_SWAP))
    return black, white


# ---------------------------------------------------------------- 棋盘
class Board:
    """棋盘：负责落子、撤销、连五判定，并以增量方式维护全局棋型总分。

    全局总分 total[role] 等于所有棋线中 role 一方棋型分之和。
    落子只会改变经过该点的 4 条棋线，因此每次落子只需重算这 4 条线，
    把“每次评估都扫全盘”的开销降到常数级，这是搜索能够加深到 6 层的关键。
    """

    def __init__(self, size: int = BOARD_SIZE):
        self.size = size
        self.grid = [[EMPTY] * size for _ in range(size)]   # 棋盘矩阵
        self.history = []                                   # 落子历史 (行, 列, 颜色)
        self.stones = 0                                     # 已落子数
        self.lines = []                                     # 所有长度不小于 5 的棋线
        self.cell_lines = [[[] for _ in range(size)] for _ in range(size)]
        self._build_lines()
        self.line_score = [(0, 0) for _ in self.lines]       # 每条线的 (黑分, 白分)
        self.total = {BLACK: 0, WHITE: 0}                    # 双方全局棋型分

    # ---------- 初始化 ----------
    def _build_lines(self):
        """预先把横、竖、两条斜线上所有长度≥5的棋线编号，并记录每个点属于哪几条线。"""
        n = self.size
        # 15 条横线
        for r in range(n):
            self._add_line([(r, c) for c in range(n)])
        # 15 条竖线
        for c in range(n):
            self._add_line([(r, c) for r in range(n)])
        # 主对角线方向（左上到右下）
        for d in range(-(n - 5), n - 4):
            line = [(r, r - d) for r in range(n) if 0 <= r - d < n]
            if len(line) >= 5:
                self._add_line(line)
        # 副对角线方向（右上到左下），同一条线上的点满足 行+列 = s
        for s in range(4, 2 * n - 5):
            line = [(r, s - r) for r in range(n) if 0 <= s - r < n]
            if len(line) >= 5:
                self._add_line(line)

    def _add_line(self, cells):
        line_id = len(self.lines)
        self.lines.append(cells)
        for pos, (r, c) in enumerate(cells):
            self.cell_lines[r][c].append((line_id, pos))

    def _line_text(self, line_id: int) -> str:
        """把一条棋线转成字符串，两端补 '2' 使边界等同于被对方封堵。"""
        cells = self.lines[line_id]
        body = ''.join('012'[self.grid[r][c]] for r, c in cells)
        return '2' + body + '2'

    def _refresh(self, r: int, c: int):
        """重算经过 (r, c) 的 4 条棋线，并同步更新全局总分。"""
        for line_id, _ in self.cell_lines[r][c]:
            old_black, old_white = self.line_score[line_id]
            self.total[BLACK] -= old_black
            self.total[WHITE] -= old_white
            new_black, new_white = line_scores(self._line_text(line_id))
            self.line_score[line_id] = (new_black, new_white)
            self.total[BLACK] += new_black
            self.total[WHITE] += new_white

    # ---------- 落子与撤销 ----------
    def place(self, r: int, c: int, role: int):
        self.grid[r][c] = role
        self.stones += 1
        self.history.append((r, c, role))
        self._refresh(r, c)

    def undo(self):
        """撤销最后一手，返回被撤销的 (行, 列, 颜色)。"""
        if not self.history:
            return None
        r, c, role = self.history.pop()
        self.grid[r][c] = EMPTY
        self.stones -= 1
        self._refresh(r, c)
        return r, c, role

    def clone(self):
        """复制一份棋盘，供 AI 在后台线程中搜索，避免与界面线程互相干扰。"""
        copy = Board(self.size)
        for r, c, role in self.history:
            copy.place(r, c, role)
        return copy

    # ---------- 判定 ----------
    def is_win(self, r: int, c: int, role: int) -> bool:
        """判断刚刚落在 (r, c) 的这手棋是否形成五连。"""
        for dr, dc in DIRECTIONS:
            count = 1
            for sign in (1, -1):
                rr, cc = r + dr * sign, c + dc * sign
                while 0 <= rr < self.size and 0 <= cc < self.size and self.grid[rr][cc] == role:
                    count += 1
                    rr += dr * sign
                    cc += dc * sign
            if count >= 5:
                return True
        return False

    def would_win(self, r: int, c: int, role: int) -> bool:
        """假设 role 落在空点 (r, c)，判断是否能立刻连五（不真正落子）。"""
        for dr, dc in DIRECTIONS:
            count = 1                                    # 把待落子点本身算进去
            for sign in (1, -1):
                rr, cc = r + dr * sign, c + dc * sign
                while 0 <= rr < self.size and 0 <= cc < self.size and self.grid[rr][cc] == role:
                    count += 1
                    rr += dr * sign
                    cc += dc * sign
            if count >= 5:
                return True
        return False

    def win_line(self, r: int, c: int, role: int):
        """若 (r, c) 处的落子形成五连，返回这五颗棋子的坐标列表，否则返回 None。"""
        for dr, dc in DIRECTIONS:
            cells = [(r, c)]
            for sign in (1, -1):
                rr, cc = r + dr * sign, c + dc * sign
                while 0 <= rr < self.size and 0 <= cc < self.size and self.grid[rr][cc] == role:
                    cells.append((rr, cc))
                    rr += dr * sign
                    cc += dc * sign
            if len(cells) >= 5:
                cells.sort()
                return cells[:5]
        return None

    def candidate_cells(self, radius: int = 2):
        """返回所有“周围两格内有棋子”的空点，作为候选落子集合。"""
        n = self.size
        cells = {}
        if not self.history:
            return [(n // 2, n // 2)]
        for r, c, _ in self.history:
            for dr in range(-radius, radius + 1):
                for dc in range(-radius, radius + 1):
                    rr, cc = r + dr, c + dc
                    if 0 <= rr < n and 0 <= cc < n and self.grid[rr][cc] == EMPTY:
                        cells[(rr, cc)] = True
        return list(cells)


# ---------------------------------------------------------------- 搜索
class SearchTimeout(Exception):
    """迭代加深超出时间预算时抛出，用于中断当前深度的搜索。"""


class AIEngine:
    """五子棋 AI：候选点排序 + 棋型评估 + Alpha-Beta 负极大值搜索。

    难度由三个参数控制：
        depth      搜索层数（偶数层保证评估发生在自己走完之后）
        width      每层保留的候选点数量，控制分支因子
        time_limit 单步思考时限，超时则采用上一层完成的结果
    """

    LEVELS = {
        '简单': dict(depth=2, width=6, time_limit=0.8, noise=0.35),
        '中等': dict(depth=4, width=10, time_limit=1.8, noise=0.05),
        '困难': dict(depth=6, width=12, time_limit=3.0, noise=0.0),
    }

    def __init__(self, board: Board, level: str = '中等', defense_weight: float = 1.0):
        cfg = self.LEVELS.get(level, self.LEVELS['中等'])
        self.board = board
        self.depth = cfg['depth']
        self.width = cfg['width']
        self.time_limit = cfg['time_limit']
        self.noise = cfg['noise']
        self.defense_weight = defense_weight    # 由 PlayerModel 统计得到，1.0 表示攻守等权
        self.deadline = 0.0
        self.nodes = 0
        self.last_depth = 0
        self.elapsed = 0.0

    # ---------- 叶结点评估 ----------
    def _evaluate(self, role: int) -> int:
        """以 role 的视角评估局面：己方棋型分 - 对方棋型分 × 防守权重。

        防守权重大于 1 时 AI 更谨慎，小于 1 时更愿意抢攻，
        这是“根据对手棋风调整策略”的落点。
        """
        opp = BLACK if role == WHITE else WHITE
        return int(self.board.total[role] - self.board.total[opp] * self.defense_weight)

    # ---------- 候选点 ----------
    def _neighbor_weight(self, r: int, c: int, role: int) -> int:
        """邻域权重：附近棋子越近、越多，这个点越值得考虑。

        同色棋子权重更高（便于己方连成一片），异色棋子权重稍低但同样重要（需要封堵）。
        再叠加一个“靠近中心”的小奖励，让开局自然占中。
        """
        n = self.board.size
        weight = max(0, 7 - (abs(r - n // 2) + abs(c - n // 2)))
        for dr in range(-1, 2):
            for dc in range(-1, 2):
                if dr == 0 and dc == 0:
                    continue
                rr, cc = r + dr, c + dc
                if 0 <= rr < n and 0 <= cc < n:
                    stone = self.board.grid[rr][cc]
                    if stone == role:
                        weight += 3
                    elif stone != EMPTY:
                        weight += 2
        return weight

    def _candidates(self, role: int, limit: int):
        """生成并按启发式权重排序的候选落子点。"""
        cells = self.board.candidate_cells()
        scored = [(self._neighbor_weight(r, c, role), r, c) for r, c in cells]
        scored.sort(reverse=True)
        return [(r, c) for _, r, c in scored[:limit]]

    # ---------- 负极大值搜索 ----------
    def _negamax(self, depth: int, alpha: int, beta: int, role: int, ply: int) -> int:
        """Alpha-Beta 负极大值搜索。

        depth 为剩余层数；ply 为当前层数，用于让“越快取胜越好”。
        返回值始终是“当前行棋方 role 的视角”下的分数，
        因此子结点结果取负号即可交给上一层使用，代码不必区分最大层和最小层。
        """
        self.nodes += 1
        if (self.nodes & 255) == 0 and time.monotonic() > self.deadline:
            raise SearchTimeout                      # 每 256 个结点检查一次时间，减少计时开销

        if depth <= 0:
            return self._evaluate(role)

        opp = BLACK if role == WHITE else WHITE
        candidates = self._candidates(role, self.width)
        if not candidates:
            return self._evaluate(role)

        # 先看自己能否立刻连五：能则直接返回胜势，越早取胜分数越高
        for r, c in candidates[:16]:
            if self.board.would_win(r, c, role):
                return WIN_SCORE - ply

        # 再看对手是否已经有成五点：此时只能封堵，其余着法一律不必考虑
        blocks = [(r, c) for r, c in candidates if self.board.would_win(r, c, opp)]
        if blocks:
            candidates = blocks

        best = -INF
        for r, c in candidates:
            self.board.place(r, c, role)
            if self.board.is_win(r, c, role):
                value = WIN_SCORE - ply            # 直接连五
            else:
                value = -self._negamax(depth - 1, -beta, -alpha, opp, ply + 1)
            self.board.undo()

            if value > best:
                best = value
            if best > alpha:
                alpha = best
            if alpha >= beta:
                break                              # 剪枝：这一支已经不可能被上一层选中
        return best

    # ---------- 根结点 ----------
    def _root_search(self, role: int, depth: int, candidates):
        """在根结点逐个试下，返回 (最佳着法, 分值)。根结点不做 Beta 剪枝，以便取到最优解。"""
        alpha, beta = -INF, INF
        best_move, best_value = None, -INF
        for r, c in candidates:
            self.board.place(r, c, role)
            if self.board.is_win(r, c, role):
                value = WIN_SCORE
            else:
                value = -self._negamax(depth - 1, -beta, -alpha,
                                       BLACK if role == WHITE else WHITE, 1)
            self.board.undo()
            if value > best_value:
                best_value, best_move = value, (r, c)
            if best_value > alpha:
                alpha = best_value
        return best_move, best_value

    # ---------- 对外接口 ----------
    def choose_move(self, role: int):
        """为 role 选一步棋，返回 (行, 列)。"""
        start = time.monotonic()
        self.deadline = start + self.time_limit
        self.nodes = 0
        self.last_depth = 0

        # 空盘直接占天元
        if self.board.stones == 0:
            self.elapsed = time.monotonic() - start
            return (self.board.size // 2, self.board.size // 2)

        candidates = self._candidates(role, max(self.width * 2, 16))
        opp = BLACK if role == WHITE else WHITE

        # 规则一：自己能连五，立刻取胜
        for r, c in candidates:
            if self.board.would_win(r, c, role):
                self.elapsed = time.monotonic() - start
                return (r, c)

        # 规则二：对手能连五，必须封堵
        blocks = [(r, c) for r, c in candidates if self.board.would_win(r, c, opp)]
        if blocks:
            self.elapsed = time.monotonic() - start
            return blocks[0]

        # 规则三：迭代加深。先搜浅层拿到一个可用着法，再逐步加深；
        # 时间用完就停，保证界面不会长时间卡住。
        best_move = candidates[0]
        depth = 2
        while depth <= self.depth:
            try:
                move, _ = self._root_search(role, depth, candidates)
                if move is not None:
                    best_move = move
                    self.last_depth = depth
            except SearchTimeout:
                break
            depth += 2

        # 简单难度加入随机扰动：以一定概率在候选点中换一个次优着法，
        # 让低难度对局更像“会犯错的初学者”，同时避免每局棋路完全一样。
        if self.noise > 0 and random.random() < self.noise and len(candidates) > 2:
            best_move = random.choice(candidates[:3])

        self.elapsed = time.monotonic() - start
        return best_move


# ---------------------------------------------------------------- 对手模型
class PlayerModel:
    """记录对手棋风，形成轻量的“学习与适应”能力。

    统计量：对手每局形成的活三数、冲四数，以及胜负记录。
    对手越爱进攻，AI 的防守权重越高；对手越保守，AI 越主动抢攻。
    数据保存在同目录的 gomoku_profile.json 中，跨对局累积。
    """

    FILE_NAME = 'gomoku_profile.json'

    def __init__(self, path: str = None):
        base = os.path.dirname(os.path.abspath(__file__))
        self.path = path or os.path.join(base, self.FILE_NAME)
        self.data = {
            'games': 0,
            'ai_wins': 0,
            'human_wins': 0,
            'human_open3': 0.0,      # 对手每局平均活三数
            'human_four': 0.0,       # 对手每局平均冲四及以上数
            'defense_weight': 1.0,   # AI 当前采用的防守权重
        }
        self.load()

    def load(self):
        try:
            with open(self.path, 'r', encoding='utf-8') as f:
                saved = json.load(f)
            for key in self.data:
                if key in saved:
                    self.data[key] = saved[key]
        except (OSError, ValueError):
            pass          # 首次运行时没有档案文件，使用默认值即可

    def save(self):
        try:
            with open(self.path, 'w', encoding='utf-8') as f:
                json.dump(self.data, f, ensure_ascii=False, indent=2)
        except OSError:
            pass

    @staticmethod
    def _count_threats(board: Board, r: int, c: int, role: int):
        """统计某一手棋在四个方向上形成的活三与冲四数量。"""
        three = four = 0
        n = board.size
        for dr, dc in DIRECTIONS:
            text = ''
            for k in range(-4, 5):
                rr, cc = r + dr * k, c + dc * k
                if not (0 <= rr < n and 0 <= cc < n):
                    text += '2'
                elif board.grid[rr][cc] == role:
                    text += '1'
                elif board.grid[rr][cc] == EMPTY:
                    text += '0'
                else:
                    text += '2'
            three += text.count('01110') + text.count('010110') + text.count('011010')
            four += (text.count('011110') + text.count('011112') + text.count('211110')
                     + text.count('11011') + text.count('10111') + text.count('11101'))
        return three, four

    def observe_game(self, history, human_role: int, human_win: bool):
        """一局结束后统计对手棋风，并更新防守权重。"""
        replay = Board()
        three = four = 0
        for r, c, role in history:
            replay.place(r, c, role)
            if role == human_role:
                t, f = self._count_threats(replay, r, c, role)
                three += t
                four += f

        games = self.data['games'] + 1
        self.data['games'] = games
        if human_win:
            self.data['human_wins'] += 1
        else:
            self.data['ai_wins'] += 1
        # 滑动平均，避免单局异常拉偏权重
        self.data['human_open3'] = round((self.data['human_open3'] * (games - 1) + three) / games, 3)
        self.data['human_four'] = round((self.data['human_four'] * (games - 1) + four) / games, 3)

        attack_index = min(1.0, self.data['human_open3'] / 6.0)
        self.data['defense_weight'] = round(min(1.15, 1.0 + 0.15 * attack_index), 3)
        self.save()


# ---------------------------------------------------------------- 界面
class GomokuApp:
    """图形界面：左侧棋盘，右侧控制面板。"""

    CELL = 40          # 相邻两条线的像素间距
    MARGIN = 36        # 棋盘外边距
    RADIUS = 16        # 棋子半径

    COLOR_BOARD = '#E9C287'
    COLOR_LINE = '#7A5230'
    COLOR_PANEL = '#F7F4EC'

    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title('五子棋人机对弈系统')
        self.root.configure(bg=self.COLOR_PANEL)
        self.root.resizable(False, False)

        self.board = Board()
        self.human_role = BLACK
        self.ai_role = WHITE
        self.turn = BLACK
        self.game_over = False
        self.thinking = False
        self.last_move = None
        self.win_cells = []
        self.hint_cell = None
        self.model = PlayerModel()

        self._build_ui()
        self._draw_board()
        self._update_status('轮到你了，请落子（你执黑先行）')

    # ---------- 界面搭建 ----------
    def _build_ui(self):
        board_px = self.CELL * (BOARD_SIZE - 1) + 2 * self.MARGIN
        self.canvas = tk.Canvas(self.root, width=board_px, height=board_px,
                                bg=self.COLOR_BOARD, highlightthickness=0, cursor='hand2')
        self.canvas.grid(row=0, column=0, padx=(16, 8), pady=16)
        self.canvas.bind('<Button-1>', self._on_click)

        panel = tk.Frame(self.root, bg=self.COLOR_PANEL, width=250)
        panel.grid(row=0, column=1, sticky='ns', padx=(4, 16), pady=16)
        panel.grid_propagate(False)

        tk.Label(panel, text='五子棋人机对弈', font=('微软雅黑', 16, 'bold'),
                 bg=self.COLOR_PANEL, fg='#3B2E22').pack(pady=(4, 2))
        tk.Label(panel, text='人工智能课程大作业', font=('微软雅黑', 9),
                 bg=self.COLOR_PANEL, fg='#8A7A68').pack(pady=(0, 12))

        # 难度选择
        row = tk.Frame(panel, bg=self.COLOR_PANEL)
        row.pack(fill='x', pady=4)
        tk.Label(row, text='难度', font=('微软雅黑', 11), bg=self.COLOR_PANEL).pack(side='left')
        self.level_var = tk.StringVar(value='中等')
        combo = ttk.Combobox(row, textvariable=self.level_var, values=('简单', '中等', '困难'),
                             state='readonly', width=8, font=('微软雅黑', 10))
        combo.pack(side='right')

        self.status_var = tk.StringVar(value='')
        tk.Label(panel, textvariable=self.status_var, font=('微软雅黑', 10), bg=self.COLOR_PANEL,
                 fg='#4A3B2C', wraplength=220, justify='left').pack(fill='x', pady=(10, 6))

        self.info_var = tk.StringVar(value='')
        tk.Label(panel, textvariable=self.info_var, font=('微软雅黑', 9), bg=self.COLOR_PANEL,
                 fg='#7A6A58', wraplength=220, justify='left').pack(fill='x')

        # 按钮
        btn_style = dict(font=('微软雅黑', 11), width=12, relief='flat',
                         bg='#8C6239', fg='white', activebackground='#A5764B',
                         activeforeground='white', cursor='hand2')
        self.new_btn = tk.Button(panel, text='新局', command=self.new_game, **btn_style)
        self.new_btn.pack(pady=(16, 6))
        self.undo_btn = tk.Button(panel, text='悔棋', command=self.undo_move, **btn_style)
        self.undo_btn.pack(pady=6)
        self.hint_btn = tk.Button(panel, text='提示', command=self.hint, **btn_style)
        self.hint_btn.pack(pady=6)

        # 统计信息
        self.stat_var = tk.StringVar(value=self._stat_text())
        tk.Label(panel, textvariable=self.stat_var, font=('微软雅黑', 9), bg=self.COLOR_PANEL,
                 fg='#6B5B49', justify='left').pack(side='bottom', pady=8)

    def _stat_text(self):
        d = self.model.data
        return ('累计对局：%d 局   AI 胜 %d   你胜 %d\n对手活三均值：%.1f   防守权重：%.2f'
                % (d['games'], d['ai_wins'], d['human_wins'], d['human_open3'], d['defense_weight']))

    # ---------- 绘制 ----------
    def _xy(self, r, c):
        """把棋盘坐标转换成画布像素坐标。"""
        return self.MARGIN + c * self.CELL, self.MARGIN + r * self.CELL

    def _draw_board(self):
        self.canvas.delete('all')
        size = BOARD_SIZE - 1
        # 网格线
        for i in range(BOARD_SIZE):
            x0, y0 = self._xy(0, i)
            x1, y1 = self._xy(size, i)
            width = 2 if i in (0, size) else 1
            self.canvas.create_line(x0, y0, x1, y1, fill=self.COLOR_LINE, width=width)
            x0, y0 = self._xy(i, 0)
            x1, y1 = self._xy(i, size)
            self.canvas.create_line(x0, y0, x1, y1, fill=self.COLOR_LINE, width=width)
        # 五个星位
        for (r, c) in ((3, 3), (3, 11), (11, 3), (11, 11), (7, 7)):
            x, y = self._xy(r, c)
            self.canvas.create_oval(x - 3, y - 3, x + 3, y + 3, fill=self.COLOR_LINE, outline='')
        # 坐标标注
        for i in range(BOARD_SIZE):
            x, _ = self._xy(0, i)
            self.canvas.create_text(x, self.MARGIN - 20, text=chr(ord('A') + i),
                                    font=('微软雅黑', 8), fill='#8A6A45')
            _, y = self._xy(i, 0)
            self.canvas.create_text(self.MARGIN - 20, y, text=str(i + 1),
                                    font=('微软雅黑', 8), fill='#8A6A45')

    def _draw_stone(self, r, c, role, ghost=False):
        x, y = self._xy(r, c)
        rad = self.RADIUS
        if role == BLACK:
            self.canvas.create_oval(x - rad, y - rad, x + rad, y + rad,
                                    fill='#1A1A1A', outline='#000000', width=1, tags='stone')
            self.canvas.create_oval(x - rad * 0.55, y - rad * 0.65, x - rad * 0.05, y - rad * 0.15,
                                    fill='#5A5A5A', outline='', tags='stone')      # 高光
        else:
            self.canvas.create_oval(x - rad, y - rad, x + rad, y + rad,
                                    fill='#FBFBF7', outline='#9A9A94', width=1, tags='stone')
            self.canvas.create_oval(x - rad * 0.55, y - rad * 0.65, x - rad * 0.05, y - rad * 0.15,
                                    fill='#FFFFFF', outline='', tags='stone')
        if ghost:
            self.canvas.create_oval(x - rad - 4, y - rad - 4, x + rad + 4, y + rad + 4,
                                    outline='#C0392B', width=2, dash=(3, 3), tags='ghost')

    def _render(self):
        """重绘全部棋子、最后一手标记和五连高亮。"""
        self.canvas.delete('stone')
        self.canvas.delete('ghost')
        for r in range(BOARD_SIZE):
            for c in range(BOARD_SIZE):
                role = self.board.grid[r][c]
                if role:
                    self._draw_stone(r, c, role)
        if self.last_move:
            r, c = self.last_move
            x, y = self._xy(r, c)
            self.canvas.create_rectangle(x - 4, y - 4, x + 4, y + 4, outline='#D64541',
                                         width=2, tags='stone')
        if self.win_cells:
            x0, y0 = self._xy(*self.win_cells[0])
            x1, y1 = self._xy(*self.win_cells[-1])
            self.canvas.create_line(x0, y0, x1, y1, fill='#D64541', width=4, dash=(6, 4),
                                    tags='stone')
        if self.hint_cell:
            r, c = self.hint_cell
            x, y = self._xy(r, c)
            self.canvas.create_oval(x - 18, y - 18, x + 18, y + 18, outline='#1F6FB2',
                                    width=2, dash=(4, 3), tags='ghost')

    def _update_status(self, text):
        self.status_var.set(text)

    # ---------- 交互 ----------
    def _pixel_to_cell(self, x, y):
        """把鼠标点击的像素坐标换算成最近的交叉点，超出范围返回 None。"""
        c = round((x - self.MARGIN) / self.CELL)
        r = round((y - self.MARGIN) / self.CELL)
        if 0 <= r < BOARD_SIZE and 0 <= c < BOARD_SIZE:
            x0, y0 = self._xy(r, c)
            if abs(x - x0) <= self.CELL * 0.45 and abs(y - y0) <= self.CELL * 0.45:
                return r, c
        return None

    def _on_click(self, event):
        if self.game_over or self.thinking or self.turn != self.human_role:
            return
        cell = self._pixel_to_cell(event.x, event.y)
        if cell is None or self.board.grid[cell[0]][cell[1]] != EMPTY:
            return
        self.hint_cell = None
        self._play(cell[0], cell[1], self.human_role)
        if not self.game_over:
            self.turn = self.ai_role
            self._start_ai()

    def _play(self, r, c, role):
        """真正落子并处理胜负判定。"""
        self.board.place(r, c, role)
        self.last_move = (r, c)
        self._render()
        if self.board.is_win(r, c, role):
            self.win_cells = self.board.win_line(r, c, role) or []
            self.game_over = True
            self._render()
            human_win = (role == self.human_role)
            self.model.observe_game(self.board.history, self.human_role, human_win)
            self.stat_var.set(self._stat_text())
            self._update_status('你赢了！' if human_win else 'AI 获胜。')
            messagebox.showinfo('对局结束', '恭喜，你赢了！' if human_win else 'AI 连成五子，你输了。')
            return True
        if self.board.stones == BOARD_SIZE * BOARD_SIZE:
            self.game_over = True
            self._update_status('棋盘已满，本局和棋。')
            return True
        return False

    def _start_ai(self):
        """在后台线程中计算 AI 着法，避免界面卡死。"""
        self.thinking = True
        self._update_status('AI 思考中…')
        snapshot = self.board.clone()
        level = self.level_var.get()
        defense = self.model.data['defense_weight']

        def work():
            engine = AIEngine(snapshot, level, defense)
            move = engine.choose_move(self.ai_role)
            info = dict(nodes=engine.nodes, depth=engine.last_depth,
                        elapsed=engine.elapsed, move=move, level=level)
            self.root.after(0, lambda: self._finish_ai(info))

        threading.Thread(target=work, daemon=True).start()

    def _finish_ai(self, info):
        self.thinking = False
        if self.game_over:
            return
        r, c = info['move']
        shown_depth = info['depth'] if info['depth'] else 2
        self.info_var.set('上一手：%s  深度 %d 层\n搜索结点 %d 个，用时 %.2f 秒'
                          % (info['level'], shown_depth, info['nodes'], info['elapsed']))
        self._play(r, c, self.ai_role)
        if not self.game_over:
            self.turn = self.human_role
            self._update_status('轮到你了，请落子')

    def new_game(self):
        if self.thinking:
            return
        self.board = Board()
        self.turn = BLACK
        self.game_over = False
        self.last_move = None
        self.win_cells = []
        self.hint_cell = None
        self.info_var.set('')
        self._render()
        self._update_status('新的一局开始，你执黑先行')

    def undo_move(self):
        """悔棋：撤销一个来回（AI 的一手 + 自己的一手）。"""
        if self.thinking or not self.board.history:
            return
        self.board.undo()
        if self.board.history and self.board.history[-1][2] == self.ai_role:
            self.board.undo()
        self.game_over = False
        self.win_cells = []
        self.hint_cell = None
        self.last_move = self.board.history[-1][:2] if self.board.history else None
        self.turn = self.human_role
        self._render()
        self._update_status('已悔棋，请重新落子')

    def hint(self):
        """提示：用“中等”难度为玩家计算一步推荐着法。"""
        if self.game_over or self.thinking or self.turn != self.human_role:
            return
        self._update_status('正在计算提示…')

        def work():
            snapshot = self.board.clone()
            engine = AIEngine(snapshot, '中等', 1.0)
            move = engine.choose_move(self.human_role)
            self.root.after(0, lambda: self._show_hint(move))

        threading.Thread(target=work, daemon=True).start()

    def _show_hint(self, move):
        self.hint_cell = move
        self._render()
        r, c = move
        self._update_status('建议下在 %s%d（蓝圈处）' % (chr(ord('A') + c), r + 1))


def main():
    root = tk.Tk()
    GomokuApp(root)
    root.mainloop()


if __name__ == '__main__':
    main()
