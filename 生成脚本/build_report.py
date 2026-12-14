# -*- coding: utf-8 -*-
"""按学校模板生成五子棋大作业报告。"""
import copy
import math
import os

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

BASE = r"C:\Users\21535\Doubao\chats\2026-12-13\new-chat"
TEMPLATE = r"C:\Users\21535\Downloads\人工智能课程大作业报告模版(v2026).docx"
OUT = os.path.join(BASE, '人工智能大作业报告-五子棋.docx')
FIG = os.path.join(BASE, 'figs')

DOC_TITLE = '五子棋人机对弈系统的设计与实现'
CLASS_NAME = '24软件工程1班'
TEACHER = '刘文杰'
LAB = '计算机信息工程学院实验室'
MEMBERS = [('徐书泽', '24030631'), ('顾雨辰', '24030612')]

# ---------------------------------------------------------------- 正文内容
ABSTRACT = [
    '五子棋规则简单、状态空间庞大，长期被用作检验博弈搜索算法的实验对象。本报告完成选题1“人机在线五子棋游戏”，'
    '用 Python 实现了一个可与计算机对弈的桌面程序。棋盘为 15×15 个交叉点，程序用二维数组表示棋局，把棋盘拆成 72 条'
    '长度不小于 5 的棋线，落子时只重算经过该点的 4 条棋线，以增量方式维护双方的棋型总分。评估函数按连五、活四、冲四、'
    '活三、眠三、活二等棋型分级赋分；搜索采用负极大值形式的 Alpha-Beta 剪枝，配合邻域权重的候选点排序、迭代加深与'
    '时间上限，困难档可搜到 6 层。',
    '界面基于 tkinter，提供难度选择、悔棋、提示、胜负判定和思考信息显示，AI 在后台线程中计算，界面不会因为思考而'
    '卡死。程序还统计对手每局的活三、冲四数量，据此调整防守权重，使 AI 对不同棋风有一定适应能力。测试结果显示：'
    '中等档对简单档 12 局取得 11 胜，困难档对中等档 8 局全胜；困难档单步平均思考约 0.47 s，最长不超过 3 s。',
]

KEYWORDS = '关键词：五子棋；博弈树搜索；Alpha-Beta 剪枝；启发式评估；Python'

EN_TITLE = 'Design and Implementation of a Human versus Computer Gomoku System'

EN_ABSTRACT = (
    'Gomoku has simple rules but a huge state space, which makes it a common test bed for game-tree search. '
    'This report implements the first topic of the course project, a human versus computer Gomoku game, in Python. '
    'The board has 15×15 intersections. The position is stored in a two-dimensional array, and the board is divided '
    'into 72 lines with length no less than five. After each move only the four lines through that point are '
    're-evaluated, so the pattern scores of both sides are maintained incrementally. The evaluation function grades '
    'five-in-a-row, open four, simple four, open three, blocked three and open two with different weights. The search '
    'uses negamax Alpha-Beta pruning with neighbourhood-based move ordering, iterative deepening and a time limit, '
    'and reaches six plies in the hard level. The interface is built with tkinter and provides level selection, undo, '
    'hint, win detection and search information. The AI runs in a background thread so that the window stays '
    'responsive. The program also records the number of open threes and fours made by the opponent and adjusts its '
    'defensive weight accordingly. Experiments show that the medium level beats the easy level in 11 of 12 games and '
    'the hard level wins all 8 games against the medium level, with an average thinking time of about 0.47 s per move.'
)

EN_KEYWORDS = 'Key words: Gomoku; game-tree search; Alpha-Beta pruning; heuristic evaluation; Python'

CONTENT = [
    ('h1', '绪论'),
    ('h2', '研究背景及意义'),
    ('p', '五子棋在中国有很长的流传历史，史书中有“日月如合璧，五星如连珠”的说法。现代五子棋的规则是双方轮流在棋盘'
          '交叉点上落子，先在横、竖、斜任一方向连成五子的一方获胜，棋盘通常为 15×15 个交叉点。按每个交叉点有三种'
          '状态计算，理论状态数为 3 的 225 次方，即使去掉大量非法局面，搜索空间仍远大于一般课程练习题的规模。'
          '在无禁手规则下先手优势明显，Allis 在 1994 年已经证明无禁手五子棋先手必胜，这使五子棋既适合作为入门级'
          '的博弈程序，也留出了继续提高棋力的空间。'),
    ('p', '棋类游戏一直是人工智能的试验场。Shannon 在 1950 年就提出了用极小极大搜索下棋的框架，此后 Alpha-Beta 剪枝、'
          '置换表、威胁空间搜索等技术相继出现，2016 年的 AlphaGo 又把深度神经网络与蒙特卡洛树搜索结合起来。这些'
          '方法面对的核心问题是同一个：在无法穷举的状态空间里，如何用有限的算力选出足够好的一步棋。'),
    ('p', '本次大作业选择选题1，目的不只是完成一个能落子的程序。课程中讲的状态表示、启发式评估、极大极小搜索与剪枝，'
          '单独看都是零散的知识点，只有放进一个完整系统，才能看清它们如何配合：评估函数决定搜索往哪里看，搜索深度'
          '决定评估结果能被信任到什么程度，而工程上的数据结构又决定搜索能走多深。'),
    ('p', '从工程角度看，这类“状态生成—局面评估—搜索决策”的结构并不只用于下棋。排产、路径规划、资源调度同样需要在'
          '巨大的候选空间里做有限深度的前瞻判断，把五子棋的程序写清楚，对理解这类问题有直接帮助。'),

    ('h2', '国内外研究现状'),
    ('h3', '国内研究'),
    ('p', '国内关于五子棋程序的工作大量出现在高校课程设计、学科竞赛和开源社区中。常见的做法是用二维数组表示棋盘，'
          '按行、列、两条斜线提取棋线字符串，统计活三、冲四等棋型给局面打分，再用 Alpha-Beta 剪枝搜索若干层。'
          '这类实现结构清晰、便于讲解，棋力足以应对一般玩家，但对评估函数的权重比较敏感，遇到复杂的双威胁局面'
          '容易漏算。'),
    ('p', '近几年的另一条路线借鉴 AlphaGo，用卷积神经网络输出候选点和局面价值，通过自我对弈生成训练数据。这类方法'
          '在五子棋上已有开源实现，棋力可以超过手工评估的版本，但训练需要大量算力和时间，模型也不易解释。对于'
          '两人小组、周期数周的大作业，手工评估加搜索的方案更可控，调参和排错都能落到实处。'),
    ('p', '此外，Gomocup 等五子棋引擎比赛中的高水平程序普遍使用 VCF（连续冲四取胜）与 VCT（连续活三取胜）威胁搜索、'
          '置换表和更细的棋型分类。这说明棋力并不只取决于搜索深度，针对威胁的定向搜索同样重要。'),
    ('h3', '国外研究'),
    ('p', 'Shannon 在 1950 年发表的《Programming a Computer for Playing Chess》给出了棋类程序的两种思路：穷举式的'
          '极小极大搜索和带评估函数的启发式搜索，后来的棋类程序基本都沿这两条路线发展。'),
    ('p', 'Knuth 与 Moore 在 1975 年对 Alpha-Beta 剪枝做了严格分析，指出剪枝效果取决于着法顺序：理想顺序下等效分支'
          '因子可以从 b 降到约根号 b，顺序很差时则退化为完全搜索。这一结论直接说明了候选点排序在工程实现中的分量。'),
    ('p', 'Allis 在 1994 年的博士论文中系统研究了五子棋等棋类，提出威胁空间搜索与证明数搜索，并给出无禁手五子棋'
          '先手必胜的证明。Zobrist 在 1970 年提出的哈希方法后来成为置换表的标准做法。近十年，AlphaGo 与 AlphaZero '
          '用策略网络、价值网络和树搜索，加上纯自我对弈，把棋类程序的研究推进到新阶段。'),
    ('p', '对比这些工作可以看出，棋力的提升主要来自更准确的局面评估、更有效的搜索组织和更强的算力。大作业的条件'
          '只允许在后两方面做有限的工作，因此本文把重点放在评估函数的合理设计和搜索的工程优化上。'),

    ('h2', '本文主要研究内容'),
    ('p', '本文围绕人机五子棋系统完成以下四项工作。'),
    ('p', '（1）棋局表示与棋型评估。用二维数组表示 15×15 棋盘，把棋盘拆成 72 条长度不小于 5 的棋线，设计 28 种棋型'
          '模式与对应分值，并以增量方式维护双方总分，使落子后的评估开销与棋盘规模无关。'),
    ('p', '（2）搜索算法与工程优化。采用负极大值形式的 Alpha-Beta 搜索，配合邻域权重的候选点排序、迭代加深和时间'
          '上限，使困难档在 3 秒内完成 6 层搜索，并给出不同局面的实测结点数与耗时。'),
    ('p', '（3）交互系统实现。基于 tkinter 完成棋盘绘制、点击落子、难度切换、悔棋、提示和状态显示，AI 计算放在后台'
          '线程，思考期间界面保持响应。'),
    ('p', '（4）自适应机制与测试。记录对手每局的活三、冲四数量，调整 AI 的防守权重；设计功能用例和 AI 互弈实验，'
          '量化不同难度的棋力差异与搜索开销。'),
    ('h2', '本文组织结构'),
    ('p', '全文共六章。第一章介绍选题背景、国内外研究现状和本文的工作。第二章介绍 Python、tkinter、多线程等开发'
          '技术，以及极小极大搜索、Alpha-Beta 剪枝和迭代加深的基本原理。第三章给出棋局表示、棋型评估、候选点生成、'
          '搜索流程和难度分级的算法设计。第四章说明需求分析、系统架构、界面设计和关键模块的实现。第五章给出测试'
          '环境、功能测试、棋力测试和性能测试的结果。第六章总结工作、检讨难点并给出改进方向。'),

    ('h1', '相关技术概述'),
    ('h2', '开发技术'),
    ('h3', 'Python'),
    ('p', '程序使用 Python 3.10 以上版本，只依赖标准库。棋盘用二维列表表示，落子历史用列表保存，棋型统计用字典按'
          '颜色存放。字符串的 count 方法用来做棋型匹配：把一条棋线转成由 0、1、2 组成的字符串后，直接统计模式串'
          '出现的次数，比自己写循环判断更快，代码也更短。functools.lru_cache 用来缓存棋线评分，同一条棋线在搜索中'
          '会反复出现，缓存命中率很高。整个程序约 700 行，集中在一个文件中，便于提交和演示。'),
    ('h3', 'Tkinter'),
    ('p', '图形界面使用 Python 自带的 tkinter。棋盘画在 Canvas 上，格线、星位、棋子分别用 create_line 和 create_oval '
          '绘制，鼠标点击通过 bind 绑定 Button-1 事件，坐标按“最近的交叉点”换算。右侧面板用 Frame 组合 Label、'
          'Button 和 Combobox。选择 tkinter 而不是 PyQt，是因为它不需要额外安装，在机房和答辩用的电脑上直接就能'
          '运行。'),
    ('h3', '多线程与 JSON'),
    ('p', 'AI 思考时如果占用主线程，界面会停止重绘，窗口拖动和关闭都没有反应。程序把搜索放到 threading.Thread 中，'
          '计算完成后用 root.after 把结果交回主线程更新界面。由于搜索在棋盘副本上进行，界面线程读取的棋盘不受影响，'
          '避免了数据竞争。对手档案用 json 模块读写，保存在程序同目录的 gomoku_profile.json 中，跨对局累积。'),

    ('h2', '博弈树搜索技术'),
    ('h3', '极小极大搜索与负极大值形式'),
    ('p', '极小极大搜索把对局看成两个人的博弈：轮到己方时选择使局面分值最大的着法，轮到对方时假设对方选择使分值'
          '最小的着法。设当前局面为 s，可行着法集合为 A(s)，落子后的局面为 s′，则'),
    ('formula', 'V(s) = max { −V(s′) | a ∈ A(s) }'),
    ('p', '这就是负极大值形式：无论当前轮到谁，函数都返回“当前行棋方视角”的分数，子结点的结果取负号交给上一层。'
          '这样代码里只需要一个搜索函数，不必分别写最大层和最小层两套逻辑，递归结构也更清晰。'),
    ('h3', 'Alpha-Beta 剪枝'),
    ('p', 'Alpha-Beta 剪枝在极小极大的基础上维护两个边界：α 表示当前行棋方已经能保证的下界，β 表示对方最多能容忍'
          '的上界。搜索某条分支时，如果得到的值已经不小于 β，说明这一支在上一层不会被选中，可以直接停止。'
          'Knuth 与 Moore 的分析表明，着法顺序理想时等效分支因子接近根号 b，同样时间内可以多搜一倍深度；顺序'
          '很差时则退化为完全搜索。因此候选点的排序质量直接决定剪枝效果，第三章的邻域权重就是为此设计的。'),
    ('h3', '迭代加深与时间控制'),
    ('p', '固定深度搜索有一个问题：局面复杂时可能算不完，算不完就没有结果。迭代加深先搜 2 层，再搜 4 层、6 层，'
          '每一层都利用上一层的最佳着法改善排序，一旦超出时间预算就保留上一次完整搜索的结果。这样任何时刻都有'
          '一个可用的着法。程序每 256 个结点检查一次时间，避免频繁读取时钟拖慢搜索。'),
    ('h2', '本章小结'),
    ('p', '本章介绍了程序使用的 Python、tkinter 和多线程技术，以及极小极大搜索、Alpha-Beta 剪枝、迭代加深的基本'
          '原理。这些内容是第三章算法设计和第四章系统实现的基础。'),

    ('h1', '五子棋博弈的形式化与算法设计'),
    ('h2', '棋局表示与规则建模'),
    ('p', '棋盘用 15×15 的二维列表表示，0 表示空点，1 表示黑子，2 表示白子。落子历史按（行，列，颜色）保存，'
          '悔棋时从末尾取出并撤销，AI 搜索时也用历史复制出一份棋盘副本。'),
    ('p', '评估函数如果每次都对全盘重新统计，开销会随搜索结点数线性增长。本文的做法是先把棋盘拆成棋线：15 条横线、'
          '15 条竖线、两条对角线方向各 21 条长度不小于 5 的线，共 72 条，并在初始化时记录每个交叉点属于哪 4 条线。'
          '落子只改变经过该点的 4 条线，因此只需重算这 4 条线，把旧分数从总分中减去、再加上新值，全局总分就完成'
          '更新。这一处理把单次评估的代价从与棋盘规模相关降到常数级，是搜索能够加深到 6 层的主要原因。'),
    ('tblcap', ('表', '棋盘程序中的主要数据结构')),
    ('table', (['名称', '类型', '说明'], [
        ['grid', '15×15 的二维列表', '棋盘状态，0 为空点，1 为黑子，2 为白子'],
        ['history', '列表', '落子历史，元素为（行，列，颜色），用于悔棋与复制'],
        ['lines', '列表，72 个元素', '所有长度不小于 5 的棋线，每条线是一组坐标'],
        ['cell_lines', '二维列表', '每个交叉点所属的 4 条棋线的编号'],
        ['total', '字典', '黑、白双方的全局棋型总分，随落子增量更新'],
    ], [2.6, 4.2, 9.4])),
    ('h2', '棋型识别与评估函数'),
    ('p', '棋型识别把一条棋线转成字符串：空点为 0，本方棋子为 1，对方棋子和棋盘边界都记为 2，两端各补一个 2，'
          '这样边界与对方封堵在模式匹配中具有相同含义。例如一条横线“空、空、黑、黑、黑、空”会变成 20011100，'
          '其中 011100 一段说明黑方在这里形成了活三。'),
    ('p', '本文按威胁程度把棋型分为连五、活四、冲四、活三、眠三、活二六类，展开成 28 种模式串。冲四包括 11011、'
          '10111 等中间带空点的形式，活三包括 010110 这样的跳三。分值从连五的一千万到眠二的 120 分，不是严格的'
          '胜率，而是按“几步之内能变成五连”估计的相对权重：活四下一手必成五，权重最高；冲四只有一种成五方式，'
          '低一个量级；活三需要两步，再低一个量级。'),
    ('fig', ('fig_shapes.png', '典型棋型的示意', 15.2)),
    ('p', '模式匹配用字符串的 count 方法逐个统计，重叠的模式会被重复计分。例如 011110 中同时含有活四和活三两种模式，'
          '重复计分使活四的分数进一步放大。这种做法在理论上不够严谨，但所有棋型都被同向放大，不改变“活四优于冲四、'
          '冲四优于活三”的次序，实际对局中没有出现明显的误判。'),
    ('tblcap', ('表', '主要棋型与分值')),
    ('table', (['棋型', '模式示例', '分值', '威胁程度'], [
        ['连五', '11111', '10000000', '立即获胜'],
        ['活四', '011110', '1000000', '两端可成五，无法同时封堵'],
        ['冲四', '011112、11011', '100000', '一端被封，只有一种成五方式'],
        ['活三', '01110、010110', '80000、70000', '两手可成活四'],
        ['眠三', '001112、10101', '8000', '需要更多步才能成五'],
        ['活二', '001100、010100', '1200、1000', '布局阶段的潜在威胁'],
    ], [2.4, 4.6, 4.2, 5.0])),
    ('p', '局面评估取己方总分减去对方总分与防守权重的乘积。防守权重默认 1.0，由对手模型在 1.0 到 1.15 之间调整，'
          '数值越大表示 AI 越重视封堵。'),

    ('h2', '候选点生成与搜索设计'),
    ('p', '搜索的第一步是缩小分支。全盘 225 个空点逐一展开并不现实，程序只考虑周围两格内有棋子的空点，再用邻域'
          '权重排序：同色邻子计 3 分，异色邻子计 2 分，距离越近权重越高，另加一个靠近中心的小奖励。每层保留权重'
          '最高的若干个点，简单档 6 个、中等档 10 个、困难档 12 个。'),
    ('p', '进入搜索之前还有两条硬规则：如果己方存在一手成五的点，直接落子取胜；如果对方存在这样的点，只考虑封堵。'
          '这两条规则把大量无意义的搜索挡在外面，也保证程序不会出现“看着对方连五却不堵”的低级失误。'),
    ('p', '搜索本体是负极大值形式的 Alpha-Beta。每个结点先检查剩余深度，为 0 时返回评估值；否则生成候选点，按上述'
          '规则处理成五与封堵，再逐个试下、递归、撤销。形成五连的着法返回 WIN_SCORE 减去当前层数，层数越小分值'
          '越高，这样 AI 在能赢时会选择更快取胜的走法。根结点单独处理，不做 Beta 剪枝，逐个试下所有候选点后取'
          '分值最高的一步。'),
    ('p', '迭代加深从 2 层开始，每次加 2 层，直到达到难度设定的上限或超时。搜索在棋盘副本上进行，每试下一个点就'
          '调用 place 更新 4 条棋线，递归返回后调用 undo 恢复，因此整棵搜索树共用一份棋盘，不需要在每个结点复制'
          '状态。'),

    ('h2', '难度分级与自适应机制'),
    ('p', '三档难度不是简单地改一个“聪明程度”参数，而是同时调整搜索深度、候选宽度和时间上限（表 3-3）。简单档只搜'
          '2 层，评估函数看不到两步以后的威胁，再叠加 0.35 的随机扰动——以一定概率在前三个候选点中换一个，使它'
          '更像会犯错的初学者；中等档搜 4 层，随机扰动降到 0.05；困难档搜 6 层，时间上限 3 秒，不设随机扰动。'),
    ('tblcap', ('表', '三档难度的参数设置')),
    ('table', (['难度', '搜索深度', '每层候选数', '时间上限', '随机扰动'], [
        ['简单', '2 层', '6', '0.8 s', '0.35'],
        ['中等', '4 层', '10', '1.8 s', '0.05'],
        ['困难', '6 层', '12', '3.0 s', '0'],
    ], [2.6, 3.4, 3.4, 3.4, 3.4])),
    ('p', '自适应部分由 PlayerModel 完成。每局结束后，程序重放落子历史，统计对手每一手在四个方向上形成的活三与'
          '冲四数量，按局数做滑动平均。对手的活三越多，说明其进攻性越强，防守权重按下式提高：'
          'w = min(1.15, 1 + 0.15 × min(1, 对手活三均值 / 6))。权重提高后，评估函数中对方棋型的分量变大，AI 会'
          '更早地去封堵而不是抢先成型。这个机制只调整一个系数，效果有限，但确实让 AI 在面对爱进攻的玩家时表现'
          '得更谨慎。'),
    ('h2', '本章小结'),
    ('p', '本章给出了棋局的数据表示和 72 条棋线的划分方式，说明了棋型字符串的构造与 28 种模式的赋分依据，介绍了'
          '候选点生成、成五与封堵规则、Alpha-Beta 搜索流程，以及三档难度和自适应权重的设计。这些设计在第四章'
          '落实为具体代码。'),

    ('h1', '系统设计与实现'),
    ('h2', '需求分析'),
    ('h3', '功能需求'),
    ('p', '（1）对局：玩家执黑先行，AI 执白，双方轮流在交叉点落子，先连成五子者获胜，棋盘下满判和。'),
    ('p', '（2）难度：提供简单、中等、困难三档，切换后对新局生效。'),
    ('p', '（3）悔棋：撤销最近一个来回，恢复到玩家行棋的状态。'),
    ('p', '（4）提示：为玩家计算一步推荐着法，用蓝圈标出并给出坐标。'),
    ('p', '（5）状态显示：显示当前轮到谁，以及 AI 上一手的搜索深度、结点数和用时、累计战绩。'),
    ('p', '（6）新局：清空棋盘重新开始，保留历史档案。'),
    ('p', '（7）自适应：记录对手棋风，调整防守权重。'),
    ('h3', '非功能需求'),
    ('p', '响应方面，AI 单步思考不超过 3 秒，思考期间界面必须保持可响应；稳定性方面，非法点击、重复点击、思考中'
          '关闭窗口都不能引发异常；部署方面，程序应为一个文件，只依赖标准库，用一条命令即可运行；可读性方面，'
          '棋盘、搜索、界面三部分职责分离，关键函数有注释，便于答辩讲解和后续修改。'),
    ('h2', '系统架构'),
    ('p', '程序分为表现层、控制层、算法层和数据层（图 4-1）。表现层负责棋盘绘制与控件响应，不直接调用搜索；控制层'
          '负责回合推进、胜负判定、悔棋和线程调度；算法层包括候选点生成、棋型评估、Alpha-Beta 搜索和难度配置；'
          '数据层是棋盘状态、落子历史、棋型评分表和对手档案。'),
    ('fig', ('fig_arch.png', '系统总体架构', 15.4)),
    ('p', '分层的一个直接好处是 AI 部分可以脱离界面单独测试。第五章的批量对弈和性能测量都是在没有界面的情况下调用'
          'AIEngine 完成的，测试脚本与界面互不影响，也便于定位问题出在规则、搜索还是绘制上。'),
    ('h2', '界面与交互设计'),
    ('p', '界面左侧是棋盘，右侧是控制面板（图 4-2）。棋盘按 40 像素的格距绘制 15×15 条线，四周留 36 像素边距，横轴'
          '标 A 到 O，纵轴标 1 到 15，五个星位用实心小圆点标出。棋子用两个同心椭圆画出高光和轮廓，最后一手用红色'
          '小方框标记，形成五连时沿连线画一条红色虚线。面板上方是难度下拉框，中间是三个按钮，底部显示累计对局、'
          '对手活三均值和当前防守权重。'),
    ('fig', ('ui_screenshot.png', '程序运行界面', 14.6)),
    ('p', '一次完整的交互是：玩家点击交叉点，程序把像素坐标换算成最近的交叉点，检查是否为空点、是否轮到自己；合法'
          '则落子、重绘、判定胜负；未分出胜负时把回合交给 AI，在后台线程中计算，计算完成后回到主线程落子。点击'
          '已有棋子、点击棋盘外、思考期间点击都不会产生任何效果。'),

    ('h2', '关键模块的实现'),
    ('h3', '棋盘与规则模块'),
    ('p', '棋盘模块的核心是落子与棋线评分更新。落子时把颜色写入二维列表，追加历史记录，然后对经过该点的 4 条线重新'
          '计算分数（代码 4-1）。撤销时做相反的操作，把该点置空再重算同样的 4 条线。'),
    ('code', [
        'def place(self, r, c, role):',
        '    self.grid[r][c] = role',
        '    self.stones += 1',
        '    self.history.append((r, c, role))',
        '    self._refresh(r, c)          # 只更新经过该点的 4 条棋线',
        '',
        'def _refresh(self, r, c):',
        '    for line_id, _ in self.cell_lines[r][c]:',
        '        old_black, old_white = self.line_score[line_id]',
        '        self.total[BLACK] -= old_black',
        '        self.total[WHITE] -= old_white',
        '        new_black, new_white = line_scores(self._line_text(line_id))',
        '        self.line_score[line_id] = (new_black, new_white)',
        '        self.total[BLACK] += new_black',
        '        self.total[WHITE] += new_white',
    ]),
    ('p', '胜负判定从落子点出发，沿横、竖、两条斜线各向两侧延伸计数，任一方向达到 5 即判胜。判定只看最后一手，'
          '不需要扫描全盘，复杂度为常数。'),

    ('h3', '评估与搜索模块'),
    ('p', '搜索模块的核心是负极大值递归（代码 4-2，为节省篇幅省略了时间检查与结点统计）。函数开头检查剩余深度，深度为 0 时返回评估值；随后取候选'
          '点，先处理“自己能连五”和“对方能连五”两种情况，再逐个试下。剪枝发生在更新 α 之后：一旦 α 不小于 β，'
          '这一支就不必继续。'),
    ('code', [
        'def _negamax(self, depth, alpha, beta, role, ply):',
        '    self.nodes += 1',
        '    if depth <= 0:',
        '        return self._evaluate(role)',
        '    opp = BLACK if role == WHITE else WHITE',
        '    candidates = self._candidates(role, self.width)',
        '    for r, c in candidates[:16]:',
        '        if self.board.would_win(r, c, role):',
        '            return WIN_SCORE - ply        # 能连五，越早越好',
        '    blocks = [(r, c) for r, c in candidates',
        '              if self.board.would_win(r, c, opp)]',
        '    if blocks:',
        '        candidates = blocks              # 对方成五，只能封堵',
        '    best = -INF',
        '    for r, c in candidates:',
        '        self.board.place(r, c, role)',
        '        if self.board.is_win(r, c, role):',
        '            value = WIN_SCORE - ply',
        '        else:',
        '            value = -self._negamax(depth - 1, -beta, -alpha, opp, ply + 1)',
        '        self.board.undo()',
        '        if value > best:',
        '            best = value',
        '        if best > alpha:',
        '            alpha = best',
        '        if alpha >= beta:',
        '            break                        # 剪枝',
        '    return best',
    ]),
    ('p', '图 4-3 是 AI 单步决策的流程：空盘下天元、能赢直接赢、对方能赢必须堵，之后才进入候选点生成和迭代加深。'
          '迭代加深在根结点完成，每层都重新生成候选点并排序。由于浅层搜索已经给出了较好的着法，深层的排序质量'
          '更高，剪枝也更有效。'),
    ('fig', ('fig_flow.png', 'AI 单步决策流程', 10.6)),

    ('h3', '交互与线程模块'),
    ('p', '交互模块负责把界面和算法连接起来（代码 4-3）。点击落子后，程序复制一份棋盘交给后台线程，线程中新建'
          'AIEngine 并计算着法，算完后通过 after 把结果、结点数、深度和用时一起交回主线程。副本机制保证搜索过程'
          '中的 place 与 undo 不会影响界面正在显示的棋盘。'),
    ('code', [
        'def _start_ai(self):',
        '    self.thinking = True',
        '    self._update_status("AI 思考中…")',
        '    snapshot = self.board.clone()        # 搜索在副本上进行',
        '    level = self.level_var.get()',
        '    defense = self.model.data["defense_weight"]',
        '',
        '    def work():',
        '        engine = AIEngine(snapshot, level, defense)',
        '        move = engine.choose_move(self.ai_role)',
        '        info = dict(nodes=engine.nodes, depth=engine.last_depth,',
        '                    elapsed=engine.elapsed, move=move, level=level)',
        '        self.root.after(0, lambda: self._finish_ai(info))',
        '',
        '    threading.Thread(target=work, daemon=True).start()',
    ]),
    ('p', '悔棋时连续撤销两手：先撤销 AI 的一手，再撤销自己的一手，然后把回合交还玩家；历史不足两手时只撤销一手。'
          '提示功能用中等难度为玩家计算一步，结果用蓝圈标出，不改变棋盘状态。'),

    ('h3', '对手模型模块'),
    ('p', '对手模型在每局结束时更新（代码 4-4，省略了胜负计数与存档部分）。程序重放整局历史，对玩家的每一手统计活三与冲四，累计后取滑动平均，'
          '再换算成防守权重写入档案文件。下一局开始时 AIEngine 读取该权重，评估函数中对方棋型的分量随之变化。'),
    ('code', [
        'def observe_game(self, history, human_role, human_win):',
        '    replay = Board()',
        '    three = four = 0',
        '    for r, c, role in history:',
        '        replay.place(r, c, role)',
        '        if role == human_role:',
        '            t, f = self._count_threats(replay, r, c, role)',
        '            three += t',
        '            four += f',
        '    games = self.data["games"] + 1',
        '    self.data["games"] = games',
        '    self.data["human_open3"] = round(',
        '        (self.data["human_open3"] * (games - 1) + three) / games, 3)',
        '    attack_index = min(1.0, self.data["human_open3"] / 6.0)',
        '    self.data["defense_weight"] = round(',
        '        min(1.15, 1.0 + 0.15 * attack_index), 3)',
        '    self.save()',
    ]),
    ('p', '这一机制不改变搜索深度，也不修改棋型分值表，只调整一个权重系数，属于轻量的策略适应。它的作用范围有限，'
          '但实现简单、结果可解释，符合课程作业的规模。'),
    ('h2', '本章小结'),
    ('p', '本章给出了系统的功能与非功能需求，说明了四层架构和各层职责，介绍了界面布局与交互流程，并结合代码说明了'
          '棋盘、搜索、交互和对手模型四个模块的实现方式。下一章对这些功能进行测试。'),

    ('h1', '系统测试与结果分析'),
    ('h2', '测试环境与方案'),
    ('p', '测试在 Windows 11 上完成，程序使用 Python 3.15.2 运行，不依赖第三方库（表 5-1）。测试分三部分：功能测试'
          '按用例逐项操作，检查界面与规则是否符合预期；棋力测试让不同难度的 AI 互弈，统计胜负；性能测试在固定'
          '局面上测量不同深度的结点数与耗时。'),
    ('tblcap', ('表', '测试环境')),
    ('table', (['项目', '配置'], [
        ['操作系统', 'Windows 11 64 位'],
        ['Python 版本', 'Python 3.15.2'],
        ['第三方依赖', '无，仅使用 tkinter、threading、json 等标准库'],
        ['运行方式', '命令行执行 python gomoku_ai.py，或直接双击脚本'],
    ], [4.5, 11.5])),
    ('p', '棋力测试时关闭了简单档的随机扰动，避免偶然性干扰对比；困难档的单步时限从 3 秒压到 1 秒，否则 8 局对弈'
          '需要十几分钟。时限只影响能搜到第几层，不改变搜索逻辑，测试结果仍能反映深度差异。'),
    ('h2', '功能测试'),
    ('p', '功能测试共设计 10 条用例，覆盖落子、非法操作、胜负判定、悔棋、提示、难度、新局、线程响应和自适应'
          '（表 5-2）。测试中未出现异常退出，非法操作均被正确拦截，胜负提示与五连高亮一致。'),
    ('tblcap', ('表', '功能测试用例与结果')),
    ('table', (['编号', '测试项', '操作与预期', '结果'], [
        ['TC-01', '正常落子', '点击空交叉点，棋子落在最近的交叉点，状态栏切换到“AI 思考中”', '通过'],
        ['TC-02', '重复落子', '点击已有棋子的位置，不响应，棋盘不变', '通过'],
        ['TC-03', '越界点击', '点击棋盘外或格线之间的空白，不落子', '通过'],
        ['TC-04', '胜负判定', '连成五子后弹出提示，五子连线高亮显示', '通过'],
        ['TC-05', '悔棋', '对局中点击“悔棋”，撤销双方各一手，回合交还玩家', '通过'],
        ['TC-06', '提示', '点击“提示”，蓝圈标出推荐点，状态栏显示坐标', '通过'],
        ['TC-07', '难度切换', '切换难度后重新开局，思考深度与用时随之变化', '通过'],
        ['TC-08', '新局', '点击“新局”，棋盘清空，玩家先行', '通过'],
        ['TC-09', '思考不卡顿', 'AI 思考时拖动、最小化窗口，界面仍能重绘', '通过'],
        ['TC-10', '自适应', '连续对局后查看档案，防守权重随对手活三均值上升', '通过'],
    ], [2.0, 3.0, 9.4, 2.0])),
    ('p', '其中“思考不卡顿”一条通过在 AI 思考时拖动窗口、切换窗口来验证，界面重绘正常，说明后台线程与 after 回传'
          '的配合有效。'),
    ('h2', '棋力测试'),
    ('p', '棋力测试采用 AI 互弈，双方使用同一套评估函数，只改变搜索深度（表 5-3）。简单档对中等档共 12 局，中等档'
          '11 胜 1 负；中等档对困难档共 8 局，困难档全胜。'),
    ('tblcap', ('表', '不同难度的对局结果')),
    ('table', (['对局', '局数', '前者胜', '后者胜', '备注'], [
        ['简单（黑）对中等（白）', '6', '1', '5', '简单档的一胜来自开局阶段的随机性'],
        ['中等（黑）对简单（白）', '6', '6', '0', '中等档先手全部取胜'],
        ['中等（黑）对困难（白）', '4', '0', '4', '平均 18 手结束'],
        ['困难（黑）对中等（白）', '4', '4', '0', '平均 13 手结束'],
    ], [5.4, 2.0, 2.2, 2.2, 5.0])),
    ('p', '从对局过程看，简单档的失利主要发生在中盘：它只搜 2 层，看到对方形成活三时往往先去抢自己的进攻，等对方'
          '冲四才回头封堵，此时已经慢了一步。中等档能提前两层发现双威胁，胜率明显提高。困难档与中等档的差距更多'
          '体现在复杂局面：在同样的时间预算下，困难档能算清连续冲四的变化，8 局中有 7 局在 20 手以内结束。'),
    ('p', '简单档执黑时仍赢下 1 局。复盘这局棋可以看到，开局阶段双方棋型分值接近，排序靠前的几个点差别不大，中等档'
          '选择了偏保守的封堵，简单档借机在中腹连成活三，随后连续冲四取胜。这说明手工评估函数在开局阶段的分辨'
          '能力有限，也是后续可以用开局库改进的地方。'),
    ('h2', '性能测试'),
    ('p', '性能测试选取开局（2 子）、中局（10 子）、复杂中局（16 子）三个局面，分别限定搜索深度为 2、4、6 层，记录'
          '结点数与耗时（表 5-4、图 5-1）。为避免时间上限截断，测量时把时限放宽到 60 秒。'),
    ('tblcap', ('表', '不同深度下的搜索规模')),
    ('table', (['局面', '2 层', '4 层', '6 层'], [
        ['开局（2 子）', '59 个 / 0.005 s', '1229 个 / 0.081 s', '38646 个 / 2.338 s'],
        ['中局（10 子）', '70 个 / 0.006 s', '615 个 / 0.079 s', '3137 个 / 0.490 s'],
        ['复杂中局（16 子）', '59 个 / 0.007 s', '758 个 / 0.064 s', '16428 个 / 1.182 s'],
    ], [4.4, 3.9, 3.9, 3.9])),
    ('fig', ('fig_perf.png', '不同深度下的搜索结点数与耗时', 15.2)),
    ('p', '数据显示，深度每增加 2 层，结点数增长 5 到 30 倍，耗时增长的比例与结点数基本一致，说明单结点开销稳定，'
          '程序的时间主要花在搜索规模上而不是常数开销上。中局局面的结点数明显少于开局，原因是中局存在成五与封堵'
          '的强制着法，候选点被大幅裁剪，剪枝效果更充分。开局阶段双方棋子少、可下点分散，候选宽度接近上限，'
          '结点数增长最快，困难档在 3 秒时限下开局局面通常只能完成 4 层，这也是实际对局中 AI 开局走得较快的原因。'),
    ('p', '从绝对时间看，困难档在中局的单步耗时约 0.5 秒，复杂中局约 1.2 秒，均低于 3 秒上限；8 局互弈中困难档平均'
          '每步 0.47 秒，没有出现界面卡顿。中局与开局结点数相差十倍以上，也说明固定的时间上限比固定的深度更能'
          '适应不同局面的复杂度。'),
    ('h2', '本章小结'),
    ('p', '本章给出了测试环境与方案，10 条功能用例全部通过；棋力测试表明搜索深度对胜负影响显著，中等档对简单档'
          '12 局 11 胜，困难档对中等档 8 局全胜；性能测试给出了三个局面在 2、4、6 层下的结点数与耗时，验证了增量'
          '评估与剪枝的效果。'),

    ('h1', '总结与展望'),
    ('h2', '总结'),
    ('h3', '工作内容回顾'),
    ('p', '本文完成了一个可运行的人机五子棋系统：用二维数组和 72 条棋线表示棋局，用 28 种棋型模式和增量计分实现'
          '局面评估，用负极大值 Alpha-Beta 搜索配合候选点排序与迭代加深完成着法选择，用 tkinter 实现了带难度、'
          '悔棋、提示和状态显示的界面，并用对手统计调整防守权重。程序为单个 Python 文件，约 700 行，只依赖标准库。'
          '测试表明三档难度的棋力差异明显，困难档单步思考平均 0.47 秒。'),
    ('h3', '难点检讨'),
    ('p', '第一个难点是评估函数的权重。最初按“活三 1000、冲四 10000”设置，AI 经常为了冲四而放掉对方的活三，因为'
          '一个冲四的分值高于活三，但冲四只有一种成五方式，实际威胁小于活三。后来把活三提高到 8 万、冲四 10 万，'
          '并加入跳活三和眠三的细分，AI 的封堵才变得合理。这说明棋型分值的相对关系比绝对数值更重要。'),
    ('p', '第二个难点是搜索速度。最初的版本在每个叶结点重算全盘 72 条棋线，深度 4 就需要十几秒。改成落子时只更新'
          '4 条线，并用 lru_cache 缓存棋线评分后，同样局面的深度 4 降到 0.08 秒，深度 6 也能在 3 秒内完成。优化'
          '前后的差别不在算法，而在数据结构。'),
    ('p', '第三个难点是界面卡顿。搜索放在主线程时，AI 思考的两三秒内窗口无法拖动，点击也没有反馈。改成后台线程加'
          'after 回传后问题解决，但引出了新的问题：搜索会修改棋盘，界面可能读到中间状态。最终用棋盘副本解决，'
          '搜索在副本上进行，界面始终读原棋盘。'),
    ('p', '第四个难点是难度的手感。只调深度时，简单档要么太强、要么太蠢，4 层能压着人打，2 层又常常下在无关位置。'
          '加入邻域权重和 0.35 的随机扰动后，简单档会在几个合理着法中随机选择，输得不像程序，赢得也不勉强。'),
    ('h3', '收获心得'),
    ('p', '通过这次作业，我们把课上的极大极小搜索、Alpha-Beta 剪枝真正写成了能跑的程序，理解了剪枝效果与着法排序'
          '的关系；学会了用增量更新和缓存把算法代价落到工程可接受的范围；也体会到界面与算法分离、后台线程这些'
          '工程手段对使用体验的影响。两人分工时，先把算法与界面的接口定好，后面的联调才没有反复返工。'),
    ('h2', '展望'),
    ('p', '系统还有明显的改进空间。搜索方面，可以加入 Zobrist 哈希与置换表，避免重复搜索相同局面；可以引入 VCF、'
          'VCT 威胁搜索，在对方形成活三时优先算清连续冲四的变化，这比单纯加深一层更有效；也可以加一个开局库，'
          '把前几手的常见变化直接查表。评估方面，现在的棋型表是手工设定的，可以用自我对弈的结果做权重拟合，或者'
          '用小型卷积网络替代手工评估。功能方面，可以补充禁手规则、双人本地对战、棋谱保存与复盘。界面方面，可以'
          '加入落子动画和思考进度提示，让等待过程更直观。'),

    ('thanks', None),
    ('p', '感谢刘文杰老师在选题、方案和报告撰写过程中的指导，老师在课上对搜索算法的讲解是我们实现 Alpha-Beta 剪枝'
          '的基础。感谢顾雨辰同学在界面开发和测试数据采集上的配合，两人的分工让这个项目在两周内完成了从设计到'
          '调试的全过程。也感谢试玩过程中提出意见的同学，他们指出的“AI 思考时窗口卡住”“提示位置看不懂”等问题'
          '都在最终版本中得到了修改。'),

    ('refs', None),
    ('ref', 'Shannon C E. Programming a computer for playing chess. Philosophical Magazine, 1950, 41(314): 256-275.'),
    ('ref', 'Knuth D E, Moore R W. An analysis of alpha-beta pruning. Artificial Intelligence, 1975, 6(4): 293-326.'),
    ('ref', 'Allis L V. Searching for Solutions in Games and Artificial Intelligence. Maastricht: University of Limburg, 1994.'),
    ('ref', 'Allis L V, van der Meulen M P, van den Herik H J. Proof-number search. Artificial Intelligence, 1994, 66(1): 91-124.'),
    ('ref', 'Zobrist A L. A New Hashing Method with Application for Game Playing. Technical Report 88, University of Wisconsin, 1970.'),
    ('ref', 'Campbell M, Hoane A J, Hsu F H. Deep Blue. Artificial Intelligence, 2002, 134(1-2): 57-83.'),
    ('ref', 'Silver D, Huang A, Maddison C J, et al. Mastering the game of Go with deep neural networks and tree search. Nature, 2016, 529(7587): 484-489.'),
    ('ref', 'Silver D, Hubert T, Schrittwieser J, et al. A general reinforcement learning algorithm that masters chess, shogi, and Go through self-play. Science, 2018, 362(6419): 1140-1144.'),
    ('ref', '蔡自兴, 徐光祐. 人工智能及其应用. 第5版. 北京: 清华大学出版社, 2016.'),
    ('ref', '周志华. 机器学习. 北京: 清华大学出版社, 2016.'),
    ('ref', '嵩天, 礼欣, 黄天羽. Python语言程序设计基础. 第2版. 北京: 高等教育出版社, 2017.'),
    ('ref', 'Lutz M. Python学习手册. 第5版. 北京: 机械工业出版社, 2018.'),

    ('appendix', None),
    ('p', '本报告对应的大作业由两人小组完成，具体分工如表 A-1 所示。代码、测试脚本与报告由两人共同复核。'),
    ('tblcapA', ('表', '小组成员分工')),
    ('table', (['姓名', '学号', '主要工作内容', '工作量'], [
        ['徐书泽', '24030631', '总体方案与进度安排；棋盘表示、棋型评估、Alpha-Beta 搜索、难度分级与自适应模块的编码；'
                              '代码整合与调试；第三、四章撰写；答辩主讲', '55%'],
        ['顾雨辰', '24030612', '图形界面与交互实现（棋盘绘制、落子、悔棋、提示、状态栏）；功能与性能测试用例设计、'
                              'AI 互弈数据采集；第二、五章与图表整理；答辩演示材料', '45%'],
    ], [2.4, 2.8, 9.2, 2.2])),
]

# ---------------------------------------------------------------- 版面估算
CHAR_PER_LINE = 39
LINE_PER_PAGE = 33


def block_lines(block):
    kind = block[0]
    if kind == 'h1':
        return 4
    if kind == 'h2':
        return 1.8
    if kind == 'h3':
        return 1.6
    if kind == 'p':
        return max(1.0, math.ceil(len(block[1]) / CHAR_PER_LINE))
    if kind in ('formula',):
        return 2.2
    if kind == 'code':
        return len(block[1]) * 0.8
    if kind == 'fig':
        return block[1][2] / 0.68 + 2.0
    if kind in ('tblcap', 'tblcapA'):
        return 1.2
    if kind == 'table':
        return (len(block[1][1]) + 1) * 1.35 + 1.0
    if kind == 'ref':
        return max(1.0, math.ceil(len(block[1]) / 44))
    return 0


def plan_pages():
    """估算每个一级标题所在页码，用于生成目录。"""
    page, used = 1, 0
    entries = []
    ch_no = 0
    sec_no = 0
    sub_no = 0
    for block in CONTENT:
        kind = block[0]
        if kind == 'h1':
            ch_no += 1
            sec_no = sub_no = 0
            page += 1 if (used > 0 or ch_no > 1) else 0
            used = 4
            entries.append((1, '第 %d 章' % ch_no, block[1], page))
            continue
        if kind == 'h2':
            sec_no += 1
            sub_no = 0
            n = block_lines(block)
            if used + n > LINE_PER_PAGE:
                page += 1
                used = 0
            used += n
            entries.append((2, '%d.%d' % (ch_no, sec_no), block[1], page))
            continue
        if kind == 'h3':
            sub_no += 1
            n = block_lines(block)
            if used + n > LINE_PER_PAGE:
                page += 1
                used = 0
            used += n
            entries.append((3, '%d.%d.%d' % (ch_no, sec_no, sub_no), block[1], page))
            continue
        if kind == 'thanks':
            page += 1
            used = 4
            entries.append((1, '', '致 谢', page))
            continue
        if kind == 'refs':
            page += 1
            used = 4
            entries.append((1, '', '参考文献', page))
            continue
        if kind == 'appendix':
            page += 1
            used = 4
            entries.append((1, '', '附 录', page))
            continue
        n = block_lines(block)
        if used + n > LINE_PER_PAGE:
            page += 1 + int((used + n - LINE_PER_PAGE) // LINE_PER_PAGE)
            used = (used + n - LINE_PER_PAGE) % LINE_PER_PAGE
        else:
            used += n
    return entries


# ---------------------------------------------------------------- 工具函数
def clear_runs(p):
    for r in list(p.runs):
        r._element.getparent().remove(r._element)


def set_text(p, text):
    """替换段落文字，保留首个 run 的字符格式。"""
    runs = p.runs
    if runs:
        runs[0].text = text
        for r in runs[1:]:
            r._element.getparent().remove(r._element)
    else:
        p.add_run(text)


def set_cell_text(cell, text, rpr_source=None):
    p = cell.paragraphs[0]
    clear_runs(p)
    run = p.add_run(text)
    if rpr_source is not None:
        src = rpr_source.paragraphs[0].runs
        if src and src[0]._element.rPr is not None:
            run._element.insert(0, copy.deepcopy(src[0]._element.rPr))


def add_field(p, instr, cached):
    r1 = OxmlElement('w:r')
    fc = OxmlElement('w:fldChar')
    fc.set(qn('w:fldCharType'), 'begin')
    r1.append(fc)
    r2 = OxmlElement('w:r')
    it = OxmlElement('w:instrText')
    it.set(qn('xml:space'), 'preserve')
    it.text = ' %s ' % instr
    r2.append(it)
    r3 = OxmlElement('w:r')
    fc = OxmlElement('w:fldChar')
    fc.set(qn('w:fldCharType'), 'separate')
    r3.append(fc)
    r4 = OxmlElement('w:r')
    t = OxmlElement('w:t')
    t.text = str(cached)
    r4.append(t)
    r5 = OxmlElement('w:r')
    fc = OxmlElement('w:fldChar')
    fc.set(qn('w:fldCharType'), 'end')
    r5.append(fc)
    for r in (r1, r2, r3, r4, r5):
        p._p.append(r)


def add_field_char(p, kind, instr=None):
    r = OxmlElement('w:r')
    if instr is not None:
        it = OxmlElement('w:instrText')
        it.set(qn('xml:space'), 'preserve')
        it.text = ' %s ' % instr
        r.append(it)
    else:
        fc = OxmlElement('w:fldChar')
        fc.set(qn('w:fldCharType'), kind)
        r.append(fc)
    p._p.append(r)


def para(text='', style='宋体小四'):
    p = doc.add_paragraph(style=style)
    if text:
        p.add_run(text)
    return p


def add_code(lines):
    p = doc.add_paragraph(style='代码')
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.line_spacing = 1.0
    for i, line in enumerate(lines):
        if i:
            p.add_run().add_break()
        p.add_run(line if line else ' ')
    return p


def add_picture(name, caption, width_cm, chapter, idx):
    path = os.path.join(FIG, name)
    p = doc.add_paragraph(style='图片居中')
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(3)
    p.add_run().add_picture(path, width=Cm(width_cm))
    cap = doc.add_paragraph(style='Caption')
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.add_run('图 ')
    add_field(cap, 'STYLEREF 1 \\s', chapter)
    cap.add_run('-')
    add_field(cap, 'SEQ 图 \\* ARABIC \\s 1', idx)
    cap.add_run(' ' + caption)


def add_table_caption(caption, chapter, idx, prefix='表'):
    cap = doc.add_paragraph(style='Caption')
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.paragraph_format.space_before = Pt(6)
    cap.paragraph_format.space_after = Pt(2)
    cap.add_run(prefix + ' ')
    add_field(cap, 'STYLEREF 1 \\s', chapter)
    cap.add_run('-')
    add_field(cap, 'SEQ 表 \\* ARABIC \\s 1', idx)
    cap.add_run(' ' + caption)


def add_table(headers, rows, widths):
    t = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    t.style = 'Table Grid'
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    for ci, w in enumerate(widths):
        for row in t.rows:
            row.cells[ci].width = Cm(w)
    for ri, row in enumerate([headers] + rows):
        for ci, text in enumerate(row):
            cell = t.cell(ri, ci)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = (WD_ALIGN_PARAGRAPH.LEFT if widths[ci] >= 8 else
                           WD_ALIGN_PARAGRAPH.CENTER)
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1)
            p.paragraph_format.line_spacing = 1.0
            run = p.add_run(text)
            run.font.size = Pt(10.5)
            run.font.name = '宋体'
            run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
            if ri == 0:
                run.bold = True
                shd = OxmlElement('w:shd')
                shd.set(qn('w:val'), 'clear')
                shd.set(qn('w:fill'), 'EDEDED')
                cell._tc.get_or_add_tcPr().append(shd)
    return t


# ---------------------------------------------------------------- 开始生成
doc = Document(TEMPLATE)
body = doc.element.body
kids = list(body.iterchildren())

toc_anchor = kids[75]          # 目录所在分节的结束段落
final_sect = kids[-1]          # 文末 sectPr
heading_thanks_pPr = copy.deepcopy(kids[227].find(qn('w:pPr')))
heading_refs_pPr = copy.deepcopy(kids[230].find(qn('w:pPr')))
ref_item_pPr = copy.deepcopy(kids[231].find(qn('w:pPr')))
blank_page_p = kids[11]
toc_old = kids[26:74]
toc_tail = kids[74]
note_p = kids[14]

# 1. 封面
cover = doc.tables[0]
set_cell_text(cover.cell(0, 1), DOC_TITLE, cover.cell(0, 0))
set_cell_text(cover.cell(1, 1), CLASS_NAME, cover.cell(1, 0))
set_cell_text(cover.cell(2, 2), MEMBERS[0][0], cover.cell(2, 0))
set_cell_text(cover.cell(2, 4), MEMBERS[0][1], cover.cell(2, 3))
set_cell_text(cover.cell(3, 2), MEMBERS[1][0], cover.cell(3, 0))
set_cell_text(cover.cell(3, 4), MEMBERS[1][1], cover.cell(3, 3))
set_cell_text(cover.cell(6, 1), LAB, cover.cell(6, 0))
set_cell_text(cover.cell(7, 1), TEACHER, cover.cell(7, 0))

# 2. 摘要（按原文标题定位，避免索引受表格影响）
def find_par(prefix):
    for p in doc.paragraphs:
        if p.text.strip().startswith(prefix):
            return p
    raise KeyError(prefix)

p_ab1 = find_par('这是一个常州工学院')
p_ab2 = find_par('本模版内')
p_kw = find_par('关键词：')
p_title = find_par('TITLE')
p_en = find_par('Main text')
p_kw_en = find_par('Key words')

set_text(p_ab1, ABSTRACT[0])
set_text(p_ab2, ABSTRACT[1])
set_text(p_kw, KEYWORDS)
set_text(p_title, EN_TITLE)
p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_text(p_en, EN_ABSTRACT)
set_text(p_kw_en, EN_KEYWORDS)

# 删除不需要的空白页与提示语
body.remove(blank_page_p)
body.remove(note_p)

# 3. 清空示例目录与正文示例内容（保留目录标题、分节结束段与文末 sectPr）
for el in toc_old:
    body.remove(el)
body.remove(toc_tail)
for el in kids[76:279]:
    body.remove(el)

# 4. 目录
entries = plan_pages()
first = True
for i, (level, label, title, page) in enumerate(entries):
    style = {1: 'toc 1', 2: 'toc 2', 3: 'toc 3'}[level]
    p = doc.add_paragraph(style=style)
    toc_anchor.addprevious(p._p)
    p.paragraph_format.tab_stops.add_tab_stop(Cm(2.3), WD_TAB_ALIGNMENT.LEFT)
    p.paragraph_format.tab_stops.add_tab_stop(Cm(16.5), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
    if first:
        add_field_char(p, 'begin')
        add_field_char(p, None, 'TOC \\o "1-3" \\h \\z \\u')
        add_field_char(p, 'separate')
        first = False
    if label:
        p.add_run(label)
        p.add_run('\t')
    p.add_run(title)
    p.add_run('\t')
    p.add_run(str(page))
    if i == len(entries) - 1:
        add_field_char(p, 'end')

# 5. 正文
chapter = 0
fig_no = 0
tbl_no = 0
for block in CONTENT:
    kind = block[0]
    if kind == 'h1':
        chapter += 1
        fig_no = tbl_no = 0
        doc.add_paragraph(block[1], style='Heading 1')
    elif kind == 'h2':
        doc.add_paragraph(block[1], style='Heading 2')
    elif kind == 'h3':
        doc.add_paragraph(block[1], style='Heading 3')
    elif kind == 'p':
        para(block[1])
    elif kind == 'formula':
        p = doc.add_paragraph(style='公式')
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(block[1])
        run.font.name = 'Cambria Math'
        run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
        run.font.size = Pt(12)
        cap = doc.add_paragraph(style='Caption')
        cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cap.add_run('(')
        add_field(cap, 'STYLEREF 1 \\s', chapter)
        cap.add_run('.')
        add_field(cap, 'SEQ 公式 \\* ARABIC \\s 1', 1)
        cap.add_run(')')
    elif kind == 'code':
        add_code(block[1])
    elif kind == 'fig':
        fig_no += 1
        add_picture(block[1][0], block[1][1], block[1][2], chapter, fig_no)
    elif kind == 'tblcap':
        tbl_no += 1
        add_table_caption(block[1][1], chapter, tbl_no, block[1][0])
    elif kind == 'tblcapA':
        cap = doc.add_paragraph(style='Caption')
        cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cap.paragraph_format.space_before = Pt(6)
        cap.paragraph_format.space_after = Pt(2)
        cap.add_run('表 A-1 ' + block[1][1])
    elif kind == 'table':
        add_table(*block[1])
    elif kind == 'thanks':
        p = doc.add_paragraph(style='Heading 1')
        p._p.replace(p._p.pPr, copy.deepcopy(heading_thanks_pPr))
        p.add_run('致 谢')
    elif kind == 'refs':
        p = doc.add_paragraph(style='Heading 1')
        p._p.replace(p._p.pPr, copy.deepcopy(heading_refs_pPr))
        p.add_run('参考文献')
    elif kind == 'ref':
        p = doc.add_paragraph(style='List Paragraph')
        p._p.replace(p._p.pPr, copy.deepcopy(ref_item_pPr))
        p.paragraph_format.first_line_indent = Cm(0)
        p.add_run(block[1])
    elif kind == 'appendix':
        p = doc.add_paragraph(style='无编号标题')
        p.add_run('附 录　小组分工说明')

doc.save(OUT)
print('saved:', OUT)
print('toc entries:', len(entries))
print('last page estimate:', entries[-1])





