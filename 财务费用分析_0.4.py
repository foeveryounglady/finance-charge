"""

【程序是干啥的】
这是一个财务费用分析工具，带图形界面。流程是：
  1. 选择预算文件夹（记住一次）→ 上传年度费用明细 Excel（记住路径）
  2. 点【预览】自动清洗：SAP项号有值的行过滤掉 → 只保留部门索引中勾选的部门
     → 关键列去首尾空格 → 金额转数字 → 记账月份统一格式
  3. 只检查不分类：匹配不到科目的费用列出在预览下方的【问题窗口】，
     双击问题可弹窗查看未匹配费用（只读，回去维护科目索引或改源表后重新预览）；
     未匹配的行也照常计入预览统计
  4. 预览月度汇总（每月总金额/笔数 → 每月每部门金额/笔数）
  5. 点【生成】时才正式分类并一键生成各部门的费用执行表

【代码结构总览】
整个程序分 5 大块（类），各司其职：
  1. DataCleaner     - 数据清洗部：负责读 Excel、洗数据
  2. IndexManager    - 索引管理部：管科目索引和部门索引的读写
  3. Analyzer        - 分析部：负责分类、建账本
  4. ReportGenerator - 报告生成部：负责生成各部门 Excel 报表
  5. MainWindow      - 界面部：负责搭界面、响应用户操作

【目录结构】
  config/科目索引.xlsx     费用名称→科目 映射（手动维护+程序追加）
  config/部门索引.xlsx     承担组织→部门 映射（手动维护+程序追加）
  config/上次文件.txt      记住上次选择的文件路径
  config/计算部门.txt      记住上次勾选的部门
  config/运行日志.txt      运行日志（启动自检 + 索引体检记录），出问题好排查
  output/                 生成的部门报表

【版本与更新说明】
当前版本：0.4（2026-12-21 打包）
历史版本更新说明见「版本更新说明/」目录（0.1~0.4.txt）。

0.4 相对 0.3 的更新（共 4 项）：
1. 国内汇总表补"索引里有、预算并集没有"的科目行（2026-12-21，本版主要修复）
   - 问题：在科目索引里新增了费用分类（挂在已有一级/二级科目下），单部门三张
     表显示正常，但国内汇总表的当月版/累计版整行不显示、合计数又对。原因是
     汇总表行结构只取各部门预算文件行并集，原来只在"整个一级科目块在预算里
     都不存在"时才补索引科目行，挂在已有一级/二级下的新科目补不到；小计/
     合计/总计的金额按账本组和、块和算，所以钱一直含在合计里。
   - 改法：科目索引里有完整层级、该窗口（当月/累计各看各的）账本有金额、
     但行并集里没有对应行的科目一律补行（预算列留空、实际列按账本精确取）：
       · 已有 一级+二级 组 → 插到该组末尾，当普通明细行；
       · 已有 一级、新二级组 → 插到该一级块末尾；同组多个科目补"小计"行；
       · 整块新一级科目 → 追加在数据区最后、总计之前；多个科目时补
         "一级+合计"行作块首行（顺带修了多行只有第一行计入总计、少钱的问题）；
       · 三级==二级 的索引科目由该二级的"小计"行代表，不另补行、不重复显示。
   - 实测：真实 2611 数据（19 部门）改前/改后逐格 0 差异（当月 104 行、
     累计 105 行，总计 927.7461 / 7264.6375 万 = 账本）；造的多一级科目测试
     数据新增行全部正确出现，合计=账本。

2. 问题窗口按类型合并成一条，双击看明细（2026-11-09；编号待确认 11-10 也合并）
   - 每种问题各合并成一条（关键列异常 / 编号待确认 / 未找到预算文件 / 预算
     文件找不到预算表 / 预算表内容为空 / 预算文件里有索引里没有 / 编号与预算
     科目不一致），红色（要处理）在上、橙色（只提醒）在下；双击弹只读详情表；
     "编号待确认"双击仍是"查看未匹配费用"只读弹窗，看全部未匹配明细。

3. 弹窗字号与尺寸统一调整（2026-11-09 / 11-10）
   - 弹窗字号统一 10pt（与科目索引树一致）；未匹配弹窗由 0.3 的 12pt 改 10pt。
   - 弹窗按内容自适应，超过屏幕可用区域 90% 时封顶并出现滚动条；表单类弹窗
     同样限 90%。
   - 未匹配弹窗：四周 24px 边距、上下两栏表格间隔 4 行、上下两表按 3:7 兜底
     （上表至少占表格区 3 成、下表最多 7 成，数据少时按内容高度不强压）。

4. 没有预算时预算列不再显示"-"（2026-11-09）
   - 预算文件整表空白或整表 0 一律按"没有预算"处理；Sheet1 预算列、本年累计
     预算、费用占收入比、完成率等写 0 但用隐藏格式，肉眼空白；实际照常算。

回归测试：改造版 30 项（原 26 + 本版新增 4：汇总表补索引科目行）+ 完整回归
test_generate.py 13 项，全部通过。
"""

# ═══════════════════════════════════════════════════════════════
#  导入模块（工具箱）
# ═══════════════════════════════════════════════════════════════

import os
import re
import sys
from datetime import datetime, date
from collections import Counter, defaultdict
from concurrent.futures import ThreadPoolExecutor

import pandas as pd
from python_calamine import CalamineWorkbook
import xlsxwriter

from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QLabel, QTableWidget, QTableWidgetItem, QComboBox,
    QFileDialog, QMessageBox, QProgressBar, QSplitter, QHeaderView,
    QGroupBox, QAbstractItemView, QFrame, QTreeWidget, QTreeWidgetItem,
    QListWidget, QListWidgetItem,
)
from PySide6.QtCore import Qt, QTimer
from PySide6.QtGui import QFont, QColor


class PopupComboBox(QComboBox):
    """下拉框：保证选项列表不被主窗口盖住

    根因：给 QComboBox 设置任何样式表（包括全局 QSS）后，Qt 会放弃
    Windows 原生下拉渲染，改用自绘 popup —— 该 popup 在 Windows 上
    有 Z 序 bug，会显示在主窗口后面（raise_ 也压不过）。
    所以这里**不设置任何样式表**，让 QComboBox 完全走原生渲染；
    弹出后仍延迟一帧 raise 一次作为兜底（原生 popup 下无害）。
    """
    def showPopup(self):
        super().showPopup()
        QTimer.singleShot(0, self._raise_popup)

    def _raise_popup(self):
        try:
            win = self.view().window()
            win.raise_()
            win.activateWindow()
        except Exception:
            pass


# ═══════════════════════════════════════════════════════════════
#  路径与配置
# ═══════════════════════════════════════════════════════════════

if getattr(sys, 'frozen', False):
    # PyInstaller 打包后：__file__ 指向 _internal 目录，config 等要用
    # exe 所在目录（用户拷走整个文件夹时所有数据文件跟着 exe 走）
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_DIR = os.path.join(BASE_DIR, "config")
DATA_DIR = os.path.join(BASE_DIR, "data")
OUTPUT_DIR = os.path.join(BASE_DIR, "output")

SUBJECT_INDEX_FILE = os.path.join(CONFIG_DIR, "科目索引.xlsx")
DEPT_INDEX_FILE = os.path.join(CONFIG_DIR, "部门索引.xlsx")
LAST_FILE = os.path.join(CONFIG_DIR, "上次文件.txt")
# 运行日志：启动自检 + 索引体检结果。原来叫"启动日志.txt"，2026-10-14 起
# 索引体检不再进界面提醒，一并写到这里，随名改叫"运行日志.txt"
LOG_FILE = os.path.join(CONFIG_DIR, "运行日志.txt")

# 格式模板（共用6部模板的格式）+ 各部门预算文件目录
BUDGET_DIR = os.path.join(BASE_DIR, "预算文件")

# 不参与计算的承担组织关键词
SKIP_ORG_KEYWORDS = ['不分摊', '保证金', '押金', '借款', '还款', '资本金']

# ── 预算表科目区的边界（2026-10-13 用户拍板）──────────────────────
# 预算模板的科目区一定以"总计"行收尾，它下面只剩 销售收入/费用占收入比/
# 注：…/前提条件说明：/1、2、3 说明文字。以前从第 7 行一直读到使用区域
# 末尾、不设分界，表尾写的说明文字和手工加的零散行会被当科目读进来
# （"1、人员招聘到位"这类文字进了 Sheet1 和国内汇总表）。现在读到"总计"
# 行即视为科目区结束：它下面只认 销售收入/费用占收入比 两行本身（数值要
# 照搬），其余一律不读。实测 26 个预算文件全都有"总计"行，改后只有
# 20-毛织技术中心、32-毛织研发中心两处脏尾部消失，其余文件不受影响。
BUDGET_TAIL_WORDS = ('总计', '销售收入', '费用占收入比')


def is_budget_tail(l1, l3=''):
    """是不是模板尾部行（总计/销售收入/费用占收入比）"""
    return str(l1).strip() in BUDGET_TAIL_WORDS \
        or str(l3).strip() in BUDGET_TAIL_WORDS


# ── 预算文件里整项忽略的科目（2026-11-06 用户拍板）──────────────
# 人效费不进报表：不生成科目行，金额从"总计"里减掉，费用占收入比按
# 减后的总计重算；国内汇总表的行并集里也剔除（它的总计是逐行累加的，
# 少一行就自动少掉这部分）。
# 实测：一部 16 万/月（全年 192 万）、六部 21.67 万/月（全年 260.04 万），
# 明细 45,336 行里没有这个科目，科目索引里也没有。
IGNORED_BUDGET_SUBJECTS = ('人效费',)


def is_ignored_budget_row(l1, l2, l3):
    """预算文件里要整项忽略的科目行（人效费）：一级/二级/三级任一列命中即算"""
    for v in (l3, l2, l1):
        if str(v or '').strip() in IGNORED_BUDGET_SUBJECTS:
            return True
    return False


def is_note_text(text):
    """说明性文字而不是科目名：注：… / 前提条件说明： / 1、… / 1. … / （1）…"""
    t = str(text or '').strip()
    if not t:
        return False
    if t.startswith('注') or t.startswith('前提条件'):
        return True
    return bool(re.match(r'^[（(]?\d+\s*[、.．)）]', t))


def summary_norm_key(l1, l2, l3):
    """国内汇总表行并集去重键归一化：各部门预算文件对同一科目的三级名写法
    可能不同（"租赁费|租赁费" vs "租赁费|空"、平铺行"低值易耗品|空|低值易耗品"），
    归一为同一键避免并集重复行；本身行/合计行 C 名统一归一为空。
    B 空 → 平铺行（C 填名与否都算同一行）；B==A 且 C 空/==A → 平铺行；
    小计行保留 '小计'；C 有值且 != B → 明细行；其余（本身行/合计行）C 归一空"""
    if not l2:
        return (l1, '', '')              # 平铺行（B 空，C 填名与否同键）
    if l2 == l1 and (not l3 or l3 == l1):
        return (l1, '', '')              # 平铺行（B/C 填一级名）
    if l3 == '小计':
        return (l1, l2, '小计')
    if l3 and l3 != l2:
        return (l1, l2, l3)              # 明细行
    return (l1, l2, '')                  # 本身行/合计行（C 填名与否同键）


def unmatched_key(expense, budget_subj='', budget_code=''):
    """未匹配项归堆键（2026-09-10 用户定：**预算编码优先**）

    有预算编码 → 同一编号一律算一类（这些行本来就是按编号找科目，只是编号不在
    索引里）；没编号 → 按 预算科目 + 费用名称 分堆（费用名为空的也能各归各的科目）。"""
    if budget_code:
        return ('编号', budget_code)
    return ('科目', budget_subj, expense)


def unmatched_label(info):
    """未匹配项界面显示名：**费用名称和预算科目都明写**（空的那项写"（空）"），
    有预算编码再附上——同一堆里这两项可能各不一样（尤其按编号归堆时），
    写清楚才能看出这条为什么没匹配上、归属会连带影响哪些行"""
    def _v(x):
        return str(x).strip() if x else '（空）'

    parts = [f'费用名称：{_v(info.get("expense"))}',
             f'预算科目：{_v(info.get("budget_subj"))}']
    code = str(info.get('budget_code') or '').strip()
    if code:
        parts.append(f'预算编码：{code}')
    return '   '.join(parts)


def src_rows_label(rows, max_show=10):
    """未匹配费用的源数据位置短标签（**试做**，用户看过效果再定）

    rows: [(源表Excel行号, 月份, 组织, 金额元, 预算科目, 预算编码), ...]
    → '源表行号：12、45、78'；多于 max_show 个只列前几个，后面接 …（共 N 行）"""
    nos = sorted({r[0] for r in rows})
    if not nos:
        return ''
    head = '、'.join(str(n) for n in nos[:max_show])
    tail = f'…（共 {len(nos)} 行）' if len(nos) > max_show else ''
    return f'源表行号：{head}{tail}'


def src_rows_tooltip(rows, max_show=200):
    """鼠标悬停看逐行明细：
    行号 / 月份 / 组织 / 金额（元）/ 费用名称 预算科目 预算编码"""
    out = []
    for r in sorted(rows)[:max_show]:
        no, m, org, amt = r[:4]
        subj = ' '.join(x for x in r[4:7] if x)
        out.append(f'第{no}行\t{m}\t{org}\t{amt:,.2f}元' + (f'\t{subj}' if subj else ''))
    if len(rows) > max_show:
        out.append(f'…（共 {len(rows)} 行，只列前 {max_show} 行）')
    return '\n'.join(out)


def set_dialog_font(dlg, pt=10):
    """弹窗统一字号：与【科目索引】树的 10pt 一样大（2026-11-10 用户要求）

    主程序全局 QSS 把 QLabel/QTableWidget/QHeaderView/QPushButton 的
    font-size 写死成 11px，会盖过 QWidget.setFont；所以弹窗自己再挂一份
    只改字号的样式表（只覆盖字号，颜色/边框等仍沿用全局样式）。
    """
    f = dlg.font()
    f.setPointSize(pt)
    dlg.setFont(f)
    dlg.setStyleSheet(
        f"QLabel, QTableWidget, QPushButton {{ font-size: {pt}pt; }}"
        f"QHeaderView::section {{ font-size: {pt}pt; }}"
    )


def cap_dialog_to_screen(dlg, max_ratio=0.9):
    """表单类弹窗：按内容 adjustSize 后，限制不超过屏幕可用区域的 90%"""
    dlg.ensurePolished()   # 先把弹窗样式表/字号落到子控件，再按内容量尺寸
    dlg.adjustSize()
    scr = QApplication.primaryScreen().availableGeometry()
    dlg.resize(min(dlg.width(), int(scr.width() * max_ratio)),
               min(dlg.height(), int(scr.height() * max_ratio)))


def _table_content_size(tbl):
    """表格刚好放下内容所需的 (宽, 高)：列宽 + 表头 + 各行行高

    测量时临时把所有列改成 ResizeToContents（含最后一列 Stretch 的表格），
    量完恢复原模式，这样宽度反映真实文字宽度，不被拉伸列摊薄。"""
    tbl.ensurePolished()
    header = tbl.horizontalHeader()
    header.ensurePolished()
    modes = [header.sectionResizeMode(c) for c in range(tbl.columnCount())]
    for c in range(tbl.columnCount()):
        header.setSectionResizeMode(c, QHeaderView.ResizeToContents)
    tbl.resizeColumnsToContents()
    width = sum(tbl.columnWidth(c) for c in range(tbl.columnCount()))
    width += 2 * tbl.frameWidth()
    height = max(header.sizeHint().height(), header.height())
    height += sum(tbl.rowHeight(r) for r in range(tbl.rowCount()))
    height += 2 * tbl.frameWidth()
    for c, mode in enumerate(modes):
        header.setSectionResizeMode(c, mode)
    return width, height


def _label_natural_width(lab):
    """说明文字不折行时的自然宽度（按最长的一行算）"""
    lab.ensurePolished()
    fm = lab.fontMetrics()
    lines = (lab.text() or '').split('\n')
    return max([fm.horizontalAdvance(x) for x in lines] or [0]) + 12


def _scale_table_heights(heights, min_shares=None):
    """多张表分高度时给前几张定最低占比（2026-11-10 用户要求：
    未匹配弹窗"上面不要缩太小、下面要有最大值，大概 3:7 或 4:6"）。

    表格区总高不变：某张表内容太矮、不到 min_shares[i] 的占比，
    就把它补上来，差额从高于自身占比的其他表按余量比例扣（扣完出现滚动条）。
    """
    if not min_shares or len(heights) < 2:
        return [int(h) for h in heights]
    total = sum(heights)
    if total <= 0:
        return [int(h) for h in heights]
    mins = [s * total for s in min_shares]
    hs = [float(h) for h in heights]
    for _ in range(3):
        deficit = 0.0
        for i in range(len(hs)):
            if hs[i] < mins[i]:
                deficit += mins[i] - hs[i]
                hs[i] = mins[i]
        if deficit <= 1e-6:
            break
        spare = [max(0.0, hs[i] - mins[i]) for i in range(len(hs))]
        spare_total = sum(spare)
        if spare_total <= 1e-6:
            break
        for i in range(len(hs)):
            hs[i] -= deficit * spare[i] / spare_total
    return [int(h) for h in hs]


def fit_dialog_to_content(dlg, tables=(), labels=(), max_ratio=0.9,
                          min_shares=None):
    """把弹窗缩到刚好放下内容，只留布局自带的一点余量
    （2026-11-09 用户要求：所有弹窗调小，最多预留一小部分）

    tables: 需要按内容计算宽高的 QTableWidget（列宽先按内容调整）
    labels: 自动换行的说明 QLabel（按最终宽度折行算高度）
    min_shares: 多张表时每张表的最低高度占比（表格区总高不变），
                如上下两栏 (0.3, 0.0) = 上面至少占 3 成、下面最多 7 成
    必须在控件加完、表格填完、字号/行高定好之后调用。
    """
    dlg.ensurePolished()
    lay = dlg.layout()
    if lay is None:
        cap_dialog_to_screen(dlg, max_ratio)
        return
    scr = QApplication.primaryScreen().availableGeometry()
    max_w = int(scr.width() * max_ratio)
    max_h = int(scr.height() * max_ratio)
    m = lay.contentsMargins()

    sizes = {id(t): _table_content_size(t) for t in tables}
    table_w = max([w for w, _ in sizes.values()] or [0])
    # 说明文字也参与定宽，但最多按 560px 算——长提示适当折行，避免弹窗变成细高条
    label_w = max([_label_natural_width(x) for x in labels] or [0])
    inner_w = max(table_w, min(label_w, 560), 360)
    # 内容比屏幕高 → 会出现竖向滚动条，宽度给它留出来，免得再挤出一条横向滚动条
    if sum(h for _, h in sizes.values()) > max_h and tables:
        inner_w += max(t.verticalScrollBar().sizeHint().width() for t in tables)
    inner_w = min(inner_w, max_w - m.left() - m.right())
    # 表格比可用宽度还宽 → 会出现横向滚动条，高度给它留出来，免得最后一行被截
    for t in tables:
        w, h = sizes[id(t)]
        if w > inner_w:
            sizes[id(t)] = (w, h + t.horizontalScrollBar().sizeHint().height())

    def _height_of(widget):
        if id(widget) in sizes:
            return sizes[id(widget)][1]
        if widget in labels:
            if inner_w > 0:
                widget.setFixedWidth(inner_w)
                h = widget.heightForWidth(inner_w)
                if h > 0:
                    return h
            return widget.sizeHint().height()
        return widget.sizeHint().height()

    parts = []      # [是否表格, 高度]
    for i in range(lay.count()):
        item = lay.itemAt(i)
        wdg = item.widget()
        if wdg is not None:
            parts.append([id(wdg) in sizes, _height_of(wdg)])
        elif item.layout() is not None:
            parts.append([False, item.layout().sizeHint().height()])
        elif item.spacerItem() is not None:
            parts.append([False, item.spacerItem().sizeHint().height()])
        else:
            parts.append([False, 0])

    spacing_h = lay.spacing() * max(0, len(parts) - 1)
    table_h = sum(h for is_tbl, h in parts if is_tbl)
    fixed_h = (m.top() + m.bottom() + spacing_h
               + sum(h for is_tbl, h in parts if not is_tbl))

    # 多个表格时 QVBoxLayout 的 stretch 会互相抢高度（内容少的那张被压扁），
    # 所以按内容高度把每张表钉死；总高超过屏幕时按比例压，表内出现滚动条。
    avail = max_h - fixed_h
    if tables and table_h > max(avail, 0):
        scale = max(avail, 0) / table_h if table_h else 1
        heights = [sizes[id(t)][1] * scale for t in tables]
    else:
        heights = [sizes[id(t)][1] for t in tables]
    heights = _scale_table_heights(heights, min_shares)
    # 定完最低占比后如果总高还是超（单表 90px 下限造成），等比压回可用高度，
    # 保证弹窗不超过屏幕的 90%（2026-11-10）
    if tables and sum(heights) > max(avail, 0) > 0:
        scale = max(avail, 0) / sum(heights)
        heights = [max(int(h * scale), 90) for h in heights]
    for t, h in zip(tables, heights):
        t.setFixedHeight(h)

    total_h = min(fixed_h + sum(heights), max_h)
    dlg.resize(max(inner_w + m.left() + m.right(), 240),
               max(total_h, 140))


def sc(series):
    """series.astype(str).str.strip() 的简称（str.strip 的既有行为保持不变）"""
    return series.astype(str).str.strip()


def safe_filename(name):
    return re.sub(r'[\\/*?:"<>|]', '_', str(name))


def dept_file_name(dept_name, year_month, dept_code=''):
    """生成文件名：部门编号-部门名费用执行表-时间（编号为空时省略编号）"""
    code = f"{safe_filename(dept_code)}-" if dept_code else ''
    return f"{code}{safe_filename(dept_name)}费用执行表-{year_month}.xlsx"


# ═══════════════════════════════════════════════════════════════
#  1. 数据读取与清洗（只清洗用到的几列）
# ═══════════════════════════════════════════════════════════════

# 用到的关键列（其余列原样保留，不处理；预算编码列找不到也能跑）
KEY_COLS = {
    'month': '记账月份',
    'org': '费用承担组织',
    'expense': '费用名称',
    'amount': '金额',
    'budget_subj': '预算科目',
    'budget_code': '预算编码',
}


class DataCleaner:
    """
    清洗规则（顺序即数据处理流程）：
    1. 保留 SAP项号 为空白的行（SAP项号有值的行过滤掉）
    2. 只保留部门索引中选中的部门及其小组的数据
       （费用承担组织去掉首尾空格后匹配；不在索引/未勾选的组织整行丢弃）
    3. 关键列去除首尾空格
    4. 金额转数字（为0的行保留，空值按0）
    5. 记账月份不解析删除，统一格式为 YYYYMM / YYYY-MM
    （不再删除"关键列全空"的行——空行在第2步部门过滤时已被自然丢弃）
    """

    def __init__(self):
        self.col_map = {}   # 标准名 → 实际列名
        self.months = []    # [(YYYYMM, label), ...]

    def _parse_month(self, v):
        """把记账月份统一成 (YYYYMM, YYYY-MM)；解析不了的保留原样，不删行"""
        if v is None:
            return None
        if isinstance(v, (datetime, date)):
            return (f"{v.year}{v.month:02d}", f"{v.year}-{v.month:02d}")
        s = str(v).strip()
        if not s:
            return None
        m = re.match(r'^(\d{4})\.(\d{1,2})$', s)
        if m and 1 <= int(m.group(2)) <= 12:
            return (s.replace('.', ''), f"{m.group(1)}-{int(m.group(2)):02d}")
        m = re.match(r'^(\d{2})\.(\d{1,2})$', s)
        if m and 1 <= int(m.group(2)) <= 12:
            y, mo = 2000 + int(m.group(1)), int(m.group(2))
            return (f"{y}{mo:02d}", f"{y}-{mo:02d}")
        if re.match(r'^\d{6}$', s) and 2000 <= int(s[:4]) <= 2100 and 1 <= int(s[4:]) <= 12:
            return (s, f"{s[:4]}-{s[4:]}")
        if re.match(r'^\d{4}$', s) and 1 <= int(s[2:]) <= 12:
            y, mo = 2000 + int(s[:2]), int(s[2:])
            return (f"{y}{mo:02d}", f"{y}-{mo:02d}")
        m = re.match(r'^(\d{2,4})[-/](\d{1,2})$', s)
        if m and 1 <= int(m.group(2)) <= 12:
            y, mo = int(m.group(1)), int(m.group(2))
            if y < 100:
                y += 2000
            return (f"{y}{mo:02d}", f"{y}-{mo:02d}")
        # 日期格式: 2026-05-01 / 2026/5/1 / 2026-05-01 00:00:00
        m = re.match(r'^(\d{2,4})[-/](\d{1,2})[-/](\d{1,2})([\sT].*)?$', s)
        if m and 1 <= int(m.group(2)) <= 12:
            y, mo = int(m.group(1)), int(m.group(2))
            if y < 100:
                y += 2000
            return (f"{y}{mo:02d}", f"{y}-{mo:02d}")
        # 解析不了：保留原样（不删行），只统一首尾空格
        return (s.replace(' ', ''), s.replace(' ', ''))

    def load_and_clean(self, filepath, known_orgs=None):
        """
        读取并清洗，返回 (df_clean, months, stats)
        df_clean 保留原始列，关键列标准化为: _month/_month_label/_org/_expense/_amount/_budget_subj

        读取策略：多sheet文件自动选择"含关键列且数据行数最多"的sheet
        （避免选到索引表、空表等）

        known_orgs: 部门索引中的承担组织集合（编号+小组名，互为别名），
        清洗后只保留这些组织的数据，其余行一律丢弃（不检查、不报错）。
        """
        wb = CalamineWorkbook.from_path(filepath)
        sheet_names = wb.sheet_names

        # 扫描所有sheet，找出含关键列且行数最多的
        best_df = None
        best_rows = -1
        for i in range(len(sheet_names)):
            data = wb.get_sheet_by_index(i).to_python(skip_empty_area=True)
            if not data or len(data) < 2:
                continue
            headers = [str(h).strip() if h else f'col_{j}' for j, h in enumerate(data[0])]
            has_keys = all(
                any(kw in str(h) for h in headers)
                for kw in [KEY_COLS['month'], KEY_COLS['org'], KEY_COLS['expense'], KEY_COLS['amount']]
            )
            if not has_keys:
                continue
            if len(data) - 1 > best_rows:
                best_rows = len(data) - 1
                n_cols = len(headers)
                rows = [list(r) + [''] * (n_cols - len(r)) for r in data[1:]]
                best_df = pd.DataFrame(rows, columns=headers)

        if best_df is None:
            raise ValueError("未找到相关数据表")

        df = best_df

        stats = {'raw_rows': len(df), 'removed_sap': 0,
                 'removed_unknown_org': 0, 'kept': 0}

        # 定位关键列（预算编码找不到就跳过，其余必须找到）
        self.col_map = {}
        for std, keyword in KEY_COLS.items():
            found = None
            for c in df.columns:
                if keyword in str(c):
                    found = c
                    break
            if found is None:
                if std == 'budget_code':
                    continue   # 明细里没有预算编码列也不影响
                raise ValueError(f"未找到必需列: {keyword}")
            self.col_map[std] = found

        # ── 第1步：SAP项号有值的行过滤掉（先去掉SAP项号首尾空格再判断）──
        sap_col = None
        for c in df.columns:
            if 'SAP' in str(c):
                sap_col = c
                break
        if sap_col is not None:
            df[sap_col] = sc(df[sap_col])
            mask_sap = df[sap_col] != ''
            stats['removed_sap'] = int(mask_sap.sum())
            df = df[~mask_sap]

        # ── 第2步：只保留部门索引中勾选的部门及其小组 ──
        # 费用承担组织去掉首尾空格后匹配 known_orgs（部门编号+小组名互为别名）；
        # 不在勾选范围内的行（空组织、未勾选部门、不在索引里的组织）一律丢弃，
        # 不检查也不报错。
        org_col = self.col_map['org']
        df[org_col] = sc(df[org_col])
        # 组织列数值格式归一化：Excel 数值单元格读到 "11.0"/"11.00"，与索引文本 "11" 匹配不上，
        # 会导致该组织整行被静默丢弃（2026-08-18：11部 33 行因此丢失）→ 去掉纯数字后的 ".0" 尾巴。
        # 只在"整串为纯数字（可带 .0 尾巴）"时生效；数字+文字+字母混合的组织名
        # （如 01毛织开发组、BETTEX UK、BD-Threadify）不触发，靠索引别名原样匹配。
        df[org_col] = df[org_col].str.replace(r'^(\d+)(?:\.0+)?$', r'\1', regex=True)
        if known_orgs:
            mask_org = df[org_col].isin(known_orgs)
            stats['removed_unknown_org'] = int((~mask_org).sum())
            df = df[mask_org]

        # ── 第3步：其余关键列去除首尾空格 ──
        # （原"关键列全空的行删除"逻辑已按需求删除：空行在第2步
        #   部门过滤时已被自然丢弃，无需单独删除）
        for std in ['month', 'expense', 'budget_subj', 'budget_code']:
            if std in self.col_map:
                col = self.col_map[std]
                df[col] = sc(df[col])
        # 预算编码数值格式归一化：同组织列，Excel 数值格式读到 "2101.0" 与科目索引
        # 编号 "2101" 匹配不上，会整行进入未匹配（分类只做精确匹配）。
        # 2026-08-19 发现源表 824 行受影响 → 去掉纯数字后的 ".0" 尾巴（保留前导零）。
        if 'budget_code' in self.col_map:
            df[self.col_map['budget_code']] = df[self.col_map['budget_code']].str.replace(
                r'^(\d+)(?:\.0+)?$', r'\1', regex=True)

        # ── 第4步：关键列数据异常检查（SAP空 + 选中部门内的行）──
        # 异常行不参与统计：剔除并记录，由界面报错框提示用户处理。
        # 检查列：金额（空/非数字）、记账月份（空/格式错）；
        # 费用识别列（预算编码/预算科目/费用名称/原费用名称）全部为空、
        # 无法判断这笔费用是什么 → 报错，让用户检查原始数据重新上传。
        month_col = self.col_map['month']
        amt_col = self.col_map['amount']
        amt_raw = df[amt_col].astype(str).str.strip()
        amt_num = pd.to_numeric(amt_raw, errors='coerce')
        bad_amt = amt_raw.eq('') | amt_num.isna()      # 金额为空或不是数字
        month_parsed = df[month_col].apply(self._parse_month)
        # 合法月份 = 解析成 6 位数字（202605）；空/None/解析不了保留原样 → 异常
        bad_month = month_parsed.isna() | month_parsed.apply(
            lambda t: not (isinstance(t, tuple)
                           and re.fullmatch(r'\d{6}', str(t[0]))))
        # 费用识别列（存在哪几列就查哪几列），全部为空才算异常
        ident_cols = []
        if 'budget_code' in self.col_map:
            ident_cols.append(self.col_map['budget_code'])
        ident_cols.append(self.col_map['budget_subj'])
        ident_cols += [c for c in df.columns if '费用名称' in str(c)]
        all_ident_empty = pd.Series(True, index=df.index)
        for c in ident_cols:
            all_ident_empty &= df[c].astype(str).str.strip().eq('')
        bad_mask = bad_amt | bad_month | all_ident_empty
        bad_rows = []
        if bad_mask.any():
            for idx in df.index[bad_mask]:
                row = df.loc[idx]
                causes = []
                if bad_amt.loc[idx]:
                    v = amt_raw.loc[idx]
                    causes.append('金额为空' if v == '' else f'金额"{v}"不是数字')
                if bad_month.loc[idx]:
                    causes.append(f'记账月份"{row[month_col]}"为空或格式错误')
                if all_ident_empty.loc[idx]:
                    causes.append('预算编码/预算科目/费用名称/原费用名称都为空，无法判断费用')
                bad_rows.append((int(idx) + 2, '；'.join(causes),
                                 f'{row[month_col]} {row[self.col_map["expense"]]} 金额{amt_raw.loc[idx]}'))
            df = df[~bad_mask]
        stats['removed_bad'] = len(bad_rows)
        stats['bad_rows'] = bad_rows

        # ── 第5步：金额转数字（第4步已剔除金额空/非数字行，这里不会出现空值）──
        df[amt_col] = pd.to_numeric(df[amt_col], errors='coerce')

        # ── 第6步：记账月份统一格式，不因格式问题删行 ──
        df['_month_parsed'] = month_parsed

        # 标准列（金额：保留原始单位"元"，清洗阶段不做万元换算；
        # Sheet2 费用汇总直接用元，Sheet1 生成时才 ÷10000 转万元）
        df['_month'] = df['_month_parsed'].apply(lambda x: x[0] if x else '')
        df['_month_label'] = df['_month_parsed'].apply(lambda x: x[1] if x else '')
        df['_org'] = df[org_col]
        df['_expense'] = df[self.col_map['expense']]
        df['_amount'] = pd.to_numeric(df[amt_col], errors='coerce')
        df['_budget_subj'] = df.get(self.col_map['budget_subj'], '')
        df['_budget_code'] = (df.get(self.col_map['budget_code'], '')
                              if 'budget_code' in self.col_map else '')

        stats['kept'] = len(df)

        month_set = sorted(df['_month'].unique())
        label_map = df.drop_duplicates('_month').set_index('_month')['_month_label'].to_dict()
        self.months = [(m, label_map.get(m, m)) for m in month_set]

        return df, self.months, stats


# ═══════════════════════════════════════════════════════════════
#  2. 索引管理（科目/部门 Excel 读写）
# ═══════════════════════════════════════════════════════════════

class IndexManager:
    # 科目索引列：一级科目(第一级) | 二级科目(第二级) | 三级科目(第三级)
    #              | 科目编号(所有编号都放这一列：二级编号/三级编号)
    #              | 费用名称(该三级科目可能包含的费用名称，多个用逗号分隔；
    #              |           2026-11-05 起统一写中文逗号，读取仍兼容空格/顿号)
    # 每个二级科目的第一个三级行放二级科目名，编号列就是二级科目编号；
    # 三级科目名 = 二级科目名的行不算是真正的三级，只作为二级的编号行。
    SUBJ_COLS = ['一级科目', '二级科目', '三级科目', '科目编号', '费用名称',
                 '科目说明', '管控部门', '备注', '中英文对照', '英文名']

    @staticmethod
    def _subj_code(r):
        """行 → 科目编号（兼容旧列名"科目代码"）"""
        return str(r.get('科目编号', '') or r.get('科目代码', '') or '').strip()
    # 部门索引列：部门(一级) | 编号 | 小组（编号和小组同级，互为别名）
    DEPT_COLS = ['部门', '编号', '小组']

    def __init__(self):
        self.subj_df = None
        self.dept_df = None
        # 编号与预算科目是两个键空间，不能因为文本相同而相互兜底。
        self._subj_map = {}
        self._code_map = {}
        self._subject_candidates = {}
        self._invalid_subject_candidates = {}
        self._code_candidates = {}
        self._invalid_code_candidates = {}
        self._norm_code_candidates = {}
        self._fee_candidates = {}
        self._records = []
        self._dept_map = {}   # 组织(编号或小组名) → (部门, 小组名)
        os.makedirs(CONFIG_DIR, exist_ok=True)
        self._load()

    def _empty_subj(self):
        return pd.DataFrame(columns=self.SUBJ_COLS)

    def _empty_dept(self):
        return pd.DataFrame(columns=self.DEPT_COLS)

    def _load(self):
        try:
            if os.path.exists(SUBJECT_INDEX_FILE):
                self.subj_df = pd.read_excel(SUBJECT_INDEX_FILE, dtype=str).fillna('')
            else:
                self.subj_df = self._empty_subj()
                self.save_indexes()
            # 兼容旧列名：把"科目代码"统一改名为"科目编号"
            if '科目代码' in self.subj_df.columns and '科目编号' not in self.subj_df.columns:
                self.subj_df = self.subj_df.rename(columns={'科目代码': '科目编号'})
            # 补全缺失列（兼容旧表头）
            for col in self.SUBJ_COLS:
                if col not in self.subj_df.columns:
                    self.subj_df[col] = ''
            # 表格怎么写就怎么读：合并单元格只有首行有值，前向填充一级/二级
            # （表格里按第一行延续，读出来也要延续；科目编号列每行独立，不填充）
            for col in ('一级科目', '二级科目'):
                self.subj_df[col] = self.subj_df[col].replace('', None).ffill().fillna('')
        except Exception:
            self.subj_df = self._empty_subj()

        try:
            if os.path.exists(DEPT_INDEX_FILE):
                self.dept_df = pd.read_excel(DEPT_INDEX_FILE, dtype=str).fillna('')
            else:
                self.dept_df = self._empty_dept()
                self.save_indexes()
        except Exception:
            self.dept_df = self._empty_dept()

        self._build_maps()

    @staticmethod
    def _norm_code_key(code):
        """编号归一化：纯数字编号去掉前导零后比较（2026-11-04 用户要求）。

        Excel 把 0906 存成数字时读出来是 906（前导 0 被吃掉），补前导 0
        能对上的就认。只对纯数字生效，文字编号（设计费/投资款/
        administration expense）原样返回，不受影响。
        """
        s = str(code or '').strip()
        if not s:
            return s
        # 数字单元格有时读成 '26.0' / '3203.0'，先还原成整数串
        try:
            f = float(s)
            if f == int(f):
                s = str(int(f))
        except (TypeError, ValueError):
            pass
        if s.isdigit():
            return s.lstrip('0') or '0'
        return s

    @staticmethod
    def _split_keys(value):
        """拆分别名列，兼容旧索引的逗号、顿号和空格写法。

        pandas 读空单元格会得到 NaN；NaN 必须当成“没有值”，不能变成字符串
        'nan' 混进费用名表。
        """
        if value is None:
            return []
        try:
            if pd.isna(value):
                return []
        except (TypeError, ValueError):
            pass
        text = str(value).strip()
        if not text or text.lower() == 'nan':
            return []
        return list(dict.fromkeys(
            x.strip() for x in re.split(r'[，,;；、\s]+', text)
            if x and x.strip()))

    @staticmethod
    def _record_tuple(record):
        return record['tuple']

    def _build_maps(self):
        """构建互不兜底的两个匹配空间 + 费用名称登记表。

        预算编码只匹配“科目编号”列；预算科目只匹配“三级科目”列。
        费用名称单独登记，本版**不参与匹配**（留给以后按费用名称自动分类）。
        某键对应多行时保留候选用于报错，绝不用“先出现”或“后覆盖”猜测。
        """
        self._subj_map = {}
        self._code_map = {}
        self._subject_candidates = defaultdict(list)
        self._invalid_subject_candidates = defaultdict(list)
        self._code_candidates = defaultdict(list)
        self._invalid_code_candidates = defaultdict(list)
        self._norm_code_candidates = defaultdict(list)
        self._fee_candidates = defaultdict(list)
        self._records = []
        if self.subj_df is not None and not self.subj_df.empty:
            for i, (_, r) in enumerate(self.subj_df.iterrows()):
                l1 = str(r.get('一级科目', '') or '').strip()
                l2 = str(r.get('二级科目', '') or '').strip()
                l3 = str(r.get('三级科目', '') or '').strip()
                code = self._subj_code(r)
                note = str(r.get('科目说明', '') or '').strip()
                ctrl = str(r.get('管控部门', '') or '').strip()
                rec = {
                    'row': i + 2, 'l1': l1, 'l2': l2, 'l3': l3,
                    'code': code,
                    'fees': self._split_keys(r.get('费用名称', '')),
                    'valid': bool(l1 and l2 and l3),
                    'tuple': (l1, l2, l3, code, note, ctrl),
                }
                if not (l1 or l2 or l3 or code or rec['fees']):
                    continue
                self._records.append(rec)
                if code:
                    (self._code_candidates if rec['valid']
                     else self._invalid_code_candidates)[code].append(rec)
                    # 去掉前导零的编号索引：只用于“Excel 数字格式吃掉前导 0”
                    # 的容错，精确编号优先
                    self._norm_code_candidates[
                        self._norm_code_key(code)].append(rec)
                if l3:
                    (self._subject_candidates if rec['valid']
                     else self._invalid_subject_candidates)[l3].append(rec)
                for fee in rec['fees']:
                    # 同一行“费用名称 = 三级科目名”是自动填充，保留在登记表里
                    # 方便查重时排除本行，但不进匹配表、不当作别名。
                    self._fee_candidates[fee].append(rec)
        for key, candidates in self._code_candidates.items():
            if len(candidates) == 1:
                self._code_map[key] = self._record_tuple(candidates[0])
        for key, candidates in self._subject_candidates.items():
            if len(candidates) == 1:
                self._subj_map[key] = self._record_tuple(candidates[0])

        self._dept_map = {}
        if self.dept_df is not None and not self.dept_df.empty:
            for _, r in self.dept_df.iterrows():
                big = str(r.get('部门', '')).strip()
                code = str(r.get('编号', '')).strip()
                team = str(r.get('小组', '')).strip()
                if team and big:
                    self._dept_map[team] = (big, team)
                if code and code != team and big:
                    # 编号和小组名互为别名，都映射到同一小组
                    self._dept_map[code] = (big, team)

    def save_indexes(self):
        os.makedirs(CONFIG_DIR, exist_ok=True)
        # 写盘失败弹窗（2026-08-20 用户要求）：最常见原因是索引文件被 Excel
        # 打开占用——此时内存映射已改、本次会话仍能识别，但下次启动就忘了，
        # 必须明确告知用户关掉 Excel 后重试
        try:
            self.subj_df.to_excel(SUBJECT_INDEX_FILE, index=False)
        except Exception as e:
            if QApplication.instance():
                QMessageBox.warning(
                    None, '保存失败',
                    f'科目索引保存失败，本次记住的归属下次启动会丢失。\n'
                    f'请关闭 Excel 中打开的科目索引.xlsx 后重试。\n\n{e}')
        try:
            self.dept_df.to_excel(DEPT_INDEX_FILE, index=False)
        except Exception as e:
            if QApplication.instance():
                QMessageBox.warning(
                    None, '保存失败',
                    f'部门索引保存失败，本次记住的归属下次启动会丢失。\n'
                    f'请关闭 Excel 中打开的部门索引.xlsx 后重试。\n\n{e}')
        # 写盘后自动重建映射缓存：调用方改完 df 只需 save_indexes 一次，
        # 无需再手动调 _build_maps（历史遗留的显式调用已逐步移除）
        self._build_maps()

    def subject_info(self, value):
        """取唯一预算科目键的记录；不在编号空间中查找。"""
        if isinstance(value, tuple) and len(value) >= 3:
            for r in self._records:
                if r['valid'] and r['tuple'] == value:
                    return r['tuple']
            return None
        return self._subj_map.get(str(value or '').strip())

    def all_subjects(self):
        """全部三级科目 → (l1,l2,l3,code,note,ctrl) 列表（_subj_map 的公开入口）
        编号/名称/费用名多键指向同一科目，按值去重并保持索引表行序"""
        return list(dict.fromkeys(r['tuple'] for r in self._records if r['valid']))

    def check_conflicts(self):
        """科目索引体检：返回冲突描述列表（空列表 = 没发现问题）

        规则（2026-11-04 用户拍板）：
        ① 三级科目名全表唯一；重复时按名称匹配会整体阻断。
        ② 费用名称全表唯一，且不能撞其他行的三级科目名；同一行
           “费用名称 = 自己的三级科目名”是自动填充，允许。
        ③ 科目编号全表唯一；重复时按编号匹配会整体阻断。
        ④ 一级/二级/三级科目和科目编号必须填全；缺任何一项，这一行
           程序都用不上（2026-11-04 用户要求：编号不允许为空）。

        一级/二级科目名重复不算问题：它们只作分类，树里按名称合并。
        只体检、只报告，不自动改动索引。行号按 Excel 实际行号
        （表头第 1 行，数据从第 2 行起）。
        """
        df = self.subj_df
        if df is None or df.empty:
            return []
        out = []
        recs = []
        for i, (_, r) in enumerate(df.iterrows()):
            excel_row = i + 2                       # 表头占第 1 行
            l1 = str(r.get('一级科目', '') or '').strip()
            l2 = str(r.get('二级科目', '') or '').strip()
            l3 = str(r.get('三级科目', '') or '').strip()
            code = self._subj_code(r)
            fees = self._split_keys(r.get('费用名称', ''))
            if not (l1 or l2 or l3 or code or fees):
                continue                            # 整行空白，不算问题
            path = ' / '.join([p for p in (l1, l2, l3) if p]) or '(空)'
            recs.append({'row': excel_row, 'l1': l1, 'l2': l2, 'l3': l3,
                         'code': code, 'fees': fees, 'path': path,
                         'tup': (l1, l2, l3, code,
                                 str(r.get('科目说明', '') or '').strip(),
                                 str(r.get('管控部门', '') or '').strip())})

        # 两个互不干扰的键空间：编号、名称。名称空间同时放三级科目名和
        # 费用名称——同一行 fee=l3 只会产生一行，不算冲突；另一行用同一串
        # 字就会被下面的 by_row 抓出来。
        keys = {}
        for r in recs:
            if r['code']:
                keys.setdefault(('code', r['code']), []).append((r, '科目编号'))
            if r['l3']:
                keys.setdefault(('name', r['l3']), []).append((r, '三级科目名'))
            for f in r['fees']:
                keys.setdefault(('name', f), []).append((r, '费用名称'))

        for (space, k), hits in keys.items():
            by_row = {}                # 行号 → (记录, [角色…])，同一行只列一次
            role_rows = {'三级科目名': set(), '费用名称': set()}
            for r, rl in hits:
                by_row.setdefault(r['row'], (r, []))[1].append(rl)
                role_rows.setdefault(rl, set()).add(r['row'])
            if len(by_row) < 2:
                continue               # 同一行里"费用名=三级名"是正常写法
            where = '；'.join(
                f"第{rw}行（{'、'.join(rls)}：{r['path']}）"
                for rw, (r, rls) in sorted(by_row.items()))
            # 撞名 = 有行用这串字当三级科目名，另有一行（不是它自己）纯当费用名。
            # 同一行 fee=自己的 l3 不算；两行都是 l3 时是③之外的①，不是撞名。
            fee_only = role_rows['费用名称'] - role_rows['三级科目名']
            if space == 'code':
                out.append(f"③ 编号 {k} 被 {len(by_row)} 行共用 —— {where}。"
                           f"预算编码 {k} 将进入“编号待确认”，不会自动归属。")
            elif role_rows['三级科目名'] and fee_only:
                out.append(f"② 费用名称 {k} 与另一行的三级科目名撞名 —— {where}。"
                           f"费用名称不能和其他科目的三级科目名相同，请改名或合并。")
            elif len(role_rows['三级科目名']) >= 2:
                out.append(f"① {k} 被 {len(by_row)} 行的三级科目名重复使用 —— {where}。"
                           f"预算编码为空时该预算科目无法自动匹配，必须先确认索引。")
            else:
                out.append(f"② 费用名称 {k} 被 {len(by_row)} 行重复使用 —— {where}。"
                           f"费用名称全表只能出现在一个科目下，请改名或合并。")

        # ④ 缺列行：一级/二级/三级/科目编号任何一项空，这一行都算没填完
        for r in recs:
            missing = [name for name, val in
                       (('一级科目', r['l1']), ('二级科目', r['l2']),
                        ('三级科目', r['l3']), ('科目编号', r['code']))
                       if not val]
            if missing:
                out.append(f"④ 第{r['row']}行填得不完整（{r['path']}）："
                           f"缺 {'、'.join(missing)}。"
                           f"一级/二级/三级科目和科目编号都要有值，"
                           f"否则程序读不进去这一行，永远匹配不上"
                           f"（一级/二级按表格合并单元格往下延续即可）。")
        return out

    @staticmethod
    def _row_path_from_row(r):
        """一行 → "一级 / 二级 / 三级" 路径文本（给查重提示用）"""
        parts = [str(r.get(c, '') or '').strip()
                 for c in ('一级科目', '二级科目', '三级科目')]
        return ' / '.join([p for p in parts if p]) or '(空)'

    def _new_subject_row(self, l1, l2, l3, code='', fee_name=None):
        """新建科目行：所有列一次填好，不留下空串/NaN。

        费用名称默认 = 三级科目名；以后按费用名称分类时这一行直接可用。
        fee_name 是本次要登记的额外费用名（可选），与三级名相同则不重复加。
        """
        l3 = str(l3 or '').strip()
        fees = [l3] if l3 else []
        extra = str(fee_name or '').strip()
        if extra and extra not in fees:
            fees.append(extra)
        return {'一级科目': l1, '二级科目': l2, '三级科目': l3,
                '科目编号': code, '费用名称': '，'.join(fees),
                '科目说明': '', '管控部门': '', '备注': '',
                '中英文对照': '', '英文名': ''}

    def _l1_exists(self, name, exclude_mask=None):
        """一级科目名是否已存在（一级只作分类，重名时树里合并，不再新建节点）"""
        name = str(name or '').strip()
        if not name:
            return None
        df = self.subj_df
        if df is None or df.empty:
            return None
        m = sc(df['一级科目']) == name
        if exclude_mask is not None:
            m &= ~exclude_mask
        if not m.any():
            return None
        return self._row_path_from_row(df.loc[m].iloc[0])

    def _l2_exists(self, l1, name, exclude_mask=None):
        """指定一级下是否已有同名二级（同名二级在树里合并，不再新建节点）"""
        l1 = str(l1 or '').strip()
        name = str(name or '').strip()
        if not l1 or not name:
            return None
        df = self.subj_df
        if df is None or df.empty:
            return None
        m = (sc(df['一级科目']) == l1) & (sc(df['二级科目']) == name)
        if exclude_mask is not None:
            m &= ~exclude_mask
        if not m.any():
            return None
        return self._row_path_from_row(df.loc[m].iloc[0])

    def _l3_taken(self, name, exclude_mask=None):
        """三级科目名是否已被任何行占用（全表唯一，匹配只认三级名）"""
        name = str(name or '').strip()
        if not name:
            return None
        df = self.subj_df
        if df is None or df.empty:
            return None
        m = sc(df['三级科目']) == name
        if exclude_mask is not None:
            m &= ~exclude_mask
        if not m.any():
            return None
        return self._row_path_from_row(df.loc[m].iloc[0])

    def _fee_taken(self, name, own_l3='', exclude_mask=None):
        """费用名称查重：不能和别的三级科目名相同，也不能被别的行当费用名用。

        同一行“费用名称 = 自己的三级科目名”是自动填充，放行。
        返回占用行的路径文本，或 None。
        """
        name = str(name or '').strip()
        own_l3 = str(own_l3 or '').strip()
        if not name or name == own_l3:
            return None
        df = self.subj_df
        if df is None or df.empty:
            return None
        m = sc(df['三级科目']) == name
        if exclude_mask is not None:
            m &= ~exclude_mask
        if m.any():
            return self._row_path_from_row(df.loc[m].iloc[0])
        for idx, row in df.iterrows():
            if exclude_mask is not None and bool(exclude_mask.loc[idx]):
                continue
            if name in self._split_keys(row.get('费用名称', '')):
                return self._row_path_from_row(row)
        return None

    def remember_expense(self, fee_name, l1, l2, l3):
        """把费用名记到指定三级科目的“费用名称”列。

        本版匹配只查三级科目名，费用名称只作登记（以后按费用名称分类）。
        返回 (ok, message)；同名费用只能出现在一个科目下，撞别的三级名也拒绝。
        """
        fee_name = str(fee_name or '').strip()
        if not fee_name:
            return False, '费用名称为空。'
        df = self.subj_df
        if df is None or df.empty:
            return False, '科目索引为空。'
        mask = (sc(df['一级科目']) == l1) & \
               (sc(df['二级科目']) == l2) & \
               (sc(df['三级科目']) == l3)
        idxs = df.index[mask]
        if len(idxs) == 0:
            # 目标行不存在：先按新科目规则查重，不能借“记住费用名”绕过索引
            occ = self._l3_taken(l3)
            if occ:
                return False, f'三级科目 {l3} 已存在：{occ}'
            occ = self._fee_taken(fee_name, l3)
            if occ:
                return False, f'费用名称 {fee_name} 已被其他科目使用：{occ}'
            # 编号不允许为空：没给编号就默认 = 三级科目名（与界面新增科目同口径）
            code = l3
            dup = df[sc(df['科目编号']) == code]
            if len(dup):
                return False, f'编号 {code} 已被其他科目使用：{self._row_path_from_row(dup.iloc[0])}'
            df.loc[len(df)] = self._new_subject_row(l1, l2, l3, code, fee_name)
            self.save_indexes()   # 写盘后自动重建映射缓存
            return True, ''
        if len(idxs) > 1:
            return False, f'目标科目在索引中不唯一（{len(idxs)} 行），请先修复索引。'
        idx = idxs[0]
        own_l3 = str(df.at[idx, '三级科目']).strip()
        if fee_name == own_l3:
            return True, ''       # 自动填充，不用重复记
        occ = self._fee_taken(fee_name, own_l3, exclude_mask=mask)
        if occ:
            return False, f'费用名称 {fee_name} 已被其他科目使用：{occ}'
        names = self._split_keys(df.at[idx, '费用名称'])
        if own_l3 and own_l3 not in names:
            names.insert(0, own_l3)
        if fee_name not in names:
            names.append(fee_name)
        df.at[idx, '费用名称'] = '，'.join(names)
        self.save_indexes()   # 写盘后自动重建映射缓存
        return True, ''

    @staticmethod
    def _candidate_labels(candidates):
        return [f"第{r['row']}行：{r['l1']} / {r['l2']} / {r['l3']}（编号 {r['code'] or '空'}）"
                for r in candidates]

    def resolve_subject(self, expense_name='', budget_subj='', budget_code=''):
        """统一的明细/预算行科目解析器。

        返回 {record,status,message,candidates,warning}。有预算编码时绝不退回
        预算科目；预算科目只查“三级科目名”表。费用名称本版不参与匹配，只在
        人工确认窗口里展示。

        编号容错（2026-11-04 用户要求）：精确编号找不到时，纯数字编号去掉
        前导零再找一次（Excel 把 0906 存成 906 的情况）。归一后命中多行
        仍按“重复”处理，不猜。
        """
        code = str(budget_code or '').strip()
        subject = str(budget_subj or '').strip()
        if code:
            valid = self._code_candidates.get(code, [])
            invalid = self._invalid_code_candidates.get(code, [])
            if not valid and not invalid:
                # 前导 0 容错：Excel 把 0906 存成数字时读出来是 906，
                # 补回前导 0 能对上就用（2026-11-04 用户要求）；
                # 文字编号归一后与原串相同，不受影响
                hits = self._norm_code_candidates.get(
                    self._norm_code_key(code), [])
                valid = [r for r in hits if r['valid']]
                invalid = [r for r in hits if not r['valid']]
            total = len(valid) + len(invalid)
            if total == 1 and len(valid) == 1:
                record = self._record_tuple(valid[0])
                warning = ''
                warning_info = None
                if subject:
                    subject_valid = self._subject_candidates.get(subject, [])
                    subject_invalid = self._invalid_subject_candidates.get(subject, [])
                    if (len(subject_valid) == 1 and not subject_invalid
                            and self._record_tuple(subject_valid[0]) != record):
                        # 给界面弹窗用的结构化信息：只保留行号/编码/编码对应科目/
                        # 原表科目名，不再展示"预算科目指向哪个三级科目"
                        warning_info = {'code': code, 'code_l3': str(record[2]).strip(),
                                        'subject': subject}
                        warning = (f'预算编码 {code} 对应“{record[2]}”，'
                                   f'预算科目填写“{subject}”；已按编码归属。')
                return {'record': record, 'status': 'matched_by_code', 'message': '',
                        'candidates': self._candidate_labels(valid), 'warning': warning,
                        'warning_info': warning_info}
            if total > 1:
                return {'record': None, 'status': 'code_ambiguous',
                        'message': f'预算编码 {code} 在科目索引中重复或命中无效行，无法判断归属。',
                        'candidates': self._candidate_labels(valid + invalid), 'warning': ''}
            if invalid:
                return {'record': None, 'status': 'code_invalid_record',
                        'message': f'预算编码 {code} 只命中层级不完整的索引行，无法使用。',
                        'candidates': self._candidate_labels(invalid), 'warning': ''}
            return {'record': None, 'status': 'code_not_found',
                    'message': f'预算编码 {code} 未维护进科目索引。',
                    'candidates': [], 'warning': ''}
        if not subject:
            return {'record': None, 'status': 'missing_code_and_subject',
                    'message': '预算编码和预算科目都为空，需要用户确认编号。',
                    'candidates': [], 'warning': ''}
        valid = self._subject_candidates.get(subject, [])
        invalid = self._invalid_subject_candidates.get(subject, [])
        total = len(valid) + len(invalid)
        if total == 1 and len(valid) == 1:
            return {'record': self._record_tuple(valid[0]), 'status': 'matched_by_subject',
                    'message': '', 'candidates': self._candidate_labels(valid), 'warning': ''}
        if total > 1:
            return {'record': None, 'status': 'subject_ambiguous',
                    'message': f'预算编码为空，预算科目“{subject}”在索引中有多个归属。',
                    'candidates': self._candidate_labels(valid + invalid), 'warning': ''}
        if invalid:
            return {'record': None, 'status': 'subject_invalid_record',
                    'message': f'预算科目“{subject}”只命中层级不完整的索引行，无法使用。',
                    'candidates': self._candidate_labels(invalid), 'warning': ''}
        return {'record': None, 'status': 'subject_not_found',
                'message': f'预算编码为空，预算科目“{subject}”未维护进科目索引。',
                'candidates': [], 'warning': ''}

    def classify_subject(self, expense_name, budget_subj='', budget_code=''):
        """兼容旧调用：仅在统一解析成功时返回科目记录。"""
        return self.resolve_subject(expense_name, budget_subj, budget_code)['record']

    def resolve_budget_row(self, l1='', l2='', l3='', code=''):
        """预算表一行的归一入口，和明细使用完全相同的优先级。"""
        display_subject = str(l3 or l2 or l1 or '').strip()
        return self.resolve_subject('', display_subject, code)

    def classify_dept(self, org_code):
        """费用承担组织 → (部门, 小组名) 或 None（只在部门索引中匹配，编号/小组名均可）"""
        if not org_code:
            return None
        n = str(org_code).strip()
        if n in self._dept_map:
            return self._dept_map[n]
        return None

    def orgs_of_depts(self, selected_bigs=None):
        """勾选部门 → 这些部门下所有小组的组织集合（编号+小组名）。
        selected_bigs: 勾选的部门名集合；None=全部部门。"""
        orgs = set()
        if self.dept_df is not None and not self.dept_df.empty:
            for _, r in self.dept_df.iterrows():
                big = str(r.get('部门', '')).strip()
                if selected_bigs is not None and big not in selected_bigs:
                    continue
                for k in (str(r.get('编号', '')).strip(), str(r.get('小组', '')).strip()):
                    if k:
                        orgs.add(k)
        return orgs

    def known_orgs(self):
        """部门索引中存在的承担组织集合（编号 + 小组名，互为别名），用于清洗时过滤"""
        orgs = set()
        if self.dept_df is not None and not self.dept_df.empty:
            for _, r in self.dept_df.iterrows():
                team = str(r.get('小组', '')).strip()
                code = str(r.get('编号', '')).strip()
                if team:
                    orgs.add(team)
                if code:
                    orgs.add(code)
        return orgs


# ═══════════════════════════════════════════════════════════════
#  3. 分类 + 三层账本
# ═══════════════════════════════════════════════════════════════

class Analyzer:
    """分析部：预览阶段只检查不分类，生成阶段才正式分类并构建账本"""

    def __init__(self, index: IndexManager):
        self.index = index
        self.matched_rows = []            # (idx, 部门, 小组, 完整科目记录)
        # 归堆键 unmatched_key(...)：('编号',编号) 或 ('科目',预算科目,费用名)
        # 值：{count,amount,depts,by_month,rows, expense,budget_subj,budget_code,names}
        # names = 整堆出现过的 费用名称+预算科目（去重，保留备用）
        self.unmatched_subjects = {}
        self.subject_warnings = {}
        self.unmatched_depts = {}         # 组织 → {count, amount, sample}
        self.month_dept = defaultdict(lambda: [0.0, 0])  # (月,部门) → [金额, 笔数]
        self.group_ledger = defaultdict(float)   # (月,部门,小组,l1,l2,l3) → 金额
        self.dept_ledger = defaultdict(float)    # (月,部门,l1,l2,l3) → 金额
        self.total_ledger = defaultdict(float)   # (月,l1,l2,l3) → 金额
        self.groups_by_dept = defaultdict(set)   # 部门 → {小组名}

    def _record_unmatched(self, idx, month, big_group, amount, expense, bsubj, bcode, resolved):
        """记录同一解析失败原因的一组待确认编号。"""
        key = (resolved['status'],) + unmatched_key(expense, bsubj, bcode)
        info = self.unmatched_subjects.setdefault(
            key, {'count': 0, 'amount': 0.0, 'depts': set(),
                  'by_month': defaultdict(lambda: [0.0, 0]), 'rows': [],
                  'expense': expense, 'budget_subj': bsubj, 'budget_code': bcode,
                  'names': [], 'reason': resolved['status'],
                  'message': resolved['message'], 'candidates': resolved['candidates']})
        info['count'] += 1
        info['amount'] += amount
        info['depts'].add(big_group)
        info['by_month'][month][0] += amount
        info['by_month'][month][1] += 1
        for name in (expense, bsubj):
            if name and name not in info['names']:
                info['names'].append(name)
        info['rows'].append((int(idx) + 2, month, big_group, amount, expense, bsubj, bcode))

    def _record_warning(self, resolved, idx, month, big_group, amount,
                        expense, bsubj, bcode):
        """记录"编号与预算科目不一致"（已按编号归属）——按同一组
        (预算编码, 预算科目, 费用名称) 归堆，保留每一行的源表位置，
        供问题窗口双击弹窗直接列行号（2026-11-09 用户要求）。"""
        info = resolved.get('warning_info')
        if not info:
            return
        key = (bcode, bsubj, expense)
        item = self.subject_warnings.get(key)
        if item is None:
            item = {'code': info.get('code', bcode),
                    'code_l3': info.get('code_l3', ''),
                    'subject': info.get('subject', bsubj),
                    'rows': []}
            self.subject_warnings[key] = item
        item['rows'].append(
            (int(idx) + 2, month, big_group, amount, expense, bsubj, bcode))

    def check_only(self, df_clean, allowed_depts=None):
        """预览阶段：只检查不分类

        逐行检查科目能否匹配（预算编码有值先按编号；编号为空才按预算科目
        精确匹配三级科目名；费用名称本版不参与匹配），
        匹配不到的费用名记入 unmatched_subjects（在预览下方的问题窗口展示）。
        所有行（包括匹配不到科目的行）都计入 month_dept——
        预览统计 = SAP项号过滤 + 部门过滤后剩下的全部行。

        allowed_depts: 允许参与计算的大组集合（None=全部）。
        本流程中部门已在清洗阶段过滤，这里仅作一致性约束。
        """
        self.unmatched_subjects = {}
        self.unmatched_depts = {}
        self.subject_warnings = {}
        self.month_dept = defaultdict(lambda: [0.0, 0])

        # 缓存：同一组织/费用只匹配一次（大幅提速）
        dept_cache = {}
        subj_cache = {}

        for idx, row in df_clean.iterrows():
            org = str(row['_org']).strip()
            expense = str(row['_expense']).strip()
            amount = float(row['_amount'])
            month = str(row['_month'])

            # 部门解析（清洗时已按勾选部门过滤，这里必然能解析到）
            if org in dept_cache:
                dept_info = dept_cache[org]
            else:
                dept_info = self.index.classify_dept(org)
                dept_cache[org] = dept_info
            if dept_info is None:
                continue
            big_group, team = dept_info
            if allowed_depts is not None and big_group not in allowed_depts:
                continue

            # 科目匹配检查（只查不写；匹配不到 → 问题清单，但仍计入统计）
            bsubj = str(row.get('_budget_subj', '')).strip()
            bcode = str(row.get('_budget_code', '')).strip()
            sc_key = (expense, bsubj, bcode)
            if sc_key in subj_cache:
                subj_info = subj_cache[sc_key]
            else:
                subj_info = self.index.resolve_subject(expense, bsubj, bcode)
                subj_cache[sc_key] = subj_info

            if subj_info['record'] is None:
                self._record_unmatched(idx, month, big_group, amount, expense, bsubj, bcode,
                                       subj_info)
            else:
                self._record_warning(subj_info, idx, month, big_group, amount,
                                     expense, bsubj, bcode)

            # 全部行都计入月度/部门汇总（含未匹配科目的行）
            self.month_dept[(month, big_group)][0] += amount
            self.month_dept[(month, big_group)][1] += 1

        return not self.unmatched_subjects

    def classify_all(self, df_clean, allowed_depts=None):
        """生成阶段：逐行正式分类，收集未匹配项

        allowed_depts: 允许参与计算的大组集合（None=全部）
        """
        self.matched_rows = []
        self.unmatched_subjects = {}
        self.unmatched_depts = {}
        self.subject_warnings = {}

        # 缓存：同一费用名/组织只分类一次（大幅提速）
        dept_cache = {}
        subj_cache = {}

        for idx, row in df_clean.iterrows():
            org = str(row['_org']).strip()
            expense = str(row['_expense']).strip()
            amount = float(row['_amount'])

            month = str(row['_month'])

            if org in dept_cache:
                dept_info = dept_cache[org]
            else:
                dept_info = self.index.classify_dept(org)
                dept_cache[org] = dept_info
            if dept_info is None:
                info = self.unmatched_depts.setdefault(
                    org, {'count': 0, 'amount': 0.0, 'sample': expense,
                          'by_month': defaultdict(lambda: [0.0, 0])})
                info['count'] += 1
                info['amount'] += amount
                info['by_month'][month][0] += amount
                info['by_month'][month][1] += 1
                if not info['sample']:
                    info['sample'] = expense
                continue

            big_group, team = dept_info

            # 未勾选的部门不参与计算
            if allowed_depts is not None and big_group not in allowed_depts:
                continue

            bsubj = str(row.get('_budget_subj', '')).strip()
            bcode = str(row.get('_budget_code', '')).strip()
            sc_key = (expense, bsubj, bcode)
            if sc_key in subj_cache:
                subj_info = subj_cache[sc_key]
            else:
                subj_info = self.index.resolve_subject(expense, bsubj, bcode)
                subj_cache[sc_key] = subj_info

            if subj_info['record'] is None:
                self._record_unmatched(idx, month, big_group, amount, expense, bsubj, bcode,
                                       subj_info)
                continue
            self._record_warning(subj_info, idx, month, big_group, amount,
                                 expense, bsubj, bcode)
            self.matched_rows.append((idx, big_group, team, subj_info['record']))

        return (not self.unmatched_subjects and not self.unmatched_depts)

    @property
    def has_unmatched(self):
        return bool(self.unmatched_subjects or self.unmatched_depts)

    def build_ledger(self, df_clean):
        """从匹配结果构建三层账本"""
        # 每次重建前清空账本：同一程序会话内可能多次生成（连点两次生成按钮），
        # 不清空会重复累加，决算金额变成 2 倍、3 倍；部门分组列表同样要清，
        # 否则会保留上次勾选的部门，多生成空报表
        self.group_ledger = defaultdict(float)
        self.dept_ledger = defaultdict(float)
        self.total_ledger = defaultdict(float)
        self.groups_by_dept = defaultdict(set)
        for (idx, big, team, subject) in self.matched_rows:
            row = df_clean.loc[idx]
            month = str(row['_month'])
            amount = float(row['_amount'])
            l1, l2, l3, code, note, ctrl = subject

            self.group_ledger[(month, big, team, l1, l2, l3)] += amount
            self.dept_ledger[(month, big, l1, l2, l3)] += amount
            self.total_ledger[(month, l1, l2, l3)] += amount
            self.groups_by_dept[big].add(team)


# ── Sheet1 模板列/行布局（0-based）──
# 列序：科目四列(A-D) → 预算12个月(E-P) → 预算本年累计(Q) → 费用占收入比(R)
#      → 管控部门/科目说明/备注(S/T/U，灰色) → 决算区(每月份2列：实际金额+完成率)
# MONTH_COLS 中的预算列(4-15)与决算列(21-43)与这些常量对应
COL_L1, COL_L2, COL_L3, COL_NO = 0, 1, 2, 3        # A-D：一级/二级/三级科目、序号
COL_BUDGET_START = 4                                # E：预算列起点（12个月连续）
COL_BUDGET_TOTAL = 16                               # Q：预算本年累计（灰色）
COL_RATIO = 17                                      # R：费用占收入比（灰色）
COL_CTRL, COL_NOTE, COL_REMARK = 18, 19, 20         # S/T/U：管控部门/科目说明/备注
COL_DEC_START = 21                                  # V：决算区起点（每月份2列，结束动态）
# 行：标题/收入行/决算标题/表头两行/数据区起点
ROW_TITLE = 0            # 第1行：年份+费用执行表
ROW_INCOME = 3           # 第4行：本年预计收入
ROW_DEC_HDR = 4          # 第5行："决算金额"合并标题
ROW_HDR1 = 5             # 第6行：表头第1行
ROW_HDR2 = 6             # 第7行：表头第2行
ROW_DATA0 = 7            # 第8行：数据区起始行


# ═══════════════════════════════════════════════════════════════
#  4. 部门报表生成
# ═══════════════════════════════════════════════════════════════

class ReportGenerator:
    """
    按6部模板（1）格式生成部门执行表：
    - Sheet1 费用执行：动态科目行（预算文件科目+明细科目）+ 模板合并逻辑 + 模板样式
    - Sheet2 费用汇总：行=三级科目，列=各小组×月份（+部门级直接费用组）
    - Sheet3 费用明细：原始明细全部列原样复制
    预算：界面指定文件夹，每部门一个预算表（格式同模板A-R列）
    """

    # 月份 → (预算列, 实际列)  0-based
    # 财务年月序默认 2025年12月~2026年11月（账本数据为空时的兜底）；
    # generate 时按账本数据最早月份动态推断财务年并重建实例属性（见 _fiscal_months_from），
    # 一般不会用到默认值
    MONTH_COLS = {
        '202512': (4, 21), '202601': (5, 23), '202602': (6, 25), '202603': (7, 27),
        '202604': (8, 29), '202605': (9, 31), '202606': (10, 33), '202607': (11, 35),
        '202608': (12, 37), '202609': (13, 39), '202610': (14, 41), '202611': (15, 43),
    }
    MONTH_LABELS = [
        ('202512', '25年12月'), ('202601', '1月'), ('202602', '2月'), ('202603', '3月'),
        ('202604', '4月'), ('202605', '5月'), ('202606', '6月'), ('202607', '7月'),
        ('202608', '8月'), ('202609', '9月'), ('202610', '10月'), ('202611', '11月'),
    ]

    # ── 财务年月序动态推断 ──
    # 财务年 = 上一年12月 ~ 当年11月（12个月）。账本数据最早月份落在哪个财务年，
    # 报表的 12 个月就从那个财务年取：
    #   最早 202605 → 2025年12月~2026年11月；最早 202412 → 2023年12月~2024年11月；
    #   最早 202512（本身是12月）→ 2025年12月~2026年11月
    def _fiscal_months_from(self, earliest_ym):
        """按账本最早月份重建 self.MONTH_LABELS / self.MONTH_COLS。
        预算列固定从 E 列(4)起连续12列，决算列从 DEC_START(21)起每月份2列（与模板布局一致）；
        12月标签"25年12月"（两位年），1~11月标签"1月"~"11月"。"""
        y, mo = int(earliest_ym[:4]), int(earliest_ym[4:])
        y0 = y if mo == 12 else y - 1   # 财务年起点年：最早月份是12月 → 当年；否则上一年
        self.MONTH_LABELS = [(f"{y0}12", f"{y0 % 100}年12月")]
        self.MONTH_LABELS += [(f"{y0 + 1}{m:02d}", f"{m}月") for m in range(1, 12)]
        self.MONTH_COLS = {ym: (COL_BUDGET_START + i, COL_DEC_START + i * 2)
                           for i, (ym, _) in enumerate(self.MONTH_LABELS)}

    def __init__(self, output_dir=None, budget_dir=None):
        # 输出目录：不在这里建。生成文件时才按"文件对应的时间"建文件夹
        # （如 202605费用执行/），见 _ensure_output_dir。
        # output_dir = 用户指定的输出根文件夹（None=默认 output/），
        # 生成结果都建在它下面的"年月费用执行"文件夹里。
        self.output_dir = output_dir
        self.budget_dir = budget_dir or BUDGET_DIR
        self._batch_dir = None      # 本次生成已建好的文件夹（一次生成一个文件夹）

    # ── 输出文件夹（懒创建）：「年月」费用生成/ ──
    # 不管生成几个文件，一次生成都新建一个文件夹（建在用户指定根/默认 output/ 下），
    # 命名"XXXXXX费用生成"（XXXXXX=年月，如 202606费用生成）；
    # 同一批（generate_all）内多次 generate 复用同一个文件夹；
    # 同名文件夹已存在时追加括号序号（202606费用生成(1)、(2)…），不覆盖旧结果。
    def _ensure_output_dir(self, year_month):
        if self._batch_dir:
            return self._batch_dir
        folder = f"{year_month}费用生成"
        base = os.path.join(self.output_dir or OUTPUT_DIR, folder)
        n = 1
        while os.path.exists(base):
            base = os.path.join(self.output_dir or OUTPUT_DIR, f"{folder}({n})")
            n += 1
        self._batch_dir = base
        return self._batch_dir

    # ── 预算文件查找 ──
    # 命名规则"编号-部门名称"（如 6-六部.xlsx）：编号或名称有一个对上就行；
    # 一般看编号（名称可能有别名），编号 6 和 06 是一个意思（去掉前导零再比）
    def _find_budget_file(self, dept_name, dept_code=''):
        if not os.path.isdir(self.budget_dir):
            return None
        code_norm = str(dept_code).strip().lstrip('0') if dept_code else ''
        for f in os.listdir(self.budget_dir):
            if not (f.endswith('.xlsx') and not f.startswith('~$')):
                continue
            name = f[:-5]   # 去 .xlsx 后缀
            if dept_name in name:
                return os.path.join(self.budget_dir, f)
            if code_norm:
                head = name.split('-')[0].strip()   # 文件名"-"前的编号
                if head.lstrip('0') == code_norm:
                    return os.path.join(self.budget_dir, f)
        return None

    # ── 预算表定位：文件里读哪一张工作表 ──
    # 预算文件可能带封面/填写要求/多部门残留等辅助表，预算表不一定是第 1 张。
    # 规则（2026-09-09 用户拍板：先滤隐藏表、再关键词匹配）：
    #   ① 过滤隐藏工作表 —— python_calamine 的 sheets_metadata.visible
    #      随开表一并返回（Hidden/VeryHidden 排除），零额外开销；
    #   ② 在可见表里找带模板表头"一级科目/二级科目/三级科目"的第 1 张表
    #      （该表头行是预算模板特征，封面/填写要求/汇总/明细都没有；
    #       只前 10 行探测，命中即返回，不解析多余大表）；
    #   ③ 全部找不到退回旧行为——直接读第 1 张表（老文件行为不变、不崩；
    #      旧版 calamine 没有 sheets_metadata 时等同"全部可见 + 表头匹配"）。
    def _budget_sheet_data(self, budget_file):
        """定位并返回 (预算表内容, 是否命中模板表)。

        matched=False 说明文件里没有任何可见表带模板表头（预算表被隐藏、
        或文件格式不是预算模板）——此时返回第 1 张表内容兜底（老行为），
        但由调用方用 matched 决定是否向用户提示文件结构问题。
        """
        wb = CalamineWorkbook.from_path(budget_file)
        count = len(wb.sheet_names)
        metas = getattr(wb, 'sheets_metadata', None)
        if metas is not None and len(metas) == count:
            # 排除式判定：str(枚举)='SheetVisibleEnum.Hidden/VeryHidden/Visible'，
            # 只有隐藏类含 'Hidden'（不能用 'Visible' in ... —— 类名本身含 Visible，
            # 会放行所有表）；未知形态一律按可见处理
            order = [i for i, m in enumerate(metas)
                     if 'Hidden' not in str(getattr(m, 'visible', ''))]
        else:
            order = list(range(count))
        for i in order:
            data = wb.get_sheet_by_index(i).to_python(skip_empty_area=False)
            if self._is_budget_sheet(data):
                return data, True
        return wb.get_sheet_by_index(0).to_python(skip_empty_area=False), False

    @staticmethod
    def _is_budget_sheet(data):
        """预算模板特征：前 10 行里有一行 A/B/C 同时是 一级科目/二级科目/三级科目"""
        for row in data[:10]:
            if len(row) >= 3 and str(row[0]).strip() == '一级科目' \
                    and str(row[1]).strip() == '二级科目' \
                    and str(row[2]).strip() == '三级科目':
                return True
        return False

    @staticmethod
    def _budget_data_is_empty(data):
        """预算表内容是否为空（体检用）：模板科目数据行（第 7 行起）的
        12 个月预算列 + 本年累计列（E..Q，0 基列 4..16）没有任何非零数值。
        空白、0、0.0、'-' 都算没填（生成时显示 '-'）；只填了部分月份的
        不算空。收入行（B 列第 3 行）是收入不是费用预算，不参与判断。
        """
        for row in data[6:]:
            for v in row[4:17]:
                if v is None:
                    continue
                if isinstance(v, (int, float)):
                    if float(v) > 0:
                        return False
                else:
                    s = str(v).strip()
                    if s and s not in ('0', '0.0', '-'):
                        try:
                            if float(s) > 0:
                                return False
                        except ValueError:
                            continue   # 文本（说明等）不算预算数
        return True

    # ── 预算文件体检（预览问题窗口三级提示用，不阻止生成）──
    #   正常    → None
    #   no_file → 找不到预算文件（预算文件夹里没有 编号-部门名称.xlsx）
    #   no_match→ 有文件，但可见表里没有一张带模板表头（表被隐藏/格式不对）
    #   empty   → 命中预算表，但预算数值格无任何非零数（部门今年没编预算）
    def budget_check(self, dept_name, dept_code='', index=None):
        """预算文件体检（预览用）：返回 (问题代码, 索引里没有的科目名列表)

        问题代码：'no_file' 没找到文件 / 'no_match' 找不到预算表 /
        'empty' 预算表没填数 / None 正常（与旧 budget_issue 同口径）。
        第二个返回值供"预算文件里有、科目索引里没有的科目"提醒用
        （2026-10-13 用户要求：只提醒，不阻断生成，也不自动建科目）。"""
        if not os.path.isdir(self.budget_dir):
            return 'no_file', []
        bf = self._find_budget_file(dept_name, dept_code)
        if not bf:
            return 'no_file', []
        try:
            data, matched = self._budget_sheet_data(bf)
        except Exception:
            return 'no_match', []
        if not matched:
            return 'no_match', []
        unknown = self._unknown_subjects(data, index) if index is not None else []
        if self._budget_data_is_empty(data):
            return 'empty', unknown
        return None, unknown

    def _unknown_subjects(self, data, index):
        """预算表里出现、科目索引里查不到的科目名（去重、保持出现顺序）

        取名字的口径与 summary_norm_key 一致：明细行取三级科目，平铺行取
        一级科目，本身行取二级科目；合计行/小计行/尾部行/说明文字不算科目。
        判"查得到"用 classify_subject（编号优先、名称其次），与生成时同一套。
        """
        out = []
        for (l1, l2, l3, code, _vals) in self._budget_rows_from_data(data, index):
            if not l1 or is_budget_tail(l1, l3) or is_note_text(l1):
                continue
            if l3 == '小计':
                continue
            if not l2:
                name = l1                       # 平铺行（只写一级，如 低值易耗品）
            elif l2 == l1 and (not l3 or l3 == l1):
                name = l1                       # 平铺行（B/C 填一级名）
            elif l3 and l3 != l2:
                name = l3                       # 明细行
            elif not l3 and l2.endswith('合计'):
                continue                        # 合计行（管理费用合计），不是科目
            else:
                name = l2                       # 本身行（C 空或 C==B）
            name = str(name).strip()
            if not name or is_note_text(name):
                continue
            if index.classify_subject(name, name, code):
                continue                        # 索引里有（按编号或名称）
            if name not in out:
                out.append(name)
        return out

    def budget_issue(self, dept_name, dept_code=''):
        """兼容旧调用：只取问题代码"""
        return self.budget_check(dept_name, dept_code)[0]

    # ── 读预算文件：返回 (三级→[12月预算,累计], 科目行列表[(l1,l2,l3,code,note,ctrl)]) ──
    # index：科目索引（可选）。传了就用来纠正"只写了三级科目的行"的层级
    #        （见下面孤儿行那段注释），不传就按老规则前向填充。
    def _read_budget(self, budget_file, index=None):
        data, _ = self._budget_sheet_data(budget_file)
        budget = {}
        subjects = []   # 预算文件的科目行（按模板行结构，含层级）
        # 本年预计收入：模板第3行（0基第2行）第2列，单位万元（该行第17列注明"单位：万元"）
        income = None
        if data and len(data) > 2 and len(data[2]) > 1:
            v = data[2][1]
            try:
                income = float(v) if v is not None and str(v).strip() != '' else None
            except (ValueError, TypeError):
                income = None
        seen = set()
        cur_l1 = ''
        cur_l2 = ''
        in_tail = False   # 读到"总计"行后置真：科目区结束（2026-10-13）
        # R 列（0-based 17）"费用占收入比"：预算文件只在合计/小计行填值
        # （如"管理费用合计"行 0.02086、"办公费小计"行 56.535），这些行
        # l3 为空或"小计"，下面会被跳过——先在这里把 R 值留下，生成时
        # 照搬到 Sheet1 对应合计/小计行的 R 列（预算文件只读到 R 列，
        # R 之后的列一律不读）
        l1_ratio = {}   # 合计行：l1 → R 值
        l2_ratio = {}   # 小计行：(l1, l2) → R 值
        # 合计/小计/总计/销售收入/二级本身行/平铺行的预算值（12个月+Q累计），
        # 生成时整行照搬（空白月份保持 None 留空，0 显示"-"）
        sum_budget = {'l1': {}, 'l2': {}, 'total': None, 'sales': None, 'flat': {}}
        ignored_rows = []   # 整项忽略的科目行（人效费）：数值留着从总计里减
        if data and len(data) >= 8:
            for row in data[6:]:
                if not any(row):
                    continue
                l1 = str(row[0]).strip() if row[0] else ''
                l2 = str(row[1]).strip() if len(row) > 1 and row[1] else ''
                l3 = str(row[2]).strip() if len(row) > 2 and row[2] else ''
                code = str(row[3]).strip() if len(row) > 3 and row[3] else ''
                # 尾部边界（2026-10-13）：读到"总计"即科目区结束，之后只认
                # 销售收入/费用占收入比 两行本身（数值要照搬），表尾手写的
                # 说明文字与零散行一律不当科目读
                if is_budget_tail(l1, l3):
                    in_tail = True
                elif in_tail or (not l2 and not l3 and is_note_text(l1)):
                    continue
                raw_l1, raw_l2 = l1, l2   # 填充前的一级/二级（判孤儿行用）
                # 合并单元格：一级/二级前向填充
                # 新一级区块出现时二级上下文重置：避免上一段的二级名
                # 污染本区块的平铺科目（如 税金/佣金 这类 l2 为空的科目）
                if l1:
                    cur_l1 = l1
                    cur_l2 = ''
                else:
                    l1 = cur_l1
                if l2:
                    cur_l2 = l2
                else:
                    l2 = cur_l2
                # 只写了三级科目的行（2026-10-13）：模板缺了一整段科目、被
                # 手工补在某个区块下面时（如 24-集采中心 把"佣金"补在
                # 固定资产区块里），前向填充会把它认成该区块的子科目，
                # 于是生成 "固定资产/其他固定资产/佣金"，索引里独立的
                # 佣金(编号39)反被顶掉。该名称在科目索引里有定义时层级
                # 以索引为准（行定义以索引为准，同 _merge_budget_by_code）；
                # 索引里没有才保持继承来的层级。实测全量 1094 个这种行里
                # 只有 2 行（集采中心/44-产品开发中心的佣金）会因此改变，
                # 其余（如 管理费用/业务招待费/住宿交通费）本来就一致。
                if index is not None and not raw_l1 and not raw_l2 and l3:
                    info = index.resolve_budget_row(l1, l2, l3, code)['record']
                    if info and info[0] and info[1]:
                        l1, l2 = info[0], info[1]
                # 整项忽略的科目（人效费，2026-11-06 用户拍板）：不生成科目行，
                # 12个月+累计的数值记下来，读完再从总计/合计/小计里减掉
                if is_ignored_budget_row(l1, l2, l3):
                    ivs = []
                    for c in range(COL_BUDGET_START, COL_BUDGET_TOTAL + 1):
                        v = row[c] if c < len(row) else None
                        try:
                            ivs.append(float(v) if v is not None
                                       and str(v).strip() != '' else None)
                        except (ValueError, TypeError):
                            ivs.append(None)
                    ignored_rows.append((l1, l2, l3, ivs))
                    continue
                if len(row) > COL_RATIO and row[COL_RATIO] is not None:
                    rvs = str(row[COL_RATIO]).strip()
                    if rvs:
                        try:
                            rv = float(rvs)
                            if l3 == '小计':
                                l2_ratio[(l1, l2)] = rv
                            elif not l3:
                                l1_ratio[l1] = rv
                        except (ValueError, TypeError):
                            pass
                if not l3 or l3 == '小计' or l3.startswith('='):
                    # 合计/总计/销售收入行的预算：生成时整行照搬，不自己算
                    # （预算文件的"管理费用合计""办公费小计""总计""销售收入"行
                    # 都有完整数值）；空月份保持 None，生成时留空不置零
                    vs = []
                    for c in range(COL_BUDGET_START, COL_BUDGET_TOTAL + 1):
                        v = row[c] if c < len(row) else None
                        try:
                            vs.append(float(v) if v is not None and str(v).strip() != '' else None)
                        except (ValueError, TypeError):
                            vs.append(None)
                    if l1 == '总计':
                        sum_budget['total'] = vs
                    elif l1 == '销售收入':
                        sum_budget['sales'] = vs
                    elif l3 == '小计':
                        sum_budget['l2'][(l1, l2)] = vs
                    elif not l3 and l2.endswith('合计'):
                        sum_budget['l1'][l1] = vs
                    elif not l3 and l2 and l2 != l1 and (l1, l2) not in sum_budget['l2']:
                        # 二级本身行（三级为空，如"租赁费"）：小计行预算也照搬
                        # 本身行（空白月份保持 None，留空不置 0）；已有小计行值不覆盖
                        sum_budget['l2'][(l1, l2)] = vs
                    elif not l3 and l1 and not l2 and l1 != '费用占收入比':
                        # 一级平铺科目行（二级/三级为空，如"低值易耗品"）：
                        # 值挂到 sum_budget['flat']，生成时该科目的平铺行
                        # （direct 行）按原值照搬（空白月份保持 None 留空）
                        sum_budget['flat'][l1] = vs
                    continue
                vals = []
                for c in range(COL_BUDGET_START, COL_BUDGET_TOTAL + 1):
                    v = row[c] if c < len(row) else None
                    try:
                        # 明细科目：文件空白月份保留 None（生成时留空），
                        # 0 与非空数值原样保留（0 显示"-"）
                        vals.append(float(v) if v is not None and str(v).strip() != '' else None)
                    except (ValueError, TypeError):
                        vals.append(None)
                if l3 not in budget:
                    budget[l3] = vals
                if l3 == l2 and l2 and l1 and l2 != l1 and (l1, l2) not in sum_budget['l2']:
                    # 二级本身行（如"工资|工资"）：小计行的预算也照搬本身行
                    # （空白月份保持 None，留空不置 0）；已有小计行值时不覆盖
                    svs = []
                    for c in range(COL_BUDGET_START, COL_BUDGET_TOTAL + 1):
                        v = row[c] if c < len(row) else None
                        try:
                            svs.append(float(v) if v is not None and str(v).strip() != '' else None)
                        except (ValueError, TypeError):
                            svs.append(None)
                    sum_budget['l2'][(l1, l2)] = svs
                # 收集科目行（含层级），用于生成时补充
                if l3 not in seen:
                    seen.add(l3)
                    subjects.append((l1, l2, l3, code))

        # 忽略行（人效费）的金额从"照搬行"里减掉（2026-11-06 用户拍板）：
        # 总计必减；人效费挂在某个一级/二级下时，所在合计/小计行也减，
        # 避免报表上"总计 ≠ 上面各行之和"。
        def _sub_vals(target, sub):
            if target is None:
                return
            for i, v in enumerate(sub):
                if v is not None and i < len(target) and target[i] is not None:
                    target[i] -= v

        for (il1, il2, _il3, ivs) in ignored_rows:
            _sub_vals(sum_budget['total'], ivs)
            _sub_vals(sum_budget['l1'].get(il1), ivs)
            _sub_vals(sum_budget['l2'].get((il1, il2)), ivs)

        # 模板尾部的"费用占收入比"行：读 12 个月 + 本年累计列的值，
        # 生成时"费用占收入比"行 E~T 列直接照搬这里（该行三级为空，不会被当科目读入）
        budget_ratio = [None] * 13
        if data:
            for row in data[6:]:
                if row and row[0] and str(row[0]).strip() == '费用占收入比':
                    for c in range(COL_BUDGET_START, COL_BUDGET_TOTAL + 1):
                        v = row[c] if c < len(row) else None
                        try:
                            budget_ratio[c - COL_BUDGET_START] = (
                                float(v) if v is not None and str(v).strip() != '' else None)
                        except (ValueError, TypeError):
                            budget_ratio[c - COL_BUDGET_START] = None
                    break
        # 费用占收入比按"减掉人效费后的总计"重算（2026-11-06 用户拍板）：
        # 文件里的比例 = 总计/销售收入，减了人效费就在原比例上减去
        # 人效费/销售收入，保留文件自己的小数口径；分母取文件"销售收入"行
        # （没有该行时用本年预计收入：月=收入/12，累计=收入）
        if ignored_rows and sum_budget['total'] is not None:
            sales_vals = sum_budget['sales']
            for i in range(len(budget_ratio)):
                if budget_ratio[i] is None:
                    continue
                sub = 0.0
                for (_l1, _l2, _l3, ivs) in ignored_rows:
                    if i < len(ivs) and ivs[i] is not None:
                        sub += ivs[i]
                if not sub:
                    continue
                if sales_vals and i < len(sales_vals) and sales_vals[i]:
                    base = sales_vals[i]
                elif income:
                    base = income if i >= 12 else income / 12
                else:
                    base = None
                if base:
                    budget_ratio[i] = round(budget_ratio[i] - sub / base, 10)
        return budget, subjects, income, budget_ratio, l1_ratio, l2_ratio, sum_budget

    # ── 国内汇总表：预算文件行序列（保留全部行，含合计/小计/平铺/尾部）──
    # 与 _read_budget 同一套 l1/l2 前向填充与取值规则，但逐行保留（不按类型
    # 分进 dict），供汇总表的"行并集"使用；vals13=[12个月+本年累计]，
    # 文件空白月份保留 None（生成时留空）
    # code：D 列"序号"（实际是科目索引的科目编号，如 0101/2001；也可能填科目
    # 名/费用名）——汇总表按编号匹配同一科目用（2026-09-10），无编号为 ''
    def _read_budget_rows(self, budget_file, index=None):
        data, _ = self._budget_sheet_data(budget_file)
        return self._budget_rows_from_data(data, index)

    def _budget_rows_from_data(self, data, index=None):
        """预算表内容 → 行序列（不重读文件；供 _read_budget_rows 与体检复用）"""
        rows = []
        cur_l1 = ''
        cur_l2 = ''
        in_tail = False   # 读到"总计"行后置真：科目区结束（2026-10-13）
        for row in (data[6:] if data and len(data) >= 8 else []):
            if not any(row):
                continue
            l1 = str(row[0]).strip() if row[0] else ''
            l2 = str(row[1]).strip() if len(row) > 1 and row[1] else ''
            l3 = str(row[2]).strip() if len(row) > 2 and row[2] else ''
            code = str(row[3]).strip() if len(row) > 3 and row[3] else ''
            # 尾部边界（2026-10-13）：读到"总计"即科目区结束，之后只认
            # 销售收入/费用占收入比 两行本身，表尾的说明文字与零散行不读
            if is_budget_tail(l1, l3):
                in_tail = True
            elif in_tail or (not l2 and not l3 and is_note_text(l1)):
                continue
            raw_l1, raw_l2 = l1, l2   # 填充前的一级/二级（判孤儿行用）
            # 合并单元格：一级/二级前向填充（新一级区块出现时二级上下文重置）
            if l1:
                cur_l1 = l1
                cur_l2 = ''
            else:
                l1 = cur_l1
            if l2:
                cur_l2 = l2
            else:
                l2 = cur_l2
            # 只写了三级科目的行：层级以科目索引为准（2026-10-13，
            # 同 _read_budget 里那段注释——集采中心佣金被填到固定资产下）
            if index is not None and not raw_l1 and not raw_l2 and l3:
                info = index.resolve_budget_row(l1, l2, l3, code)['record']
                if info and info[0] and info[1]:
                    l1, l2 = info[0], info[1]
            if not l1 and not l2 and not l3:
                continue
            # 整项忽略的科目（人效费，2026-11-06 用户拍板）：不进汇总表行并集。
            # 汇总表的"总计"是逐行累加出来的，少一行就自动少这部分，不用另减；
            # 预算体检的"索引里没有的科目"提醒也一并跳过（是我们主动忽略的）。
            if is_ignored_budget_row(l1, l2, l3):
                continue
            vals = []
            for c in range(COL_BUDGET_START, COL_BUDGET_TOTAL + 1):
                v = row[c] if c < len(row) else None
                try:
                    vals.append(float(v) if v is not None and str(v).strip() != '' else None)
                except (ValueError, TypeError):
                    vals.append(None)
            rows.append((l1, l2, l3, code, vals))
        return rows

    # 部门编号：部门索引中 小组名==部门名 的那一行（该行编号即部门编号）；
    # 预览时检查预算文件是否齐全也用同一个取法
    def _dept_code(self, analyzer, dept_name):
        dept_code = ''
        ddf = analyzer.index.dept_df
        if ddf is not None and not ddf.empty:
            m = (sc(ddf['部门']) == dept_name) & \
                (sc(ddf['小组']) == dept_name)
            if m.any():
                dept_code = str(ddf.loc[m, '编号'].iloc[0] or '').strip()
        return dept_code

    def generate(self, dept_name, year_month, analyzer, df_detail):
        # 财务年月序按账本数据动态推断：最早月份 → 所在财务年（上一年12月~当年11月），
        # 决定报表 12 个月份列（预算列/决算列/表头月份标签全部跟随）
        if analyzer.dept_ledger:
            self._fiscal_months_from(min(analyzer.dept_ledger)[0])
        # 先确保输出文件夹建好（第一次调 generate 时按「时间」建 202605费用执行 文件夹）
        os.makedirs(self._ensure_output_dir(year_month), exist_ok=True)
        dept_code = self._dept_code(analyzer, dept_name)
        filepath = os.path.join(
            self._ensure_output_dir(year_month),
            dept_file_name(dept_name, year_month, dept_code))
        # 同名文件已存在时：追加括号序号生成新文件（如 名字(1).xlsx），不覆盖、不报错
        if os.path.exists(filepath):
            base, ext = os.path.splitext(filepath)
            n = 1
            while os.path.exists(f"{base}({n}){ext}"):
                n += 1
            filepath = f"{base}({n}){ext}"

        wb = xlsxwriter.Workbook(filepath, {'strings_to_numbers': False})

        fmts = self._build_formats(wb)

        # 实际数据：账本是元，Sheet1 用万元，这里 ÷10000 转换单位
        actual = defaultdict(float)
        for (m, d, l1, l2, l3), amt in analyzer.dept_ledger.items():
            if d == dept_name:
                actual[(m, l1, l2, l3)] += amt / 10000

        # 预算读取（第三项=本年预计收入，单位万元；预算文件没有该数时保持空白；
        # 第四项=预算文件"费用占收入比"行的值（12个月+本年累计），该行照搬用）
        budget = {}
        budget_subjects = []
        income = None
        budget_ratio = [None] * 13
        l1_ratio = {}    # 预算文件合计行的 R 列值（费用占收入比）
        l2_ratio = {}    # 预算文件小计行的 R 列值
        sum_budget = {'l1': {}, 'l2': {}, 'total': None, 'sales': None, 'flat': {}}  # 合计/小计/总计/销售收入行的预算值（照搬用）
        bf = self._find_budget_file(dept_name, dept_code)
        if bf:
            try:
                (budget, budget_subjects, income, budget_ratio,
                 l1_ratio, l2_ratio, sum_budget) = self._read_budget(
                    bf, index=analyzer.index)
            except Exception as e:
                print(f"  [预算] {dept_name} 读取失败: {e}")
        else:
            print(f"  [预算] 未找到 {dept_name} 预算文件（{self.budget_dir}）")

        # ════════════════════════════════════════════
        # Sheet1 费用执行
        # ════════════════════════════════════════════
        ws1 = wb.add_worksheet(f"{year_month[:4]}费用执行")
        self._write_sheet1(ws1, dept_name, year_month, analyzer, actual,
                           budget, budget_subjects, income, budget_ratio,
                           l1_ratio, l2_ratio, sum_budget, fmts)

        # ════════════════════════════════════════════
        # Sheet2 费用汇总：行=三级科目，列=部门/小组×月份
        # ════════════════════════════════════════════
        ws2 = wb.add_worksheet("费用汇总")
        self._write_sheet2(ws2, dept_name, analyzer, budget, fmts,
                           flat_budget=sum_budget['flat'])

        # ════════════════════════════════════════════
        # Sheet3 费用明细：原始列全复制
        # ════════════════════════════════════════════
        ws3 = wb.add_worksheet("费用明细")
        self._write_sheet3(ws3, df_detail, fmts)

        wb.close()
        return filepath

    def _build_formats(self, wb):
        """模板样式：宋体12；返回全部格式 dict（Sheet1/Sheet2/Sheet3 共用）"""
        fmt_title = wb.add_format({'bold': True, 'font_size': 26, 'align': 'center',
                                    'valign': 'vcenter', 'font_name': '宋体'})
        fmt_h = wb.add_format({'bold': True, 'font_size': 12, 'align': 'center',
                                'valign': 'vcenter', 'border': 1, 'font_name': '宋体'})
        fmt_l1 = wb.add_format({'font_size': 12, 'align': 'left', 'valign': 'vcenter',
                                 'border': 1, 'font_name': '宋体'})
        fmt_l2 = wb.add_format({'font_size': 12, 'align': 'left', 'valign': 'vcenter',
                                 'border': 1, 'font_name': '宋体'})
        fmt_l3 = wb.add_format({'font_size': 12, 'align': 'left', 'valign': 'vcenter',
                                 'border': 1, 'font_name': '宋体'})
        fmt_code = wb.add_format({'font_size': 12, 'align': 'center', 'valign': 'vcenter',
                                   'border': 1, 'font_name': 'Times New Roman'})
        # 数值格式只控制显示（两位小数）；写入单元格的是原始数据（写表前仅
        # round 10 去浮点噪声，不截断真实位数——公式栏可见完整值）
        fmt_num = wb.add_format({'font_size': 12, 'align': 'right', 'valign': 'vcenter',
                                  'border': 1, 'num_format': '0.00', 'font_name': 'Times New Roman'})
        fmt_rate = wb.add_format({'font_size': 12, 'align': 'center', 'valign': 'vcenter',
                                   'border': 1, 'num_format': '0%', 'font_name': 'Times New Roman'})
        fmt_text = wb.add_format({'font_size': 12, 'align': 'left', 'valign': 'vcenter',
                                   'border': 1, 'font_name': '宋体'})
        # 表头合并格（仅"决算金额"用）：带边框，让决算金额格有线；
        # 注意：第5行其余格子保持无边框（补边框循环从第6行才开始）
        fmt_h_nb = wb.add_format({'bold': True, 'font_size': 12, 'align': 'center',
                                  'valign': 'vcenter', 'border': 1, 'font_name': '宋体'})
        # 无边框文本（Sheet1 第4行"本年预计收入"标签区：不画线）
        fmt_text_nb = wb.add_format({'font_size': 12, 'align': 'left', 'valign': 'vcenter',
                                     'font_name': '宋体'})
        # 无边框右对齐数字（第4行"本年预计收入"的数值：单位万元，与标签同行、不画线；
        # 精确到个位数，不带小数）
        fmt_num_nb = wb.add_format({'font_size': 12, 'align': 'right', 'valign': 'vcenter',
                                    'num_format': '0', 'font_name': 'Times New Roman'})
        # 灰色背景（合计行/底部行/Q-U列）
        GRAY = '#D9D9D9'
        fmt_gray = wb.add_format({'font_size': 12, 'align': 'left', 'valign': 'vcenter',
                                   'border': 1, 'bg_color': GRAY, 'font_name': '宋体'})
        fmt_gray_num = wb.add_format({'font_size': 12, 'align': 'right', 'valign': 'vcenter',
                                       'border': 1, 'bg_color': GRAY, 'num_format': '0.00',
                                       'font_name': 'Times New Roman'})
        fmt_gray_rate = wb.add_format({'font_size': 12, 'align': 'center', 'valign': 'vcenter',
                                        'border': 1, 'bg_color': GRAY, 'num_format': '0%',
                                        'font_name': 'Times New Roman'})
        # "费用占收入比"行的数值：小数形式（0.06 而不是 6%），取两位小数
        fmt_gray_ratio = wb.add_format({'font_size': 12, 'align': 'center', 'valign': 'vcenter',
                                        'border': 1, 'bg_color': GRAY, 'num_format': '0.00',
                                        'font_name': 'Times New Roman'})
        # 底部三行（总计/销售收入/费用占收入比）加粗版：所有字体加粗
        fmt_l1_bold = wb.add_format({'font_size': 12, 'bold': True, 'align': 'left',
                                     'valign': 'vcenter', 'border': 1, 'font_name': '宋体'})
        fmt_gray_bold = wb.add_format({'font_size': 12, 'bold': True, 'align': 'left',
                                       'valign': 'vcenter', 'border': 1, 'bg_color': GRAY,
                                       'font_name': '宋体'})
        fmt_gray_num_bold = wb.add_format({'font_size': 12, 'bold': True, 'align': 'right',
                                           'valign': 'vcenter', 'border': 1, 'bg_color': GRAY,
                                           'num_format': '0.00', 'font_name': 'Times New Roman'})
        fmt_gray_rate_bold = wb.add_format({'font_size': 12, 'bold': True, 'align': 'center',
                                            'valign': 'vcenter', 'border': 1, 'bg_color': GRAY,
                                            'num_format': '0%', 'font_name': 'Times New Roman'})
        fmt_gray_ratio_bold = wb.add_format({'font_size': 12, 'bold': True, 'align': 'center',
                                             'valign': 'vcenter', 'border': 1, 'bg_color': GRAY,
                                             'num_format': '0.00', 'font_name': 'Times New Roman'})
        fmt_acct_gray_bold = wb.add_format({'font_size': 12, 'bold': True, 'align': 'right',
                                            'valign': 'vcenter', 'border': 1, 'bg_color': GRAY,
                                            'num_format': '_(* #,##0.00_);_(* (#,##0.00);_(* "-"_);_(@_)',
                                            'font_name': 'Times New Roman'})
        fmt_rate0_gray_bold = wb.add_format({'font_size': 12, 'bold': True, 'align': 'center',
                                             'valign': 'vcenter', 'border': 1, 'bg_color': GRAY,
                                             'num_format': '0.00%;-0.00%;"-"',
                                             'font_name': 'Times New Roman'})
        # 表尾说明行（"注："/"前提条件说明："）：无边框、加粗，表格之外不画线
        fmt_note = wb.add_format({'font_size': 12, 'bold': True, 'align': 'left',
                                  'valign': 'vcenter', 'font_name': '宋体'})
        # 财务专用格式（会计格式）：无值的格置 0，显示为 "-"（合计行/小计行/
        # 单明细二级行/本年累计两列的无值格；灰色区域用带灰底的变体）
        fmt_acct = wb.add_format({'font_size': 12, 'align': 'right', 'valign': 'vcenter',
                                  'border': 1, 'num_format': '_(* #,##0.00_);_(* (#,##0.00);_(* "-"_);_(@_)',
                                  'font_name': 'Times New Roman'})
        fmt_acct_gray = wb.add_format({'font_size': 12, 'align': 'right', 'valign': 'vcenter',
                                       'border': 1, 'bg_color': GRAY,
                                       'num_format': '_(* #,##0.00_);_(* (#,##0.00);_(* "-"_);_(@_)',
                                       'font_name': 'Times New Roman'})
        # 完成率列（百分比）无值置 0 显示 "-"
        fmt_rate0 = wb.add_format({'font_size': 12, 'align': 'center', 'valign': 'vcenter',
                                   'border': 1, 'num_format': '0.00%;-0.00%;"-"',
                                   'font_name': 'Times New Roman'})
        fmt_rate0_gray = wb.add_format({'font_size': 12, 'align': 'center', 'valign': 'vcenter',
                                        'border': 1, 'bg_color': GRAY,
                                        'num_format': '0.00%;-0.00%;"-"',
                                        'font_name': 'Times New Roman'})
        # 空单元格的默认边框：通过 set_column 的默认格式应用，
        # 只作用于该列"没写过"的格子，已写内容/格式的格不受影响
        fmt_border = wb.add_format({'border': 1})
        # Sheet2 小组块交替色：浅青绿/浅黄绿（表头+数据整块上色，饱和度调低）
        BLUE = '#D6EDF1'
        YELLOW = '#F7F9EA'
        fmt_h_blue = wb.add_format({'bold': True, 'font_size': 12, 'align': 'center',
                                    'valign': 'vcenter', 'border': 1, 'bg_color': BLUE,
                                    'font_name': '宋体'})
        fmt_h_yellow = wb.add_format({'bold': True, 'font_size': 12, 'align': 'center',
                                      'valign': 'vcenter', 'border': 1, 'bg_color': YELLOW,
                                      'font_name': '宋体'})
        fmt_num_blue = wb.add_format({'font_size': 12, 'align': 'right', 'valign': 'vcenter',
                                      'border': 1, 'bg_color': BLUE, 'num_format': '#,##0.00',
                                      'font_name': 'Times New Roman'})
        fmt_num_yellow = wb.add_format({'font_size': 12, 'align': 'right', 'valign': 'vcenter',
                                        'border': 1, 'bg_color': YELLOW, 'num_format': '#,##0.00',
                                        'font_name': 'Times New Roman'})
        # Sheet2 无值格置 0 显示"-"（会计格式，带所属块的块色背景）
        fmt_acct_blue = wb.add_format({'font_size': 12, 'align': 'right', 'valign': 'vcenter',
                                       'border': 1, 'bg_color': BLUE,
                                       'num_format': '_(* #,##0.00_);_(* (#,##0.00);_(* "-"_);_(@_)',
                                       'font_name': 'Times New Roman'})
        fmt_acct_yellow = wb.add_format({'font_size': 12, 'align': 'right', 'valign': 'vcenter',
                                         'border': 1, 'bg_color': YELLOW,
                                         'num_format': '_(* #,##0.00_);_(* (#,##0.00);_(* "-"_);_(@_)',
                                         'font_name': 'Times New Roman'})
        # Sheet2 空白格的块色边框：没数据的格也跟所属小组块同色
        fmt_border_blue = wb.add_format({'border': 1, 'bg_color': BLUE})
        fmt_border_yellow = wb.add_format({'border': 1, 'bg_color': YELLOW})
        # Sheet2 金额单位是元（千分位两位小数），与 Sheet1 的万元格式(fmt_num)分开
        fmt_num_yuan = wb.add_format({'font_size': 12, 'align': 'right', 'valign': 'vcenter',
                                      'border': 1, 'num_format': '#,##0.00',
                                      'font_name': 'Times New Roman'})
        # 部门没有可用预算（无预算文件 / 找不到预算表 / 预算表整表为 0 或空）：
        # 预算列写 0 但用"零值不显示"的格式（第三段 0 留空），肉眼看到空白
        # （2026-11-09 用户要求：没有预算表时不要显示"-"）
        ZERO_HIDE = '0.00;-0.00;;'
        fmt_hide0 = wb.add_format({'font_size': 12, 'align': 'right', 'valign': 'vcenter',
                                   'border': 1, 'num_format': ZERO_HIDE,
                                   'font_name': 'Times New Roman'})
        fmt_hide0_gray = wb.add_format({'font_size': 12, 'align': 'right', 'valign': 'vcenter',
                                        'border': 1, 'bg_color': GRAY,
                                        'num_format': ZERO_HIDE,
                                        'font_name': 'Times New Roman'})
        return {
            'title': fmt_title, 'h': fmt_h, 'l1': fmt_l1, 'l2': fmt_l2, 'l3': fmt_l3,
            'code': fmt_code, 'num': fmt_num, 'rate': fmt_rate, 'text': fmt_text,
            'gray': fmt_gray, 'gray_num': fmt_gray_num, 'gray_rate': fmt_gray_rate,
            'gray_ratio': fmt_gray_ratio, 'acct': fmt_acct, 'acct_gray': fmt_acct_gray,
            'rate0': fmt_rate0, 'rate0_gray': fmt_rate0_gray,
            'l1_bold': fmt_l1_bold, 'gray_bold': fmt_gray_bold,
            'gray_num_bold': fmt_gray_num_bold, 'gray_rate_bold': fmt_gray_rate_bold,
            'gray_ratio_bold': fmt_gray_ratio_bold,
            'acct_gray_bold': fmt_acct_gray_bold, 'rate0_gray_bold': fmt_rate0_gray_bold,
            'note': fmt_note,
            'border': fmt_border, 'h_nb': fmt_h_nb,
            'text_nb': fmt_text_nb, 'num_nb': fmt_num_nb,
            'h_blue': fmt_h_blue, 'h_yellow': fmt_h_yellow,
            'num_blue': fmt_num_blue, 'num_yellow': fmt_num_yellow,
            'acct_blue': fmt_acct_blue, 'acct_yellow': fmt_acct_yellow,
            'num_yuan': fmt_num_yuan,
            'border_blue': fmt_border_blue, 'border_yellow': fmt_border_yellow,
            'hide0': fmt_hide0, 'hide0_gray': fmt_hide0_gray,
        }

    def _write_sheet2(self, ws2, dept_name, analyzer, budget, fmts, flat_budget=None):
        """Sheet2 费用汇总：行=三级科目，列=部门/小组×月份。
        不顶格：Excel第1行留空；表头两行：第2行=小组编号（跨月份列合并）+汇总列名
        （小组号+"汇总"），第3行=费用名称|总计|各月份；部门只有 1 个小组时
        不加小组汇总列；
        每块最左一列=该小组汇总（全部月份合计）；月份从左往右递减（最新在左）；
        相邻块 浅青绿/浅黄绿 交替（表头+数据整块上色）；最后一行=总计（每列求和）。
        单元格规则：决算有实际金额 → 填数据；决算没有但预算有金额 → 置 0 显示"-"；
        预算决算都没有 → 留空"""
        # ── 先纯计算：科目×组×月 账本、列块布局 ──
        subj_group_month = defaultdict(lambda: defaultdict(float))
        for (m, d, g, l1, l2, l3), amt in analyzer.group_ledger.items():
            if d == dept_name:
                subj_group_month[l3][(g, m)] += amt

        groups = sorted(analyzer.groups_by_dept.get(dept_name, set()))
        # 部门块 = 小组名==部门名 的本身行（如"六部"）；其余为小组块
        dept_group = dept_name if dept_name in groups else None
        team_groups = [g for g in groups if g != dept_group]

        # 组 → 编号（表头用纯编号显示）：部门索引 小组==组名 行的编号
        team_code = {}
        ddf = analyzer.index.dept_df
        if ddf is not None and not ddf.empty:
            for team, code in zip(sc(ddf['小组']),
                                  sc(ddf['编号'])):
                if team and code:
                    team_code.setdefault(team, code)

        # 月份 = 数据区间内全部月份（最早~最晚，无数据的月份也列出）；
        # 时间列从左往右递减：最新月份放最左边（如 202606 → 202601）
        all_ms = sorted({m for vals in subj_group_month.values() for (_g, m) in vals})
        month_range = []
        if all_ms:
            y, mo = int(all_ms[0][:4]), int(all_ms[0][4:])
            y1, mo1 = int(all_ms[-1][:4]), int(all_ms[-1][4:])
            while (y, mo) <= (y1, mo1):
                month_range.append(f"{y}{mo:02d}")
                mo += 1
                if mo > 12:
                    y, mo = y + 1, 1
        month_range.reverse()

        # 列块：[(组名, 显示编号, 月份列表), ...]，部门块最前
        col_groups = []
        if dept_group:
            col_groups.append((dept_group, team_code.get(dept_group, dept_group), month_range))
        for g in team_groups:
            col_groups.append((g, team_code.get(g, g), month_range))

        # 部门只有 1 个小组（无其他小组块）时不加小组汇总列
        has_sum = len(col_groups) >= 2
        sum_w = 1 if has_sum else 0   # 每块汇总列宽度（0 或 1）

        # 每列所属块的边框色：空白格跟块上色（列2起每块连续，蓝/黄交替；
        # 每块 = [1列小组汇总] + 月份列）
        col_color = {}
        col2 = 2
        for bi, (g, code, ms) in enumerate(col_groups):
            n = len(ms) if ms else 1
            f = fmts['border_blue'] if bi % 2 == 0 else fmts['border_yellow']
            for c in range(col2, col2 + n + sum_w):
                col_color[c] = f
            col2 += n + sum_w

        # ── 再写表：表头 → 科目行 → 总计行 → 补边框/列宽 ──
        # 记录已写格：表头行~最后一行所有格子（含空白）统一补边框
        w2 = set()
        # 不顶格：内容整体从第2行（0基第1行）开始写，第1行留空
        ROW_OFF = 1

        def wr2(r, c, v, fmt):
            w2.add((r + ROW_OFF, c))
            ws2.write(r + ROW_OFF, c, v, fmt)

        def mr2(r1, c1, r2, c2, v, fmt):
            for i in range(r1, r2 + 1):
                for j in range(c1, c2 + 1):
                    w2.add((i + ROW_OFF, j))
            ws2.merge_range(r1 + ROW_OFF, c1, r2 + ROW_OFF, c2, v, fmt)

        # ── 表头（第1行=小组编号跨列合并；第2行=费用名称|总计|小组汇总|月份）──
        # 费用名称/总计 在第二行；小组汇总表头也在第二行（编号合并区下方）；
        # 编号合并覆盖 [汇总列+月份列]；列0/1 留给费用名称/总计
        col = 2
        for bi, (g, code, ms) in enumerate(col_groups):
            n = len(ms) if ms else 1
            hfmt = fmts['h_blue'] if bi % 2 == 0 else fmts['h_yellow']
            # 小组编号合并（第2行表头，带块色）：覆盖小组汇总列 + 月份列
            if n + sum_w > 1:
                mr2(0, col, 0, col + n - 1 + sum_w, code, hfmt)
            else:
                wr2(0, col, code, hfmt)
            if has_sum:
                # 小组汇总列（第2行，编号合并区下方）：列名 = 小组编号 + "汇总"
                wr2(1, col, f"{code}汇总", hfmt)
            for i, m in enumerate(ms):
                wr2(1, col + sum_w + i, m, hfmt)
            col += n + sum_w
        wr2(1, 0, '费用名称', fmts['h'])
        wr2(1, 1, '总计', fmts['h'])

        # ── 科目行（第2行表头下方起），块内数字用块颜色 ──
        # 行序=科目索引的行序；索引里没有的科目排在最后
        subj_totals = {l3: sum(v.values()) for l3, v in subj_group_month.items()}
        l3_order = {}
        sdf = analyzer.index.subj_df
        if sdf is not None and not sdf.empty and '三级科目' in sdf.columns:
            for i, r in sdf.iterrows():
                nm = str(r.get('三级科目', '')).strip()
                if nm and nm not in l3_order:
                    l3_order[nm] = i
        # 月份 → 预算下标（预算12个月存在 vals[0..11]）
        month_idx = {ym: i for i, (ym, _) in enumerate(self.MONTH_LABELS)}
        rr = 2
        for l3 in sorted(subj_totals, key=lambda x: l3_order.get(x, 10 ** 9)):
            wr2(rr, 0, l3, fmts['text'])
            total = 0.0
            col = 2
            bvals = budget.get(l3)   # 该科目预算：12个月 + 本年累计
            # 一级平铺科目（预算文件只有一级名称，如"低值易耗品"）：预算值
            # 存在 sum_budget['flat']，按三级名查 budget 查不到时用它兜底，
            # 否则"预算有、决算无"的月份会留空而不是显示"-"（2026-11-06 修复）
            if bvals is None:
                bvals = (flat_budget or {}).get(l3)
            for bi, (g, code, ms) in enumerate(col_groups):
                nfmt = fmts['num_blue'] if bi % 2 == 0 else fmts['num_yellow']
                # 置 0 格（预算有、决算无）用财务格式显示"-"（带所属块的块色背景）
                zfmt = fmts['acct_blue'] if bi % 2 == 0 else fmts['acct_yellow']
                if has_sum:
                    # 小组汇总列（该组全部月份合计，按各格显示值累加与总计列口径一致）；
                    # 无金额时按科目预算判断：有预算 → 置 0 显示"-"，没有 → 留空
                    gv = sum(round(subj_group_month[l3].get((g, m), 0), 2) for m in ms)
                    if gv:
                        wr2(rr, col, round(gv, 2), nfmt)
                    else:
                        bq = (bvals[12] if bvals and len(bvals) > 12 else 0.0) or 0.0
                        if bq:
                            wr2(rr, col, 0, zfmt)
                    col += 1
                for m in ms:
                    v = subj_group_month[l3].get((g, m), 0)
                    if v:
                        wr2(rr, col, round(v, 2), nfmt)
                        total += round(v, 2)
                    else:
                        # 决算没用到：预算该月有金额 → 置 0 显示"-"；
                        # 预算也没有 → 留空（补边框循环自动填块色空底）
                        mi = month_idx.get(m)
                        b = (bvals[mi] if bvals and mi is not None
                             and len(bvals) > mi else 0.0) or 0.0
                        if b:
                            wr2(rr, col, 0, zfmt)
                    col += 1
            wr2(rr, 1, round(total, 2), fmts['num_yuan'])
            rr += 1

        # ── 总计行（最后一行）：每列求和 ──
        ncols = col   # 总列数（2 + Σ块列数）
        col_totals = [0.0] * ncols
        month_sum = 0.0   # 全部月份列显示值之和（= 各科目行"总计"列之和，不含汇总列）
        for l3 in subj_totals:
            col = 2
            for g, code, ms in col_groups:
                if has_sum:
                    # 小组汇总列 = 该块各月显示值之和（与月份列总计完全一致）
                    col_totals[col] += sum(
                        round(subj_group_month[l3].get((g, m), 0), 2) for m in ms)
                    col += 1
                for m in ms:
                    # 按各格显示值(保留2位)累加，保证"总计 = 各格之和"无舍入差
                    v = round(subj_group_month[l3].get((g, m), 0), 2)
                    col_totals[col] += v
                    month_sum += v
                    col += 1
        wr2(rr, 0, '总计', fmts['h'])
        # 总计行的 0 值也按财务格式显示"-"；
        # 总数列 = 各科目行"总计"列之和（只含月份列，汇总列是各月合计不重复计入）
        t1 = round(month_sum, 2)
        wr2(rr, 1, t1, fmts['num_yuan'] if t1 else fmts['acct'])
        for c in range(2, ncols):
            tv = round(col_totals[c], 2)
            wr2(rr, c, tv, fmts['num_yuan'] if tv else fmts['acct'])
        rr += 1

        # 补边框：表头行 ~ 最后一行（偏移 ROW_OFF 后从 Excel 第2行起），
        # 列0 ~ 总列数-1，空白格也画线；Excel第1行完全留空不动
        # （不画线不上色，颜色从第2行开始）；
        # 块内的空白格用块色（无数据月份/科目在块内自动带色）；
        # 已登记(w2)的格子不重写，避免覆盖表头/数字
        for r2 in range(ROW_OFF, rr + 1):
            for c2 in range(0, ncols):
                if (r2, c2) not in w2:
                    ws2.write(r2, c2, '', col_color.get(c2, fmts['border']))

        # 单元格调大：列宽加宽，行高统一 18
        ws2.set_column(0, 0, 24)
        ws2.set_column(1, 1, 14)
        for c in range(2, ncols):
            ws2.set_column(c, c, 13)
        ws2.set_default_row(18)

    def _write_sheet3(self, ws3, df_detail, fmts):
        """Sheet3 费用明细：原始列全复制（无标题，表头从第1行开始）"""
        if df_detail is not None and not df_detail.empty:
            cols = [c for c in df_detail.columns if not str(c).startswith('_')]
            for j, c in enumerate(cols):
                ws3.write(0, j, str(c), fmts['h'])
            rr = 1
            for _, row in df_detail.iterrows():
                for j, c in enumerate(cols):
                    ws3.write(rr, j, row.get(c, ''), fmts['text'])
                rr += 1
            for j in range(len(cols)):
                ws3.set_column(j, j, 16)
        else:
            ws3.write(0, 0, '(无明细数据)', fmts['text'])

    def _write_sheet1(self, ws, dept_name, year_month, analyzer, actual,
                      budget, budget_subjects, income, budget_ratio,
                      l1_ratio, l2_ratio, sum_budget, fmts):
        """动态科目行 + 模板合并逻辑 + 样式。
        编排器：算列布局/写表闭包，科目行计算/表头/数据行/收尾 拆给子方法。"""
        # 决算列只写到生成月份：预算列12个月全保留；决算（实际金额/完成率）
        # 只生成窗口起点~生成月份的列，未到月份的决算列不生成；
        # 本年累计/累计完成率列紧随决算区末尾（动态列号）
        active = [(ym, label) for ym, label in self.MONTH_LABELS if ym <= year_month]
        n_act = len(active)
        DEC_START = COL_DEC_START
        cum_c = DEC_START + n_act * 2   # 本年累计（实际）
        cum_r_c = cum_c + 1             # 累计完成率
        last_col = cum_r_c              # 补边框/列宽的最大列

        # 记录数据区已写的格子：边框只画在数据区（一级科目行~费用占收入比行），
        # 区域内空白格最后统一补边框，区域外（标题/表头）不画线
        written_cells = set()

        # 本部门有没有预算数据（没有预算文件 / 预算表读不出内容 / 读取失败 → False）。
        # 为 False 时预算列 E~P、本年累计预算列 Q、费用占收入比 R、完成率一律留空，
        # 不写 0（0 会被会计格式显示成"-"）：用户 2026-11-06 要求"预算文件为空或者
        # 没有预算文件都要计算实际费用执行情况，只不过把预算空出来"。
        # 实际金额照常按账本计算，与有没有预算文件无关。
        def _any_val(vals):
            # 只有出现非 0 数值才算"有预算"：整表空白/整表 0 都按没有预算处理，
            # 预算列写 0 但不显示（2026-11-09 用户要求：没有预算不要显示"-"）
            return bool(vals) and any(v is not None and v != 0 for v in vals)

        has_budget = (
            any(_any_val(v) for v in budget.values())
            or any(_any_val(v) for v in sum_budget['l1'].values())
            or any(_any_val(v) for v in sum_budget['l2'].values())
            or _any_val(sum_budget['total'])
            or _any_val(sum_budget['sales'])
            or any(_any_val(v) for v in sum_budget['flat'].values())
            or (budget_ratio is not None
                and any(v is not None and v != 0 for v in budget_ratio)))

        # 生成月份及以前有没有费用明细行（账本键 = (月份, 一级, 二级, 三级)）。
        # 为 False 时表尾加一行"本部门本期没有费用明细。"（2026-11-06 用户拍板：
        # 空表口径按生成月份为准——整期无明细、或明细都落在生成月份之后，都算）。
        has_window_rows = any(m <= year_month for (m, _l1, _l2, _l3) in actual)

        def wr(r, c, v, fmt):
            written_cells.add((r, c))
            ws.write(r, c, v, fmt)

        def mr(r1, c1, r2, c2, v, fmt):
            for i in range(r1, r2 + 1):
                for j in range(c1, c2 + 1):
                    written_cells.add((i, j))
            ws.merge_range(r1, c1, r2, c2, v, fmt)

        # 金额口径：实际=账本万元（÷10000 转换），预算=预算文件当月列，累计=预算文件累计列
        def month_amt(keys, m):
            return sum(actual.get((m, k[0], k[1], k[2]), 0.0) for k in keys)

        def budget_amt(keys, m):
            # 整个部门没有预算数据：留空（不返回 0，避免合计/小计行写 0 显示"-"）
            if not has_budget:
                return None
            # 单科目：直接取预算文件该科目当月原值（文件空白为 None，生成时留空）
            vals = budget.get(keys[0][2]) if len(keys) == 1 else None
            if vals is not None:
                for i, (ym, _) in enumerate(self.MONTH_LABELS):
                    if ym == m:
                        return vals[i] if i < len(vals) else None
                return None
            total = 0.0
            for k in keys:
                vals = budget.get(k[2])
                if vals:
                    for i, (ym, _) in enumerate(self.MONTH_LABELS):
                        if ym == m:
                            total += vals[i] if i < len(vals) and vals[i] is not None else 0.0
            return total

        def budget_total(keys):
            # 整个部门没有预算数据：留空（不返回 0）
            if not has_budget:
                return None
            # 单科目：直接取预算文件该科目本年累计列原值（文件空白为 None，留空）
            vals = budget.get(keys[0][2]) if len(keys) == 1 else None
            if vals is not None:
                return vals[12] if len(vals) > 12 else None
            total = 0.0
            for k in keys:
                vals = budget.get(k[2])
                if vals:
                    total += vals[12] if len(vals) > 12 and vals[12] is not None \
                        else sum(v for v in vals if v is not None)
            return total

        # 一行写满：预算12个月 + 决算区（实际金额/完成率）+ 本年累计/累计完成率 + Q/R 灰格
        # 通用规则：金额为 0 的格全部用财务格式显示"-"（预算列/决算区/Q 列都是）
        # 预算列（E~P）与预算文件逐格一致：文件空白（None）留空不置 0（灰行
        #   铺灰底空），0 用财务格式显示"-"，非 0 照搬数值；
        #   bvals：合计/小计/总计/销售收入/二级本身行/平铺行的预算值列表
        #   （照搬预算文件该行，不自己算）；bvals 为 None 的明细行按科目逐月
        #   取原值（budget_amt：单科目保留文件空白为 None，多科目聚合 None 当 0）
        # 决算区：预算金额非 0 但实际为 0 → 实际金额置 0 显示"-"，完成率算出 0%
        # gray：灰色区域行（一级合计/总计/销售收入/费用占收入比），无值格铺灰底；
        # Q 列（预算本年累计）：文件空白留灰底空、0 显示"-"、非 0 写数值
        # bold：底部三行（总计/销售收入/费用占收入比）所有字体加粗
        def write_row(r, keys, num_fmt=fmts['num'], rate_fmt=fmts['rate'],
                      fill_zero=False, gray=False, bold=False, ratio=None, bvals=None):
            if bold:
                num_fmt = fmts['gray_num_bold']
                rate_fmt = fmts['gray_rate_bold']
                acct0 = fmts['acct_gray_bold']
                rate0 = fmts['rate0_gray_bold']
            else:
                acct0 = fmts['acct_gray'] if gray else fmts['acct']
                rate0 = fmts['rate0_gray'] if gray else fmts['rate0']
            # 没有可用预算时预算列写 0 但隐藏显示（2026-11-09 用户要求）
            hide0 = fmts['hide0_gray'] if (gray or bold) else fmts['hide0']
            b_total = (bvals[12] if len(bvals) > 12 else None) if bvals is not None \
                else budget_total(keys)
            a_total = 0.0

            # 第 i 个月（月序）的预算值：照搬行取文件值（空白 None），明细行计算
            def bval(i, ym):
                if bvals is not None:
                    return bvals[i] if i < len(bvals) else None
                return budget_amt(keys, ym)

            # 预算列12个月全保留（每月一列）：与预算文件逐格一致——
            # 文件空白（None）留空不置 0（灰行铺灰底空），0 用财务格式
            # 显示"-"，非 0 写数值（照搬行和明细行同一套规则）
            for i, (ym, _) in enumerate(self.MONTH_LABELS):
                bc = self.MONTH_COLS[ym][0]
                if not has_budget:
                    # 没有可用预算：写 0 但显示空白（替代原来的"-"/留空）
                    wr(r, bc, 0, hide0)
                    continue
                b = bval(i, ym)
                if b is None:
                    if gray:
                        wr(r, bc, '', fmts['gray_num'])
                    continue
                if b:
                    # 写原值不截断位数（round 10 只除浮点累加噪声，保留实际位数）
                    wr(r, bc, round(b, 10), num_fmt)
                else:
                    wr(r, bc, 0, acct0)
            # 决算列只到生成月份（实际金额+完成率），未到月份不生成；
            # 照搬行完成率分母也用文件值（与预算列显示一致）
            for i, (ym, _) in enumerate(active):
                ac = DEC_START + i * 2
                b = bval(i, ym)
                a = month_amt(keys, ym)
                if a:
                    wr(r, ac, round(a, 10), num_fmt)
                    wr(r, ac + 1, round(a / b, 4) if b else '', rate_fmt)
                elif b:
                    # 预算有金额但实际没有发生：实际金额置 0（会计格式显示"-"），
                    # 完成率正常算是 0，用 rate 格式显示"0%"（rate0 格式会显示横线）
                    wr(r, ac, 0, acct0)
                    wr(r, ac + 1, 0, rate_fmt)
                elif fill_zero:
                    wr(r, ac, 0, acct0)
                    # 没有预算数据 → 完成率无分母，留空（不写 0 显示"-"）
                    wr(r, ac + 1, 0 if has_budget else '', rate0)
                elif gray:
                    wr(r, ac, '', fmts['gray_num'])
                    wr(r, ac + 1, '', fmts['gray_rate'])
                a_total += a
            # Q-U列（0-based 16-20）灰色背景：Q列（预算本年累计）与预算文件
            # 逐格一致——文件空白留灰底空、0 用财务格式显示"-"、非 0 写数值；
            # 没有可用预算时写 0 但隐藏显示（肉眼空白）
            if not has_budget:
                wr(r, COL_BUDGET_TOTAL, 0, fmts['hide0_gray'])
            elif b_total is None:
                wr(r, COL_BUDGET_TOTAL, '', fmts['gray_num'])
            elif b_total:
                wr(r, COL_BUDGET_TOTAL, round(b_total, 10), fmts['gray_num'])
            else:
                wr(r, COL_BUDGET_TOTAL, 0, fmts['acct_gray'])
            # R列（费用占收入比）灰色背景：预算文件有该行占比值则照搬，
            # 否则置0行显示"-"，其余灰底空；没有可用预算时保持空白
            if not has_budget:
                wr(r, COL_RATIO, '', fmts['gray_num'])
            elif ratio is not None:
                wr(r, COL_RATIO, ratio, fmts['gray_ratio'])
            elif fill_zero and has_budget:
                wr(r, COL_RATIO, 0, fmts['acct_gray'])
            else:
                wr(r, COL_RATIO, '', fmts['gray_num'])
            # 本年累计（实际）：所有行无值置0显示"-"；累计完成率：置0行显示"-"，灰行灰底空
            if a_total:
                wr(r, cum_c, round(a_total, 10), num_fmt)
                wr(r, cum_r_c, round(a_total / b_total, 4) if b_total else '', rate_fmt)
            elif b_total:
                # 全年预算有金额但实际为 0：本年累计金额置 0，累计完成率显示 0%
                wr(r, cum_c, 0, acct0)
                wr(r, cum_r_c, 0, rate_fmt)
            else:
                wr(r, cum_c, 0, acct0)
                if fill_zero and has_budget:
                    wr(r, cum_r_c, 0, rate0)
                elif gray:
                    wr(r, cum_r_c, '', fmts['gray_rate'])

        # 灰色区域铺底（销售收入/费用占收入比行专用）：E 列~表格最后的无值格铺灰底，
        # Q/AH（本年累计列）无值置 0 显示"-"；只填还没写过的格，不覆盖已有值；
        # 这两行属于加粗三行之一，铺底格式全部用加粗版
        def gray_fill(r):
            for c in range(COL_BUDGET_START, COL_DEC_START):
                if (r, c) not in written_cells:
                    # 没有可用预算 → 写 0 但隐藏显示（肉眼空白）
                    wr(r, c, 0 if not has_budget else '',
                       fmts['hide0_gray'] if not has_budget else fmts['gray_num_bold'])
            for i in range(len(active)):
                c = DEC_START + i * 2
                if (r, c) not in written_cells:
                    wr(r, c, '', fmts['gray_num_bold'])
                if (r, c + 1) not in written_cells:
                    wr(r, c + 1, '', fmts['gray_rate_bold'])
            if (r, COL_BUDGET_TOTAL) not in written_cells:
                # 没有可用预算 → 写 0 但隐藏显示；有预算时无值置 0 显示"-"
                wr(r, COL_BUDGET_TOTAL, 0,
                   fmts['hide0_gray'] if not has_budget else fmts['acct_gray_bold'])
            if (r, cum_c) not in written_cells:
                wr(r, cum_c, 0, fmts['acct_gray_bold'])
            if (r, cum_r_c) not in written_cells:
                wr(r, cum_r_c, '', fmts['gray_rate_bold'])
            if (r, COL_RATIO) not in written_cells:
                wr(r, COL_RATIO, '', fmts['gray_num_bold'])

        # 1) 科目行序列（纯计算）：预算文件科目 + 科目索引科目
        #    先按编号归并预算：同一 code 与索引合成一科，行定义以索引为准
        budget, budget_subjects, actual = self._merge_budget_by_code(
            analyzer, budget, budget_subjects, actual)
        line_items, l2_keys, l1_keys, all_keys = self._sheet1_line_items(
            analyzer, budget, budget_subjects)
        # 2) 标题 + 表头
        self._sheet1_write_headers(ws, year_month, income, active, n_act, DEC_START,
                                   cum_c, cum_r_c, wr, mr, fmts)
        # 3) 数据行
        state = self._sheet1_write_data_rows(
            ws, dept_name, line_items, l2_keys, l1_keys, all_keys, income,
            budget_ratio, l1_ratio, l2_ratio, sum_budget, has_budget, write_row,
            gray_fill, budget_amt, budget_total, wr, mr, fmts)
        # 4) 一级/二级纵向合并 + 补边框 + 列宽
        self._sheet1_finalize(ws, state, last_col, n_act, DEC_START, cum_c, cum_r_c,
                              written_cells, mr, fmts)
        # 5) 表尾说明（A 列，加粗无边框）：复刻预算文件尾部的"注："/"前提条件说明："；
        #    生成月份及以前没有费用明细的，在"注"与"前提条件说明："之间多一行提示
        r = state['last_r']
        wr(r, COL_L1, '注：特别情况请在备注中进行说明', fmts['note'])
        if not has_window_rows:
            wr(r + 1, COL_L1, '本部门本期没有费用明细。', fmts['note'])
            r += 1
        wr(r + 1, COL_L1, '前提条件说明：', fmts['note'])
        # ── 科目行结构：预算文件的科目 + 科目索引科目（预算没有的补上）──
        # 二级本身行（l3==l2，如"租赁费|租赁费"）不再在三级列重复出现：
        # 名称只在二级列(B)出现一次，三级列写"小计"，编号记入二级行的序号列(D)；
        # 本身行的预算/实际金额并入该二级的"小计"行
    # ── Sheet1 科目行序列：预算文件科目 + 科目索引科目（预算没有的补上）──
    def _merge_budget_by_code(self, analyzer, budget, budget_subjects, actual=None):
        """按科目编号归并预算科目：预算行与索引行同一 code 合成一科，
        行定义（名称+层级）以索引为准，预算金额累加到索引名下；
        索引没有的编号沿用预算文件的名称层级；无编号科目按名称原样保留。
        预算/实际金额都按编号归并：预算金额按 code 累加到索引名；
        账本里按预算文件名归集的金额（如"验厂费"，预算文件该行自带编号 26）
        挪到编号对应的索引名（"审核费"）下——报表行名以索引为准，取数直接对上。
        返回 (归并后的 budget, budget_subjects, actual)"""
        if not budget:
            return budget, budget_subjects, actual
        # 预算行也走统一解析器。特别是“三级为空、二级=电子设备、编号=3203”
        # 这类本身行必须按编号还原到完整索引路径，不能留在错误层级。
        new_subjects, seen, nb = [], set(), {}
        for l1, l2, l3, code in budget_subjects:
            resolved = analyzer.index.resolve_budget_row(l1, l2, l3, code)
            subject = resolved['record']
            if subject:
                rl1, rl2, rl3, rcode = subject[:4]
                row = (rl1, rl2, rl3, rcode)
                key = rl3
            else:
                # 编号异常时保持预算文件原貌用于显示；不能偷偷并进一个索引科目。
                row = (l1, l2, l3, code)
                key = l3
            if row not in seen:
                seen.add(row)
                new_subjects.append(row)
            vals = budget.get(l3)
            if vals:
                out = nb.setdefault(key, [None] * len(vals))
                for i, value in enumerate(vals):
                    if value is not None:
                        out[i] = (out[i] or 0.0) + value
        # 明细账在 Analyzer 中已经保存了解析成功时的完整科目身份，不能再按
        # 预算文件名称二次改写，否则编号重复会使预算和实际落到不同的科目。
        return nb, new_subjects, actual

    def _sheet1_line_items(self, analyzer, budget, budget_subjects):
        """纯计算：科目行序列 + 各层级 keys。返回 (line_items, l2_keys, l1_keys, all_keys)"""
        subj_map = analyzer.index.all_subjects()   # (l1,l2,l3,code,note,ctrl) 列表
        # 备注：从科目索引表按三级科目取（与 note/ctrl 同源；同名多行时后者覆盖）
        rmap = {}
        sdf = analyzer.index.subj_df
        # 显示顺序：按科目索引表的行序（即编号顺序）排一级/二级/明细；
        # 索引里没有的（预算文件独有科目）排最后兜底
        l1_order = {}
        l2_order = {}
        l3_order = {}
        if sdf is not None and not sdf.empty:
            for i, r in sdf.iterrows():
                l1r = str(r.get('一级科目', '')).strip()
                l2r = str(r.get('二级科目', '')).strip()
                l3r = str(r.get('三级科目', '')).strip()
                if l3r:
                    rmap[l3r] = str(r.get('备注', '')).strip()
                if l1r and l1r not in l1_order:
                    l1_order[l1r] = i
                if l2r and (l1r, l2r) not in l2_order:
                    l2_order[(l1r, l2r)] = i
                if l3r and (l1r, l2r, l3r) not in l3_order:
                    l3_order[(l1r, l2r, l3r)] = i
        l1_map = {}
        l2_code = {}   # (l1, l2) → 二级编号（由本身行带出）
        # 先加预算文件的科目行（保持模板层级顺序）
        for (l1, l2, l3, code) in budget_subjects:
            if not l1:
                continue
            info = analyzer.index.subject_info(l3) or ('', '', '', '', '', '')
            note = info[4] if len(info) > 4 else ''
            ctrl = info[5] if len(info) > 5 else ''
            if l3 == l2 and l2 != l1:
                # 二级本身行：只保留"存在"标记（空明细列表），编号记下，金额并进小计行
                if code:
                    l2_code[(l1, l2)] = code
                l1_map.setdefault(l1, {}).setdefault(l2, [])
                continue
            # 同一科目下重复的三级科目（科目索引文件里本身就有同名重复行，如 餐费×2）：
            # 只留一行，金额在账本/预算字典里本就按科目名汇总，合并后自动算到一个科目里
            key = l2 if l2 else l1
            items = l1_map.setdefault(l1, {}).setdefault(key, [])
            if not any(it[0] == l3 for it in items):
                items.append((l3, code, note, ctrl, rmap.get(l3, '')))
        # 再加科目索引中预算文件没有的科目
        for (l1, l2, l3, code, note, ctrl) in subj_map:
            if l3 in budget:
                continue
            if l3 == l2 and l2 != l1:
                if code:
                    l2_code[(l1, l2)] = code
                l1_map.setdefault(l1, {}).setdefault(l2, [])
                continue
            items = l1_map.setdefault(l1, {}).setdefault(l2, [])
            if not any(it[0] == l3 for it in items):
                items.append((l3, code, note, ctrl, rmap.get(l3, '')))

        # 行序列
        line_items = []
        l2_keys = {}
        l1_keys = {}
        all_keys = []

        def l1_key(x):
            return l1_order.get(x, 10 ** 9)

        def l3_key(item, l1, l2):
            return l3_order.get((l1, l2, item[0]), 10 ** 9)

        for l1 in sorted(l1_map.keys(), key=l1_key):
            l2s = l1_map[l1]
            # 先收集该一级的行并统计明细行数：
            # 只对应一行明细数据的一级科目不生成"合计"行
            l1_lines = []
            n_detail = 0
            for l2 in sorted(l2s.keys(), key=lambda x: l2_order.get((l1, x), 10 ** 9)):
                items = l2s[l2]
                if l2 == l1:
                    # 一级本身行（l2==l1 的平铺科目）：沿用原逻辑，不生成"小计"行
                    for (l3, code, note, ctrl, remark) in sorted(items, key=lambda x: l3_key(x, l1, l2)):
                        key = (l1, l2, l3)
                        l1_lines.append(('detail', l1, l2, l3, code, note, ctrl, remark, [key]))
                        l2_keys.setdefault((l1, l2), []).append(key)
                        l1_keys.setdefault(l1, []).append(key)
                        all_keys.append(key)
                        n_detail += 1
                    continue
                # 二级行：三级列写"小计"，编号写入序号列(D)。
                # 只有该二级下三级科目数 > 1 时才写小计行；只有一个三级科目时
                # 不写小计，二级本身行的金额并入唯一科目行（detail 的 keys 带上 self_key）；
                # 纯二级本身行（l3==l2 且无三级子科目，如"能源费|能源费"编号10）：
                # 本身行就是唯一科目，也要小计行显示名称+编号，金额从本身行键取
                self_key = (l1, l2, l2)
                has_sub_total = len(items) > 1
                if not items:
                    has_sub_total = True
                if has_sub_total:
                    # pure=True：纯二级本身行（无三级子科目），三级列留空不写"小计"
                    l1_lines.append(('l2_sub', l1, l2, l2_code.get((l1, l2), ''), not items))
                for (l3, code, note, ctrl, remark) in sorted(items, key=lambda x: l3_key(x, l1, l2)):
                    key = (l1, l2, l3)
                    dkeys = [key] if has_sub_total else [self_key, key]
                    l1_lines.append(('detail', l1, l2, l3, code, note, ctrl, remark, dkeys))
                    l2_keys.setdefault((l1, l2), []).append(key)
                    l1_keys.setdefault(l1, []).append(key)
                    all_keys.append(key)
                    n_detail += 1
                l2_keys.setdefault((l1, l2), []).insert(0, self_key)
                l1_keys.setdefault(l1, []).append(self_key)
                all_keys.append(self_key)
            if n_detail > 1:
                line_items.append(('l1_tot', l1))
            line_items.extend(l1_lines)
        line_items.append(('total',))
        line_items.append(('sales',))
        line_items.append(('ratio',))
        return line_items, l2_keys, l1_keys, all_keys

    # ── Sheet1 标题 + 表头（标题行/收入行/决算金额/表头两行）──
    def _sheet1_write_headers(self, ws, year_month, income, active, n_act, DEC_START,
                              cum_c, cum_r_c, wr, mr, fmts):

        # ── 标题（第1行）：年份+费用执行表，宋体26号，合并 A-Q 列 ──
        # 年份取自 year_month 前4位（如 202605 → 2026费用执行表）
        ws.merge_range(ROW_TITLE, COL_L1, ROW_TITLE, COL_BUDGET_TOTAL,
                       f"{year_month[:4]}费用执行表", fmts['title'])
        ws.set_row(ROW_TITLE, 40)
        ws.write(ROW_INCOME, COL_L1, "本年预计收入", fmts['text_nb'])
        # 本年预计收入：预算文件读来的数值（单位万元），预算文件没有该数时留空
        if income is not None:
            ws.write(ROW_INCOME, COL_L2, income, fmts['num_nb'])
        ws.write(ROW_INCOME, COL_BUDGET_TOTAL, "单位：万元", fmts['text_nb'])
        # 决算金额合并标题：从决算区起点一直到表格最后一列（本年累计/累计完成率）
        ws.merge_range(ROW_DEC_HDR, DEC_START, ROW_DEC_HDR, cum_r_c,
                       "决算金额", fmts['h_nb'])

        # 表头第6、7行：科目四列（一级/二级/三级科目、序号）、费用占收入比/管控部门/
        # 科目说明/备注、本年累计/累计完成率 全部跨两行合并成一格，
        # mr 会把两行的格都登记进 written_cells，补边框循环不会覆盖
        for c, h in [(COL_L1, '一级科目'), (COL_L2, '二级科目'), (COL_L3, '三级科目'), (COL_NO, '序号'),
                     (COL_RATIO, '费用占\n收入比'), (COL_CTRL, '管控部门'), (COL_NOTE, '科目说明'),
                     (COL_REMARK, '备注'), (cum_c, '本年累计'), (cum_r_c, '累计\n完成率')]:
            mr(ROW_HDR1, c, ROW_HDR2, c, h, fmts['h'])
        mr(ROW_HDR1, COL_BUDGET_START, ROW_HDR1, COL_BUDGET_TOTAL, '预算金额', fmts['h'])
        # 预算列12个月全保留
        for i, (ym, label) in enumerate(self.MONTH_LABELS):
            wr(ROW_HDR2, COL_BUDGET_START + i, label, fmts['h'])
        wr(ROW_HDR2, COL_BUDGET_TOTAL, '本年累计', fmts['h'])
        # 决算列只到生成月份：月份标签/实际金额/完成率 都只生成已发生的月份
        for i, (ym, label) in enumerate(active):
            mr(ROW_HDR1, DEC_START + i * 2, ROW_HDR1, DEC_START + i * 2 + 1, label, fmts['h'])
        for i, (ym, label) in enumerate(active):
            wr(ROW_HDR2, DEC_START + i * 2, '实际金额', fmts['h'])
            wr(ROW_HDR2, DEC_START + i * 2 + 1, '完成率', fmts['h'])
        ws.set_row(ROW_HDR1, 30)
        ws.set_row(ROW_HDR2, 18)

    # ── Sheet1 数据行（一级合计/小计/明细/总计/销售收入/费用占收入比）──
    # 返回各一级起止行/二级起止行/尾部起点/最后行号，供纵向合并与补边框使用
    def _sheet1_write_data_rows(self, ws, dept_name, line_items, l2_keys, l1_keys, all_keys,
                                income, budget_ratio, l1_ratio, l2_ratio, sum_budget,
                                has_budget, write_row, gray_fill, budget_amt, budget_total,
                                wr, mr, fmts):
        # ── 数据行 ──
        r = ROW_DATA0
        l1_start, l1_end = {}, {}
        prev_l1 = ''
        l2_rows = {}
        gray_rows = set()   # 灰色背景行（一级合计/总计/销售收入/费用占收入比）
        tail_start = None   # 第一个"总计"行的行号：尾部灰色行不属于任何一级

        for item in line_items:
            typ = item[0]
            if typ == 'l1_tot':
                l1 = item[1]
                l1_start[l1] = r
                if prev_l1:
                    l1_end[prev_l1] = r - 1
                prev_l1 = l1
                gray_rows.add(r)
                # 一级合计行：灰色只从 E 列（预算首月列）开始铺到表格最后，
                # A-D 列保持白底（灰色背景逻辑）
                wr(r, COL_L1, l1, fmts['l1'])
                mr(r, COL_L2, r, COL_L3, f"{l1}合计", fmts['l1'])
                wr(r, COL_NO, '', fmts['l1'])
                wr(r, COL_CTRL, '', fmts['gray'])
                wr(r, COL_NOTE, '', fmts['gray'])
                wr(r, COL_REMARK, '', fmts['gray'])
                # 合计行：预算列照搬预算文件该合计行（文件空白留空不置 0）；
                # 决算区无值格置 0 显示"-"；R 列照搬预算文件该合计行的占比值
                # （如"管理费用合计"0.02086）
                write_row(r, l1_keys.get(l1, []), fmts['gray_num'], fmts['gray_rate'],
                          fill_zero=True, gray=True, ratio=l1_ratio.get(l1),
                          bvals=sum_budget['l1'].get(l1))
                r += 1
            elif typ == 'l2_sub':
                l1, l2, code = item[1], item[2], item[3]
                pure = len(item) > 4 and item[4]
                l2_rows[(l1, l2)] = [r, r]
                wr(r, COL_L1, '', fmts['l1'])
                wr(r, COL_L2, l2, fmts['l2'])
                # 纯二级本身行（无三级子科目）三级列留空，不写"小计"
                wr(r, COL_L3, '' if pure else '小计', fmts['l3'])
                wr(r, COL_NO, code, fmts['code'])
                # S/T/U列（管控/说明/备注）灰底（Q-U列整列灰色）
                wr(r, COL_CTRL, '', fmts['gray'])
                wr(r, COL_NOTE, '', fmts['gray'])
                wr(r, COL_REMARK, '', fmts['gray'])
                # 小计行：预算列照搬预算文件该小计行（文件空白留空不置 0）；
                # 决算区无值格置 0 显示"-"；R 列照搬预算文件该小计行的占比值
                # （如"办公费小计"56.535）
                write_row(r, l2_keys.get((l1, l2), []), fill_zero=True,
                          ratio=l2_ratio.get((l1, l2)),
                          bvals=sum_budget['l2'].get((l1, l2)))
                r += 1
            elif typ == 'detail':
                l1, l2, l3, code, note, ctrl = item[1], item[2], item[3], item[4], item[5], item[6]
                remark = item[7] if len(item) > 7 else ''
                if l1 != prev_l1:
                    l1_start[l1] = r
                    if prev_l1:
                        l1_end[prev_l1] = r - 1
                    wr(r, COL_L1, l1, fmts['l1'])
                    prev_l1 = l1
                else:
                    wr(r, COL_L1, '', fmts['l1'])
                wr(r, COL_L2, l2, fmts['l2'])
                wr(r, COL_L3, l3, fmts['l3'])
                wr(r, COL_NO, code, fmts['code'])
                # S/T/U列（管控/说明/备注）灰底（Q-U列整列灰色），有值才填
                wr(r, COL_CTRL, ctrl, fmts['gray'])
                wr(r, COL_NOTE, note, fmts['gray'])
                wr(r, COL_REMARK, remark, fmts['gray'])
                # keys：单明细时带 self_key（二级本身金额并入该行）
                # 单明细二级科目行（dkeys 含 self_key）：无值格全部置 0 显示"-"
                dkeys = item[8] if len(item) > 8 else [(l1, l2, l3)]
                # 预算列逐格照搬预算文件：l3 为空的二级本身行（预算文件
                # "租赁费"式行）直接取文件该行值（空白留空、0 显示"-"）；
                # 其余明细行按科目逐月取原值，文件空白月份留空
                bv = sum_budget['l2'].get((l1, l2)) if not l3 else None
                # 一级平铺科目行（索引 l1=l2=l3，如"低值易耗品"）：预算文件里
                # 这一行只写了一级名称（二级/三级列为空），值存在
                # sum_budget['flat'][一级名]；按三级名查 budget 查不到，
                # 不补的话整行预算显示 0（2026-11-06 修复）
                if bv is None and l1 == l2 == l3:
                    bv = sum_budget['flat'].get(l1)
                write_row(r, dkeys, fill_zero=len(dkeys) > 1, bvals=bv)
                if (l1, l2) in l2_rows:
                    l2_rows[(l1, l2)][1] = r
                r += 1
            elif typ == 'total':
                if tail_start is None:
                    tail_start = r
                gray_rows.add(r)
                # 底部三行：灰色从 E 列铺到表格最后，A-D 列保持白底，字体全部加粗
                mr(r, COL_L1, r, COL_L3, '总计', fmts['l1_bold'])
                wr(r, COL_NO, '', fmts['l1_bold'])
                wr(r, COL_CTRL, '', fmts['gray_bold'])
                wr(r, COL_NOTE, '', fmts['gray_bold'])
                wr(r, COL_REMARK, '', fmts['gray_bold'])
                write_row(r, all_keys, fmts['gray_num'], fmts['gray_rate'], gray=True, bold=True,
                          bvals=sum_budget['total'])
                r += 1
            elif typ == 'sales':
                gray_rows.add(r)
                mr(r, COL_L1, r, COL_L3, '销售收入', fmts['l1_bold'])
                wr(r, COL_NO, '', fmts['l1_bold'])
                wr(r, COL_CTRL, '', fmts['gray_bold'])
                wr(r, COL_NOTE, '', fmts['gray_bold'])
                wr(r, COL_REMARK, '', fmts['gray_bold'])
                # 销售收入预算列照搬预算文件"销售收入"行（文件空白留空不置 0）；
                # 预算文件没有该行时回退：每月 = income/12，Q 列本年累计 = income
                sales_budget = sum_budget['sales']
                if has_budget and sales_budget:
                    for i, (ym, label) in enumerate(self.MONTH_LABELS):
                        bc, ac = self.MONTH_COLS[ym]
                        v = sales_budget[i] if i < len(sales_budget) else None
                        if v is not None:
                            # 文件值原样写（0 用财务格式显示"-"）
                            if v:
                                wr(r, bc, round(v, 10), fmts['gray_num_bold'])
                            else:
                                wr(r, bc, 0, fmts['acct_gray_bold'])
                    vq = sales_budget[12] if len(sales_budget) > 12 else None
                    if vq is not None:
                        if vq:
                            wr(r, COL_BUDGET_TOTAL, round(vq, 10), fmts['gray_num_bold'])
                        else:
                            wr(r, COL_BUDGET_TOTAL, 0, fmts['acct_gray_bold'])
                elif income:
                    for i, (ym, label) in enumerate(self.MONTH_LABELS):
                        bc, ac = self.MONTH_COLS[ym]
                        wr(r, bc, round(income / 12, 10), fmts['gray_num_bold'])
                    wr(r, COL_BUDGET_TOTAL, round(income, 10), fmts['gray_num_bold'])
                gray_fill(r)   # 其余无值格灰底铺底
                r += 1
            else:  # ratio
                gray_rows.add(r)
                mr(r, COL_L1, r, COL_L3, '费用占收入比', fmts['l1_bold'])
                wr(r, COL_NO, '', fmts['l1_bold'])
                wr(r, COL_CTRL, '', fmts['gray_bold'])
                wr(r, COL_NOTE, '', fmts['gray_bold'])
                wr(r, COL_REMARK, '', fmts['gray_bold'])
                # 费用占收入比：不计算，E~T 列直接从预算表"费用占收入比"行照搬
                # （12个月 + 本年累计；预算表该行无值的列保持灰底空）
                if has_budget:
                    for i, (ym, label) in enumerate(self.MONTH_LABELS):
                        bc, ac = self.MONTH_COLS[ym]
                        v = budget_ratio[i] if budget_ratio and i < len(budget_ratio) else None
                        if v is not None:
                            wr(r, bc, v, fmts['gray_ratio_bold'])
                    if budget_ratio and len(budget_ratio) > 12 and budget_ratio[12] is not None:
                        wr(r, COL_BUDGET_TOTAL, budget_ratio[12], fmts['gray_ratio_bold'])
                gray_fill(r)   # 其余无值格灰底铺底
                r += 1
        # 最后一级的结束行到"总计"行为止（尾部灰色行横向合并，不属于任何一级）
        l1_end[prev_l1] = (tail_start - 1) if tail_start is not None else (r - 1)
        return {'l1_start': l1_start, 'l1_end': l1_end, 'prev_l1': prev_l1,
                'l2_rows': l2_rows, 'tail_start': tail_start, 'last_r': r}

    # ── Sheet1 收尾：一级/二级纵向合并 + 数据区补边框 + 列宽 ──
    def _sheet1_finalize(self, ws, state, last_col, n_act, DEC_START, cum_c, cum_r_c,
                         written_cells, mr, fmts):
        l1_start = state['l1_start']
        l1_end = state['l1_end']
        l2_rows = state['l2_rows']
        r = state['last_r']

        # 一级科目纵向合并：把一级名下面的明细行合成一块，名字只显示在首格
        # 注意：合并用白底 fmts['l1']，会把一级合计行 A 格的灰底盖掉（先写灰、后被白覆盖），
        # 已知现象，灰色规则待定后一并处理
        for l1_name, s in l1_start.items():
            e = l1_end.get(l1_name, s)
            if e > s:
                mr(s, COL_L1, e, COL_L1, l1_name, fmts['l1'])
        # 二级科目纵向合并：二级名覆盖其明细行（小计行起~最后一条明细）
        for (l1, l2), (s, e) in l2_rows.items():
            if e > s:
                mr(s, COL_L2, e, COL_L2, l2, fmts['l2'])

        # 数据区补边框：第6行表头（r=5）~ 费用占收入比行（r-1），
        # 区域内所有格子（0~last_col 列）不管有没有数据都画边框；
        # 只补"没写过"的格：表头/数据格都通过 wr/mr 登记进 written_cells，
        # 已写过的格绝不会被这里重写（否则会把表头文字、数字覆盖成空白）
        for rr in range(ROW_HDR1, r):
            for cc in range(0, last_col + 1):
                if (rr, cc) not in written_cells:
                    ws.write(rr, cc, '', fmts['border'])

        # 列宽（不再带默认边框格式：边框只由数据区补边框统一控制）
        ws.set_column(COL_L1, COL_L1, 12)
        ws.set_column(COL_L2, COL_L2, 14)
        ws.set_column(COL_L3, COL_L3, 16)
        ws.set_column(COL_NO, COL_NO, 8)
        for c in range(COL_BUDGET_START, COL_BUDGET_TOTAL + 1):
            ws.set_column(c, c, 10)
        for c in range(COL_RATIO, COL_DEC_START):
            ws.set_column(c, c, 10)
        for c in range(DEC_START, DEC_START + n_act * 2):
            ws.set_column(c, c, 10)
        ws.set_column(cum_c, cum_r_c, 10)

    def dept_detail(self, dept_name, analyzer, df_clean):
        """该部门名下全部组织的明细行（原始列原样复制，含未匹配科目的行）

        ⚠️ 组织必须按**源表"费用承担组织"的原始值**判定归属，不能拿账本里的"小组名"去
        套：部门索引里"部门本身"那行的 编号 与 小组名 不同（如 编号 01 / 小组 第一事业部），
        源表里写的是编号 01 —— 只按小组名过滤，整个"部门公共"部分会整批漏掉
        （2026-09-10 修：全部门共漏 4019 行）。
        这里逐行走 classify_dept，跟账本用的是同一套映射，口径与 Sheet1/Sheet2 一致。"""
        orgs = set()
        for o in df_clean['_org'].astype(str).str.strip().unique():
            di = analyzer.index.classify_dept(o)
            if di and di[0] == dept_name:
                orgs.add(o)
        if not orgs:
            return None
        mask = df_clean['_org'].astype(str).str.strip().isin(orgs)
        return df_clean[mask].copy()

    def generate_all(self, analyzer, df_clean, months, target_month=None,
                     selected_depts=None):
        if not months:
            return []
        if target_month is None:
            target_month = months[-1][0]

        # 一次生成一个文件夹：本次所有部门文件都放进同一个"年月费用生成"文件夹
        self._batch_dir = None
        results = []
        # 勾选的部门全都没有费用行时账本为空，generate 里推不出财务年，
        # 会退回类默认的 2025年12月~2026年11月；这里用清洗后的数据月份兜底，
        # 保证空表的 12 个月份列跟着源数据走
        if not analyzer.dept_ledger and months:
            self._fiscal_months_from(min(m for m, _ in months))
        # 部门集合 = 账本里有费用的部门 ∪ 勾选的部门。
        # 勾选了、但生成月份及以前没有任何费用行的部门也出一张空表，
        # 表尾注明"本部门本期没有费用明细。"（2026-11-06 用户拍板）；
        # 有预算文件的，预算行和预算数照常显示，只是实际列全空。
        depts = set(analyzer.groups_by_dept) | set(selected_depts or ())
        for dept in sorted(depts):
            if any(k in dept for k in SKIP_ORG_KEYWORDS):
                continue
            detail = self.dept_detail(dept, analyzer, df_clean)
            fp = self.generate(dept, target_month, analyzer, detail)
            results.append((dept, fp))
        return results

    # ── 国内汇总表（当月版 + 累计版）──
    # 参照模板 "(累计)0-2025年费用预算执行情况表 - 国内汇总-2605.xlsx"（用户已清理，
    # 表格整体左移从 A 列起，无残留列）：
    #   标题 A1:H2 合并，I1=期间（当月 '期间：2605'，累计 '期间：2512-2605'），I3=单位：万元
    #   row5 表头1：A 一级科目 | B 二级科目 | C 三级科目 | D:G 汇总（预算|实际|完成率|原因）
    #     | H 起每部门 3 列（部门名跨 3 列合并）；row6 表头2：每 3 列一组 预算金额|实际金额|实际/预算
    #   数据 row7 起：行结构 = 各部门预算文件行并集（合计/小计行在前，l1/l2 前向填充，
    #   首现顺序去重）**+ 补"有账无行"的索引科目行（2026-09-11 加，见下）**；
    #   当月版 C 列补名（租赁费|租赁费、税金|税金|税金，照模板当月版），
    #   累计版 C 列照文件原样（照模板累计版）
    #   纵向合并按块动态算（不写死行号）：A 列同一级连续块、B 列小计块（小计行起连续同二级），
    #   合计行 B:C 横向合并；尾部固定行：总计/销售收入/费用占收入比/注/前提条件说明/1.0-3.0/制表人/日期
    # 数据规则：预算 = 各部门预算文件（并行读）；当月版取当月列，累计版财务年首列→当月列
    # 逐列求和（预算文件"本年累计"列是一整年，不能用）；实际 = dept_ledger（元→万元），
    # 当月版取当月、累计版取财务年内 ≤ 当月；汇总列 = 各部门之和；完成率 = 实际/预算
    # （预算空或 0 → 留空，同模板 IFERROR）；合计/小计/本身/平铺行实际 = 其下明细实际之和
    # 补行规则（2026-09-11 用户拍板）：行并集里连这个一级科目块都没有、但账本里
    # 有金额的索引科目 → 补一行（预算列空、只有实际），放数据区最后、总计之前；
    # 当月版/累计版各看各的窗口，行数可能不同
    def generate_summary(self, analyzer, months, target_month=None, selected_depts=None):
        if not months or not selected_depts:
            return None
        if target_month is None:
            target_month = months[-1][0]
        if analyzer.dept_ledger:
            self._fiscal_months_from(min(analyzer.dept_ledger)[0])
        m_idx = next((i for i, (ym, _) in enumerate(self.MONTH_LABELS) if ym == target_month),
                     len(self.MONTH_LABELS) - 1)
        fiscal_start = self.MONTH_LABELS[0][0]
        # 部门顺序：照部门索引表行序（用户 2026-08-14 要求，不按名称/编号排序）；
        # 索引表外的部门（勾选中出现的其他组织名）排最后
        dept_order = {}
        ddf = analyzer.index.dept_df
        if ddf is not None and not ddf.empty:
            for i, nm in enumerate(sc(ddf['部门'])):
                if nm not in dept_order:
                    dept_order[nm] = i
        depts = sorted((d for d in selected_depts
                        if not any(k in d for k in SKIP_ORG_KEYWORDS)),
                       key=lambda d: dept_order.get(d, 10 ** 9))
        if not depts:
            return None

        # 并行读各部门预算文件行（找不到预算文件 → 空行序列，该部门预算列全空）
        def read_budget(d):
            bf = self._find_budget_file(d, self._dept_code(analyzer, d))
            try:
                return self._read_budget_rows(bf, index=analyzer.index) if bf else []
            except Exception:
                return []
        with ThreadPoolExecutor(max_workers=min(8, len(depts))) as ex:
            rows_by_dept = dict(zip(depts, ex.map(read_budget, depts)))

        # 行并集：按归一化键首现顺序去重（summary_norm_key 归一文件间形状差异，
        # 取值保留第一个出现部门的文件值）。跨形状合并：同一 (l1,l2) 组已出现
        # 明细形状（如信息部"运杂费|其他运杂费"）后，别的文件把该组写成
        # 本身行（六部"运杂费|运杂费"）时并入该组、不另起一行（照模板行结构）。
        # 尾部固定行（总计/销售收入/费用占收入比/注/前提条件说明/1.0-3.0）
        # 不参与数据区，单独按固定位置写
        TAIL_L1 = {'总计', '销售收入', '费用占收入比', '1.0', '2.0', '3.0'}

        def is_tail(l1, l2, l3):
            # 2026-10-13：尾部判定改用统一口径——总计/销售收入/费用占收入比，
            # 以及各种写法的说明文字（"1、…"/"1. …"/"（1）…"，老的集合只认
            # '1.0'-'3.0' 这种带点的写法，顿号写法会漏进来）
            if l1 in TAIL_L1 or is_budget_tail(l1, l3):
                return True
            return not l2 and not l3 and is_note_text(l1)

        # 行键：明细行先按科目编号对到科目索引（同物异名归一，2026-09-10 用户拍板），
        # 对不上再退回名称归一化键 summary_norm_key
        def row_key(l1, l2, l3, code):
            """预算文件一行 → (行并集键, 账本三元组或 None)

            明细行能解析到科目索引时（编号优先、其次三级科目名/费用名，与
            classify_subject 同一套映射），键用索引三元组归一——预算文件按
            "费用名称"写（国内邮递费）、账本按索引"三级科目名"记（国内快递费）
            的同一科目因此并成一行、实际金额直接对上；索引里没有的编号/名称、
            以及小计/合计/平铺/本身行仍用名称归一化键。"""
            nk = summary_norm_key(l1, l2, l3)
            # 不以“三级是否为空”决定能否归一：预算表的二级本身行也常带真实
            # 科目编号（固定资产/电子设备/3203），必须映射为索引完整路径。
            # 编号重复/不存在时 resolve 返回 None，保留原行并由明细问题栏阻断。
            resolved = analyzer.index.resolve_budget_row(l1, l2, l3, code)
            tup = resolved['record']
            # 小计是模板结构行：即使 D 列沿用了某个真实编号，也必须保留
            # 小计键，不能和二级本身行压成同一行，否则该组实际会在汇总表消失。
            if tup and l3 != '小计':
                return summary_norm_key(tup[0], tup[1], tup[2]), tup[:3]
            return nk, None

        merged, seen = [], set()
        grp_has_detail = set()       # 已出现明细形状的 (l1,l2) 组
        for d in depts:
            for r in rows_by_dept[d]:
                key, triple = row_key(r[0], r[1], r[2], r[3])
                if key in seen:
                    continue
                gk = (key[0], key[1])
                if key[2] == '' and key[1] and gk in grp_has_detail:
                    continue          # 同组已有明细形状：本身行并入，不另起一行
                seen.add(key)
                if key[2] and key[2] != '小计':
                    grp_has_detail.add(gk)
                merged.append((key[0], key[1], key[2], r[4], triple))
        data_rows = [r for r in merged if not is_tail(r[0], r[1], r[2])]

        # 实际（元→万元）：(部门, l1, l2, l3) → 当月（m==target_month）/
        # 财务年内累计（fiscal_start<=m<=target_month）。两套分开聚合——
        # 之前 "m == target or 累计区间" 用或条件导致当月版实际=累计实际，
        # 当月版完成率虚高（用户 2026-08-14 指出）
        dept_actual = defaultdict(lambda: defaultdict(float))      # 当月
        dept_actual_cum = defaultdict(lambda: defaultdict(float))  # 累计
        for (m, d, l1, l2, l3), amt in analyzer.dept_ledger.items():
            if d not in depts:
                continue
            if m == target_month:
                dept_actual[d][(l1, l2, l3)] += amt / 10000
            if fiscal_start <= m <= target_month:
                dept_actual_cum[d][(l1, l2, l3)] += amt / 10000

        # ── 补"有账无行"的索引科目（2026-09-11 用户拍板 B 方案；2026-12-21 扩展）──
        # 汇总表的行结构只取各部门预算文件的行并集，没有部门报表那步"补索引科目"
        # （见 _sheet1_line_items 的"再加科目索引中预算文件没有的科目"）。于是
        # "账本里有金额、但所有预算文件都没有这个科目行"的费用在汇总表里无行可落：
        # 明细行没有它，小计/合计行也来自并集、同样没有 → 这笔钱凭空消失。
        # 实测（2608 数据）：第十五事业部 202605 一笔 1500 元"加工费"（科目索引
        # 第 84 行、编号 36；29 个预算文件无一含该行）→ 累计版少 0.15 万、总计
        # 8783.2611 万也对不上账本的 8783.41 万；当月版无差（钱不在当月）。
        # 现在给它补一行：预算列空（预算文件里没这科目）、只有实际金额，
        # 插在数据区最后、总计之前（用户拍板"数据区最后、总计之前"）。
        # 当月版/累计版各看各的窗口，**行数可能不同**（用户拍板"只加到有金额的那一版"）。
        #
        # 2026-12-21 用户要求：索引里新增的费用分类若挂在已有一级/二级科目下，
        # 预算文件都没有这行，原逻辑（只在 l1 整块不在并集时补）会让它在汇总表
        # 整行不显示（钱在小计/合计/总计里，所以合计数是对的）。现在所有层级
        # 缺失的索引科目都补，插到对应科目块内：
        #   · (l1,l2) 组已在并集 → 插到该组末尾，当普通明细行（块首行不变，
        #     总计不会重复算）；
        #   · 一级块在、二级组不在 → 插到该一级块末尾；同组多个科目补"小计"行；
        #   · 一级块整块不在 → 追加在数据区最后（原做法）；多个科目时补
        #     "一级+合计"行作块首行（原做法多行只有第一行计入总计，会少钱）。
        covered_keys = {(r[0], r[1], r[2]) for r in data_rows}

        def is_covered(l1, l2, l3):
            if summary_norm_key(l1, l2, l3) in covered_keys:
                return True     # 并集里已有这一行（含同组本身行）
            # 三级==二级 的索引科目在预算模板里由该二级的"小计"行代表
            # （索引 办公费/办公费/01 ↔ 预算表 办公费|小计|01；实际=组和），
            # 不能另补一行，否则汇总表会多出重复行
            return l3 == l2 and (l1, l2, '小计') in covered_keys

        def with_missing_rows(actual):
            """行并集 + 该窗口下"索引里有、并集里没有、账本有金额"的科目补行"""
            missing = []
            for (l1, l2, l3, _code, _note, _ctrl) in analyzer.index.all_subjects():
                if not l3:
                    continue
                if is_covered(l1, l2, l3):
                    continue
                if not any(m.get((l1, l2, l3)) for m in actual.values()):
                    continue    # 这个窗口里没有金额 → 不补行
                missing.append((l1, l2, l3))
            if not missing:
                return list(data_rows)
            # 按一级 → 二级分组（保持科目索引行序）
            by_l1 = {}
            for l1, l2, l3 in missing:
                by_l1.setdefault(l1, {}).setdefault(l2, []).append(l3)

            def detail_row(l1, l2, l3):
                # 行形状同并集（按 summary_norm_key 归一：本身行 C 留空）；
                # triple 带索引三元组 → row_actual/dept_budget 按单科目精确取
                k = summary_norm_key(l1, l2, l3)
                return (k[0], k[1], k[2], None, (l1, l2, l3))

            insert_after, tail = {}, []
            for l1, l2map in by_l1.items():
                l1_pos = [i for i, r in enumerate(data_rows) if r[0] == l1]
                if not l1_pos:
                    # 一级块整块不在并集：追加在数据区最后、总计之前
                    n_subj = sum(len(v) for v in l2map.values())
                    if n_subj > 1:
                        tail.append((l1, f'{l1}合计', '', None, None))
                    for l2, l3s in l2map.items():
                        if len(l3s) > 1:
                            tail.append((l1, l2, '小计', None, None))
                            # 三级==二级 的科目就是该二级本身，金额已含在
                            # 小计行（组和）里，不再另起一行
                            l3s = [x for x in l3s if x != l2]
                        for l3 in l3s:
                            # 沿用原补行形状（累计版 C 列=三级名）
                            tail.append((l1, l2, l3, None, (l1, l2, l3)))
                    continue
                for l2, l3s in l2map.items():
                    grp_pos = [i for i, r in enumerate(data_rows)
                               if r[0] == l1 and r[1] == l2]
                    if grp_pos:
                        # 二级组已在并集：插到该组末尾
                        insert_after.setdefault(grp_pos[-1], []).extend(
                            detail_row(l1, l2, l3) for l3 in l3s)
                    else:
                        # 一级块在、二级组不在：插到该一级块末尾；
                        # 同组多个科目补一行"小计"（三级==二级 的科目由小计行代表）
                        new_rows = []
                        if len(l3s) > 1:
                            new_rows.append((l1, l2, '小计', None, None))
                            l3s = [x for x in l3s if x != l2]
                        new_rows.extend(detail_row(l1, l2, l3) for l3 in l3s)
                        insert_after.setdefault(l1_pos[-1], []).extend(new_rows)
            out = []
            for i, r in enumerate(data_rows):
                out.append(r)
                out.extend(insert_after.get(i, ()))
            out.extend(tail)
            return out

        data_rows_mon = with_missing_rows(dept_actual)
        data_rows_cum = with_missing_rows(dept_actual_cum)

        def calc_grp_only(rows):
            """组唯一行（该 (l1,l2) 组在数据区只有一行）：预算/实际查询兜底用"""
            return {k for k, c in Counter((r[0], r[1]) for r in rows).items()
                    if c == 1}

        grp_only_mon = calc_grp_only(data_rows_mon)
        grp_only_cum = calc_grp_only(data_rows_cum)

        def build_agg(actual):
            """每部门预聚合：l2 组和 / l1 块和（明细/小计/本身/合计/平铺行实际查询 O(1)）
            → d: (明细 dict, {(l1,l2): 组和}, {l1: 块和})"""
            agg = {}
            for d, m in actual.items():
                l2s, l1s = defaultdict(float), defaultdict(float)
                for (l1, l2, l3), v in m.items():
                    l2s[(l1, l2)] += v
                    l1s[l1] += v
                agg[d] = (m, l2s, l1s)
            return agg

        dept_agg = build_agg(dept_actual)
        dept_agg_cum = build_agg(dept_actual_cum)

        def make_row_actual(agg, grp_only):
            def row_actual(d, l1, l2, l3, triple=None):
                """一行在该部门的实际（万元）：明细=单科目；小计行=该二级组和；
                本身行=该二级组和；合计行/平铺行=该一级块和。
                注意账本 l2 是"管理费用"（无"合计"后缀），合计行 l2="管理费用合计"
                查不到 l2s，必须走 l1s。
                triple：该行按科目编号对到的索引三元组（明细行）——账本键就是它，
                直接精确取数（2026-09-10 按编号匹配）；索引里没有的编号/名称行
                triple=None，仍按名字取：组唯一明细行（如"运杂费|其他运杂费"）
                账本里三级名可能不同（记在"运杂费|运杂费"）→ 查不到时兜底为该组实际"""
                if d not in agg:
                    return 0.0
                m, l2s, l1s = agg[d]
                if l3 and l3 != '小计':
                    if triple is not None and l3 != l2:
                        return m.get(triple, 0.0)    # 真正的明细行：按编号精确取数
                    if l3 == l2:
                        # 二级本身行：它是整个二级组的汇总行，必须取组和；
                        # 只取自己那一笔会把同组明细（如文具费）漏掉。
                        return l2s.get((l1, l2), 0.0)
                    v = m.get((l1, l2, l3), 0.0)
                    if v == 0 and (l1, l2) in grp_only:
                        return l2s.get((l1, l2), 0.0)
                    return v
                if not l2 and not l3:
                    return l1s.get(l1, 0.0)          # 平铺行
                if l3 == '小计':
                    return l2s.get((l1, l2), 0.0)    # 小计行
                if l2.endswith('合计'):
                    return l1s.get(l1, 0.0)          # 合计行
                return l2s.get((l1, l2), 0.0)        # 本身行
            return row_actual

        row_actual = make_row_actual(dept_agg, grp_only_mon)       # 当月版实际
        row_actual_cum = make_row_actual(dept_agg_cum, grp_only_cum)  # 累计版实际

        # 输出文件：与部门文件同批文件夹，前缀年份动态 = 预算最早年份~下一年
        # （财务年起点年 fiscal_start[:4]，如 2025 → "25-26年"，见 _fiscal_months_from）
        if not self._batch_dir:
            os.makedirs(self._ensure_output_dir(target_month), exist_ok=True)
        else:
            os.makedirs(self._batch_dir, exist_ok=True)
        budget_y0 = int(fiscal_start[:4])
        filepath = os.path.join(
            self._batch_dir or self._ensure_output_dir(target_month),
            f"{budget_y0 % 100:02d}-{(budget_y0 + 1) % 100:02d}年费用预算执行情况表-国内汇总-{target_month[2:]}.xlsx")
        if os.path.exists(filepath):
            base, ext = os.path.splitext(filepath)
            n = 1
            while os.path.exists(f"{base}({n}){ext}"):
                n += 1
            filepath = f"{base}({n}){ext}"

        wb = xlsxwriter.Workbook(filepath, {'strings_to_numbers': False})
        try:
            fmts = self._build_summary_formats(wb)
            month_label = f"{int(target_month[:4]) % 100}年{int(target_month[4:])}月"
            self._write_summary_sheet(
                wb, fmts, depts, data_rows_mon, rows_by_dept, row_key, row_actual,
                grp_only_mon,
                month_label + "费用预算执行情况汇总",
                f"期间：{target_month[2:]}", m_idx, cumulative=False)
            self._write_summary_sheet(
                wb, fmts, depts, data_rows_cum, rows_by_dept, row_key, row_actual_cum,
                grp_only_cum,
                month_label + "费用预算执行情况汇总-累计",
                f"期间：{fiscal_start[2:]}-{target_month[2:]}", m_idx, cumulative=True)
        finally:
            wb.close()
        return filepath

    def _build_summary_formats(self, wb):
        """国内汇总表样式（照模板）：标题隶书26、表头宋体12/11加粗、金额会计格式
        （0 显示"-"）、完成率 '0%' 格式、总计行加粗。
        灰色背景（同部门报表 GRAY='#D9D9D9'）：汇总列 D:G、每部门实际金额列、
        含多三级科目的一级合计行、总计/销售收入/费用占收入比三行"""
        GRAY = '#D9D9D9'
        fmt_s_title = wb.add_format({'font_size': 26, 'align': 'center',
                                     'valign': 'vcenter', 'font_name': '隶书'})
        fmt_s_i1 = wb.add_format({'bold': True, 'font_size': 12, 'font_name': '宋体'})
        fmt_s_i3 = wb.add_format({'font_size': 12, 'font_name': '宋体'})
        fmt_s_h12 = wb.add_format({'bold': True, 'font_size': 12, 'align': 'center',
                                   'valign': 'vcenter', 'border': 1, 'font_name': '宋体'})
        fmt_s_h11 = wb.add_format({'bold': True, 'font_size': 11, 'align': 'center',
                                   'valign': 'vcenter', 'border': 1, 'font_name': '宋体'})
        fmt_s_dept = wb.add_format({'bold': True, 'font_size': 12, 'align': 'center',
                                    'valign': 'vcenter', 'border': 1, 'font_name': 'Times New Roman'})
        fmt_s_l1 = wb.add_format({'font_size': 12, 'align': 'left', 'valign': 'vcenter',
                                  'border': 1, 'font_name': '宋体'})
        fmt_s_l2 = wb.add_format({'font_size': 12, 'align': 'center', 'valign': 'vcenter',
                                  'border': 1, 'font_name': '宋体'})
        fmt_s_l3 = wb.add_format({'font_size': 12, 'align': 'left', 'valign': 'vcenter',
                                  'border': 1, 'font_name': '宋体'})
        # 金额：会计格式，0 显示"-"（模板同款）；文件空白月份留空不写
        fmt_s_num = wb.add_format({'font_size': 12, 'align': 'right', 'valign': 'vcenter',
                                   'border': 1, 'num_format': '_ * #,##0.00_ ;_ * \\-#,##0.00_ ;_ * "-"??_ ;_ @_ ',
                                   'font_name': 'Times New Roman'})
        fmt_s_rate = wb.add_format({'font_size': 12, 'align': 'center', 'valign': 'vcenter',
                                    'border': 1, 'num_format': '0%', 'font_name': 'Times New Roman'})
        fmt_s_rate_dept = wb.add_format({'font_size': 12, 'align': 'center', 'valign': 'vcenter',
                                         'border': 1, 'num_format': '0%', 'font_name': '宋体'})
        # 灰底变体（列/行灰色区域用；含空值格铺底）
        fmt_s_num_gray = wb.add_format({'font_size': 12, 'align': 'right', 'valign': 'vcenter',
                                        'border': 1, 'bg_color': GRAY,
                                        'num_format': '_ * #,##0.00_ ;_ * \\-#,##0.00_ ;_ * "-"??_ ;_ @_ ',
                                        'font_name': 'Times New Roman'})
        fmt_s_rate_gray = wb.add_format({'font_size': 12, 'align': 'center', 'valign': 'vcenter',
                                         'border': 1, 'bg_color': GRAY, 'num_format': '0%',
                                         'font_name': 'Times New Roman'})
        fmt_s_rate_dept_gray = wb.add_format({'font_size': 12, 'align': 'center', 'valign': 'vcenter',
                                              'border': 1, 'bg_color': GRAY, 'num_format': '0%',
                                              'font_name': '宋体'})
        fmt_s_l2_gray = wb.add_format({'font_size': 12, 'align': 'center', 'valign': 'vcenter',
                                       'border': 1, 'bg_color': GRAY, 'font_name': '宋体'})
        # 总计行文字加粗；注/前提条件说明加粗无边框；制表人/日期普通无边框
        fmt_s_bold = wb.add_format({'bold': True, 'font_size': 12, 'align': 'center',
                                    'valign': 'vcenter', 'border': 1, 'font_name': '宋体'})
        fmt_s_bold_gray = wb.add_format({'bold': True, 'font_size': 12, 'align': 'center',
                                         'valign': 'vcenter', 'border': 1, 'bg_color': GRAY,
                                         'font_name': '宋体'})
        fmt_s_note = wb.add_format({'bold': True, 'font_size': 12, 'align': 'left',
                                    'valign': 'vcenter', 'font_name': '宋体'})
        fmt_s_tail = wb.add_format({'font_size': 12, 'align': 'left', 'valign': 'vcenter',
                                    'font_name': '宋体'})
        return {'title': fmt_s_title, 'i1': fmt_s_i1, 'i3': fmt_s_i3,
                'h12': fmt_s_h12, 'h11': fmt_s_h11, 'dept': fmt_s_dept,
                'l1': fmt_s_l1, 'l2': fmt_s_l2, 'l3': fmt_s_l3,
                'num': fmt_s_num, 'rate': fmt_s_rate, 'rate_dept': fmt_s_rate_dept,
                'num_gray': fmt_s_num_gray, 'rate_gray': fmt_s_rate_gray,
                'rate_dept_gray': fmt_s_rate_dept_gray, 'l2_gray': fmt_s_l2_gray,
                'bold': fmt_s_bold, 'bold_gray': fmt_s_bold_gray,
                'note': fmt_s_note, 'tail': fmt_s_tail}

    def _write_summary_sheet(self, wb, fmts, depts, data_rows, rows_by_dept,
                             row_key, row_actual, grp_only,
                             sheet_name, period_label, m_idx, cumulative=False):
        """写一张汇总 sheet（当月版或累计版）。
        列布局：A 一级 | B 二级 | C 三级 | D 汇总预算 | E 汇总实际 | F 汇总完成率 | G 原因
        | 每部门 3 列（预算|实际|实际/预算）。行结构=data_rows 并集；
        尾部固定：空行 / 总计 / 销售收入 / 费用占收入比 / 注 / 前提条件说明 / 1.0-3.0 / 制表人 / 日期"""
        ws = wb.add_worksheet(sheet_name)

        # 标题 A1:H2 合并；I1 期间；I3 单位
        ws.merge_range(0, 0, 1, 7, "费用预算执行对比表（国内）", fmts['title'])
        ws.write(0, 8, period_label, fmts['i1'])
        ws.write(2, 8, "单位：万元", fmts['i3'])
        ws.set_row(0, 24.75)
        ws.set_row(1, 10.05)

        # 表头 row5/6（0-based 4/5）：科目三列纵合并、汇总 D:G、每部门 3 列
        ws.merge_range(4, 0, 5, 0, "一级科目", fmts['h12'])
        ws.merge_range(4, 1, 5, 1, "二级科目", fmts['h12'])
        ws.merge_range(4, 2, 5, 2, "三级科目", fmts['h12'])
        ws.merge_range(4, 3, 4, 6, "汇总", fmts['h12'])
        for i, h in enumerate(("预算金额", "实际金额", "（实际/预算）完成率", "异常变动原因分析")):
            ws.write(5, 3 + i, h, fmts['h12'] if i == 0 else fmts['h11'])
        for i, d in enumerate(depts):
            c0 = 7 + i * 3
            ws.merge_range(4, c0, 4, c0 + 2, d, fmts['dept'])
            ws.write(5, c0, "预算金额", fmts['h12'])
            ws.write(5, c0 + 1, "实际金额", fmts['h11'])
            ws.write(5, c0 + 2, "实际/预算", fmts['h11'])
        ws.set_row(4, 14)                        # 表头行高（同数据行）
        ws.set_row(5, 14)

        def budget_of(vals):
            """该行预算值：当月版=当月列原值（None 留空）；累计版=首列→当月列逐列求和
            （None 当 0，照"逐月计算"口径，不用文件"本年累计"列）"""
            if cumulative:
                s = 0.0
                for v in vals[:m_idx + 1]:
                    if v is not None:
                        s += v
                return s
            return vals[m_idx] if m_idx < len(vals) else None

        # 每部门行 → 预算 vals（按行键查找：编号对上的行与并集用同一把键，
        # 文件间三级名写法不同也能对上；部门无此行 → None）
        dept_row_vals = []
        for d in depts:
            m = {}
            for (l1, l2, l3, code, vals) in rows_by_dept[d]:
                key, _ = row_key(l1, l2, l3, code)
                m[key] = vals
            dept_row_vals.append(m)

        def dept_budget(j, l1, l2, l3, triple=None):
            """该部门该行的预算值：优先精确查该部门自己文件里的这一行（编号对上的
            行已按索引三元组归一键，必然能查到）；名称行查不到时，组唯一行兜底为
            该部门同组所有行预算之和（跨形状并入的行预算不丢）；无此行 → None"""
            rv = dept_row_vals[j].get((l1, l2, l3))
            if rv is not None:
                return budget_of(rv)
            if triple is None and (l1, l2) in grp_only:
                total, anyv = 0.0, False
                for (k1, k2, _k3), vals in dept_row_vals[j].items():
                    if k1 == l1 and k2 == l2:
                        b = budget_of(vals)
                        if b is not None:
                            total += b
                            anyv = True
                return total if anyv else None
            return None

        def wsum(r, c, v, fmt):
            """金额格：None 铺底带边框不写值（数据范围格都加边框约定）；
            0 写 0（会计格式显示"-"）；非 0 round 10 写值"""
            if v is None:
                ws.write_blank(r, c, None, fmt)
                return
            if v:
                ws.write(r, c, round(v, 10), fmt)
            else:
                ws.write(r, c, 0, fmt)

        def wrate(r, c, a, b, fmt):
            """完成率：分母空/0 → 铺底不写值；否则 round(a/b, 4)（同模板 IFERROR）"""
            if not b:
                ws.write_blank(r, c, None, fmt)
                return
            if a:
                ws.write(r, c, round(a / b, 4), fmt)
            else:
                ws.write(r, c, 0, fmt)

        # ── 数据区：行结构=并集；A 列同 l1 连续块合并、B 列小计块合并、
        # 合计行 B:C 横向合并；D 汇总预算/汇总实际/完成率 + 每部门 3 列 ──
        r = 6
        a_blocks, b_blocks = [], []          # [首行, 末行, l1] / [首行, 末行, l1, l2]
        d_total, e_total = 0.0, 0.0
        dept_total = [[0.0, 0.0] for _ in depts]   # 每部门 [预算合计, 实际合计]
        for i, (l1, l2, l3, vals, triple) in enumerate(data_rows):
            # A 列块：连续同 l1
            if a_blocks and a_blocks[-1][2] == l1 and a_blocks[-1][1] == r - 1:
                a_blocks[-1][1] = r
            else:
                a_blocks.append([r, r, l1])
            is_block_first = a_blocks[-1][0] == r    # 块首行（合计/本身/平铺）
            # B 列小计块：l3=='小计' 起连续同 (l1,l2) 的明细行扩展（长度>1 才合并）
            if l3 == '小计':
                b_blocks.append([r, r, l1, l2])
            elif b_blocks and l3 and b_blocks[-1][2] == l1 and b_blocks[-1][3] == l2:
                b_blocks[-1][1] = r
            # 科目名：当月版补名照模板（本身行 C 填二级名、平铺行 B/C 填一级名）；
            # 累计版照文件原样不补名（模板累计版 低值易耗品/税金/人效费 B/C 空、
            # 本身行 C 空、明细行 C 照文件）
            if cumulative:
                b_val, c_val = l2, l3
            else:
                c_val = l3 if l3 else (l2 or l1)
                b_val = l2 if l2 else l1
            is_heji = (not l3 and l2.endswith('合计'))
            # 灰色背景：汇总列 D:G 全灰、每部门实际金额列全灰（用户 2026-08-14 要求）；
            # 含多三级科目的一级合计行整行灰（A 列属纵向合并块保持白底，B:C 起全灰）
            f_num = fmts['num_gray'] if is_heji else fmts['num']
            f_rate_dept = fmts['rate_dept_gray'] if is_heji else fmts['rate_dept']
            # A 列：块首行写值（多行块循环后合并覆盖）
            if a_blocks[-1][0] == r:
                ws.write(r, 0, l1, fmts['l1'])
            # B/C 列：合计行 B:C 横向合并（灰底）；其余行 B 列块首写值、C 列写科目名
            if is_heji:
                ws.merge_range(r, 1, r, 2, b_val, fmts['l2_gray'])
            else:
                ws.write(r, 1, b_val, fmts['l2'])
                ws.write(r, 2, c_val, fmts['l3'])
            # 汇总列：预算=各部门该行预算之和（None 当 0，全空也 0 显示"-"）；
            # 实际=各部门行实际之和；完成率=实际/预算
            d_sum, e_sum = 0.0, 0.0
            for j, d in enumerate(depts):
                b = dept_budget(j, l1, l2, l3, triple)
                if b is not None:
                    d_sum += b
                a = row_actual(d, l1, l2, l3, triple)
                e_sum += a
                c0 = 7 + j * 3
                wsum(r, c0, b, f_num)          # 预算列：仅合计行灰
                wsum(r, c0 + 1, a, fmts['num_gray'])   # 实际金额列：全灰
                wrate(r, c0 + 2, a, b, f_rate_dept)    # 完成率列：仅合计行灰
                if is_block_first:             # 总计只累加块首行（模板口径）：
                    dept_total[j][0] += b or 0.0
                    dept_total[j][1] += a
            wsum(r, 3, d_sum, fmts['num_gray'])
            wsum(r, 4, e_sum, fmts['num_gray'])
            wrate(r, 5, e_sum, d_sum, fmts['rate_gray'])
            ws.write_blank(r, 6, None, fmts['num_gray'])   # G 原因列：灰底空格
            if is_block_first:
                # 小计行/明细行的值已含在块首行（合计行/本身行）里，
                # 逐行累加会把块内各层重复算进总计（模板 2 月版 R97 公式验证）
                d_total += d_sum
                e_total += e_sum
            ws.set_row(r, 14)                  # 格子高度（用户 2026-08-14 要求：13→14）
            r += 1
        # 纵向合并（动态算的行区间）：A 列一级块、B 列小计块
        for blk in a_blocks:
            if blk[1] > blk[0]:
                ws.merge_range(blk[0], 0, blk[1], 0, blk[2], fmts['l1'])
        for blk in b_blocks:
            if blk[1] > blk[0]:
                ws.merge_range(blk[0], 1, blk[1], 1, blk[3], fmts['l2'])

        # ── 尾部固定行（模板位置：总计/销售收入/费用占收入比/注/空/前提条件/
        # 1.0-3.0/空/制表人/日期；数据区后直接总计，不留空行——用户 2026-08-14 要求）
        # 总计/销售收入/费用占收入比三行：整行灰底（用户 2026-08-14 要求），
        # 无值格也铺灰底
        ws.merge_range(r, 0, r, 2, "总计", fmts['bold_gray'])
        wsum(r, 3, d_total, fmts['num_gray'])
        wsum(r, 4, e_total, fmts['num_gray'])
        wrate(r, 5, e_total, d_total, fmts['rate_gray'])
        ws.write_blank(r, 6, None, fmts['num_gray'])
        for j in range(len(depts)):
            c0 = 7 + j * 3
            wsum(r, c0, dept_total[j][0], fmts['num_gray'])
            wsum(r, c0 + 1, dept_total[j][1], fmts['num_gray'])
            wrate(r, c0 + 2, dept_total[j][1], dept_total[j][0], fmts['rate_dept_gray'])
        r += 1
        ws.merge_range(r, 0, r, 2, "销售收入", fmts['bold_gray'])     # 模板该行数值留空
        for c in range(3, 7 + 3 * len(depts)):                       # D 列起铺到最后一个部门列
            ws.write_blank(r, c, None, fmts['num_gray'])
        r += 1
        ws.merge_range(r, 0, r, 2, "费用占收入比", fmts['bold_gray'])  # 模板该行数值留空
        for c in range(3, 7 + 3 * len(depts)):
            ws.write_blank(r, c, None, fmts['num_gray'])
        r += 1
        ws.write(r, 0, "注：特别情况请在备注中进行说明", fmts['note'])
        r += 2
        ws.write(r, 0, "前提条件说明：", fmts['note'])
        for k in (1.0, 2.0, 3.0):
            r += 1
            ws.write(r, 0, k, fmts['tail'])

        # 列宽（照模板：科目列宽、汇总列宽、每部门 预算/实际/完成率）
        # 尾部各行行高同数据行（数据区循环已设，这里统一补尾部）
        for rr in range(6, r + 1):
            ws.set_row(rr, 14)
        ws.set_column(0, 0, 11.3)
        ws.set_column(1, 1, 13.9)
        ws.set_column(2, 2, 16.0)
        ws.set_column(3, 3, 13.9)
        ws.set_column(4, 4, 16.0)
        ws.set_column(5, 5, 11.3)
        ws.set_column(6, 6, 31.3)
        for j in range(len(depts)):
            c0 = 7 + j * 3
            ws.set_column(c0, c0, 10.7)
            ws.set_column(c0 + 1, c0 + 1, 9.1)
            ws.set_column(c0 + 2, c0 + 2, 7.2)


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("财务费用分析")
        self.setMinimumSize(1067, 683)
        # 启动后按原比例等比缩小到约 5/6（先让布局算出真实尺寸再缩）
        QTimer.singleShot(0, self._shrink_window)

        self.index = IndexManager()
        self.analyzer = Analyzer(self.index)
        self.cleaner = DataCleaner()
        self.budget_dir = None       # 预算文件夹：初始未选择，点【预算】按钮选择
        self.output_dir = None       # 用户指定的输出文件夹（None=默认 output/）
        self.generator = ReportGenerator(budget_dir=self.budget_dir,
                                         output_dir=self.output_dir)

        self.df_clean = None
        self.df_active = None      # 按勾选组织过滤后的数据
        self.months = []
        self.current_file = None
        self.budget_issues = {}    # 预览时预算文件体检结果：部门 → (问题代码, 部门编号)
        # 预算文件里有、科目索引里没有的科目：部门 → (部门编号, [科目名…])
        # （2026-10-13 用户要求：只提醒维护索引，不阻断生成、不自动建科目）
        self.budget_unknown = {}
        # 索引体检（①三级名重复/②费用名重复或撞名/③编号重复/④缺列行）不再进问题窗口提醒，
        # 有的话写进 config/运行日志.txt（2026-10-14 用户要求）；
        # 这里记住上次写过的，避免每次预览重复追加同一批
        self._logged_conflicts = []

        self._build_ui()
        self._load_last_file()
        self._load_budget_dir()
        self._load_output_dir()
        self.refresh_trees()
        self._write_startup_log()

        self.statusBar().showMessage("就绪")

    def _write_startup_log(self):
        """启动自检：把索引加载状态写入 config/运行日志.txt 便于排查

        文件每次启动重写（不留旧内容，永远反映最近一次启动）；索引体检
        结果（①三级名重复/②费用名重复或撞名/③编号重复/④缺列行）有的话
        也一并记进去——2026-10-14 用户要求：索引体检不再进界面提醒，有的
        话只写日志备查。"""
        try:
            lines = []
            lines.append(f"BASE_DIR: {BASE_DIR}")
            lines.append(f"CONFIG_DIR: {CONFIG_DIR}")
            lines.append(f"科目索引文件: {SUBJECT_INDEX_FILE} 存在={os.path.exists(SUBJECT_INDEX_FILE)}")
            lines.append(f"部门索引文件: {DEPT_INDEX_FILE} 存在={os.path.exists(DEPT_INDEX_FILE)}")
            lines.append(f"科目索引 DataFrame: {None if self.index.subj_df is None else len(self.index.subj_df)}行")
            lines.append(f"部门索引 DataFrame: {None if self.index.dept_df is None else len(self.index.dept_df)}行")
            if self.index.subj_df is not None and not self.index.subj_df.empty:
                lines.append(f"科目索引列名: {list(self.index.subj_df.columns)}")
            if self.index.dept_df is not None and not self.index.dept_df.empty:
                lines.append(f"部门索引列名: {list(self.index.dept_df.columns)}")
            lines.append(f"科目树节点: {self.tree_subject.topLevelItemCount()}")
            lines.append(f"部门树节点: {self.tree_dept.topLevelItemCount()}")
            conf = self.index.check_conflicts()
            lines.append("")
            if conf:
                lines.append(f"索引体检：{len(conf)} 处冲突"
                             f"（①三级名重复/②费用名重复或撞名/③编号重复/④缺列行）")
                lines += [f"  {c}" for c in conf]
            else:
                lines.append("索引体检：没发现问题")
            self._logged_conflicts = conf
            head = f"===== 运行日志 启动 {datetime.now():%Y-%m-%d %H:%M:%S} ====="
            with open(LOG_FILE, 'w', encoding='utf-8') as f:
                f.write(head + '\n' + '\n'.join(lines) + '\n')
        except Exception as e:
            print(f"[自检] 写日志失败: {e}")

    def _log_conflicts(self, where):
        """索引体检：有冲突、且和上次记录的不一样时，追加一段到运行日志

        （2026-10-14 用户要求：索引体检不进界面提醒，只写日志；预览时调用。
        索引一般在启动时读入、会话中途可能被增改，所以预览时再核一遍）"""
        try:
            conf = self.index.check_conflicts()
        except Exception:
            return
        if conf and conf != getattr(self, '_logged_conflicts', None):
            try:
                head = (f"\n===== 运行日志 {datetime.now():%Y-%m-%d %H:%M:%S}"
                        f" 索引体检（{where}）：{len(conf)} 处 =====")
                with open(LOG_FILE, 'a', encoding='utf-8') as f:
                    f.write(head + '\n' + '\n'.join(f"  {c}" for c in conf) + '\n')
            except Exception as e:
                print(f"[日志] 写入失败: {e}")
        self._logged_conflicts = conf

    # ── 索引树刷新 ──
    def refresh_trees(self):
        """重建科目索引树和部门索引树

        展开/折叠状态和焦点选中在重建后恢复：
        - 程序刚打开时默认全部折叠（不展开）
        - 使用过程中用户展开/折叠的节点保持原样，不强制恢复
        - 添加/编辑后光标（焦点+高亮）保持在原来那个节点，直到点击控件外
        """

        # 记录当前选中节点和展开状态，重建后恢复
        subj_sel = self._item_meta(self.tree_subject)
        dept_sel = self._item_meta(self.tree_dept)
        subj_exp = self._expanded_state(self.tree_subject)
        dept_exp = self._expanded_state(self.tree_dept)

        # 索引为空提示：居中显示在模块背景底部
        self.lbl_subj_empty.setVisible(
            self.index.subj_df is None or self.index.subj_df.empty)
        self.lbl_dept_empty.setVisible(
            self.index.dept_df is None or self.index.dept_df.empty)

        def mk_item(text, meta=None):
            """创建可编辑节点"""
            item = QTreeWidgetItem([text])
            item.setFlags(item.flags() | Qt.ItemIsEditable)
            if meta is not None:
                item.setData(0, Qt.UserRole, meta)
            return item

        # ── 科目树: 一级 > 二级(编号+名称) > 三级(编号+名称) ──
        # 按表格行序原样读，不重新编号：
        #   二级的第一个三级行放二级科目名，该行的科目编号 = 二级科目编号；
        #   三级科目名 == 二级科目名的行不算是真正的三级；
        #   二级下没有真正三级科目时，二级节点不可展开（叶子）。
        self.tree_subject.clear()
        subj_df = self.index.subj_df
        l1_nodes = {}   # 一级 → [(二级名, 二级编号, [(三级编号, 三级名), ...])]（保持行序）
        if subj_df is not None and not subj_df.empty:
            for _, r in subj_df.iterrows():
                l1 = str(r.get('一级科目', '')).strip()
                l2 = str(r.get('二级科目', '')).strip()
                l3 = str(r.get('三级科目', '')).strip()
                code = self.index._subj_code(r)
                if not (l1 and l2 and l3):
                    continue
                fees = [f for f in self.index._split_keys(r.get('费用名称', ''))
                        if f and f != l3]
                groups = l1_nodes.setdefault(l1, [])
                g = next((x for x in groups if x[0] == l2), None)
                if g is None:
                    g = [l2, '', [], []]
                    groups.append(g)
                if l3 == l2:
                    # 三级=二级名的行：编号列就是二级科目编号；
                    # 该行本身也占一个三级科目名，额外费用名挂到二级节点下展示
                    if code:
                        g[1] = code
                    if fees:
                        g[3] = fees
                else:
                    g[2].append((code, l3, fees))

        def add_fee_items(parent, fees, owner_l3):
            """三级科目下的费用名称：只读展示，不参与本版匹配

            费用名唯一性由 _fee_taken 保证：不会与其他三级名/其他科目的
            费用名重复，所以这里只按名字展示即可。"""
            for fee in fees:
                it = QTreeWidgetItem([fee])
                it.setFlags(Qt.ItemIsSelectable | Qt.ItemIsEnabled)
                it.setData(0, Qt.UserRole,
                           {'level': 'fee', 'name': fee, 'code': '',
                            'owner': owner_l3})
                it.setToolTip(0,
                    f"费用名称：{fee}\n所属三级科目：{owner_l3}\n"
                    f"只读登记项，不参与本版匹配；要改请双击上级三级科目。")
                parent.addChild(it)

        for l1 in l1_nodes.keys():
            item_l1 = mk_item(l1, {'level': 'l1', 'name': l1})
            self.tree_subject.addTopLevelItem(item_l1)
            for l2, l2code, children, self_fees in l1_nodes[l1]:
                text2 = f"{l2code} {l2}".strip() if l2code else l2
                item_l2 = mk_item(text2, {'level': 'l2', 'name': l2, 'code': l2code})
                item_l1.addChild(item_l2)
                for l3code, l3, fees in children:
                    text3 = f"{l3code} {l3}".strip() if l3code else l3
                    item_l3 = mk_item(text3, {'level': 'l3', 'name': l3, 'code': l3code})
                    item_l2.addChild(item_l3)
                    add_fee_items(item_l3, fees, l3)
                add_fee_items(item_l2, self_fees, l2)
        # 程序刚打开时默认不展开（首次调用记录为空 → 全部折叠）；
        # 使用中由末尾的 _restore_expanded 恢复用户当前的展开状态

        # ── 部门树: 部门(带编号) > 小组（部门可勾选）──
        # 规则：小组名==部门名的行 = 部门本身（该行编号即部门编号）；
        #       小组名!=部门名的行 = 分组（该行编号即小组编号，编号和小组互为别名）。
        #       不分小组的部门只有本身行 → 叶子节点。部门按部门编号升序排列。
        # 重建期间屏蔽 itemChanged：setData/setCheckState 会触发信号，
        # 不能让半成品状态覆盖勾选记忆或触发重新分类
        self.tree_dept.blockSignals(True)
        try:
            self.tree_dept.clear()
            dept_nodes = {}   # 部门 → {'code': 部门编号, 'teams': [(编号, 小组名), ...]}
            for (big, code, team) in self.index.dept_df[['部门', '编号', '小组']].itertuples(index=False):
                big = str(big).strip()
                code = str(code).strip()
                team = str(team).strip()
                if not big:
                    continue
                node = dept_nodes.setdefault(big, {'code': '', 'teams': []})
                if team == big:
                    # 小组名==部门名 → 部门本身，编号即部门编号
                    if code:
                        node['code'] = code
                elif team:
                    node['teams'].append((code, team))

            remembered = self._load_depts_selection()
            # 部门按部门编号升序（无编号的排最后）
            for big, node in sorted(dept_nodes.items(),
                    key=lambda kv: (0 if kv[1]['code'] else 1, self._natural_key(kv[1]['code']))):
                text = f"{node['code']} {big}".strip()
                item_big = mk_item(text, {'level': 'big', 'name': big, 'code': node['code']})
                item_big.setFlags(item_big.flags() | Qt.ItemIsUserCheckable)
                # 默认全选；有记忆时按记忆勾选
                item_big.setCheckState(0,
                    Qt.Checked if (remembered is None or big in remembered) else Qt.Unchecked)
                self.tree_dept.addTopLevelItem(item_big)
                for code, team in sorted(node['teams'], key=lambda x: self._natural_key(x[0])):
                    # 文本：编号 小组名（编号==小组名时只显示一个）
                    text = f"{code} {team}" if code and code != team else (team or code)
                    item_tm = mk_item(text, {'level': 'team', 'name': team, 'code': code})
                    item_big.addChild(item_tm)
        finally:
            self.tree_dept.blockSignals(False)

        # 重建后恢复展开状态（使用中的展开/折叠保持原样）
        self._restore_expanded(self.tree_subject, subj_exp)
        self._restore_expanded(self.tree_dept, dept_exp)

        # 重建后恢复焦点选中（节点不存在时跳过，如刚被删除）
        self._restore_selection(self.tree_subject, subj_sel)
        self._restore_selection(self.tree_dept, dept_sel)

    # ── 树状态记忆：展开/折叠 + 焦点选中 ──
    @staticmethod
    def _item_meta(tree):
        """当前选中节点的 meta（dict）"""
        it = tree.currentItem()
        if it is None:
            return None
        return it.data(0, Qt.UserRole)

    @staticmethod
    def _expanded_state(tree):
        """记录树当前的展开状态：所有层级（含三级下的费用子节点）→ 是否展开"""
        states = {}

        def walk(it):
            m = it.data(0, Qt.UserRole)
            key = (m.get('level'), m.get('name'), m.get('code')) if m else it.text(0)
            states[key] = it.isExpanded()
            for i in range(it.childCount()):
                walk(it.child(i))

        for i in range(tree.topLevelItemCount()):
            walk(tree.topLevelItem(i))
        return states

    def _restore_expanded(self, tree, states):
        """恢复展开状态（只展开用户之前展开过的节点，其余保持折叠）"""
        if not states:
            return

        def walk(it):
            m = it.data(0, Qt.UserRole)
            key = (m.get('level'), m.get('name'), m.get('code')) if m else it.text(0)
            if states.get(key):
                it.setExpanded(True)
            for i in range(it.childCount()):
                walk(it.child(i))

        for i in range(tree.topLevelItemCount()):
            walk(tree.topLevelItem(i))

    @staticmethod
    def _find_tree_item(tree, name, code):
        """深度优先找 (名称+编号) 都匹配的节点，找不到返回 None"""
        def walk(item):
            m = item.data(0, Qt.UserRole)
            if m and m.get('name') == name and m.get('code') == code:
                return item
            for i in range(item.childCount()):
                r = walk(item.child(i))
                if r:
                    return r
            return None

        for i in range(tree.topLevelItemCount()):
            r = walk(tree.topLevelItem(i))
            if r:
                return r
        return None

    def _restore_selection(self, tree, meta):
        """按 (名称+编号) 在重建后的树里找回并选中（不比较级别——
        科目升级/降级后节点层级变了，仍要能找回并保持焦点）；
        setFocus 延迟到事件循环下一次，确保弹窗/按钮事件结束后
        光标（键盘焦点+高亮）最终落在原节点上"""
        if not meta:
            return
        r = self._find_tree_item(tree, meta.get('name'), meta.get('code'))
        if r:
            tree.setCurrentItem(r)
            tree.scrollToItem(r)
            QTimer.singleShot(0, tree.setFocus)

    # ── 树节点编辑保存 ──
    @staticmethod
    def _natural_key(s):
        """自然排序键：'B1','B2','B10' 按数字部分升序，而不是 'B1','B10','B2'"""
        return [int(t) if t.isdigit() else t.lower()
                for t in re.split(r'(\d+)', str(s))]

    def _subject_item_changed(self, item, col):
        """科目树 itemChanged 防御：编辑已改为双击弹窗（_subject_edit），
        这里只拦截"文本没变"的误触发（如重建树时 setData），不做任何写回"""
        return

    def _commit_changes(self, msg):
        """增删改后的标准收尾三步：保存索引（自动重建映射缓存）+ 刷新树 + 状态栏提示"""
        self.index.save_indexes()   # 写盘后自动重建映射缓存
        self.refresh_trees()
        self.statusBar().showMessage(msg)

    def _subject_edit(self, item, col):
        """科目树双击编辑 → 弹窗输入 编号+名称，写回科目索引"""
        meta = item.data(0, Qt.UserRole)
        if not meta:
            return
        level = meta.get('level')
        old_name = meta.get('name', '')
        old_code = meta.get('code', '')
        if level == 'fee':
            QMessageBox.information(self, "提示",
                "费用名称是只读展示，不能直接编辑。\n"
                "要改某个科目的费用名称，请双击它所属的三级科目。")
            return
        title = {'l1': '编辑一级科目', 'l2': '编辑二级科目', 'l3': '编辑三级科目'}.get(level)
        if not title:
            return
        df = self.index.subj_df
        if df is None or df.empty:
            return
        try:
            if level == 'l3':
                # 三级科目：完整编辑（编号+名称+费用名称+科目说明+管控部门+备注）
                mask = sc(df['三级科目']) == old_name
                if old_code:
                    mask &= sc(df['科目编号']) == old_code
                if not mask.any():
                    QMessageBox.warning(self, "提示", "索引中找不到该三级科目")
                    return
                r0 = df.loc[mask].iloc[0]
                vals = self._input_subject_full("编辑三级科目", {
                    'code': old_code, 'name': old_name,
                    'fees': str(r0.get('费用名称', '')),
                    'note': str(r0.get('科目说明', '')),
                    'ctrl': str(r0.get('管控部门', '')),
                    'remark': str(r0.get('备注', '')),
                })
                if vals is None:
                    return
                # 名称必填（2026-11-05 用户要求）：框里本来就是原名，只有用户
                # 主动清空才会走到这里——直接拦下，不静默沿用原名
                if not (vals['name'] or '').strip():
                    QMessageBox.warning(self, "名称不能为空",
                        "三级科目名不能为空。\n"
                        "名称是匹配依据，留空会让这个科目在报表里消失。\n\n"
                        "不想改名称就保留原样，直接点确定即可。")
                    return
                new_l3 = vals['name'].strip()
                new_code = (vals['code'] or new_l3).strip()
                # 1) 三级科目名全表唯一（匹配只认这一列），且不能撞别行的费用名
                kind, occ = self._l3_or_fee_taken(new_l3, exclude_mask=mask)
                if kind == 'l3':
                    QMessageBox.warning(self, "名称重复",
                        f"三级科目名 {new_l3} 已被使用：\n{occ}\n\n"
                        f"三级科目名是匹配键，全表只能有一处，请换名称后再保存。")
                    return
                if kind == 'fee':
                    QMessageBox.warning(self, "费用名称冲突",
                        f"费用名称 {new_l3} 已被其他科目使用：\n{occ}\n\n"
                        f"改成 {new_l3} 会让它同时成为三级科目名和别行的费用名，"
                        f"索引会产生歧义，请换名称后再保存。")
                    return
                # 2) 科目编号全表唯一
                occ = self._code_taken(new_code, exclude_mask=mask)
                if occ:
                    QMessageBox.warning(self, "编号重复",
                        f"编号 {new_code} 已被科目使用：\n{occ}\n请更换编号后再保存")
                    return
                # 3) 费用名称：全表唯一，且不能撞别的三级科目名。
                #    旧三级名是自动填充，改名时替换成新名；留空则自动补新名。
                fees = [f for f in self.index._split_keys(vals['fees'])
                        if f != old_name]
                if new_l3 and new_l3 not in fees:
                    fees.insert(0, new_l3)
                if not fees and new_l3:
                    fees = [new_l3]
                checked = []
                for f in fees:
                    if f in checked:
                        continue
                    if f != new_l3:
                        occ = self.index._fee_taken(f, new_l3, exclude_mask=mask)
                        if occ:
                            QMessageBox.warning(self, "费用名称重复",
                                f"费用名称 {f} 已被其他科目使用：\n{occ}\n\n"
                                f"费用名称全表只能出现在一个科目下，请改名或合并。")
                            return
                    checked.append(f)
                df.loc[mask, '科目编号'] = new_code
                df.loc[mask, '三级科目'] = new_l3
                df.loc[mask, '费用名称'] = '，'.join(checked)
                df.loc[mask, '科目说明'] = vals['note']
                df.loc[mask, '管控部门'] = vals['ctrl']
                df.loc[mask, '备注'] = vals['remark']
            else:
                # 编辑一级：只问名称，连编号框都不显示（2026-11-05 用户拍板）。
                # 一级科目没有编号——编号从二级开始，三级编号是二级的分支；
                # 索引里"一=二=三"那些行的编号属于同名二级科目，不是一级的。
                # 编辑二级：编号必填，清空直接拦下（框里预填的是原编号，
                # 只有主动清空才会走到拦截，不会让原有编号被无声清掉）。
                code, name = self._input_code_name(
                    title, old_code, old_name,
                    code_hint='', show_code=(level != 'l1'))
                if name is None or not name.strip():
                    return
                name = name.strip()
                if level == 'l2' and not code:
                    QMessageBox.warning(self, "编号不能为空",
                        "二级科目编号不能为空。\n"
                        "如没有数字编号，可直接填写科目名称\n")
                    return
                if level == 'l1':
                    # 一级名：全表一级列改，不碰任何编号列。
                    # 改成已有一级名 = 合并到那组，不再拦。
                    df.loc[sc(df['一级科目']) == old_name, '一级科目'] = name
                elif level == 'l2':
                    # 二级名：只改当前一级下的这一组；编号只写本身行。
                    # 同名二级在树里合并，不再拦。
                    l1 = self._node_l1(item)
                    group = (sc(df['一级科目']) == l1) & \
                            (sc(df['二级科目']) == old_name)
                    selfrow = group & (sc(df['三级科目']) == old_name)
                    if selfrow.any():
                        # 二级本身行的三级名会跟着改，必须继续满足三级名唯一；
                        # 也不能撞上别行已登记的费用名（否则索引出现歧义）
                        kind, occ = self._l3_or_fee_taken(name, exclude_mask=selfrow)
                        if kind == 'l3':
                            QMessageBox.warning(self, "名称重复",
                                f"三级科目名 {name} 已被使用：\n{occ}\n\n"
                                f"二级本身行的三级科目名会跟着二级名一起改；"
                                f"三级科目名全表只能有一处，请换名称后再保存。")
                            return
                        if kind == 'fee':
                            QMessageBox.warning(self, "费用名称冲突",
                                f"费用名称 {name} 已被其他科目使用：\n{occ}\n\n"
                                f"改成 {name} 会让它同时成为三级科目名和别行的"
                                f"费用名，索引会产生歧义，请换名称后再保存。")
                            return
                    occ = self._code_taken(code, exclude_mask=selfrow)
                    if occ:
                        QMessageBox.warning(self, "编号重复",
                            f"编号 {code} 已被科目使用：\n{occ}\n请更换编号后再保存")
                        return
                    if selfrow.any():
                        # 本身行的自动填充费用名：旧三级名换新三级名
                        for idx in df.index[selfrow]:
                            fees = [f for f in self.index._split_keys(
                                        df.at[idx, '费用名称']) if f != old_name]
                            if name not in fees:
                                fees.insert(0, name)
                            df.at[idx, '费用名称'] = '，'.join(fees)
                    df.loc[group, '二级科目'] = name
                    df.loc[selfrow, '三级科目'] = name
                    if code:
                        df.loc[selfrow, '科目编号'] = code
            self._commit_changes(f"已修改: {old_name}")
        except Exception as e:
            QMessageBox.critical(self, "保存失败", str(e))

    def _dept_item_changed(self, item, col):
        """部门树 itemChanged：只处理勾选变化（编辑已改为双击弹窗 _dept_edit）"""
        meta = item.data(0, Qt.UserRole)
        if not meta:
            return
        if meta.get('level') != 'big':
            return
        # 大组勾选变化：只保存勾选记忆，不主动重跑——等用户点【预览】
        self._save_depts_selection(self._selected_depts())
        if self.df_clean is not None:
            self.statusBar().showMessage(
                "部门勾选已保存，点【预览】按新勾选重新清洗")

    def _dept_edit(self, item, col):
        """部门树双击编辑 → 弹窗输入 编号+名称，写回部门索引"""
        meta = item.data(0, Qt.UserRole)
        if not meta:
            return
        level = meta.get('level')
        old_name = meta.get('name', '')
        old_code = meta.get('code', '')
        title = '编辑部门' if level == 'big' else ('编辑小组' if level == 'team' else '')
        if not title:
            return
        code, name = self._input_code_name(title, old_code, old_name, name_optional=True)
        if name is None:
            return
        name = name.strip()
        # 名称留空 → 自动存为和编号一样（小组名可以不写）
        if not name and code:
            name = code
        if not name:
            return

        df = self.index.dept_df
        if df is None:
            return
        try:
            if level == 'big':
                # 部门名：部门列全改；本身行（小组==旧部门名）的小组列同步改
                big_mask = sc(df['部门']) == old_name
                selfrow = big_mask & (sc(df['小组']) == old_name)
                if name != old_name:
                    df.loc[big_mask, '部门'] = name
                    df.loc[selfrow, '小组'] = name
                # 部门编号：写在本身行（小组==部门名）的编号列；
                # 该部门没有本身行时（旧表结构）追加一行部门本身
                if code:
                    if selfrow.any():
                        df.loc[selfrow, '编号'] = code
                    else:
                        df.loc[len(df)] = {'部门': name, '编号': code, '小组': name}
            elif level == 'team':
                # 小组：按 (部门+小组名) 定位（编号可同时改）
                big = self._dept_node_big(item)
                mask = (sc(df['部门']) == big) & \
                       (sc(df['小组']) == old_name)
                if old_code:
                    mask &= sc(df['编号']) == old_code
                if code:
                    df.loc[mask, '编号'] = code
                if name != old_name:
                    df.loc[mask, '小组'] = name
            self._commit_changes(f"已修改: {old_name} → {name}")
        except Exception as e:
            QMessageBox.critical(self, "保存失败", str(e))

    # ── 公共输入框：编号 + 名称 ──
    def _input_code_name(self, title, default_code='', default_name='',
                         code_editable=True, name_optional=False, code_hint='可空',
                         show_code=True):
        """弹窗输入两个值：编号、名称。返回 (编号, 名称) 或 (None, None)
        code_editable=False：编号框灰掉不可填（新增一级科目时编号由二级/三级填，
        一级科目行本身不填编号）
        show_code=False：整个编号框不显示，只问名称，返回的编号固定是 ''
        （2026-11-05 用户拍板：一级科目没有编号，编号从二级开始，
        编辑一级科目不该出现编号框）

        标签括号里的说明是给用户看的（2026-09-11 用户要求"可以为空的加上括号提醒"）：
        留空的后果各调用点不同（有的是拿名称顶上，有的保持原值），所以由调用方用
        code_hint 写清楚。**科目类**弹窗统一写"必填，不填就用名称"或"留空不改"
        （2026-11-05 用户要求：编号不允许为空，不能再写"可空"误导）；
        部门/小组弹窗仍可写"可空"，名称留空拿编号顶上（由 name_optional 说明）"""
        from PySide6.QtWidgets import QDialog, QFormLayout, QLineEdit, QDialogButtonBox
        dlg = QDialog(self)
        dlg.setWindowTitle(title)
        set_dialog_font(dlg)
        layout = QFormLayout(dlg)
        code_edit = QLineEdit(default_code)
        if not code_editable:
            code_edit.setEnabled(False)   # 灰掉编号框：新增一级科目无需填编号
        name_edit = QLineEdit(default_name)
        # code_hint 为空 → 只写"编号:"，不带括号（2026-11-05 用户要求
        # 新增子级去掉括号，标签干净一点）
        if code_editable and code_hint:
            code_label = f"编号（{code_hint}）:"
        else:
            code_label = "编号:"
        if show_code:
            layout.addRow(code_label, code_edit)
        layout.addRow("名称（可空）:" if name_optional else "名称:", name_edit)
        btns = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        btns.accepted.connect(dlg.accept)
        btns.rejected.connect(dlg.reject)
        layout.addRow(btns)
        cap_dialog_to_screen(dlg)
        if dlg.exec() == QDialog.Accepted:
            if not show_code:
                return '', name_edit.text().strip()
            return code_edit.text().strip(), name_edit.text().strip()
        return None, None

    def _input_add_l1(self):
        """新增一级科目弹窗：一级科目名称(必填) + 二级科目名称(预填一级名,可改)
        + 二级科目编号(可空)
        一级只作分类，创建一级时必须同时建默认二级科目；编号不自动生成，
        留空由调用方填成二级名称（编号和名称完全等价）。
        标签写全"一级科目名称/二级科目名称/二级科目编号"、不挂括号说明
        （2026-11-05 用户要求）。
        返回 (一级名, 二级名, 编号) 或 (None, None, None)（取消）"""
        from PySide6.QtWidgets import QDialog, QFormLayout, QLineEdit, QDialogButtonBox
        dlg = QDialog(self)
        dlg.setWindowTitle("新增一级科目")
        set_dialog_font(dlg)
        layout = QFormLayout(dlg)
        l1_edit = QLineEdit()
        l2_edit = QLineEdit()
        code_edit = QLineEdit()

        def sync_l2(text):
            if not l2_edit.isModified():
                l2_edit.setText(text)

        l1_edit.textChanged.connect(sync_l2)   # 二级名默认跟一级名，用户改过就不动
        # 标签写全科目层级、去掉括号说明（2026-11-05 用户要求）
        layout.addRow("一级科目名称:", l1_edit)                   # 必填（下面会拦）
        layout.addRow("二级科目名称:", l2_edit)                   # 留空 = 同上级
        layout.addRow("二级科目编号:", code_edit)                 # 留空 = 用二级名
        btns = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        btns.accepted.connect(dlg.accept)
        btns.rejected.connect(dlg.reject)
        layout.addRow(btns)
        cap_dialog_to_screen(dlg)
        if dlg.exec() == QDialog.Accepted:
            l1 = l1_edit.text().strip()
            l2 = l2_edit.text().strip() or l1
            if not l1:
                QMessageBox.warning(self, "提示", "一级科目名称不能为空")
                return self._input_add_l1()
            return l1, l2, code_edit.text().strip()
        return None, None, None

    def _input_subject_full(self, title, defaults):
        """三级科目完整编辑弹窗：编号、名称、费用名称、科目说明、管控部门、备注
        返回 dict 或 None（取消）"""
        from PySide6.QtWidgets import QDialog, QFormLayout, QLineEdit, QDialogButtonBox
        dlg = QDialog(self)
        dlg.setWindowTitle(title)
        set_dialog_font(dlg)
        layout = QFormLayout(dlg)
        edits = {}
        # 标签说明（2026-11-05 用户要求）：编号/名称是必填项，不再写"可空"。
        # 编号留空只是兜底——自动取名称顶上；名称留空在保存时会被拦下。
        for key, label in [('code', '编号（必填，不填就用名称）:'),
                           ('name', '名称（必填）:'),
                           ('fees', '费用名称（可空）:'),
                           ('note', '科目说明（可空）:'),
                           ('ctrl', '管控部门（可空）:'),
                           ('remark', '备注（可空）:')]:
            e = QLineEdit(defaults.get(key, ''))
            if key == 'fees':
                e.setMinimumHeight(32)   # 费用名称框加高（2026-11-05 用户要求）
            edits[key] = e
            layout.addRow(label, e)
            # 费用名称输入提示：多个名称用逗号隔开（2026-11-05 起统一用逗号）
            if key == 'fees':
                tip = QLabel('多个名称用逗号隔开，如：快递费，物流费')
                tip.setStyleSheet('color: #888888;')   # 字号跟随弹窗统一大字号
                tip.setWordWrap(True)
                layout.addRow('', tip)
        btns = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        btns.accepted.connect(dlg.accept)
        btns.rejected.connect(dlg.reject)
        layout.addRow(btns)
        cap_dialog_to_screen(dlg)
        if dlg.exec() == QDialog.Accepted:
            return {k: e.text().strip() for k, e in edits.items()}
        return None

    # ── 科目树：新增 ──
    def _code_taken(self, code, exclude_mask=None):
        """编号是否已被索引中其他行占用。

        返回占用行的路径文本（一级/二级/三级）或 None。
        exclude_mask: 布尔 Series，标记"正在编辑的那一行"，查重时跳过它。
        """
        if not code:
            return None
        df = self.index.subj_df
        if df is None or df.empty:
            return None
        m = sc(df['科目编号']) == code
        if exclude_mask is not None:
            m &= ~exclude_mask
        if not m.any():
            return None
        r0 = df.loc[m].iloc[0]
        parts = [str(r0.get(c, '')).strip() for c in ('一级科目', '二级科目', '三级科目')]
        parts = [p for p in parts if p]
        return ' / '.join(parts)

    def _l3_or_fee_taken(self, name, exclude_mask=None):
        """三级名冲突检查：返回 (kind, 占用路径)，无冲突 (None, None)。

        三级科目名不只是不能和别的三级名重复，也不能撞上别行已登记的
        费用名——费用名全表唯一且不能和三级名同字，两个方向都要拦。
        """
        occ = self.index._l3_taken(name, exclude_mask=exclude_mask)
        if occ:
            return 'l3', occ
        occ = self.index._fee_taken(name, '', exclude_mask=exclude_mask)
        if occ:
            return 'fee', occ
        return None, None

    def _subject_add(self, mode):
        """mode: 'l1'=新增一级, 'child'=选中节点的子级"""
        df = self.index.subj_df
        if df is None:
            return
        if mode == 'l1':
            # 新增一级：必须同时建默认二级科目（预填一级名，用户可直接改）。
            # 一级只作分类；同名一级已在 → 合并，不再新建节点。
            l1, l2, code = self._input_add_l1()
            if not l1:
                return
            occ = self.index._l1_exists(l1)
            if occ:
                QMessageBox.warning(self, "一级科目已存在",
                    f"一级科目 {l1} 已存在：\n{occ}\n\n"
                    f"一级科目重名会自动合并，请直接在现有节点下新增二级科目。")
                return
            kind, occ = self._l3_or_fee_taken(l2)
            if kind == 'l3':
                QMessageBox.warning(self, "名称重复",
                    f"三级科目名 {l2} 已被使用：\n{occ}\n\n"
                    f"三级科目名全表只能有一处，请换名称后再新增。")
                return
            if kind == 'fee':
                QMessageBox.warning(self, "费用名称冲突",
                    f"费用名称 {l2} 已被其他科目使用：\n{occ}\n\n"
                    f"用它当三级科目名会和别行的费用名同字，请换名称后再新增。")
                return
            code = code or l2
            occ = self._code_taken(code)
            if occ:
                QMessageBox.warning(self, "编号重复",
                    f"编号 {code} 已被科目使用：\n{occ}\n请更换编号后再新增")
                return
            df.loc[len(df)] = self.index._new_subject_row(l1, l2, l2, code)
            self._commit_changes(f"已新增一级科目: {l1}（默认二级: {l2}）")
            return

        item = self.tree_subject.currentItem()
        if item is None:
            QMessageBox.warning(self, "提示", "请先选中一个科目节点，再点'新增子级'")
            return
        meta = item.data(0, Qt.UserRole)
        if not meta:
            return
        level = meta.get('level')
        if level == 'fee':
            QMessageBox.information(self, "提示",
                "费用名称是只读展示，下面不能再新增子级。\n"
                "要改费用名称，请双击它所属的三级科目。")
            return

        if level == 'l1':
            default_code = ''
            default_name = ''
        elif level in ('l2', 'l3'):
            default_code = meta.get('code', '')
            default_name = ''
        else:
            return
        # 科目树的"新增子级"不再在编号后面挂括号说明（2026-11-05 用户要求）。
        # 兜底行为没变：编号留空仍自动取名称。
        code, name = self._input_code_name(
            "新增子级", default_code, default_name, code_hint='')
        if name is None or not name:
            return
        if level == 'l1':
            # 先查二级是否已存在：已经有了就不要再往下建，否则提示会被
            # 后面的三级名查重挡住，用户看到的理由不对
            l1 = meta['name']
            occ = self.index._l2_exists(l1, name)
            if occ:
                QMessageBox.warning(self, "二级科目已存在",
                    f"一级科目 {l1} 下已有二级科目 {name}：\n{occ}\n\n"
                    f"请在该二级科目下新增三级科目。")
                return
        elif level == 'l3':
            # 三级科目下只展示费用名称（只读），不能再新增子级
            QMessageBox.information(self, "提示",
                "三级科目下不能再新增子级\n\n"
                "要添加新的三级科目，请选中它所属的二级科目，再点'新增子级'。\n"
                "费用名称是只读展示，要改请双击该三级科目。")
            return

        # 三级科目名全表唯一（无论新建二级还是三级，最后都落成一行三级名）
        kind, occ = self._l3_or_fee_taken(name)
        if kind == 'l3':
            QMessageBox.warning(self, "名称重复",
                f"三级科目名 {name} 已被使用：\n{occ}\n\n"
                f"三级科目名是匹配键，全表只能有一处，请换名称后再新增。")
            return
        if kind == 'fee':
            QMessageBox.warning(self, "费用名称冲突",
                f"费用名称 {name} 已被其他科目使用：\n{occ}\n\n"
                f"用它当三级科目名会和别行的费用名同字，请换名称后再新增。")
            return
        code = code or name   # 编号留空 → 默认=名称（编号和名称完全等价）
        occ = self._code_taken(code)
        if occ:
            QMessageBox.warning(self, "编号重复",
                f"编号 {code} 已被科目使用：\n{occ}\n请更换编号后再新增")
            return

        if level == 'l1':
            # 一级下新增二级：二级=三级=名称，编号列 = 二级科目编号
            l1 = meta['name']
            df.loc[len(df)] = self.index._new_subject_row(l1, name, name, code)
        elif level == 'l2':
            # 二级下新增三级
            l1 = self._node_l1(item)
            l2 = meta['name']
            df.loc[len(df)] = self.index._new_subject_row(l1, l2, name, code)
        else:
            return
        self._commit_changes(f"已新增: {code} {name}")

    def _node_l1(self, item):
        """找节点的所属一级科目"""
        while item.parent() is not None:
            item = item.parent()
        meta = item.data(0, Qt.UserRole)
        return meta.get('name', '') if meta else ''

    def _node_l2(self, item):
        """找节点的所属二级科目"""
        p = item.parent()
        if p is None:
            return ''
        meta = p.data(0, Qt.UserRole)
        return meta.get('name', '') if meta else ''

    # ── 科目树：删除 ──
    def _subject_delete(self):
        item = self.tree_subject.currentItem()
        if item is None:
            QMessageBox.warning(self, "提示", "请先选中要删除的节点")
            return
        meta = item.data(0, Qt.UserRole)
        if not meta:
            return
        level = meta.get('level')
        name = meta.get('name', '')
        if level == 'fee':
            QMessageBox.information(self, "提示",
                "费用名称是只读展示，不能单独删除。\n"
                "要去掉它，请双击上级三级科目，在“费用名称”里删掉后保存。")
            return
        df = self.index.subj_df
        if df is None or df.empty:
            return

        if QMessageBox.question(self, "确认删除",
                f"确定删除 '{name}' 及其所有下级科目？") != QMessageBox.Yes:
            return

        try:
            if level == 'l1':
                df.drop(df[sc(df['一级科目']) == name].index, inplace=True)
            elif level == 'l2':
                l1 = self._node_l1(item)
                mask = (sc(df['一级科目']) == l1) & \
                       (sc(df['二级科目']) == name)
                df.drop(df[mask].index, inplace=True)
            elif level == 'l3':
                # 删指定三级科目（按名称+编号定位）
                code = meta.get('code', '')
                mask = sc(df['三级科目']) == name
                if code:
                    mask &= sc(df['科目编号']) == code
                df.drop(df[mask].index, inplace=True)
            df.reset_index(drop=True, inplace=True)
            self._commit_changes(f"已删除: {name}")
        except Exception as e:
            QMessageBox.critical(self, "删除失败", str(e))

    # ── 科目树：右键升级/降级 ──
    def _subject_menu(self, pos):
        """科目树右键菜单：升一级 / 降一级"""
        from PySide6.QtWidgets import QMenu
        item = self.tree_subject.itemAt(pos)
        if item is None:
            return
        meta = item.data(0, Qt.UserRole)
        if meta and meta.get('level') == 'fee':
            self.statusBar().showMessage("费用名称是只读展示，不能升级/降级")
            return
        self.tree_subject.setCurrentItem(item)
        menu = QMenu(self)
        act_up = menu.addAction("升一级（下级科目跟随）")
        act_dn = menu.addAction("降一级（下级科目跟随）")
        act = menu.exec(self.tree_subject.viewport().mapToGlobal(pos))
        if act == act_up:
            self._subject_move_level('up')
        elif act == act_dn:
            self._subject_move_level('down')

    def _pick_target(self, title, items, default=''):
        """下拉框弹窗选择目标一级科目，返回选中项或 None（取消）"""
        from PySide6.QtWidgets import QDialog, QFormLayout, QDialogButtonBox
        dlg = QDialog(self)
        dlg.setWindowTitle(title)
        set_dialog_font(dlg)
        layout = QFormLayout(dlg)
        combo = PopupComboBox()
        combo.addItems(items)
        combo.setSizeAdjustPolicy(QComboBox.AdjustToContents)
        if default in items:
            combo.setCurrentText(default)
        layout.addRow("目标一级科目:", combo)
        btns = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        btns.accepted.connect(dlg.accept)
        btns.rejected.connect(dlg.reject)
        layout.addRow(btns)
        cap_dialog_to_screen(dlg)
        if dlg.exec() == QDialog.Accepted:
            return combo.currentText()
        return None

    def _subject_move_level(self, direction):
        """科目升级/降级（整棵子树跟随），'up'=升一级 'down'=降一级

        升级：
          三级 → 二级：直接挂靠在原来的一级下面，不弹窗
          二级 → 一级：其下所有三级都升为二级，成为顶级一级
          一级已顶级，不能升级
        降级：
          二级 → 三级：弹窗选择挂在哪个二级下面（目标二级，排除自己），
                       整棵降为该二级下的三级
          一级 → 二级：弹窗选择挂在哪个一级下面（排除自己），
                       整体降为该一级下的二级，其原二级们变三级
          三级已最低，不能降级
        编号列保持原值，行位置不变（科目索引按表格原样读）
        """
        item = self.tree_subject.currentItem()
        if item is None:
            QMessageBox.warning(self, "提示", "请先选中要升级/降级的科目节点")
            return
        meta = item.data(0, Qt.UserRole)
        if not meta:
            return
        level = meta.get('level')
        name = meta.get('name', '')
        code = meta.get('code', '')
        if level == 'fee':
            QMessageBox.information(self, "提示",
                "费用名称是只读展示，不能升级/降级。\n"
                "要调整科目层级，请选中科目节点操作。")
            return
        df = self.index.subj_df
        if df is None or df.empty:
            return

        l1 = self._node_l1(item)
        l2 = self._node_l2(item) if level == 'l3' else ''

        def col(c):
            return sc(df[c])

        # 所有一级科目名（弹窗选择的目标列表，去空去重）
        all_l1 = sorted({x for x in col('一级科目') if x})

        try:
            if direction == 'up':
                if level == 'l1':
                    QMessageBox.information(self, "提示", "一级科目已经是最顶级，不能升级")
                    return
                if level == 'l2':
                    # 二级升一级：其下所有三级都升为二级，成为顶级一级
                    # 本身行 (a,b,b)→(b,b,b)；三级行 (a,b,c)→(b,c,c)
                    mask = (col('一级科目') == l1) & (col('二级科目') == name)
                    m_self = mask & (col('三级科目') == name)
                    m_kids = mask & (col('三级科目') != name)
                    df.loc[m_self, '一级科目'] = name
                    df.loc[m_kids, '一级科目'] = name
                    df.loc[m_kids, '二级科目'] = df.loc[m_kids, '三级科目'].values
                elif level == 'l3':
                    # 三级升二级：直接挂靠在原来的一级下面 (a,b,c)→(a,c,c)
                    mask = (col('一级科目') == l1) & (col('二级科目') == l2) & \
                           (col('三级科目') == name)
                    if code:
                        mask &= col('科目编号') == code
                    df.loc[mask, '二级科目'] = name
            else:
                if level == 'l3':
                    QMessageBox.information(self, "提示", "三级科目已经是最低级别，不能降级")
                    return
                if level == 'l1':
                    # 弹窗选目标一级（排除自己），a 整体降为其下的二级
                    others = [x for x in all_l1 if x != name]
                    if not others:
                        QMessageBox.information(self, "提示", "没有其他一级科目可供降级")
                        return
                    target = self._pick_target("降级 - 选择目标一级科目", others)
                    if target is None:
                        return
                    m_self = (col('一级科目') == name) & (col('二级科目') == name) & \
                             (col('三级科目') == name)
                    m_kids = (col('一级科目') == name) & (col('二级科目') != name)
                    df.loc[m_self, '一级科目'] = target             # (t,a,a)
                    df.loc[m_kids, '一级科目'] = target             # 一级=t
                    df.loc[m_kids, '二级科目'] = name                # 二级=a，原二级们变三级
                elif level == 'l2':
                    # 弹窗只列原一级下的二级科目（带上编号，排除自己），
                    # 整棵降为目标二级下的三级，一级不变
                    seen = {}   # 二级名 → 二级编号（本身行的编号）
                    for _, r in df.iterrows():
                        a = str(r.get('一级科目', '')).strip()
                        b2 = str(r.get('二级科目', '')).strip()
                        if a == l1 and b2 and b2 != name:
                            c3 = str(r.get('三级科目', '')).strip()
                            code2 = self.index._subj_code(r) if c3 == b2 else ''
                            if b2 not in seen:
                                seen[b2] = code2
                            elif code2 and not seen[b2]:
                                seen[b2] = code2   # 本身行后出现时补上编号
                    if not seen:
                        QMessageBox.information(self, "提示",
                            "该一级科目下没有其他二级科目可供降级")
                        return
                    items = []
                    for b2 in seen:
                        bcode = seen[b2]
                        items.append(f"{bcode} {b2}".strip() if bcode else b2)
                    default = items[0]
                    target = self._pick_target("降级 - 选择目标二级科目", items, default)
                    if target is None:
                        return
                    # 从显示文本（可能带编号前缀）还原二级名
                    tl2 = target
                    for b2, bcode in seen.items():
                        disp = f"{bcode} {b2}".strip() if bcode else b2
                        if disp == target:
                            tl2 = b2
                            break
                    mask = (col('一级科目') == l1) & (col('二级科目') == name)
                    df.loc[mask, '二级科目'] = tl2   # (l1,tl2,b) (l1,tl2,c)
            self._commit_changes(f"科目已{'升级' if direction == 'up' else '降级'}: {name}")
        except Exception as e:
            QMessageBox.critical(self, "保存失败", str(e))

    # ── 部门树：新增 ──
    def _dept_add(self, mode):
        """mode: 'big'=新增部门(一级), 'child'=选中部门下新增小组"""
        df = self.index.dept_df
        if df is None:
            return
        if mode == 'big':
            code, name = self._input_code_name("新增部门", name_optional=True)
            if name is None:
                return
            # 名称留空 → 自动用编号当部门名（与编辑部门/新增小组的惯例对齐，2026-08-25 实施）
            if not name and code:
                name = code
            if not name:
                QMessageBox.warning(self, "提示", "编号和部门名称不能都为空")
                return
            # 部门行：部门=名称、编号=编号、小组=名称（编号和小组互为别名）
            df.loc[len(df)] = {'部门': name, '编号': code if code else name, '小组': name}
            self._commit_changes(f"已新增部门: {code} {name}")
            return

        item = self.tree_dept.currentItem()
        if item is None:
            QMessageBox.warning(self, "提示", "请先选中一个部门节点，再点'新增子级'")
            return
        meta = item.data(0, Qt.UserRole)
        if not meta:
            return
        level = meta.get('level')

        if level == 'big':
            # 选中的是部门 → 新增小组（编号+名称）
            # 小组名/编号可以有一个不填：留空时默认=另一个（编号和名称完全等价）
            code, team = self._input_code_name("新增小组", name_optional=True)
            if team is None:
                return
            team = team.strip()
            if not team:
                team = code
            if not code:
                code = team
            if not team:
                QMessageBox.warning(self, "提示", "编号和小组名不能都为空")
                return
            df.loc[len(df)] = {'部门': meta['name'], '编号': code, '小组': team}
        elif level == 'team':
            # 小组是叶子，下面不能再新增
            QMessageBox.information(self, "提示",
                "小组下不能再新增子级\n\n"
                "要添加新的小组，请选中它所属的部门，再点'新增子级'")
            return
        else:
            return
        self._commit_changes("已新增小组")

    def _dept_node_big(self, item):
        """找部门树节点的所属大组"""
        while item.parent() is not None:
            item = item.parent()
        meta = item.data(0, Qt.UserRole)
        return meta.get('name', '') if meta else ''

    # ── 部门树：删除 ──
    def _dept_delete(self):
        item = self.tree_dept.currentItem()
        if item is None:
            QMessageBox.warning(self, "提示", "请先选中要删除的节点")
            return
        meta = item.data(0, Qt.UserRole)
        if not meta:
            return
        level = meta.get('level')
        name = meta.get('name', '')
        df = self.index.dept_df
        if df is None or df.empty:
            return

        if QMessageBox.question(self, "确认删除",
                f"确定删除 '{name}' 及其所有下级？") != QMessageBox.Yes:
            return

        try:
            if level == 'big':
                df.drop(df[sc(df['部门']) == name].index, inplace=True)
            elif level == 'team':
                code = meta.get('code', '')
                mask = (sc(df['编号']) == code) & \
                       (sc(df['小组']) == name)
                df.drop(df[mask].index, inplace=True)
            df.reset_index(drop=True, inplace=True)
            self._commit_changes(f"已删除: {name}")
        except Exception as e:
            QMessageBox.critical(self, "删除失败", str(e))

    # ── 布局 ──
    def _build_ui(self):
        central = QWidget()
        self.setCentralWidget(central)
        root = QVBoxLayout(central)
        root.setSpacing(8)
        root.setContentsMargins(10, 10, 10, 10)

        # 顶部：上传 | 文件路径 | 月份 | 预览
        top = QFrame()
        top.setStyleSheet("QFrame{background:#e8f3ef; border-radius:6px;}")
        top_layout = QHBoxLayout(top)
        top_layout.setContentsMargins(12, 10, 12, 10)

        # 最左边：预算路径 + 选择按钮（初始未选择，显示"预算:未选择"）
        self.lbl_budget = QLabel("预算:未选择")
        self.lbl_budget.setStyleSheet("color:#4a5568;")
        self.lbl_budget.setToolTip("点击选择预算文件夹")
        top_layout.addWidget(self.lbl_budget)
        self.btn_budget = QPushButton("预算")
        self.btn_budget.setMinimumHeight(38)
        self.btn_budget.setStyleSheet(self._btn_style("#7fb8a8"))
        self.btn_budget.clicked.connect(self._pick_budget_dir)
        top_layout.addWidget(self.btn_budget)

        # 输出路径 + 选择按钮：生成结果直接输出到用户指定文件夹
        self.lbl_output = QLabel("输出:未指定（默认 output/）")
        self.lbl_output.setStyleSheet("color:#4a5568;")
        self.lbl_output.setToolTip("点击选择输出文件夹（生成结果保存到该文件夹）")
        top_layout.addWidget(self.lbl_output)
        self.btn_output = QPushButton("输出")
        self.btn_output.setMinimumHeight(38)
        self.btn_output.setStyleSheet(self._btn_style("#7fb8a8"))
        self.btn_output.clicked.connect(self._pick_output_dir)
        top_layout.addWidget(self.btn_output)

        # 文件路径
        self.lbl_file = QLabel("未选择文件")
        self.lbl_file.setStyleSheet("color:#4a5568;")
        top_layout.addWidget(self.lbl_file, 1)

        # 上传|预览在右
        self.btn_upload = QPushButton("上传")
        self.btn_upload.setMinimumHeight(38)
        self.btn_upload.setStyleSheet(self._btn_style("#4db6ac"))
        self.btn_upload.clicked.connect(self.upload)
        top_layout.addWidget(self.btn_upload)

        self.btn_clean = QPushButton("预览")
        self.btn_clean.setMinimumHeight(38)
        self.btn_clean.setStyleSheet(self._btn_style("#4db6ac"))
        self.btn_clean.setEnabled(True)
        self.btn_clean.clicked.connect(self.clean_and_analyze)
        top_layout.addWidget(self.btn_clean)

        root.addWidget(top)

        # 中间：科目索引 | 部门索引(带勾选) | 月度预览
        splitter = QSplitter(Qt.Horizontal)

        # 科目索引树（可双击编辑 + 新增/删除）
        subj_box = QGroupBox("科目索引")
        subj_layout = QVBoxLayout(subj_box)
        subj_bar = QHBoxLayout()
        btn_subj_l1 = QPushButton("新增一级")
        btn_subj_l1.clicked.connect(lambda: self._subject_add('l1'))
        btn_subj_child = QPushButton("新增子级")
        btn_subj_child.clicked.connect(lambda: self._subject_add('child'))
        btn_subj_del = QPushButton("删除选中")
        btn_subj_del.clicked.connect(self._subject_delete)
        subj_bar.addWidget(btn_subj_l1)
        subj_bar.addWidget(btn_subj_child)
        subj_bar.addWidget(btn_subj_del)
        subj_bar.addStretch()
        subj_layout.addLayout(subj_bar)

        self.tree_subject = QTreeWidget()
        self.tree_subject.setHeaderHidden(True)
        # 双击 → 弹窗编辑（编号+名称）；右键 → 升级/降级；itemChanged 仅防御
        self.tree_subject.setContextMenuPolicy(Qt.CustomContextMenu)
        self.tree_subject.customContextMenuRequested.connect(self._subject_menu)
        self.tree_subject.itemDoubleClicked.connect(self._subject_edit)
        self.tree_subject.itemChanged.connect(self._subject_item_changed)
        subj_layout.addWidget(self.tree_subject)

        # 索引为空提示：居中显示在模块背景底部
        self.lbl_subj_empty = QLabel("科目索引为空\n请点击上方 新增一级 手动添加")
        self.lbl_subj_empty.setAlignment(Qt.AlignCenter)
        self.lbl_subj_empty.setStyleSheet("color:#b0b6c0; font-size:13px; padding:6px;")
        self.lbl_subj_empty.setVisible(False)
        subj_layout.addWidget(self.lbl_subj_empty)

        splitter.addWidget(subj_box)

        # 部门索引树（带勾选框 + 双击编辑 + 新增/删除）
        dept_box = QGroupBox("部门索引")
        dept_layout = QVBoxLayout(dept_box)
        dept_bar = QHBoxLayout()
        btn_dept_big = QPushButton("新增部门")
        btn_dept_big.clicked.connect(lambda: self._dept_add('big'))
        btn_dept_child = QPushButton("新增子级")
        btn_dept_child.clicked.connect(lambda: self._dept_add('child'))
        btn_dept_del = QPushButton("删除选中")
        btn_dept_del.clicked.connect(self._dept_delete)
        dept_bar.addWidget(btn_dept_big)
        dept_bar.addWidget(btn_dept_child)
        dept_bar.addWidget(btn_dept_del)
        dept_bar.addStretch()
        dept_layout.addLayout(dept_bar)

        # 全选/全不选 单独放第二行
        dept_bar2 = QHBoxLayout()
        btn_dept_all = QPushButton("全选")
        btn_dept_all.clicked.connect(lambda: self._set_all_depts(True))
        btn_dept_none = QPushButton("全不选")
        btn_dept_none.clicked.connect(lambda: self._set_all_depts(False))
        dept_bar2.addWidget(btn_dept_all)
        dept_bar2.addWidget(btn_dept_none)
        dept_bar2.addStretch()
        dept_layout.addLayout(dept_bar2)

        self.tree_dept = QTreeWidget()
        self.tree_dept.setHeaderHidden(True)
        # 双击 → 弹窗编辑（编号+名称）；itemChanged 只处理勾选
        self.tree_dept.itemDoubleClicked.connect(self._dept_edit)
        self.tree_dept.itemChanged.connect(self._dept_item_changed)
        dept_layout.addWidget(self.tree_dept)

        # 索引为空提示：居中显示在模块背景底部
        self.lbl_dept_empty = QLabel("部门索引为空\n请点击上方 新增部门 手动添加")
        self.lbl_dept_empty.setAlignment(Qt.AlignCenter)
        self.lbl_dept_empty.setStyleSheet("color:#b0b6c0; font-size:13px; padding:6px;")
        self.lbl_dept_empty.setVisible(False)
        dept_layout.addWidget(self.lbl_dept_empty)
        splitter.addWidget(dept_box)

        # 月度费用汇总预览（树：月份 → 部门，两列，表格样式）
        left_box = QGroupBox("月度费用汇总预览")
        left_layout = QVBoxLayout(left_box)
        self.tree_month = QTreeWidget()
        self.tree_month.setColumnCount(2)
        self.tree_month.setHeaderHidden(True)
        # 隐藏表头后仍需固定列宽：第0列拉伸，金额列固定90
        hdr = self.tree_month.header()
        hdr.setStretchLastSection(False)
        hdr.setSectionResizeMode(0, QHeaderView.Stretch)
        hdr.setSectionResizeMode(1, QHeaderView.Fixed)
        self.tree_month.setColumnWidth(1, 90)
        self.tree_month.setAlternatingRowColors(True)
        self.tree_month.setIndentation(14)

        # 问题小窗口（无标题）：预览阶段只检查不分类——匹配不到科目的费用列
        # 在这里；未匹配的行照常计入上方预览统计；双击条目弹窗查看未匹配费用
        # （只读，2026-11-06 起弹窗内不再提供归属/新建科目）。
        # 常驻显示：没有问题时显示"全部已匹配"占位提示，不隐藏。
        # 问题框与预览树之间放纵向分隔条：条目多时可拖高看全，不设固定上限高
        self.list_issues = QListWidget()
        self.list_issues.setMinimumHeight(40)
        self.list_issues.itemDoubleClicked.connect(self._on_issue_dblclick)
        issues_split = QSplitter(Qt.Vertical)
        issues_split.setChildrenCollapsible(False)
        issues_split.addWidget(self.tree_month)
        issues_split.addWidget(self.list_issues)
        issues_split.setStretchFactor(0, 1)
        issues_split.setStretchFactor(1, 0)
        issues_split.setSizes([500, 90])
        left_layout.addWidget(issues_split)

        self.lbl_stats = QLabel("等待上传数据...")
        self.lbl_stats.setStyleSheet("color:#4a5568;")
        self.lbl_stats.setWordWrap(True)
        left_layout.addWidget(self.lbl_stats)

        # 单位说明：放在模块最底部一行，右对齐
        lbl_unit = QLabel("单位：万元")
        lbl_unit.setAlignment(Qt.AlignRight)
        lbl_unit.setStyleSheet("color:#8a94a3; font-size:12px;")
        left_layout.addWidget(lbl_unit)
        splitter.addWidget(left_box)

        # 部门索引宽度 = 科目索引宽度（保持一致）；两个索引框都收窄，
        # 剩余宽度全部给月度费用汇总预览（窗口拉伸时预览跟随扩大）
        subj_w = 160
        dept_w = subj_w
        splitter.setStretchFactor(0, 0)
        splitter.setStretchFactor(1, 0)
        splitter.setStretchFactor(2, 1)
        splitter.setSizes([subj_w, dept_w, 1000])

        root.addWidget(splitter, 1)

        # 底部：进度条(小,最左) | 月份下拉(固定大小) | 生成按钮(最右)
        bottom = QHBoxLayout()
        bottom.setSpacing(8)

        self.progress = QProgressBar()
        self.progress.setVisible(False)
        self.progress.setMaximumHeight(14)
        self.progress.setFixedWidth(180)
        bottom.addWidget(self.progress)

        bottom.addStretch(1)

        lbl_month = QLabel("月份:")
        lbl_month.setFixedHeight(24)
        bottom.addWidget(lbl_month)
        self.combo_month = PopupComboBox()
        self.combo_month.setFixedSize(110, 26)
        self.combo_month.setEnabled(False)
        bottom.addWidget(self.combo_month)

        self.btn_gen = QPushButton("生成费用执行表")
        self.btn_gen.setMinimumHeight(42)
        self.btn_gen.setMinimumWidth(180)
        self.btn_gen.setEnabled(False)
        self.btn_gen.setStyleSheet(self._btn_style("#4db6ac", big=True))
        self.btn_gen.clicked.connect(self.generate)
        bottom.addWidget(self.btn_gen)

        root.addLayout(bottom)

    def _shrink_window(self):
        """启动后把窗口等比缩小到约 5/6（保持原比例）"""
        self.resize(int(self.width() * 5 / 6), int(self.height() * 5 / 6))

    @staticmethod
    def _btn_style(color, big=False):
        pad = "padding:10px 26px; font-size:14px;" if big else "padding:8px 20px; font-size:12px;"
        return (
            f"QPushButton{{background:{color}; color:white; border:none;"
            f"border-radius:4px; {pad} font-weight:bold;}}"
            f"QPushButton:hover{{background:{color}cc;}}"
            f"QPushButton:disabled{{background:#c5d6d0; color:#fff;}}"
        )

    # ── 上次文件记忆 ──
    def _load_last_file(self):
        try:
            if os.path.exists(LAST_FILE):
                with open(LAST_FILE, 'r', encoding='utf-8') as f:
                    path = f.read().strip()
                if path and os.path.exists(path):
                    self.current_file = path
                    self.lbl_file.setText(path)
                    self.statusBar().showMessage(f"上次文件: {path}")
        except Exception:
            pass

    def _save_last_file(self, path):
        try:
            os.makedirs(CONFIG_DIR, exist_ok=True)
            with open(LAST_FILE, 'w', encoding='utf-8') as f:
                f.write(path)
        except Exception:
            pass

    # ── 预算文件夹记忆 ──
    BUDGET_DIR_FILE = os.path.join(CONFIG_DIR, "预算路径.txt")

    def _load_budget_dir(self):
        try:
            if os.path.exists(self.BUDGET_DIR_FILE):
                with open(self.BUDGET_DIR_FILE, 'r', encoding='utf-8') as f:
                    path = f.read().strip()
                if path and os.path.isdir(path):
                    self.budget_dir = path
                    self.generator.budget_dir = path
                    self.lbl_budget.setText(f"预算:{path}")
        except Exception:
            pass

    def _save_budget_dir(self, path):
        try:
            os.makedirs(CONFIG_DIR, exist_ok=True)
            with open(self.BUDGET_DIR_FILE, 'w', encoding='utf-8') as f:
                f.write(path)
        except Exception:
            pass

    def _pick_budget_dir(self):
        path = QFileDialog.getExistingDirectory(
            self, "选择预算文件夹（每部门一个预算表）",
            self.budget_dir if self.budget_dir and os.path.isdir(self.budget_dir) else BASE_DIR)
        if not path:
            return
        self.budget_dir = path
        self.generator.budget_dir = path
        self.lbl_budget.setText(f"预算:{path}")
        self._save_budget_dir(path)
        self.statusBar().showMessage(f"预算文件夹: {path}")

    # ── 输出文件夹记忆 ──
    OUTPUT_DIR_FILE = os.path.join(CONFIG_DIR, "输出路径.txt")

    def _load_output_dir(self):
        try:
            if os.path.exists(self.OUTPUT_DIR_FILE):
                with open(self.OUTPUT_DIR_FILE, 'r', encoding='utf-8') as f:
                    path = f.read().strip()
                if path and os.path.isdir(path):
                    self.output_dir = path
                    self.generator.output_dir = path
                    self.lbl_output.setText(f"输出:{path}")
        except Exception:
            pass

    def _save_output_dir(self, path):
        try:
            os.makedirs(CONFIG_DIR, exist_ok=True)
            with open(self.OUTPUT_DIR_FILE, 'w', encoding='utf-8') as f:
                f.write(path)
        except Exception:
            pass

    def _pick_output_dir(self):
        path = QFileDialog.getExistingDirectory(
            self, "选择输出文件夹（生成结果保存到该文件夹）",
            self.output_dir if self.output_dir else BASE_DIR)
        if not path:
            return
        self.output_dir = path
        self.generator.output_dir = path
        self.lbl_output.setText(f"输出:{path}")
        self._save_output_dir(path)
        self.statusBar().showMessage(f"输出文件夹: {path}")

    # ── 上传（完成后自动预览）──
    def upload(self):
        start = os.path.dirname(self.current_file) if self.current_file else DATA_DIR
        path, _ = QFileDialog.getOpenFileName(self, "选择年度费用明细", start, "Excel (*.xlsx *.xls)")
        if not path:
            return
        self.current_file = path
        self.lbl_file.setText(path)
        self._save_last_file(path)
        self.btn_clean.setEnabled(True)
        self.btn_gen.setEnabled(False)
        self.statusBar().showMessage(f"已选择: {path}")
        # 上传完自动预览（清洗+计算）
        self.clean_and_analyze()

    # ── 部门勾选记忆 ──
    def _depts_file(self):
        return os.path.join(CONFIG_DIR, "计算部门.txt")

    def _load_depts_selection(self):
        """读取上次勾选的大组，返回 set 或 None(无记录=全选)"""
        try:
            if os.path.exists(self._depts_file()):
                with open(self._depts_file(), 'r', encoding='utf-8') as f:
                    return set(x.strip() for x in f.read().splitlines() if x.strip())
        except Exception:
            pass
        return None

    def _save_depts_selection(self, depts):
        try:
            os.makedirs(CONFIG_DIR, exist_ok=True)
            with open(self._depts_file(), 'w', encoding='utf-8') as f:
                f.write('\n'.join(sorted(depts)))
        except Exception:
            pass

    def _selected_depts(self):
        """从部门树读取勾选的大组（纯部门名，不带编号前缀——
        节点文本是"B1 一车间"格式，勾选记忆按部门名存取，两者必须一致）"""
        depts = set()
        for i in range(self.tree_dept.topLevelItemCount()):
            item = self.tree_dept.topLevelItem(i)
            if item.checkState(0) == Qt.Checked:
                m = item.data(0, Qt.UserRole)
                depts.add(m.get('name', '') if m else item.text(0))
        return depts

    def _set_all_depts(self, checked):
        """全选 / 全不选 部门树的大组勾选

        批量勾选时先屏蔽 itemChanged 信号（避免每个节点都触发一次重新分类），
        全部设置完后再统一保存勾选记忆并重新分类一次。
        """
        self.tree_dept.blockSignals(True)
        try:
            for i in range(self.tree_dept.topLevelItemCount()):
                self.tree_dept.topLevelItem(i).setCheckState(
                    0, Qt.Checked if checked else Qt.Unchecked)
        finally:
            self.tree_dept.blockSignals(False)
        self._save_depts_selection(self._selected_depts())
        if self.df_clean is not None:
            self.statusBar().showMessage(
                "部门勾选已保存，点【预览】按新勾选重新清洗")

    # ── 月度预览树：月份 → 部门总费用（月份倒序，默认不展开）──
    # 统计口径 = SAP项号过滤 + 部门过滤后剩下的全部行（含科目未匹配的行，
    # 未匹配问题在下方问题窗口单独展示，不在这里单列）。
    def _fill_month_tree(self):
        self.tree_month.clear()
        if self.df_active is None or not self.months:
            return

        # 月份倒序（最新在前）；金额换算成万元显示（账本原始单位是元）
        for ym, label in reversed(self.months):
            depts = {big: v for (m, big), v in self.analyzer.month_dept.items()
                     if m == ym}
            if not depts:
                continue
            total = sum(v[0] for v in depts.values())
            total_cnt = sum(v[1] for v in depts.values())

            item_m = QTreeWidgetItem([f"{label}    {total_cnt}笔", f"{total / 10000:.2f}"])
            item_m.setFlags(item_m.flags() & ~Qt.ItemIsEditable)
            item_m.setTextAlignment(1, Qt.AlignRight | Qt.AlignVCenter)
            self.tree_month.addTopLevelItem(item_m)

            for big in sorted(depts, key=lambda x: -depts[x][0]):
                amt, cnt = depts[big]
                child = QTreeWidgetItem([f"  {big}    {cnt}笔", f"{amt / 10000:.2f}"])
                child.setFlags(child.flags() & ~Qt.ItemIsEditable)
                child.setTextAlignment(1, Qt.AlignRight | Qt.AlignVCenter)
                item_m.addChild(child)

        # 默认不展开，用户点击展开

    # ── 未匹配费用弹窗：只读查看（2026-11-06 用户拍板）──
    def _resolve_unmatched_subjects(self):
        """匹配不到科目的费用 → 只读弹窗：列出未匹配的科目堆 + 源表逐行位置。

        2026-11-06 用户拍板：弹窗只用来给用户查看，不再提供归属（下拉选
        一级/二级/三级、新建科目、写回索引全删掉），提示用户回去维护
        config/科目索引.xlsx，或修改源明细表的预算编码/预算科目后重新预览。
        原来的归属弹窗整套代码备份在 未匹配归属逻辑_备份_2026-11-06.py。
        """
        um = self.analyzer.unmatched_subjects
        if not um:
            return

        from PySide6.QtWidgets import QDialog

        def _v(x):
            return str(x).strip() if x else '（空）'

        dlg = QDialog(self)
        dlg.setWindowTitle("查看未匹配费用")
        # 字号与【科目索引】树一致（10pt）：提示语、表格、表头、按钮全部跟着变
        # （2026-11-06 从 9pt 放大；2026-11-10 用户要求改成和索引一样大）
        set_dialog_font(dlg)
        big_font = dlg.font()
        row_h = dlg.fontMetrics().height() + 10   # 行高随字号放大
        layout = QVBoxLayout(dlg)
        # 2026-11-10 用户要求：表格紧贴上一行文案，和下一行文案之间空几行；
        # 弹窗四周留出余量，不要贴着边
        layout.setContentsMargins(24, 24, 24, 24)
        layout.setSpacing(0)
        line_gap = dlg.fontMetrics().lineSpacing() * 4   # 上下两栏之间空四行

        tip = QLabel("以下费用匹配不到科目\n\n"
                     "如果无法匹配到科目请到【科目索引】中维护\n"
                     "如预算编码与【科目索引】不一致，请回到明细表中修改。")
        tip.setWordWrap(True)
        layout.addWidget(tip)

        # ── 上表：未匹配的科目堆，一堆一行（按金额从大到小）──
        keys = sorted(um, key=lambda k: -um[k]['amount'])
        tbl = QTableWidget(len(keys), 7)
        tbl.setHorizontalHeaderLabels(
            ['预算编码', '预算科目', '费用名称', '笔数', '金额(元)', '部门', '原因'])
        tbl.setEditTriggers(QAbstractItemView.NoEditTriggers)
        tbl.setSelectionBehavior(QAbstractItemView.SelectRows)
        tbl.setSelectionMode(QAbstractItemView.SingleSelection)
        tbl.setAlternatingRowColors(True)
        tbl.verticalHeader().setVisible(False)
        # 字号/行高与弹窗一致（表头不会自动继承表格字体，单独设置）
        tbl.setFont(big_font)
        hdr = tbl.horizontalHeader()
        hdr.setFont(big_font)
        tbl.verticalHeader().setDefaultSectionSize(row_h)
        for _c in range(7):
            hdr.setSectionResizeMode(
                _c, QHeaderView.Stretch if _c == 6 else QHeaderView.ResizeToContents)
        for i, key in enumerate(keys):
            info = um[key]
            vals = [_v(info.get('budget_code')),
                    _v(info.get('budget_subj')),
                    _v(info.get('expense')),
                    str(info['count']),
                    f"{info['amount']:,.2f}",
                    '、'.join(sorted(info['depts'])),
                    info.get('message', '') or '']
            for c, v in enumerate(vals):
                it = QTableWidgetItem(v)
                it.setToolTip(v)          # 被拉伸列截断时可悬停看全文
                if c in (3, 4):
                    it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                tbl.setItem(i, c, it)
            candidates = info.get('candidates') or []
            if candidates:
                tbl.item(i, 0).setToolTip(
                    f"{vals[0]}\n\n候选索引行：\n" + '\n'.join(candidates))
        layout.addWidget(tbl, 2)
        layout.addSpacing(line_gap)   # 上表与下方说明之间空几行

        # ── 下表：选中科目的源表逐行位置 ──
        # 行号 = 源表 Excel 行号（表头第 1 行），与问题窗口"关键列异常 源表第N行"同一口径
        detail_tip = QLabel(
            "该费用在源数据中的位置（行号 = 源表 Excel 行号，可在源表里按行号直接定位）：")
        detail_tip.setWordWrap(True)
        layout.addWidget(detail_tip)   # 下表紧贴这行说明，不留空
        detail = QTableWidget(0, 7)
        detail.setHorizontalHeaderLabels(
            ['源表行号', '月份', '费用承担组织', '金额(元)',
             '费用名称', '预算科目', '预算编码'])
        detail.setEditTriggers(QAbstractItemView.NoEditTriggers)
        detail.setSelectionBehavior(QAbstractItemView.SelectRows)
        detail.setAlternatingRowColors(True)
        detail.verticalHeader().setVisible(False)
        detail.setFont(big_font)
        dhdr = detail.horizontalHeader()
        dhdr.setFont(big_font)
        detail.verticalHeader().setDefaultSectionSize(row_h)
        for _c in range(7):
            dhdr.setSectionResizeMode(
                _c, QHeaderView.Stretch if _c == 6 else QHeaderView.ResizeToContents)
        layout.addWidget(detail, 3)   # 明细框调高：上下 2:3（2026-11-06 用户要求）

        def refresh_rows(row, _col=0, _prev_row=0, _prev_col=0):
            """选中上方某个未匹配科目 → 下方列出它在源表里的每一行（按行号升序）"""
            detail.setRowCount(0)
            if row < 0 or row >= len(keys):
                return
            rows = um[keys[row]].get('rows', [])
            detail.setRowCount(len(rows))
            for i, (no, m, org, amt, exp, bsubj, bcode) in enumerate(sorted(rows)):
                for c, v in enumerate(
                        [str(no), m, org, f'{amt:,.2f}', exp, bsubj, bcode]):
                    it = QTableWidgetItem(v)
                    if c in (0, 3):
                        it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                    detail.setItem(i, c, it)

        layout.addSpacing(10)   # 明细表和按钮之间留一点空
        btns = QHBoxLayout()
        btns.addStretch(1)
        btn_close = QPushButton("关闭")
        btns.addWidget(btn_close)
        layout.addLayout(btns)

        btn_close.clicked.connect(dlg.accept)
        tbl.currentCellChanged.connect(refresh_rows)
        tbl.setCurrentCell(0, 0)      # 默认选中第一堆，打开就有明细
        # 上下两栏高度按 3:7 兜底（2026-11-10 用户要求：上面不要缩太小、
        # 下面要有最大值，大概 3:7 或 4:6）——上表至少占表格区 3 成
        fit_dialog_to_content(dlg, tables=(tbl, detail), labels=(tip, detail_tip),
                              min_shares=(0.3, 0.0))
        dlg.exec()

    def _on_issue_dblclick(self, item):
        """双击问题条目 → 按类型弹详情窗口（2026-11-09 用户要求：
        "编号待确认"保持只读明细窗口；其余类型各自合并成一条，双击看详情）"""
        role = item.data(Qt.UserRole)
        if role == 'unmatched':
            self._resolve_unmatched_subjects()
        elif role == 'bad_rows':
            self._show_bad_rows_dialog()
        elif role in ('no_file', 'no_match', 'empty'):
            self._show_budget_issue_dialog(role)
        elif role == 'unknown':
            self._show_budget_unknown_dialog()
        elif role == 'subject_warning':
            self._show_subject_warning_dialog()

    def _show_issue_table(self, title, tip, headers, rows, right_cols=()):
        """问题详情通用弹窗：说明文字 + 只读表格 + 关闭按钮。
        字号与"查看未匹配费用"弹窗、【科目索引】树一致（10pt）。
        窗口大小由内容决定，刚好放下为止（2026-11-09 用户要求）。"""
        from PySide6.QtWidgets import QDialog
        dlg = QDialog(self)
        dlg.setWindowTitle(title)
        set_dialog_font(dlg)
        big_font = dlg.font()
        layout = QVBoxLayout(dlg)
        lab = QLabel(tip)
        lab.setWordWrap(True)
        layout.addWidget(lab)
        tbl = QTableWidget(len(rows), len(headers))
        tbl.setHorizontalHeaderLabels(headers)
        tbl.setEditTriggers(QAbstractItemView.NoEditTriggers)
        tbl.setSelectionBehavior(QAbstractItemView.SelectRows)
        tbl.setSelectionMode(QAbstractItemView.SingleSelection)
        tbl.setAlternatingRowColors(True)
        tbl.verticalHeader().setVisible(False)
        tbl.setFont(big_font)
        hdr = tbl.horizontalHeader()
        hdr.setFont(big_font)
        tbl.verticalHeader().setDefaultSectionSize(dlg.fontMetrics().height() + 10)
        for c in range(len(headers)):
            # 最后一列拉伸吃掉多余宽度，前面各列按内容定宽
            hdr.setSectionResizeMode(
                c, QHeaderView.Stretch if c == len(headers) - 1
                else QHeaderView.ResizeToContents)
        for i, row in enumerate(rows):
            for c, v in enumerate(row):
                s = '' if v is None else str(v)
                it = QTableWidgetItem(s)
                it.setToolTip(s)          # 被拉伸列截断时可悬停看全文
                if c in right_cols:
                    it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                tbl.setItem(i, c, it)
        layout.addWidget(tbl)
        btns = QHBoxLayout()
        btns.addStretch(1)
        btn_close = QPushButton("关闭")
        btns.addWidget(btn_close)
        layout.addLayout(btns)
        btn_close.clicked.connect(dlg.accept)
        fit_dialog_to_content(dlg, tables=(tbl,), labels=(lab,))
        dlg.exec()

    def _show_bad_rows_dialog(self):
        bad = getattr(self, 'bad_rows', [])
        self._show_issue_table(
            "关键列异常（已剔除不计统计）",
            "以下行的关键列数据异常，未计入统计。请在源数据中修正后，重新点击预览。",
            ['源表行号', '异常原因', '行内容'],
            [[r, cause, summ] for r, cause, summ in bad],
            right_cols=(0,))

    def _show_budget_issue_dialog(self, kind):
        """预算文件体检详情：no_file / no_match / empty"""
        metas = {
            'no_file': ("未找到预算文件",
                        "以下部门没有找到预算文件。请将预算文件放入预算文件夹，"
                        "命名规则：编号-部门名称.xlsx。\n"
                        "仅提示，不影响生成；该部门预算列为空。"),
            'no_match': ("预算文件找不到预算表",
                         "以下部门的预算文件里没有任何一张可见表带预算模板表头"
                         "（表头需含 一级科目/二级科目/三级科目）。\n"
                         "可能是预算表被隐藏了，或文件不是预算模板格式。\n"
                         "仅提示，不影响生成；该部门预算列为空。"),
            'empty': ("预算表内容为空",
                      "以下部门的预算表能读到，但 12 个月预算没有任何非零数。\n"
                      "仅提示，不影响生成；该部门预算列显示为空白。"),
        }
        title, tip = metas[kind]
        rows = [[dc or '', d] for d, (issue, dc) in
                sorted(self.budget_issues.items()) if issue == kind]
        self._show_issue_table(title, tip, ['部门编号', '部门名称'], rows)

    def _show_budget_unknown_dialog(self):
        unk = getattr(self, 'budget_unknown', {})
        rows = []
        for d in sorted(unk):
            dc, names = unk[d]
            rows.append([dc or '', d, '、'.join(names)])
        self._show_issue_table(
            "预算科目未维护进索引",
            "以下科目在预算文件里存在、科目索引里查不到。\n"
            "仅提示，不影响生成，也不会自动新建科目。\n"
            "确实要用的科目，请到【科目索引】页补充（补完重新预览）。",
            ['部门编号', '部门名称', '索引里没有的科目'], rows)

    def _show_subject_warning_dialog(self):
        """编号与预算科目不一致：第一列直接是源表行号，不展开二级明细"""
        rows = []
        for w in self.analyzer.subject_warnings.values():
            for r in w.get('rows', []):
                rows.append([r[0], w.get('code', ''), w.get('code_l3', ''),
                             w.get('subject', '')])
        rows.sort(key=lambda x: int(x[0]) if str(x[0]).isdigit() else 0)
        self._show_issue_table(
            "编号与预算科目不一致（已按编码归属）",
            "以下行的预算编码与预算科目名称不一致，已按预算编码为准归属到对应科目。\n"
            "如需按预算科目归属，请修改源表的预算编码后重新预览。",
            ['源表行号', '预算编码', '编码对应科目', '预算科目（原表填写）'],
            rows, right_cols=(0,))

    def _refresh_issues(self):
        """刷新预览下方的问题窗口：列出关键列异常行、匹配不到科目的费用、找不到预算文件的部门

        关键列异常行已剔除不计统计（必须先修正源数据重新清洗）；
        未匹配的行照常计入上方预览统计，这里只是提示"哪里有问题"。
        2026-11-09 起：每种问题类型各合并成一条，双击弹详情窗口；
        红色（要处理）排上面，橙色（只提醒）排下面。
        （"编号待确认"2026-11-10 起也合并成一条，双击看全部明细）
        全部解决后才允许生成报表（生成时正式分类才不会丢数据）。

        橙色"索引维护提醒"（2026-10-13 起，只提醒不阻断生成）：
        预算文件里有、索引里没有的科目。索引体检结果
        （①三级名重复 / ②费用名重复或撞名 / ③编号重复 / ④缺列行）
        2026-10-14 起不再进这里，
        有的话写到 config/运行日志.txt（见 _write_startup_log / _log_conflicts）。
        """
        um = self.analyzer.unmatched_subjects
        bad = getattr(self, 'bad_rows', [])
        unk = getattr(self, 'budget_unknown', {})
        warnings = self.analyzer.subject_warnings
        self.list_issues.clear()

        # 每种问题合成一条（双击看详情）；
        # 红色（要处理）排在上面，橙色（只提醒）排在下面。
        red, orange = [], []

        def add(bucket, text, role, extra=None):
            bucket.append((text, role, extra))

        if bad:
            add(red, f"关键列异常：共 {len(bad)} 行（已剔除不计统计）", 'bad_rows')
        # 编号待确认：所有堆合成一条，双击看全部明细（2026-11-10 用户要求）
        if um:
            total_cnt = sum(info['count'] for info in um.values())
            total_amt = sum(info['amount'] for info in um.values())
            add(red,
                f"编号待确认：共 {len(um)} 项（{total_cnt} 笔 /"
                f" {total_amt / 10000:.2f}万元）",
                'unmatched')
        # 预算文件体检：红 = 缺文件/找不到预算表（要处理），
        # 橙 = 预算表没填数（可忽略）
        for kind, role, tpl in (
                ('no_file', 'no_file', "未找到预算文件：共 {n} 个部门"),
                ('no_match', 'no_match', "预算文件找不到预算表：共 {n} 个部门"),
                ('empty', 'empty', "预算表内容为空：共 {n} 个部门")):
            n = sum(1 for issue, _dc in self.budget_issues.values() if issue == kind)
            if n:
                add(red if kind in ('no_file', 'no_match') else orange,
                    tpl.format(n=n), role)
        # 索引维护提醒（0.3 新增，只提醒不阻断生成，橙色）：
        #   预算文件里有、科目索引里没有的科目 → 建议补进索引
        # （索引体检①~④类问题 2026-10-14 起不再进问题窗口，只写运行日志）
        if unk:
            add(orange, f"预算文件里有、索引里没有：共 {len(unk)} 个部门", 'unknown')
        # 编号与预算科目不一致：只提示，不拦生成（已按编号归属）
        if warnings:
            n = sum(len(w.get('rows', [])) for w in warnings.values())
            add(orange,
                f"编号与预算科目不一致（已按编码归属）：共 {n} 笔",
                'subject_warning')

        for bucket, color in ((red, '#c0392b'), (orange, '#d68910')):
            for text, role, _extra in bucket:
                it = QListWidgetItem(text)
                it.setForeground(QColor(color))
                it.setData(Qt.UserRole, role)
                it.setToolTip("双击查看详情")
                self.list_issues.addItem(it)
        if um:
            self.statusBar().showMessage(
                f"{len(um)} 项编号待确认，请双击下方问题条目处理")
        if not um and not bad and not self.budget_issues and not unk and not warnings:
            # 常驻：无问题时显示占位提示
            it = QListWidgetItem("（全部费用已匹配科目）")
            it.setForeground(QColor('#8a94a3'))
            self.list_issues.addItem(it)
        # 关键列异常或未匹配 → 不允许生成（需先解决）；无问题 → 可生成
        self.btn_gen.setEnabled(not bad and not um)

    # ── 清洗 + 检查（分类在生成时才做）──
    def clean_and_analyze(self):
        """点击【预览】：按勾选部门清洗 → 检查科目匹配 → 刷新预览/问题窗口"""
        if not self.current_file:
            return
        try:
            self.progress.setVisible(True)
            self.progress.setValue(10)
            self.statusBar().showMessage("清洗中...")

            # 先刷新部门树（恢复勾选记忆），再按勾选部门清洗
            self.refresh_trees()
            selected = self._selected_depts()
            self._save_depts_selection(selected)

            if not selected:
                QMessageBox.warning(self, "提示", "请先勾选要计算的部门")
                self.progress.setVisible(False)
                return

            self._clean_and_refresh(selected)
            self.progress.setValue(100)
            self.progress.setVisible(False)

            if self.analyzer.unmatched_subjects:
                self.statusBar().showMessage(
                    f"清洗完成：{len(self.analyzer.unmatched_subjects)} 项费用"
                    f"匹配不到科目，请双击下方问题条目处理")
            else:
                self.statusBar().showMessage("清洗完成，全部费用已匹配科目")
        except Exception as e:
            self.progress.setVisible(False)
            QMessageBox.critical(self, "错误", str(e))

    def _clean_and_refresh(self, selected):
        """清洗核心：按勾选部门过滤 → 只检查不分类 → 刷新预览/问题窗口"""
        orgs = self.index.orgs_of_depts(selected)

        df, months, stats = self.cleaner.load_and_clean(
            self.current_file, known_orgs=orgs)
        self.df_clean = df
        self.df_active = df
        self.months = months
        self.progress.setValue(40)

        bad_rows = stats.get('bad_rows', [])
        self.bad_rows = bad_rows
        bad_n = len(bad_rows)
        self.lbl_stats.setText(
            f"原始 {stats['raw_rows']} 行\n"
            f"去除: SAP项号 {stats['removed_sap']} 行"
            f" / 不在选中部门 {stats['removed_unknown_org']} 行"
            f"{f' / 关键列异常 {bad_n} 行' if bad_n else ''}"
            f" → 保留 {stats['kept']} 行"
        )

        # 关键列异常：剔除不统计，异常行列出在下方问题窗口等待用户处理
        # （不弹窗：问题窗口是专门的报错位置，处理完重新清洗才能生成）

        # 月份下拉：默认选最新月份
        self.combo_month.clear()
        for ym, label in months:
            self.combo_month.addItem(label, ym)
        if months:
            self.combo_month.setCurrentIndex(len(months) - 1)
        self.combo_month.setEnabled(True)

        # 只检查不分类：未匹配科目进问题窗口；全部行计入月度/部门汇总
        self.analyzer.check_only(df, allowed_depts=selected)
        # 预算文件体检（三级，均不阻止生成，结果进问题窗口）：
        #   no_file  = 没找到预算文件（命名规则 编号-部门名称.xlsx）
        #   no_match = 有文件但可见表里没有预算模板表（表头需含 一级科目/二级科目/三级科目，
        #              或预算表被隐藏/文件格式不符）
        #   empty    = 命中预算表但预算数值格无任何非零数（部门今年没编预算，
        #              生成时预算列显示 '-'）
        self.budget_issues = {}
        self.budget_unknown = {}
        for d in sorted(selected):
            dc = self.generator._dept_code(self.analyzer, d)
            issue, unknown = self.generator.budget_check(d, dc, self.analyzer.index)
            if issue:
                self.budget_issues[d] = (issue, dc)   # (问题级别, 部门编号)
            if unknown:
                self.budget_unknown[d] = (dc, unknown)   # 索引里没有的科目名
        # 索引体检（①三级名重复/②费用名重复或撞名/③编号重复/④缺列行）：
        # 不改索引、不进问题窗口，
        # 有的话写 config/运行日志.txt（2026-10-14 用户要求）
        self._log_conflicts('预览')
        self._fill_month_tree()
        self._refresh_issues()

    # ── 生成 ──
    def generate(self):
        try:
            if self.df_active is None:
                QMessageBox.warning(self, "提示", "请先清洗数据")
                return

            # 关键列异常未处理完：阻止生成（异常行已剔除未计入统计）
            if getattr(self, 'bad_rows', None):
                QMessageBox.warning(
                    self, "关键列数据异常",
                    f"还有 {len(self.bad_rows)} 行关键列数据异常未处理"
                    f"（已剔除、未计入统计）。\n\n"
                    f"请查看下方问题窗口，修正源数据后重新清洗，再生成。")
                return

            target_month = self.combo_month.currentData()
            if not target_month:
                QMessageBox.warning(self, "提示", "请选择生成月份")
                return

            self.progress.setVisible(True)
            self.progress.setValue(10)
            self.btn_gen.setEnabled(False)
            self.statusBar().showMessage(f"生成中（{target_month}）...")

            # 生成时才正式分类（预览阶段只检查不分类）；
            # 未匹配的行不参与账本，这里做最后一道确认
            selected = self._selected_depts()
            self.analyzer.classify_all(self.df_active, allowed_depts=selected)
            if self.analyzer.has_unmatched:
                self._refresh_issues()
                QMessageBox.warning(
                    self, "仍有未匹配",
                    f"{len(self.analyzer.unmatched_subjects)} 项费用、"
                    f"{len(self.analyzer.unmatched_depts)} 个部门未匹配，"
                    f"未匹配的明细不参与计算。\n\n"
                    f"请先在预览下方的问题窗口双击处理后再生成。")
                return

            self.analyzer.build_ledger(self.df_active)
            self.progress.setValue(50)

            # 传 selected：勾选但没有费用行的部门也生成空表
            results = self.generator.generate_all(
                self.analyzer, self.df_active, self.months, target_month,
                selected)
            self.progress.setValue(100)
            self.progress.setVisible(False)

            # 国内汇总表（当月版+累计版）：失败不阻断部门文件，单独提示
            summary_err = ''
            try:
                summary_fp = self.generator.generate_summary(
                    self.analyzer, self.months, target_month, selected)
            except Exception as e:
                summary_fp = None
                summary_err = f"\n\n[国内汇总表生成失败] {e}"

            # 显示实际输出文件夹（output/202605费用执行/ 或带括号序号的同名文件夹）
            out_folder = os.path.dirname(results[0][1]) if results else OUTPUT_DIR
            msg = f"已生成 {len(results)} 个部门文件:\n{out_folder}\n\n"
            for dept, fp in results[:20]:
                msg += f"  {os.path.basename(fp)}\n"
            if len(results) > 20:
                msg += f"  ... 共 {len(results)} 个\n"
            if summary_fp:
                msg += f"\n国内汇总表（当月版+累计版）:\n  {os.path.basename(summary_fp)}\n"
            msg += summary_err
            # 数据对比：清洗总额 == 入账总额 + 未入账金额（账本完整性，单位万元）
            # 生成前已保证无未匹配（has_unmatched 阻止），正常情况下未入账=0"账目平"；
            # 若不等说明账本构建有问题（漏行/重复累加），一眼可见
            try:
                clean_total = float(self.df_active['_amount'].sum())
                ledger_total = float(sum(self.analyzer.total_ledger.values()))
                unaccounted = clean_total - ledger_total
                msg += (f"\n数据对比: 清洗总额 {clean_total/10000:.2f} 万元"
                        f" = 入账 {ledger_total/10000:.2f} 万元"
                        f" + 未入账 {unaccounted/10000:.2f} 万元"
                        + (" ⚠ 有未入账金额！" if unaccounted > 1e-6 else " ✓ 账目平"))
            except Exception:
                pass
            QMessageBox.information(self, "生成完成", msg)
            self.statusBar().showMessage(f"生成完成: {len(results)} 个文件")
        except Exception as e:
            self.progress.setVisible(False)
            QMessageBox.critical(self, "错误", str(e))
        finally:
            # 有问题 → 保持禁用（需先处理下方问题窗口）；无问题 → 可再次生成
            self.btn_gen.setEnabled(not self.analyzer.unmatched_subjects)


# ═══════════════════════════════════════════════════════════════
#  启动
# ═══════════════════════════════════════════════════════════════

if __name__ == "__main__":
    app = QApplication(sys.argv)
    app.setStyle('Fusion')

    app.setStyleSheet("""
        QMainWindow { background: #f5f7f6; }
        QGroupBox {
            font-size: 12px; font-weight: bold; color: #2d3a35;
            border: 1px solid #d5e0db; border-radius: 6px;
            margin-top: 12px; padding: 16px 8px 8px 8px;
            background: white;
        }
        QGroupBox::title {
            subcontrol-origin: margin; left: 12px;
            padding: 0 8px; background: white;
        }
        QTableWidget {
            border: 1px solid #d5e0db; gridline-color: #e8efeb;
            background: white; font-size: 11px;
        }
        QTableWidget::item:selected { background: #d7efe8; color: #1d3a30; }
        QHeaderView::section {
            background: #e8f3ef; color: #2d3a35;
            border: none; border-bottom: 1px solid #d5e0db;
            padding: 6px 10px; font-size: 11px; font-weight: bold;
            text-align: center;
        }
        QPushButton {
            background: #e8f3ef; border: 1px solid #c8dcd4;
            border-radius: 4px; padding: 6px 16px;
            font-size: 11px; color: #2d3a35;
        }
        QPushButton:hover { background: #d7efe8; }
        QPushButton:disabled { color: #a8bcb4; }
        # 注意：不能给 QComboBox 写样式表——任何 QComboBox 样式都会让 Qt
        # 关闭 Windows 原生下拉渲染，自绘 popup 在 Windows 上有被主窗口
        # 遮挡的 Z 序 bug。QComboBox 保持原生外观（在 PopupComboBox 里
        # 同样不设样式），只用最小高度/宽度控制尺寸。
        QLabel { font-size: 11px; color: #2d3a35; }
        QProgressBar {
            border: 1px solid #c8dcd4; border-radius: 3px;
            text-align: center; font-size: 10px; background: #e8f3ef;
        }
        QProgressBar::chunk { background: #4db6ac; border-radius: 2px; }
        QStatusBar { background: #e8f3ef; border-top: 1px solid #d5e0db; }
        QStatusBar QLabel { color: #2d3a35; font-size: 11px; }
        /* 提示/确认/报错弹窗字号与【科目索引】树一致（10pt） */
        QMessageBox QLabel { font-size: 10pt; }
        QMessageBox QPushButton { font-size: 10pt; }
    """)

    app.setFont(QFont("微软雅黑", 10))

    w = MainWindow()
    w.show()
    sys.exit(app.exec())
