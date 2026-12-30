# -*- coding: utf-8 -*-
"""自动化测试：清洗 → 分类 → 账本 → 生成，结果与源数据对比（开发期工具，不进打包 exe）

运行：python 测试/test_generate.py
原理：用一套固定假数据跑完整流程，断言输出数字（数据对比）——
  1. 清洗统计（SAP 过滤数 / 部门过滤数 / 保留行数）
  2. 账本守恒：清洗总额 == 账本总额 + 未匹配金额
  3. 生成文件读回：Sheet1 当月实际/本年累计/预算列/完成率 == 预期；Sheet2 总计 == 各格之和
  4. 重复生成不重复累加（历史 bug：连点两次生成金额翻倍）
不依赖 GUI，直接调用 DataCleaner / IndexManager / Analyzer / ReportGenerator。
"""
import os
import sys
import shutil
import tempfile
import unittest

import xlsxwriter
import pandas as pd
from python_calamine import CalamineWorkbook

_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)
from _load_app import load_app

app = load_app()


def _num(v):
    """单元格值 → float（None/空 → 0.0）"""
    if v is None:
        return 0.0
    s = str(v).strip()
    return float(s) if s else 0.0


class TestGenerate(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        """构造临时假数据：部门索引 / 科目索引 / 明细账本 / 预算文件"""
        cls.tmp = tempfile.mkdtemp(prefix='财务测试_')
        cfg = os.path.join(cls.tmp, 'config')
        os.makedirs(cfg, exist_ok=True)
        in_dir = os.path.join(cls.tmp, 'input')
        os.makedirs(in_dir, exist_ok=True)
        cls.budget_dir = os.path.join(cls.tmp, '预算文件')
        os.makedirs(cls.budget_dir, exist_ok=True)
        cls.out_dir = os.path.join(cls.tmp, 'output')

        # ── 部门索引：测试部（本身行+两个小组），编号和小组互为别名 ──
        w = xlsxwriter.Workbook(os.path.join(cfg, '部门索引.xlsx'))
        s = w.add_worksheet()
        for c, h in enumerate(['部门', '编号', '小组']):
            s.write(0, c, h)
        for r, (big, code, team) in enumerate([
                ('测试部', '01', '测试部'), ('测试部', '0101', '一组'),
                ('测试部', '0102', '二组')], start=1):
            s.write(r, 0, big)
            s.write(r, 1, code)
            s.write(r, 2, team)
        w.close()

        # ── 科目索引：二级"办公费"下 2 个三级科目（数量 > 1 才会生成小计行）──
        w = xlsxwriter.Workbook(os.path.join(cfg, '科目索引.xlsx'))
        s = w.add_worksheet()
        for c, h in enumerate(app.IndexManager.SUBJ_COLS):
            s.write(0, c, h)
        s.write(1, 0, '管理费用')
        s.write(1, 1, '办公费')
        s.write(1, 2, '办公费')
        s.write(1, 3, '6601')
        s.write(2, 0, '管理费用')
        s.write(2, 1, '办公费')
        s.write(2, 2, '文具费')
        s.write(2, 3, '6602')
        s.write(2, 4, '文具用品')   # 费用名称列：只作登记，本版不参与匹配（预算文件按编号 6602 命中）
        s.write(3, 0, '管理费用')
        s.write(3, 1, '办公费')
        s.write(3, 2, '印刷费')   # 预算文件有行、账本无实际：测"预算有值/实际空"
        s.write(3, 3, '6603')
        # 默认二级（三格同名）：一级只作分类、不带真二级的科目形态，
        # has_l2 判定下仍按科目出 detail 行（编号=名称等价）
        s.write(4, 0, '低值易耗品')
        s.write(4, 1, '低值易耗品')
        s.write(4, 2, '低值易耗品')
        s.write(4, 3, '41')
        w.close()

        # ── 明细账本：关键列按 KEY_COLS 关键词命名，SAP 列名含 "SAP" ──
        detail_fp = os.path.join(in_dir, '费用明细.xlsx')
        w = xlsxwriter.Workbook(detail_fp)
        s = w.add_worksheet()
        headers = ['记账月份', '费用承担组织', '费用名称', '金额',
                   'SAP项号', '预算科目', '预算编码']
        for c, h in enumerate(headers):
            s.write(0, c, h)
        # 金额单位：元。行 5 未匹配（编码 9999 不在索引），行 6 被 SAP 过滤，行 7 部门不在索引
        # 预算科目/预算编码是关键列（异常检查列），正常行都填上值
        rows = [
            ['202605', '测试部', '办公用品', 10000, '', '办公用品', '6601'],
            ['202605', '一组', '办公用品', 20000, '', '办公用品', '6601'],
            ['202605', '二组', '办公用品', 30000, '', '办公用品', '6601'],
            ['202606', '测试部', '办公用品', 40000, '', '办公用品', '6601'],
            ['202606', '测试部', '文具费', 6000, '', '文具费', '6602'],
            ['202605', '测试部', '快递费', 999, '', '快递费', '9999'],
            ['202605', '测试部', '办公用品', 500, 'SAP-1', '办公用品', '6601'],
            ['202605', '其他部', '办公用品', 1000, '', '办公用品', '6601'],
        ]
        for r, row in enumerate(rows, start=1):
            for c, v in enumerate(row):
                s.write(r, c, v)
        w.close()

        # ── 预算文件：1-测试部.xlsx（模板布局：第3行收入，第7行起科目行）──
        bfp = os.path.join(cls.budget_dir, '1-测试部.xlsx')
        w = xlsxwriter.Workbook(bfp)
        s = w.add_worksheet()
        # 第3行（0基2）B 列 = 本年预计收入（万元）
        s.write(2, 1, 1000)
        # 第7行（0基6）起：A 一级 | B 二级 | C 三级 | D 编号 | E~P 12月预算 | Q 累计 | R 占比
        # 本身行 100×12；小计行（l2 内多科目合计）150×12；明细行 文具费 50×12、印刷费 50×12
        def budget_row(r, l3, code, val, cum):
            s.write(r, 0, '管理费用')
            s.write(r, 1, '办公费')
            s.write(r, 2, l3)
            s.write(r, 3, code)
            for i in range(12):
                s.write(r, 4 + i, val)
            s.write(r, 16, cum)
        budget_row(6, '办公费', '6601', 100, 1200)   # 本身行
        budget_row(7, '小计', '6601', 150, 1800)     # 小计行
        budget_row(8, '文具用品', '6602', 50, 600)   # 明细行（写"费用名称"，索引三级名是"文具费"）
        budget_row(9, '印刷费', '6603', 50, 600)     # 明细行（无实际发生）
        w.close()

        # ── monkeypatch 全局路径到临时目录（IndexManager 读这些常量）──
        app.CONFIG_DIR = cfg
        app.SUBJECT_INDEX_FILE = os.path.join(cfg, '科目索引.xlsx')
        app.DEPT_INDEX_FILE = os.path.join(cfg, '部门索引.xlsx')

        # ── 跑主流程：索引 → 清洗 → 分类 → 账本 → 生成 ──
        cls.index = app.IndexManager()
        cls.cleaner = app.DataCleaner()
        cls.orgs = cls.index.orgs_of_depts({'测试部'})
        cls.df, cls.months, cls.stats = cls.cleaner.load_and_clean(detail_fp, known_orgs=cls.orgs)
        cls.analyzer = app.Analyzer(cls.index)
        cls.analyzer.classify_all(cls.df, allowed_depts={'测试部'})
        cls.analyzer.build_ledger(cls.df)
        cls.gen = app.ReportGenerator(output_dir=cls.out_dir, budget_dir=cls.budget_dir)
        cls.results = cls.gen.generate_all(cls.analyzer, cls.df, cls.months, '202606')

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.tmp, ignore_errors=True)

    # ── 1. 清洗统计 ──
    def test_01_clean_stats(self):
        self.assertEqual(self.stats['raw_rows'], 8, '原始行数')
        self.assertEqual(self.stats['removed_sap'], 1, 'SAP 过滤数')
        self.assertEqual(self.stats['removed_unknown_org'], 1,
                         '不在勾选范围内的部门一律静默丢弃（其他部）')
        self.assertEqual(self.stats['kept'], 6, '保留行数')
        self.assertEqual(self.stats['removed_bad'], 0, '主流程数据无异常')

    # ── 2. 账本守恒：清洗总额 == 账本总额 + 未匹配金额 ──
    def test_02_ledger_conservation(self):
        clean_total = float(self.df['_amount'].sum())            # 清洗总额（元）
        ledger_total = float(sum(self.analyzer.total_ledger.values()))  # 账本总额（元）
        unmatched = clean_total - ledger_total                   # 未入账金额
        self.assertAlmostEqual(clean_total, 106999.0, places=6)
        self.assertAlmostEqual(ledger_total, 106000.0, places=6,
                               msg='账本应只含匹配成功的 5 行（10000+20000+30000+40000+6000）')
        self.assertAlmostEqual(unmatched, 999.0, places=6,
                               msg='未匹配行（快递费 999）金额应完整计入差额')
        self.assertAlmostEqual(ledger_total + unmatched, clean_total, places=6,
                               msg='守恒等式必须成立')

    # ── 3. 生成文件读回断言（Sheet1：决算区列号 21 起，每月 2 列）──
    def test_03_generated_sheet1(self):
        self.assertEqual(len(self.results), 1, '应生成 1 个部门文件')
        fp = self.results[0][1]
        self.assertTrue(os.path.exists(fp), '文件存在')
        self.assertTrue(fp.endswith('01-测试部费用执行表-202606.xlsx'), os.path.basename(fp))

        data = CalamineWorkbook.from_path(fp).get_sheet_by_index(0).to_python(
            skip_empty_area=False)
        # MONTH_LABELS: 202512..202611，202606 为第 7 个月（i=6）
        # 预算当月列 = 4+6 = 10（K）；决算实际列 = 21+12 = 33（AH）；完成率 = 34
        # 本年累计实际列 = 21+7*2 = 35（AI）；累计完成率 = 36
        # 小计行（C 列='小计'）：预算照搬预算文件 150（小计行值优先于本身行）
        # 实际 = 账本当月 40000+6000 元 → 4.6 万元
        sub = next((r for r in data if r and str(r[2]).strip() == '小计'), None)
        self.assertIsNotNone(sub, '报表应有小计行（二级下三级科目>1）')
        self.assertAlmostEqual(_num(sub[10]), 150.0, places=6, msg='预算当月列')
        self.assertAlmostEqual(_num(sub[33]), 4.6, places=6, msg='当月实际(万元)')
        self.assertAlmostEqual(_num(sub[34]), round(4.6 / 150, 4), places=6,
                               msg='当月完成率=4.6/150')
        self.assertAlmostEqual(_num(sub[35]), 10.6, places=6,
                               msg='本年累计实际=(1+2+3+4.6)万')
        self.assertAlmostEqual(_num(sub[36]), round(10.6 / 1800, 4), places=6,
                               msg='累计完成率=10.6/1800')
        # 默认二级（三格同名）出 detail 行：三级列显示科目名，无金额无预算
        flat = next((r for r in data if r and str(r[2]).strip() == '低值易耗品'), None)
        self.assertIsNotNone(flat, '默认二级应出科目行')
        self.assertAlmostEqual(_num(flat[33]), 0.0, places=6, msg='默认二级-当月实际')
        # 总计行：当月实际 4.6 万、本年累计 10.6 万（与上面的列号相同）
        total = next((r for r in data if r and str(r[0]).strip() == '总计'), None)
        self.assertIsNotNone(total, '报表应有总计行')
        self.assertAlmostEqual(_num(total[33]), 4.6, places=6, msg='总计-当月实际')
        self.assertAlmostEqual(_num(total[35]), 10.6, places=6, msg='总计-本年累计')

    # ── 4. Sheet2 总计 == 各格显示值之和（元）──
    def test_04_sheet2_total(self):
        fp = self.results[0][1]
        data = CalamineWorkbook.from_path(fp).get_sheet_by_index(1).to_python(
            skip_empty_area=False)
        total = next((r for r in data if r and str(r[0]).strip() == '总计'), None)
        self.assertIsNotNone(total, 'Sheet2 应有总计行')
        self.assertAlmostEqual(_num(total[1]), 106000.0, places=2,
                               msg='Sheet2 总计列(元) = 10000+20000+30000+40000+6000')

    # ── 5. 关键列异常行：剔除不统计，bad_rows 带源表行号与原因 ──
    def test_05_bad_rows(self):
        fp = os.path.join(self.tmp, 'input', '费用明细_异常.xlsx')
        w = xlsxwriter.Workbook(fp)
        s = w.add_worksheet()
        headers = ['记账月份', '费用承担组织', '费用名称', '金额',
                   'SAP项号', '预算科目', '预算编码']
        for c, h in enumerate(headers):
            s.write(0, c, h)
        rows = [
            ['202605', '测试部', '办公用品', 10000, '', '办公用品', '6601'],  # 正常（Excel 第2行）
            ['202605', '测试部', '办公用品', 'abc', '', '办公用品', '6601'],  # 金额非数字（第3行）
            ['badmonth', '测试部', '办公用品', 1000, '', '办公用品', '6601'],  # 月份格式错（第4行）
            ['202605', '测试部', '', 1000, '', '', ''],                     # 费用识别4列全空（第5行）
            ['202605', '测试部', '办公用品', 1000, 'SAP-1', '办公用品', '6601'],  # 有SAP不检查（第6行）
            ['202605', '其他部', '办公用品', 1000, '', '办公用品', '6601'],  # 不在勾选范围→静默丢弃（第7行）
            ['202605', '测试部', '办公用品', 1000, '', '', '6601'],         # 预算科目空但费用名称有值→不报（第8行）
        ]
        for r, row in enumerate(rows, start=1):
            for c, v in enumerate(row):
                s.write(r, c, v)
        w.close()

        df, months, stats = self.cleaner.load_and_clean(fp, known_orgs=self.orgs)
        self.assertEqual(stats['removed_bad'], 3, '异常行数（SAP 非空行不检查）')
        self.assertEqual(stats['kept'], 2, '保留正常行+单列空行（第8行不报）')
        self.assertEqual(stats['removed_sap'], 1, 'SAP 过滤先行')
        self.assertEqual(stats['removed_unknown_org'], 1, '其他部静默丢弃')
        rows_no = [r for r, _, _ in stats['bad_rows']]
        self.assertEqual(rows_no, [3, 4, 5], '源表行号 = Excel 1基行号')
        causes = [c for _, c, _ in stats['bad_rows']]
        self.assertIn('金额"abc"不是数字', causes)
        self.assertIn('记账月份"badmonth"为空或格式错误', causes)
        self.assertIn('预算编码/预算科目/费用名称/原费用名称都为空，无法判断费用', causes)
        self.assertNotIn('预算科目为空', causes, '单列空不报，只要任一识别列有值')
        self.assertEqual(float(df['_amount'].sum()), 11000.0, '剔除后剩正常行+单列空行金额')

    # ── 6. 重复生成不重复累加（历史 bug 回归）──
    def test_05_regenerate_no_double(self):
        self.analyzer.classify_all(self.df, allowed_depts={'测试部'})
        self.analyzer.build_ledger(self.df)     # 会先清空再重建
        results2 = self.gen.generate_all(self.analyzer, self.df, self.months, '202606')
        fp2 = results2[0][1]
        self.assertNotEqual(fp2, self.results[0][1], '第二次生成应在新文件夹（不覆盖）')
        data = CalamineWorkbook.from_path(fp2).get_sheet_by_index(0).to_python(
            skip_empty_area=False)
        total = next((r for r in data if r and str(r[0]).strip() == '总计'), None)
        self.assertAlmostEqual(_num(total[35]), 10.6, places=6,
                               msg='本年累计实际仍为 10.6 万（不翻倍）')
        ledger_total = float(sum(self.analyzer.total_ledger.values()))
        self.assertAlmostEqual(ledger_total, 106000.0, places=6, msg='账本未翻倍')


    # ── 6. 国内汇总表：明细行按科目编号匹配（预算文件写"费用名称"、
    #       账本按索引"三级科目名"记，异名同物的实际金额必须落在同一行）──
    def test_06_summary_code_match(self):
        fp = self.gen.generate_summary(self.analyzer, self.months, '202606',
                                       selected_depts={'测试部'})
        self.assertTrue(fp and os.path.exists(fp), '汇总表应生成')
        # 列布局：A/B/C 科目 | D 汇总预算 | E 汇总实际 | F 完成率 | G 原因
        #          | H 部门预算 | I 部门实际 | J 部门完成率
        data = CalamineWorkbook.from_path(fp).get_sheet_by_index(0).to_python(
            skip_empty_area=False)
        row = next((r for r in data if r and str(r[2]).strip() == '文具费'), None)
        self.assertIsNotNone(row, '预算文件的"文具用品"行应按索引三级名"文具费"出现')
        self.assertAlmostEqual(_num(row[4]), 0.6, places=6, msg='汇总实际(万元)')
        self.assertAlmostEqual(_num(row[7]), 50.0, places=6, msg='部门预算金额')
        self.assertAlmostEqual(_num(row[8]), 0.6, places=6,
                               msg='部门实际金额=账本 6000 元（旧写法按名字查取不到=0）')
        self.assertFalse(any(r and str(r[2]).strip() == '文具用品' for r in data),
                         '不应另起一行"文具用品"')
        # 累计版同一条规则
        data_cum = CalamineWorkbook.from_path(fp).get_sheet_by_index(1).to_python(
            skip_empty_area=False)
        row_cum = next((r for r in data_cum if r and str(r[2]).strip() == '文具费'), None)
        self.assertIsNotNone(row_cum, '累计版同样按编号匹配')
        self.assertAlmostEqual(_num(row_cum[8]), 0.6, places=6, msg='累计版部门实际')

    # ── 7. Sheet3 取数：源表"费用承担组织"写的是**部门编号**（如 01）的行也要进明细 ──
    #       部门索引里"部门本身"那行的 编号≠小组名（01 / 测试部），源表里两种写法都可能有；
    #       只按账本里的"小组名"过滤，写编号的那批会整批漏掉（2026-09-10 全部门漏 4019 行）
    def test_07_dept_detail_all_rows(self):
        # ① 现有夹具（组织列写小组名）：Sheet3 行数必须等于清洗后总行数
        d3 = next((f for f in self.results if f[0] == '测试部'), None)
        self.assertIsNotNone(d3, '测试部报表应生成')
        data3 = CalamineWorkbook.from_path(d3[1]).get_sheet_by_name('费用明细').to_python(
            skip_empty_area=False)
        self.assertEqual(len(data3) - 1, len(self.df),
                         'Sheet3 数据行数应等于该部门清洗后的全部行数')

        # ② 合成一行：费用承担组织 = 部门编号 '01'（不在账本的"小组名"里）
        df = self.df.copy()
        src = df.iloc[0].copy()
        src['_org'] = '01'
        df = pd.concat([df, src.to_frame().T], ignore_index=True)
        detail = self.gen.dept_detail('测试部', self.analyzer, df)
        self.assertIsNotNone(detail)
        self.assertIn('01', set(detail['_org'].astype(str)),
                      '组织列写部门编号 01 的行必须进 Sheet3（旧写法整批漏掉）')
        self.assertEqual(len(detail), len(df), '测试部所有行都应进明细，一行不漏')

    # ── 8. 汇总表补"有账无行"的索引科目行（2026-09-11 用户拍板）──
    #       汇总表的行结构只取各部门预算文件的行并集，没有部门报表那步"补索引科目"；
    #       索引里有、预算文件里没有的科目，账本里的钱在汇总表里**无行可落**
    #       （实测 第十五事业部 202605 的 1500 元"加工费"→ 累计版少 0.15 万、
    #        总计对不上账本）。修法：这类科目补一行（预算列空、只有实际），
    #       放数据区最后、总计之前；当月版/累计版各看各的窗口。
    def test_08_summary_orphan_subject_row(self):
        # 夹具里"低值易耗品"（编号 41）在科目索引里有、预算文件里没有这个科目行。
        # 给它一笔 202605 的实际（目标月 202606 没有）→ 只该补进累计版
        df = self.df.copy()
        src = df.iloc[0].copy()
        src['_month'] = '202605'
        src['_org'] = '测试部'
        src['_expense'] = '低值易耗品'
        src['_amount'] = 8000.0
        src['_budget_subj'] = '低值易耗品'
        src['_budget_code'] = '41'
        df = pd.concat([df, src.to_frame().T], ignore_index=True)
        an = app.Analyzer(self.index)
        an.classify_all(df, allowed_depts={'测试部'})
        an.build_ledger(df)

        fp = self.gen.generate_summary(an, self.months, '202606',
                                       selected_depts={'测试部'})
        self.assertTrue(fp and os.path.exists(fp), '汇总表应生成')
        # 列布局：0 A | 1 B | 2 C | 3 汇总预算 | 4 汇总实际 | 5 完成率 | 6 原因
        #          | 7 部门预算 | 8 部门实际 | 9 部门完成率
        mon = CalamineWorkbook.from_path(fp).get_sheet_by_index(0).to_python(
            skip_empty_area=False)
        cum = CalamineWorkbook.from_path(fp).get_sheet_by_index(1).to_python(
            skip_empty_area=False)

        row_cum = next((r for r in cum if r and str(r[2]).strip() == '低值易耗品'), None)
        self.assertIsNotNone(row_cum, '累计版应补出"低值易耗品"行（补行前账本这 8000 元无处落）')
        self.assertAlmostEqual(_num(row_cum[8]), 0.8, places=6,
                               msg='该行部门实际 = 账本 8000 元')
        self.assertAlmostEqual(_num(row_cum[3]), 0.0, places=6,
                               msg='预算列空/0（预算文件里没这个科目，不凭空造预算）')
        self.assertFalse(any(r and str(r[2]).strip() == '低值易耗品' for r in mon),
                         '当月版不该出现该行（当月没有金额，用户拍板"只加到有金额的那一版"）')

        # 总计必须与账本对上（补行前累计版正好少这 0.8 万）
        def total_dept_actual(data):
            row = next(r for r in data if r and str(r[0]).strip() == '总计')
            return _num(row[8])
        want_cum = sum(v for (m, d, *_), v in an.dept_ledger.items()
                       if d == '测试部') / 10000
        self.assertAlmostEqual(total_dept_actual(cum), want_cum, places=6,
                               msg='累计版总计必须等于账本累计（补行前少 0.8 万）')
        want_mon = sum(v for (m, d, *_), v in an.dept_ledger.items()
                       if d == '测试部' and m == '202606') / 10000
        self.assertAlmostEqual(total_dept_actual(mon), want_mon, places=6,
                               msg='当月版总计仍要等于账本当月')


class TestBudgetReadGuards(unittest.TestCase):
    """预算文件读取边界 + 科目索引体检（2026-10-13 三类问题：
    ① 表尾说明文字被当科目读进来、② 孤儿行层级被前向填充带错、
    ③ 索引里的重名/死行没人发现）。夹具独立于 TestGenerate。"""

    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.mkdtemp(prefix='财务测试_读取_')
        cfg = os.path.join(cls.tmp, 'config')
        os.makedirs(cfg, exist_ok=True)
        cls.budget_dir = os.path.join(cls.tmp, '预算文件')
        os.makedirs(cls.budget_dir, exist_ok=True)

        # 部门索引：一个部门
        w = xlsxwriter.Workbook(os.path.join(cfg, '部门索引.xlsx'))
        s = w.add_worksheet()
        for c, h in enumerate(['部门', '编号', '小组']):
            s.write(0, c, h)
        for c, v in enumerate(['测试部', '01', '测试部']):
            s.write(1, c, v)
        w.close()

        # 科目索引：含一条重名（快递费 两行，编号都留空 → 前一行成死行）
        w = xlsxwriter.Workbook(os.path.join(cfg, '科目索引.xlsx'))
        s = w.add_worksheet()
        for c, h in enumerate(app.IndexManager.SUBJ_COLS):
            s.write(0, c, h)
        for r, (l1, l2, l3, code, fees) in enumerate([
                ('管理费用', '办公费', '办公费', '6601', ''),
                ('管理费用', '办公费', '文具费', '6602', '文具用品'),
                ('管理费用', '办公费', '快递费', '', ''),        # 行4
                ('营业费用', '运杂费', '快递费', '', ''),        # 行5：重名 → 行4 变死行
                ('低值易耗品', '低值易耗品', '低值易耗品', '41', ''),
                ('佣金', '佣金', '佣金', '40', '')], start=1):
            for c, v in enumerate([l1, l2, l3, code, fees]):
                if v:
                    s.write(r, c, v)
        w.close()

        # 预算文件：模板表头在第 6 行，科目区第 7 行起，第 11 行是"总计"，
        # 总计之后还有"销售收入"行 + 两行说明文字（真实文件里就是这么写的）
        w = xlsxwriter.Workbook(os.path.join(cls.budget_dir, '1-测试部.xlsx'))
        s = w.add_worksheet()
        s.write(2, 1, 1000)                                    # 本年预计收入
        for c, h in enumerate(['一级科目', '二级科目', '三级科目', '科目编号']):
            s.write(5, c, h)                                   # 模板表头

        def brow(r, l1, l2, l3, code, val):
            for c, v in enumerate([l1, l2, l3, code]):
                if v:
                    s.write(r, c, v)
            for i in range(12):
                s.write(r, 4 + i, val)
            s.write(r, 16, val * 12)

        brow(6, '管理费用', '办公费', '办公费', '6601', 100)
        # 孤儿行：只有 C 列写"佣金"（A/B 空）。真实 24-集采中心文件就是这样，
        # 前向填充会把它塞进上一个区块的"固定资产/其他固定资产"下
        brow(7, '', '', '佣金', '40', 50)
        brow(8, '管理费用', '办公费', '文具用品', '6602', 50)   # 写费用名称，按编号命中
        brow(9, '未索引费', '', '', '', 10)                     # 索引里没有的科目
        brow(10, '总计', '', '', '', 210)
        brow(11, '销售收入', '', '', '', 900)
        s.write(12, 0, '1、人员招聘到位')
        s.write(13, 0, '注：以上数字为估算')
        w.close()

        app.CONFIG_DIR = cfg
        app.SUBJECT_INDEX_FILE = os.path.join(cfg, '科目索引.xlsx')
        app.DEPT_INDEX_FILE = os.path.join(cfg, '部门索引.xlsx')
        cls.index = app.IndexManager()
        cls.gen = app.ReportGenerator(output_dir=os.path.join(cls.tmp, 'output'),
                                      budget_dir=cls.budget_dir)
        cls.bfp = os.path.join(cls.budget_dir, '1-测试部.xlsx')

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def _rows(self):
        return self.gen._read_budget_rows(self.bfp, self.index)

    # ── 9. 读取边界：读到"总计"就停，表尾说明文字不再当科目 ──
    def test_09_budget_tail_boundary(self):
        rows = self._rows()
        texts = [str(r[0]) for r in rows] + [str(r[2]) for r in rows]
        self.assertFalse([t for t in texts if '人员招聘到位' in t or t.startswith('注')],
                         '总计之后的说明文字不该被读成科目')
        self.assertTrue([r for r in rows if str(r[0]).strip() == '总计'],
                        '"总计"行本身保留（后续按尾部行过滤）')
        self.assertTrue([r for r in rows if str(r[0]).strip() == '销售收入'],
                        '"销售收入"行本身保留')
        self.assertEqual(len(rows), 6, '6 行：办公费/佣金/文具用品/未索引费/总计/销售收入')

    # ── 10. 孤儿行（只有三级科目有值）层级以索引为准 ──
    def test_10_orphan_row_uses_index_hierarchy(self):
        rows = self._rows()
        row = next((r for r in rows if str(r[2]).strip() == '佣金'), None)
        self.assertIsNotNone(row, '佣金行应读出')
        self.assertEqual((row[0], row[1]), ('佣金', '佣金'),
                         '只有三级有值时应取索引里的层级，不能继承上一区块（固定资产/其他固定资产）')
        # 未传 index 时保持旧行为（前向填充），保证兼容
        rows_old = self.gen._read_budget_rows(self.bfp)
        row_old = next((r for r in rows_old if str(r[2]).strip() == '佣金'), None)
        self.assertEqual((row_old[0], row_old[1]), ('管理费用', '办公费'),
                         '不传索引时仍走前向填充（旧调用不受影响）')

    # ── 11. 预算文件里有、索引里没有的科目 → 只提醒（budget_check 第二返回值）──
    def test_11_budget_check_unknown_subjects(self):
        issue, unknown = self.gen.budget_check('测试部', '01', self.index)
        self.assertIsNone(issue, '这个预算文件不空、有模板表 → 无问题代码')
        self.assertEqual(unknown, ['未索引费'],
                         '只报索引里真没有的：佣金/文具用品(按编号)都能命中')
        # 旧接口 budget_issue 只取问题代码，行为不变
        self.assertEqual(self.gen.budget_issue('测试部', '01'), issue)

    # ── 12. 索引体检：三级科目名重复 ──
    def test_12_index_check_conflicts(self):
        conf = self.index.check_conflicts()
        self.assertTrue(any(c.startswith('①') and '快递费' in c for c in conf),
                        '两行三级科目同名要报出来：%r' % (conf,))


if __name__ == '__main__':
    unittest.main(verbosity=2)
