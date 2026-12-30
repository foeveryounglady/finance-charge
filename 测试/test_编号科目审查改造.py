# -*- coding: utf-8 -*-
"""编号优先、三级科目名回退、费用名称只登记不匹配的回归测试。

2026-11-04 规则：
- 匹配只认两项：科目编号；预算编码为空时才按 三级科目名 精确匹配。
- 费用名称只作登记（以后按费用名称分类用），本版不参与匹配。
- 索引唯一性：三级科目名全表唯一；费用名称全表唯一且不能撞别的三级名；
  科目编号全表唯一且不允许为空（2026-11-04 用户要求）；一级/二级名重复
  在树里合并，不算冲突。
"""
import os
import sys
import shutil
import tempfile
import unittest

import pandas as pd
import xlsxwriter
from collections import defaultdict
from python_calamine import CalamineWorkbook

_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)
from _load_app import load_app

app = load_app()


def make_index(rows):
    index = app.IndexManager()
    index.subj_df = pd.DataFrame(rows, columns=app.IndexManager.SUBJ_COLS).fillna('')
    index.dept_df = pd.DataFrame([
        {'部门': '测试部', '编号': 'D1', '小组': '测试组'},
    ], columns=app.IndexManager.DEPT_COLS)
    index._build_maps()
    # 测试不落盘：remember_expense 内部会 save_indexes，改存到内存重建映射
    index.save_indexes = lambda: index._build_maps()
    return index


def subject(l1, l2, l3, code, fees=''):
    return {'一级科目': l1, '二级科目': l2, '三级科目': l3,
            '科目编号': code, '费用名称': fees}


class TestNumberSubjectResolution(unittest.TestCase):
    def setUp(self):
        self.index = make_index([
            subject('管理费用', '办公费', '文具费', '01', fees='文具费 办公用品'),
            subject('管理费用', '差旅费', '交通费', '02', fees='交通费 打车费'),
        ])

    def test_unique_code_has_absolute_priority(self):
        result = self.index.resolve_subject('随便填', '交通费', '01')
        self.assertEqual('matched_by_code', result['status'])
        self.assertEqual('文具费', result['record'][2])
        self.assertTrue(result['warning'])

    def test_unknown_or_duplicate_code_never_falls_back_to_subject(self):
        self.assertEqual('code_not_found',
                         self.index.resolve_subject('', '文具费', '404')['status'])
        duplicate = make_index([
            subject('管理费用', '办公费', '文具费', '18'),
            subject('管理费用', '福利费', '福利费', '18'),
        ])
        result = duplicate.resolve_subject('', '文具费', '18')
        self.assertEqual('code_ambiguous', result['status'])
        self.assertIsNone(result['record'])

    def test_empty_code_uses_only_unique_budget_subject(self):
        self.assertEqual('文具费', self.index.resolve_subject('', '文具费', '')['record'][2])
        self.assertEqual('missing_code_and_subject',
                         self.index.resolve_subject('', '', '')['status'])
        # 费用名称不再参与匹配：办公用品是文具费的费用名，预算科目写它匹配不上
        self.assertEqual('subject_not_found',
                         self.index.resolve_subject('', '办公用品', '')['status'])
        self.assertEqual('subject_not_found',
                         self.index.resolve_subject('办公用品', '未维护科目', '')['status'])

    def test_code_and_subject_spaces_are_independent(self):
        index = make_index([
            subject('A', 'A2', '甲科目', '文字编号'),
            subject('B', 'B2', '文字编号', 'B-01'),
        ])
        # 同一个字符串"文字编号"：编号空间指向甲科目，名称空间指向乙科目
        self.assertEqual('甲科目', index.resolve_subject('', '文字编号', '文字编号')['record'][2])
        self.assertEqual('B', index.resolve_subject('', '文字编号', '')['record'][0])
        self.assertEqual('文具费', self.index.resolve_subject('', '文具费', '01')['record'][2])

    def test_leading_zero_code_is_tolerated(self):
        index = make_index([
            subject('管理费用', '汽车费用', '其他汽车费用', '0906'),
            subject('管理费用', '租赁费', '租赁费', '02'),
        ])
        for code in ('906', '0906', 906):
            result = index.resolve_subject('', '其他汽车费用', code)
            self.assertEqual('matched_by_code', result['status'], repr(code))
            self.assertEqual('0906', result['record'][3])
        self.assertEqual('matched_by_code',
                         index.resolve_subject('', '租赁费', '2')['status'])
        self.assertEqual('code_not_found',
                         index.resolve_subject('', '', 'adm exp')['status'],
                         '文字编号还是精确匹配，不做归一')
        # 精确编号优先于归一命中
        both = make_index([
            subject('A', 'A2', '甲', '906'),
            subject('B', 'B2', '乙', '0906'),
        ])
        self.assertEqual('A', both.resolve_subject('', '', '906')['record'][0])
        # 归一后撞上多个不同编号 → 仍然算重复，不猜
        ambiguous = make_index([
            subject('A', 'A2', '甲', '01'),
            subject('B', 'B2', '乙', '001'),
        ])
        self.assertEqual('code_ambiguous',
                         ambiguous.resolve_subject('', '', '1')['status'])

    def test_incomplete_index_rows_block_by_code_and_by_name(self):
        index = make_index([subject('管理费用', '', '文具费', '01')])
        self.assertEqual('code_invalid_record',
                         index.resolve_subject('', '文具费', '01')['status'])
        self.assertEqual('subject_invalid_record',
                         index.resolve_subject('', '文具费', '')['status'])

    def test_analyzer_keeps_reason_and_does_not_classify_by_expense_name(self):
        df = pd.DataFrame([{
            '_org': 'D1', '_expense': '办公用品', '_amount': 100.0,
            '_month': '202605', '_budget_subj': '文具费', '_budget_code': '404',
        }])
        analyzer = app.Analyzer(self.index)
        self.assertFalse(analyzer.check_only(df))
        issue = next(iter(analyzer.unmatched_subjects.values()))
        self.assertEqual('code_not_found', issue['reason'])
        self.assertIn('404', issue['message'])

    def test_expense_name_ignored_but_subject_name_matches(self):
        base = {'_org': 'D1', '_expense': '办公用品', '_amount': 100.0,
                '_month': '202605', '_budget_code': ''}
        ok = app.Analyzer(self.index)
        ok_df = pd.DataFrame([{**base, '_budget_subj': '文具费'}])
        self.assertTrue(ok.classify_all(ok_df))
        ok.build_ledger(ok_df)
        self.assertEqual(100.0, ok.dept_ledger[
            ('202605', '测试部', '管理费用', '办公费', '文具费')])

        bad = app.Analyzer(self.index)
        self.assertFalse(bad.check_only(
            pd.DataFrame([{**base, '_budget_subj': '办公用品'}])))
        issue = next(iter(bad.unmatched_subjects.values()))
        self.assertEqual('subject_not_found', issue['reason'])

    def test_fixed_asset_budget_row_normalizes_to_ledger_identity(self):
        index = make_index([
            subject('固定资产', '固定资产合计', '电子设备', '3203'),
        ])
        df = pd.DataFrame([{
            '_org': 'D1', '_expense': '购置设备', '_amount': 3000.0,
            '_month': '202605', '_budget_subj': '电子设备', '_budget_code': '3203',
        }])
        analyzer = app.Analyzer(index)
        self.assertTrue(analyzer.classify_all(df))
        analyzer.build_ledger(df)
        triple = ('固定资产', '固定资产合计', '电子设备')
        self.assertEqual(3000.0, analyzer.dept_ledger[('202605', '测试部', *triple)])
        generator = app.ReportGenerator()
        budget, rows, actual = generator._merge_budget_by_code(
            analyzer, {'': [10.0] * 13}, [('固定资产', '电子设备', '', '3203')],
            analyzer.total_ledger)
        self.assertEqual([('固定资产', '固定资产合计', '电子设备', '3203')], rows)
        self.assertIn('电子设备', budget)
        self.assertEqual(3000.0, actual[('202605', *triple)])


class TestIndexUniqueness(unittest.TestCase):
    def setUp(self):
        self.index = make_index([
            subject('管理费用', '办公费', '文具费', '01', fees='文具费 办公用品'),
            subject('营业费用', '办公费', '快递费', '02', fees='快递费'),
        ])

    def test_name_helpers(self):
        self.assertTrue(self.index._l1_exists('管理费用'))
        self.assertIsNone(self.index._l1_exists('不存在'))
        self.assertTrue(self.index._l2_exists('管理费用', '办公费'))
        self.assertIsNone(self.index._l2_exists('管理费用', '差旅费'))
        self.assertTrue(self.index._l3_taken('文具费'))
        self.assertIsNone(self.index._l3_taken('不存在'))
        # 二级名可在不同一级下重复；二级名本身不是三级名，不占三级名的位置
        self.assertIsNone(self.index._l3_taken('办公费'))

    def test_fee_taken(self):
        self.assertTrue(self.index._fee_taken('快递费'), '撞别的三级科目名')
        self.assertTrue(self.index._fee_taken('办公用品'), '撞别的行的费用名')
        self.assertIsNone(self.index._fee_taken('文具费', own_l3='文具费'),
                          '自己的三级名是自动填充，放行')
        mask = self.index.subj_df['三级科目'] == '文具费'
        self.assertIsNone(self.index._fee_taken('办公用品', '文具费', exclude_mask=mask),
                          '排除自己这行后，自己的费用名不算被占用')
        self.assertIsNone(self.index._fee_taken('新费用'))

    def test_remember_expense_adds_name_and_rejects_duplicates(self):
        ok, msg = self.index.remember_expense('新费用', '管理费用', '办公费', '文具费')
        self.assertTrue(ok, msg)
        row = self.index.subj_df[self.index.subj_df['三级科目'] == '文具费'].iloc[0]
        self.assertIn('新费用', self.index._split_keys(row['费用名称']))

        ok, msg = self.index.remember_expense('快递费', '管理费用', '办公费', '文具费')
        self.assertFalse(ok)
        self.assertIn('已被其他科目使用', msg)

        ok, msg = self.index.remember_expense('办公用品', '营业费用', '办公费', '快递费')
        self.assertFalse(ok)
        self.assertIn('已被其他科目使用', msg)

        ok, msg = self.index.remember_expense('', '管理费用', '办公费', '文具费')
        self.assertFalse(ok)
        self.assertIn('为空', msg)

    def test_remember_expense_creates_missing_subject_with_fee(self):
        ok, msg = self.index.remember_expense('新费用', '管理费用', '办公费', '新三级')
        self.assertTrue(ok, msg)
        row = self.index.subj_df[self.index.subj_df['三级科目'] == '新三级'].iloc[0]
        self.assertEqual('新三级，新费用', row['费用名称'],
                         '多个费用名称用中文逗号分隔（2026-11-05 用户要求）')
        self.assertEqual('新三级', row['科目编号'], '编号不允许为空，默认 = 三级名')
        # 三级名已存在（别的路径下）→ 不能借归堆绕过唯一性
        ok, msg = self.index.remember_expense('另一个费用', 'A', 'B', '文具费')
        self.assertFalse(ok)
        self.assertIn('已存在', msg)
        # 费用名已被别行使用 → 新建这一行也必须拒绝，不能借归堆造出重复费用名
        ok, msg = self.index.remember_expense('办公用品', 'A', 'B', '又一个新三级')
        self.assertFalse(ok)
        self.assertIn('已被其他科目使用', msg)
        self.assertFalse(
            (self.index.subj_df['三级科目'] == '又一个新三级').any(),
            '拒绝时不应该留下半成品行')

    def test_remember_expense_default_code_must_not_collide(self):
        index = make_index([subject('A', 'A2', '甲', '乙')])
        ok, msg = index.remember_expense('费用X', 'B', 'B2', '乙')
        self.assertFalse(ok, '默认编号 = 三级名，撞了别行的编号也要拒绝')
        self.assertIn('编号 乙', msg)
        self.assertFalse((index.subj_df['三级科目'] == '乙').any())

    def test_fee_names_are_written_with_chinese_comma(self):
        """多个费用名称统一用中文逗号写（2026-11-05 用户要求）。

        读取仍兼容旧数据的空格/顿号/英文逗号，避免老索引突然失效。
        """
        ok, msg = self.index.remember_expense('新费用一', '管理费用', '办公费', '文具费')
        self.assertTrue(ok, msg)
        ok, msg = self.index.remember_expense('新费用二', '管理费用', '办公费', '文具费')
        self.assertTrue(ok, msg)
        cur = self.index.subj_df.loc[
            self.index.subj_df['三级科目'] == '文具费', '费用名称'].iloc[0]
        self.assertEqual('文具费，办公用品，新费用一，新费用二', cur)
        # 旧写法照样能拆开
        for legacy in ('甲 乙', '甲、乙', '甲,乙', '甲，乙'):
            self.assertEqual(['甲', '乙'], self.index._split_keys(legacy), legacy)

    def test_new_subject_row_fills_every_column(self):
        row = self.index._new_subject_row('A', 'B', 'C', '09')
        self.assertEqual(list(row.keys()), app.IndexManager.SUBJ_COLS)
        self.assertEqual(row['费用名称'], 'C')
        self.assertEqual(row['科目编号'], '09')
        self.assertTrue(all(isinstance(v, str) for v in row.values()),
                        '不能留 NaN/空串以外的非字符串值')
        row2 = self.index._new_subject_row('A', 'B', 'C', '09', '额外费用')
        self.assertEqual(row2['费用名称'], 'C，额外费用')
        self.assertNotIn(' ', row2['费用名称'], '名称之间不再用空格分隔')

    def test_check_conflicts_duplicate_l3(self):
        index = make_index([
            subject('管理费用', '办公费', '文具费', '01', fees='文具费'),
            subject('营业费用', '运杂费', '文具费', '02', fees='文具费'),
        ])
        conf = index.check_conflicts()
        self.assertEqual(1, len(conf), conf)
        self.assertTrue(conf[0].startswith('①'), conf[0])

    def test_check_conflicts_duplicate_fee(self):
        index = make_index([
            subject('A', 'A2', '甲', '01', fees='甲 共同费用'),
            subject('B', 'B2', '乙', '02', fees='乙 共同费用'),
        ])
        conf = index.check_conflicts()
        self.assertEqual(1, len(conf), conf)
        self.assertIn('② 费用名称 共同费用', conf[0])

    def test_check_conflicts_fee_vs_l3(self):
        index = make_index([
            subject('A', 'A2', '甲', '01', fees='甲'),
            subject('B', 'B2', '乙', '02', fees='乙 甲'),
        ])
        conf = index.check_conflicts()
        self.assertEqual(1, len(conf), conf)
        self.assertIn('撞名', conf[0])

    def test_check_conflicts_duplicate_code(self):
        index = make_index([
            subject('A', 'A2', '甲', '26', fees='甲'),
            subject('B', 'B2', '乙', '26', fees='乙'),
        ])
        conf = index.check_conflicts()
        self.assertEqual(1, len(conf), conf)
        self.assertIn('③ 编号 26', conf[0])

    def test_check_conflicts_incomplete_row(self):
        index = make_index([subject('财务费用', '', '结算手续费', '30')])
        conf = index.check_conflicts()
        self.assertEqual(1, len(conf), conf)
        self.assertIn('④ 第2行', conf[0])

    def test_check_conflicts_requires_code(self):
        index = make_index([subject('管理费用', '办公费', '文具费', '')])
        conf = index.check_conflicts()
        self.assertEqual(1, len(conf), conf)
        self.assertTrue(conf[0].startswith('④'), conf[0])
        self.assertIn('科目编号', conf[0])

    def test_check_conflicts_allows_same_row_fee_and_merged_l1_l2(self):
        index = make_index([
            subject('A', 'A2', '甲', '01', fees='甲'),
            subject('A', 'A2', '乙', '02', fees='乙'),
            subject('A', 'A3', '丙', '03', fees='丙'),
        ])
        self.assertEqual([], index.check_conflicts())


class TestIgnoredBudgetSubject(unittest.TestCase):
    """预算文件里的「人效费」整项忽略（2026-11-06 用户拍板）。

    规则：不生成科目行、金额从总计（及所在合计/小计）里减掉、
    费用占收入比按减后的总计重算、国内汇总表的行并集也剔除。
    """

    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.mkdtemp(prefix='renxiao_test_')
        cls.gen = app.ReportGenerator()

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def _budget_file(self, name, rows, ratio=None):
        """按预算模板结构写一个文件：表头在第 6 行（0 基 5），数据从第 7 行起。

        rows: (一级, 二级, 三级, 编号, 月金额[, 本年累计])，12 个月同值，
        Q 列默认 = 月×12（比例行要传同样的值，否则累计比例会被放大 12 倍）。
        ratio: {行下标: R列比例}，给合计/小计/总计/费用占收入比行用。
        """
        path = os.path.join(self.tmp, name)
        wb = xlsxwriter.Workbook(path)
        ws = wb.add_worksheet('费用执行情况')
        ws.write(5, 0, '一级科目')
        ws.write(5, 1, '二级科目')
        ws.write(5, 2, '三级科目')
        ws.write(5, 3, '序号')
        for i, item in enumerate(rows):
            l1, l2, l3, code, monthly = item[:5]
            q = item[5] if len(item) > 5 else monthly * 12
            r = 6 + i
            if l1:
                ws.write(r, 0, l1)
            if l2:
                ws.write(r, 1, l2)
            if l3:
                ws.write(r, 2, l3)
            if code:
                ws.write(r, 3, code)
            for c in range(12):
                ws.write(r, 4 + c, monthly)
            ws.write(r, 16, q)
        for i, v in (ratio or {}).items():
            ws.write(6 + i, 17, v)
        wb.close()
        return path

    def test_flat_renxiao_dropped_and_total_reduced(self):
        """平铺的人效费行（只写一级/三级）：不进科目、总计减掉、比例重算"""
        f = self._budget_file('flat.xlsx', [
            ('管理费用', '办公费', '办公费', '01', 10),
            ('人效费', '', '人效费', '人效费', 16),
            ('总计', '', '', '', 26),
            ('销售收入', '', '', '', 1000),
            ('费用占收入比', '', '', '', 0.026, 0.026),
        ], ratio={4: 0.026})
        budget, subjects, _income, br, _l1r, _l2r, sb = self.gen._read_budget(f)

        self.assertNotIn('人效费', budget)
        self.assertEqual([('管理费用', '办公费', '办公费', '01')], subjects)
        # 总计 26 - 16 = 10（12 个月 + Q 累计）
        self.assertEqual([10.0] * 12 + [120.0], sb['total'])
        # 比例 0.026 - 16/1000 = 0.010（12 个月 + 本年累计）
        self.assertEqual(13, len(br))
        for v in br:
            self.assertIsNotNone(v)
            self.assertAlmostEqual(0.010, v, places=10)

    def test_nested_renxiao_reduces_subtotal_l1_and_total(self):
        """挂在二级下的人效费：小计/合计/总计都减，报表不会出现"总计≠各行之和" """
        f = self._budget_file('nested.xlsx', [
            ('管理费用', '办公费', '办公费', '01', 10),
            ('管理费用', '办公费', '人效费', '人效费', 16),
            ('管理费用', '办公费', '小计', '', 26),
            ('管理费用', '管理费用合计', '', '', 26),
            ('总计', '', '', '', 26),
            ('销售收入', '', '', '', 1000),
            ('费用占收入比', '', '', '', 0.026, 0.026),
        ], ratio={6: 0.026})
        budget, subjects, _income, br, _l1r, _l2r, sb = self.gen._read_budget(f)

        self.assertNotIn('人效费', budget)
        self.assertEqual([('管理费用', '办公费', '办公费', '01')], subjects)
        self.assertEqual([10.0] * 12 + [120.0],
                         sb['l2'][('管理费用', '办公费')])
        self.assertEqual([10.0] * 12 + [120.0], sb['l1']['管理费用'])
        self.assertEqual([10.0] * 12 + [120.0], sb['total'])
        for v in br:
            self.assertIsNotNone(v)
            self.assertAlmostEqual(0.010, v, places=10)

    def test_summary_rows_and_unknown_check_skip_renxiao(self):
        """汇总表行并集与预算体检的"索引里没有的科目"都不含人效费"""
        f = self._budget_file('summary.xlsx', [
            ('管理费用', '办公费', '办公费', '01', 10),
            ('人效费', '', '人效费', '人效费', 16),
            ('总计', '', '', '', 26),
        ])
        rows = self.gen._read_budget_rows(f)
        names = [r[2] or r[0] for r in rows]
        self.assertNotIn('人效费', names)
        self.assertIn('办公费', names)

        index = make_index([subject('管理费用', '办公费', '办公费', '01')])
        data, _matched = self.gen._budget_sheet_data(f)
        self.assertEqual([], self.gen._unknown_subjects(data, index))


class TestSummaryMissingIndexRows(unittest.TestCase):
    """国内汇总表补"索引里有、预算并集没有"的科目行（2026-12-21 用户要求）。

    改前：只有"整个一级科目块都不在并集"才补行 → 索引里新增、挂在已有一级/
    二级科目下的费用分类，汇总表当月版/累计版整行不显示（钱在小计/合计/总计
    里，所以合计数是对的）。
    改后：所有层级缺失的索引科目都补——已有二级组插到组末尾；新二级组插到
    该一级块末尾（同组多个科目补小计行）；整块新一级追加在数据区最后
    （多个科目补"一级+合计"行，作为块首行计入总计）。
    测试数据覆盖多个一级科目、多种挂法、两个部门、当月/累计两版。
    """

    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.mkdtemp(prefix='summary_missing_')
        cls.budget_dir = os.path.join(cls.tmp, 'budget')
        os.makedirs(cls.budget_dir)
        cls.out_dir = os.path.join(cls.tmp, 'out')
        cls.gen = app.ReportGenerator(output_dir=cls.out_dir,
                                      budget_dir=cls.budget_dir)
        index = make_index([
            # 已有 管理费用|办公费 组（预算文件写 小计 行）
            subject('管理费用', '办公费', '办公费', '6601', '办公费'),
            subject('管理费用', '办公费', '文具费', '6602', '文具用品'),
            subject('管理费用', '办公费', '印刷费', '6603', '印刷费'),
            # ★ 新增：挂已有组下
            subject('管理费用', '办公费', '新增A费', '6604', '新增A费'),
            subject('管理费用', '办公费', '新增B费', '6605', '新增B费'),
            # 索引有、任何月份都没发生额 → 不该补行
            subject('管理费用', '办公费', '无发生费', '6606', '无发生费'),
            # ★ 新增：管理费用下新二级组（2 个科目 → 小计行）
            subject('管理费用', '差旅费', '市内交通费', '6611', '市内交通费'),
            subject('管理费用', '差旅费', '住宿费', '6612', '住宿费'),
            # ★ 新增：管理费用下新二级组（1 个科目、三=二 → 本身行）
            subject('管理费用', '会议费', '会议费', '6613', '会议费'),
            # ★ 新增：管理费用下新二级组（三=二 + 1 个明细 → 小计行代表三=二，不另起行）
            subject('管理费用', '培训费', '培训费', '6614', '培训费'),
            subject('管理费用', '培训费', '培训材料费', '6615', '培训材料费'),
            # 已有 营业费用|邮递费 组
            subject('营业费用', '邮递费', '邮递费', '2000', '邮递费'),
            subject('营业费用', '邮递费', '国内快递费', '2001', '国内邮递费'),
            subject('营业费用', '邮递费', '国际快递费', '2002', '国际邮递费'),
            # ★ 新增：挂已有 营业费用|邮递费 组下
            subject('营业费用', '邮递费', '新增C费', '2003', '新增C费'),
            # 已有 销售费用|销售推广费 组
            subject('销售费用', '销售推广费', '销售推广费', '3001', '销售推广费'),
            # ★ 新增：整块新一级（2 个二级组 3 个科目 → 合计行+小计行）
            subject('全新大类', '子类一', '新科目甲', '9001', '新科目甲'),
            subject('全新大类', '子类一', '新科目乙', '9002', '新科目乙'),
            subject('全新大类', '子类二', '新科目丙', '9003', '新科目丙'),
            # ★ 新增：整块新一级、单科目（三=二）
            subject('全新大类二', '平铺科目', '平铺科目', '9100', '平铺科目'),
            # ★ 新增：整块新一级、三=二 科目 + 明细（小计行代表三=二，不另起行）
            subject('全新大类三', '子类甲', '子类甲', '9201', '子类甲'),
            subject('全新大类三', '子类甲', '明细科目', '9202', '明细科目'),
        ])
        index.dept_df = pd.DataFrame([
            {'部门': '测试部', '编号': '01', '小组': '测试部'},
            {'部门': '测试二部', '编号': '02', '小组': '测试二部'},
        ], columns=app.IndexManager.DEPT_COLS)
        index._build_maps()
        cls._budget('1-测试部.xlsx', [
            ('管理费用', '管理费用合计', '', '', 200),
            ('管理费用', '办公费', '小计', '6601', 150),
            ('管理费用', '办公费', '文具用品', '6602', 50),
            ('管理费用', '办公费', '印刷费', '6603', 50),
            ('营业费用', '营业费用合计', '', '', 40),
            ('营业费用', '邮递费', '小计', '2000', 40),
            ('营业费用', '邮递费', '国内快递费', '2001', 30),
            ('营业费用', '邮递费', '国际快递费', '2002', 30),
            ('销售费用', '销售费用合计', '', '', 10),
            ('销售费用', '销售推广费', '销售推广费', '3001', 10),
            ('总计', '', '', '', 250),
        ])
        cls._budget('2-测试二部.xlsx', [
            ('管理费用', '管理费用合计', '', '', 50),
            ('管理费用', '办公费', '小计', '6601', 50),
            ('总计', '', '', '', 50),
        ])
        # 账本（元）：键 = (月, 部门, 一级, 二级, 三级)
        cls.ledger = {
            ('202606', '测试部', '管理费用', '办公费', '办公费'): 40000,
            ('202606', '测试部', '管理费用', '办公费', '文具费'): 6000,
            ('202606', '测试部', '管理费用', '办公费', '新增A费'): 7000,
            ('202606', '测试部', '管理费用', '差旅费', '市内交通费'): 3000,
            ('202606', '测试部', '管理费用', '差旅费', '住宿费'): 4000,
            ('202606', '测试部', '管理费用', '会议费', '会议费'): 2000,
            ('202606', '测试部', '管理费用', '培训费', '培训费'): 1500,
            ('202606', '测试部', '管理费用', '培训费', '培训材料费'): 800,
            ('202606', '测试部', '营业费用', '邮递费', '国内快递费'): 1000,
            ('202606', '测试部', '营业费用', '邮递费', '国际快递费'): 2000,
            ('202606', '测试部', '营业费用', '邮递费', '新增C费'): 2500,
            ('202606', '测试部', '销售费用', '销售推广费', '销售推广费'): 1000,
            ('202606', '测试部', '全新大类', '子类一', '新科目甲'): 1000,
            ('202606', '测试部', '全新大类', '子类一', '新科目乙'): 2000,
            ('202606', '测试部', '全新大类', '子类二', '新科目丙'): 3000,
            ('202606', '测试部', '全新大类二', '平铺科目', '平铺科目'): 4000,
            ('202606', '测试部', '全新大类三', '子类甲', '子类甲'): 600,
            ('202606', '测试部', '全新大类三', '子类甲', '明细科目'): 400,
            ('202606', '测试二部', '管理费用', '办公费', '办公费'): 20000,
            ('202606', '测试二部', '管理费用', '办公费', '新增A费'): 1000,
            ('202606', '测试二部', '全新大类', '子类一', '新科目甲'): 500,
            # 只发生在往月：当月版不补行、累计版补
            ('202605', '测试部', '管理费用', '办公费', '新增B费'): 5000,
            ('202605', '测试二部', '管理费用', '办公费', '新增B费'): 2000,
        }
        an = app.Analyzer(index)
        an.dept_ledger = defaultdict(float, cls.ledger)
        fp = cls.gen.generate_summary(an, [('202606', '6月')], '202606',
                                      {'测试部', '测试二部'})
        if not fp:
            raise AssertionError('汇总表应生成')
        wb = CalamineWorkbook.from_path(fp)
        cls.sheet_names = wb.sheet_names
        cls.mon = wb.get_sheet_by_name(wb.sheet_names[0]).to_python(
            skip_empty_area=False)
        cls.cum = wb.get_sheet_by_name(wb.sheet_names[1]).to_python(
            skip_empty_area=False)

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.tmp, ignore_errors=True)

    @classmethod
    def _budget(cls, name, rows):
        wb = xlsxwriter.Workbook(os.path.join(cls.budget_dir, name))
        ws = wb.add_worksheet('费用预算执行表')
        ws.write(5, 0, '一级科目')
        ws.write(5, 1, '二级科目')
        ws.write(5, 2, '三级科目')
        ws.write(5, 3, '序号')
        for i, (l1, l2, l3, code, monthly) in enumerate(rows):
            r = 6 + i
            if l1:
                ws.write(r, 0, l1)
            if l2:
                ws.write(r, 1, l2)
            if l3:
                ws.write(r, 2, l3)
            if code:
                ws.write(r, 3, code)
            for c in range(12):
                ws.write(r, 4 + c, monthly)
            ws.write(r, 16, monthly * 12)
        wb.close()

    @staticmethod
    def _num(v):
        if v is None:
            return 0.0
        try:
            return float(v)
        except (TypeError, ValueError):
            return 0.0

    @classmethod
    def _row(cls, rows, **kw):
        """按某几列精确匹配找行（列下标用 c0/c1/c2 传）"""
        for r in rows:
            ok = True
            for i, want in kw.items():
                col = int(i[1:])
                got = str(r[col]).strip() if col < len(r) and r[col] is not None else ''
                if got != want:
                    ok = False
                    break
            if ok:
                return list(r) + [None] * (13 - len(r))
        return None

    def _assert_new(self, rows, cname, l1=None, l2=None,
                    total=0.0, d1=None, d2=None):
        kw = {'c2': cname}
        if l1 is not None:
            kw['c0'] = l1
        if l2 is not None:
            kw['c1'] = l2
        row = self._row(rows, **kw)
        self.assertIsNotNone(row, f'应有补行 {kw}')
        self.assertAlmostEqual(self._num(row[3]), 0.0, places=6,
                               msg=f'{cname} 预算列应为空/0')
        self.assertAlmostEqual(self._num(row[4]), total, places=6,
                               msg=f'{cname} 汇总实际')
        if d1 is not None:
            self.assertAlmostEqual(self._num(row[8]), d1, places=6,
                                   msg=f'{cname} 测试部实际')
        if d2 is not None:
            self.assertAlmostEqual(self._num(row[11]), d2, places=6,
                                   msg=f'{cname} 测试二部实际')

    def test_01_new_subjects_under_existing_groups(self):
        """挂在已有一级/二级组下的新增三级：当月有金额的补、只有往月金额的去累计版"""
        for rows in (self.mon, self.cum):
            # 新增A费：已有 管理费用|办公费 组下，当月/累计都显示
            self._assert_new(rows, '新增A费', total=0.8, d1=0.7, d2=0.1)
            # 新增C费：已有 营业费用|邮递费 组下
            self._assert_new(rows, '新增C费', total=0.25, d1=0.25, d2=0.0)
            # 三级==二级 的已有索引科目（办公费）由预算表"小计"行代表，不重复补行
            self.assertIsNone(
                self._row(rows, c2='办公费'),
                '办公费(三=二) 已由 小计 行代表，不应另补一行')
            # 已有行保持原样
            row_pen = self._row(rows, c2='文具费')
            self.assertIsNotNone(row_pen)
            self.assertAlmostEqual(self._num(row_pen[4]), 0.6, places=6)
        # 新增B费只有 202605 的金额：当月版不补，累计版补
        self.assertIsNone(self._row(self.mon, c2='新增B费'))
        self._assert_new(self.cum, '新增B费', total=0.7, d1=0.5, d2=0.2)

    def test_02_new_second_level_groups(self):
        """已有一级下、预算并集没有的二级组：多科目补小计行，单科目(三=二)本身行"""
        for rows in (self.mon, self.cum):
            sub = self._row(rows, c1='差旅费', c2='小计')
            self.assertIsNotNone(sub, '差旅费(2个新科目)应补小计行')
            self.assertAlmostEqual(self._num(sub[4]), 0.7, places=6)
            self.assertAlmostEqual(self._num(sub[3]), 0.0, places=6)
            self._assert_new(rows, '市内交通费', total=0.3, d1=0.3, d2=0.0)
            self._assert_new(rows, '住宿费', total=0.4, d1=0.4, d2=0.0)
        # 会议费：单科目、三=二 → 本身行（累计版 C 列照模板留空）
        m = self._row(self.mon, c1='会议费', c2='会议费')
        self.assertIsNotNone(m)
        self.assertAlmostEqual(self._num(m[4]), 0.2, places=6)
        c = self._row(self.cum, c1='会议费', c2='')
        self.assertIsNotNone(c, '累计版会议费应为本身行(C列空)')
        self.assertAlmostEqual(self._num(c[4]), 0.2, places=6)
        # 培训费：三=二 科目 + 1 个明细 → 小计行(组和=0.23)，三=二科目不另起一行
        for rows in (self.mon, self.cum):
            sub_tr = self._row(rows, c1='培训费', c2='小计')
            self.assertIsNotNone(sub_tr, '培训费(2个新科目)应补小计行')
            self.assertAlmostEqual(self._num(sub_tr[4]), 0.23, places=6)
            self.assertAlmostEqual(self._num(sub_tr[3]), 0.0, places=6)
            self._assert_new(rows, '培训材料费', total=0.08, d1=0.08, d2=0.0)
            self.assertIsNone(self._row(rows, c2='培训费'),
                              '培训费(三=二)已由小计行代表，不应另补一行')
            self.assertIsNone(self._row(rows, c1='培训费', c2=''),
                              '培训费(三=二)不应以本身行重复出现')

    def test_03_brand_new_l1_blocks(self):
        """整块新一级：多科目补合计行+小计行；单科目本身行；无金额不补"""
        for rows in (self.mon, self.cum):
            tot = self._row(rows, c0='全新大类', c1='全新大类合计')
            self.assertIsNotNone(tot, '新一级多科目应补"一级+合计"行')
            self.assertAlmostEqual(self._num(tot[4]), 0.65, places=6)
            self.assertAlmostEqual(self._num(tot[8]), 0.6, places=6)
            self.assertAlmostEqual(self._num(tot[11]), 0.05, places=6)
            self.assertAlmostEqual(self._num(tot[3]), 0.0, places=6)
            sub = self._row(rows, c1='子类一', c2='小计')
            self.assertIsNotNone(sub, '子类一(2个新科目)应补小计行')
            self.assertAlmostEqual(self._num(sub[4]), 0.35, places=6)
            self._assert_new(rows, '新科目甲', total=0.15, d1=0.1, d2=0.05)
            self._assert_new(rows, '新科目乙', total=0.2, d1=0.2, d2=0.0)
            self._assert_new(rows, '新科目丙', total=0.3, d1=0.3, d2=0.0)
            flat = self._row(rows, c2='平铺科目')
            self.assertIsNotNone(flat)
            self.assertAlmostEqual(self._num(flat[4]), 0.4, places=6)
            # 全新大类三：三=二 科目 + 1 个明细 → 合计行 + 小计行；三=二 不另起行
            tot3 = self._row(rows, c0='全新大类三', c1='全新大类三合计')
            self.assertIsNotNone(tot3)
            self.assertAlmostEqual(self._num(tot3[4]), 0.1, places=6)
            sub3 = self._row(rows, c1='子类甲', c2='小计')
            self.assertIsNotNone(sub3)
            self.assertAlmostEqual(self._num(sub3[4]), 0.1, places=6)
            self._assert_new(rows, '明细科目', total=0.04, d1=0.04, d2=0.0)
            self.assertIsNone(self._row(rows, c2='子类甲'),
                              '子类甲(三=二)已由小计行代表，不应另补一行')
            self.assertIsNone(self._row(rows, c1='子类甲', c2=''))
            # 无发生额的索引科目不补行
            self.assertIsNone(self._row(rows, c2='无发生费'))
            for r in rows:
                vals = [str(x) for x in r if x is not None]
                self.assertNotIn('无发生费', vals)

    def test_04_totals_and_budget_unchanged(self):
        """总计=账本（两版、两部门都对上）；已有行预算值不变"""
        led = self.ledger
        mon_sum = sum(v for (m, *_), v in led.items() if m == '202606') / 10000
        cum_sum = sum(v for (m, *_), v in led.items()) / 10000
        for rows, expect, d1, d2 in (
                (self.mon, mon_sum, 8.18, 2.15),
                (self.cum, cum_sum, 8.68, 2.35)):
            tot = self._row(rows, c0='总计')
            self.assertIsNotNone(tot)
            self.assertAlmostEqual(self._num(tot[4]), expect, places=6,
                                   msg='总计汇总实际=账本')
            self.assertAlmostEqual(self._num(tot[8]), d1, places=6,
                                   msg='总计 测试部实际')
            self.assertAlmostEqual(self._num(tot[11]), d2, places=6,
                                   msg='总计 测试二部实际')
        # 已有行预算/实际照旧
        pen = self._row(self.mon, c2='文具费')
        self.assertAlmostEqual(self._num(pen[3]), 50.0, places=6)
        self.assertAlmostEqual(self._num(pen[7]), 50.0, places=6)
        pen_c = self._row(self.cum, c2='文具费')
        self.assertAlmostEqual(self._num(pen_c[3]), 350.0, places=6)
        # 两级小计/合计只是显示层：金额不应因补行重复
        mg = self._row(self.mon, c1='管理费用合计')
        self.assertIsNotNone(mg)
        self.assertAlmostEqual(self._num(mg[4]), 8.53, places=6)


if __name__ == '__main__':
    unittest.main(verbosity=2)
