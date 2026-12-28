import os
import re
import sys
from datetime import datetime, date
from collections import defaultdict

import pandas as pd
from python_calamine import CalamineWorkbook
import xlsxwriter

from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QLabel, QTableWidget, QTableWidgetItem, QComboBox,
    QFileDialog, QMessageBox, QProgressBar, QSplitter, QHeaderView,
    QGroupBox, QAbstractItemView, QFrame, QTreeWidget, QTreeWidgetItem,
    QListWidget, QListWidgetItem,
    QInputDialog,
)
from PySide6.QtCore import Qt, QTimer
from PySide6.QtGui import QFont, QColor

class PopupComboBox(QComboBox):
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

if getattr(sys, 'frozen', False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_DIR = os.path.join(BASE_DIR, "config")
DATA_DIR = os.path.join(BASE_DIR, "data")
OUTPUT_DIR = os.path.join(BASE_DIR, "output")

SUBJECT_INDEX_FILE = os.path.join(CONFIG_DIR, "科目索引.xlsx")
DEPT_INDEX_FILE = os.path.join(CONFIG_DIR, "部门索引.xlsx")
LAST_FILE = os.path.join(CONFIG_DIR, "上次文件.txt")

BUDGET_DIR = os.path.join(BASE_DIR, "预算文件")

SKIP_ORG_KEYWORDS = ['不分摊', '保证金', '押金', '借款', '还款', '资本金']

def sc(series):
    return series.astype(str).str.strip()

def safe_filename(name):
    return re.sub(r'[\\/*?:"<>|]', '_', str(name))

def dept_file_name(dept_name, year_month, dept_code=''):
    code = f"{safe_filename(dept_code)}-" if dept_code else ''
    return f"{code}{safe_filename(dept_name)}费用执行表-{year_month}.xlsx"

KEY_COLS = {
    'month': '记账月份',
    'org': '费用承担组织',
    'expense': '费用名称',
    'amount': '金额',
    'budget_subj': '预算科目',
    'budget_code': '预算编码',
}

class DataCleaner:

    def __init__(self):
        self.col_map = {}
        self.months = []

    def _parse_month(self, v):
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
        m = re.match(r'^(\d{2,4})[-/](\d{1,2})[-/](\d{1,2})([\sT].*)?$', s)
        if m and 1 <= int(m.group(2)) <= 12:
            y, mo = int(m.group(1)), int(m.group(2))
            if y < 100:
                y += 2000
            return (f"{y}{mo:02d}", f"{y}-{mo:02d}")
        return (s.replace(' ', ''), s.replace(' ', ''))

    def load_and_clean(self, filepath, known_orgs=None):
        wb = CalamineWorkbook.from_path(filepath)
        sheet_names = wb.sheet_names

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

        self.col_map = {}
        for std, keyword in KEY_COLS.items():
            found = None
            for c in df.columns:
                if keyword in str(c):
                    found = c
                    break
            if found is None:
                if std == 'budget_code':
                    continue
                raise ValueError(f"未找到必需列: {keyword}")
            self.col_map[std] = found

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

        org_col = self.col_map['org']
        df[org_col] = sc(df[org_col])
        if known_orgs:
            mask_org = df[org_col].isin(known_orgs)
            stats['removed_unknown_org'] = int((~mask_org).sum())
            df = df[mask_org]

        for std in ['month', 'expense', 'budget_subj', 'budget_code']:
            if std in self.col_map:
                col = self.col_map[std]
                df[col] = sc(df[col])

        amt_col = self.col_map['amount']
        df[amt_col] = pd.to_numeric(df[amt_col], errors='coerce').fillna(0)

        month_col = self.col_map['month']
        df['_month_parsed'] = df[month_col].apply(self._parse_month)

        df['_month'] = df['_month_parsed'].apply(lambda x: x[0] if x else '')
        df['_month_label'] = df['_month_parsed'].apply(lambda x: x[1] if x else '')
        df['_org'] = df[org_col]
        df['_expense'] = df[self.col_map['expense']]
        df['_amount'] = pd.to_numeric(df[amt_col], errors='coerce').fillna(0)
        df['_budget_subj'] = df.get(self.col_map['budget_subj'], '')
        df['_budget_code'] = (df.get(self.col_map['budget_code'], '')
                              if 'budget_code' in self.col_map else '')

        stats['kept'] = len(df)

        month_set = sorted(df['_month'].unique())
        label_map = df.drop_duplicates('_month').set_index('_month')['_month_label'].to_dict()
        self.months = [(m, label_map.get(m, m)) for m in month_set]

        return df, self.months, stats

class IndexManager:
    SUBJ_COLS = ['一级科目', '二级科目', '三级科目', '科目编号', '费用名称',
                 '中英文对照', '英文名', '科目说明', '管控部门', '备注']

    @staticmethod
    def _subj_code(r):
        return str(r.get('科目编号', '') or r.get('科目代码', '') or '').strip()
    DEPT_COLS = ['部门', '编号', '小组']

    def __init__(self):
        self.subj_df = None
        self.dept_df = None
        self._subj_map = {}
        self._code_map = {}
        self._dept_map = {}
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
            if '科目代码' in self.subj_df.columns and '科目编号' not in self.subj_df.columns:
                self.subj_df = self.subj_df.rename(columns={'科目代码': '科目编号'})
            for col in self.SUBJ_COLS:
                if col not in self.subj_df.columns:
                    self.subj_df[col] = ''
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

    def _build_maps(self):
        self._subj_map = {}
        self._code_map = {}
        if self.subj_df is not None and not self.subj_df.empty:
            for _, r in self.subj_df.iterrows():
                l1 = str(r.get('一级科目', '')).strip()
                l2 = str(r.get('二级科目', '')).strip()
                l3 = str(r.get('三级科目', '')).strip()
                code = self._subj_code(r)
                note = str(r.get('科目说明', '')).strip()
                ctrl = str(r.get('管控部门', '')).strip()
                if not (l1 and l2 and l3):
                    continue
                self._subj_map[l3] = (l1, l2, l3, code, note, ctrl)
                if code:
                    self._code_map.setdefault(code, (l1, l2, l3, code, note, ctrl))
                fees = str(r.get('费用名称', '')).strip()
                if fees:
                    for f in re.split(r'[，,;；、\s]+', fees):
                        f = f.strip()
                        if f:
                            self._subj_map[f] = (l1, l2, l3, code, note, ctrl)

        self._dept_map = {}
        if self.dept_df is not None and not self.dept_df.empty:
            for _, r in self.dept_df.iterrows():
                big = str(r.get('部门', '')).strip()
                code = str(r.get('编号', '')).strip()
                team = str(r.get('小组', '')).strip()
                if team and big:
                    self._dept_map[team] = (big, team)
                if code and code != team and big:
                    self._dept_map[code] = (big, team)

    def save_indexes(self):
        os.makedirs(CONFIG_DIR, exist_ok=True)
        try:
            self.subj_df.to_excel(SUBJECT_INDEX_FILE, index=False)
        except Exception:
            pass
        try:
            self.dept_df.to_excel(DEPT_INDEX_FILE, index=False)
        except Exception:
            pass
        self._build_maps()

    def subject_info(self, l3):
        return self._subj_map.get(l3)

    def all_subjects(self):
        return list(self._subj_map.values())

    def remember_expense(self, fee_name, l1, l2, l3):
        df = self.subj_df
        if df is None or df.empty:
            return False
        mask = (sc(df['一级科目']) == l1) & \
               (sc(df['二级科目']) == l2) & \
               (sc(df['三级科目']) == l3)
        idxs = df.index[mask]
        if len(idxs) == 0:
            df.loc[len(df)] = {'一级科目': l1, '二级科目': l2, '三级科目': l3,
                               '科目编号': '', '费用名称': fee_name,
                               '中英文对照': '', '英文名': '', '科目说明': '',
                               '管控部门': '', '备注': ''}
        else:
            idx = idxs[0]
            cur = str(df.at[idx, '费用名称']).strip()
            names = {x for x in re.split(r'[，,;；、\s]+', cur) if x} if cur else set()
            if fee_name not in names:
                df.at[idx, '费用名称'] = cur + ('，' + fee_name if cur else fee_name)
        self.save_indexes()
        return True

    def classify_subject(self, expense_name, budget_subj='', budget_code=''):
        def exact(v):
            v = str(v).strip()
            if v:
                return self._subj_map.get(v)
            return None

        def contains(v, use_code=False):
            v = str(v).strip()
            if not v:
                return None
            src = self._code_map if use_code else self._subj_map
            cands = [(len(k), val) for k, val in src.items() if k and (k in v or v in k)]
            if cands:
                cands.sort(key=lambda x: -x[0])
                return cands[0][1]
            return None

        bc = str(budget_code).strip()
        if bc and bc in self._code_map:
            return self._code_map[bc]
        bs = str(budget_subj).strip()
        if bs:
            r = exact(bs) or contains(bs)
            if r:
                return r
        if expense_name:
            r = exact(expense_name) or contains(expense_name)
            if r:
                return r
        return None

    def classify_dept(self, org_code):
        if not org_code:
            return None
        n = str(org_code).strip()
        if n in self._dept_map:
            return self._dept_map[n]
        return None

    def orgs_of_depts(self, selected_bigs=None):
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

class Analyzer:

    def __init__(self, index: IndexManager):
        self.index = index
        self.matched_rows = []
        self.unmatched_subjects = {}
        self.unmatched_depts = {}
        self.month_dept = defaultdict(lambda: [0.0, 0])
        self.group_ledger = defaultdict(float)
        self.dept_ledger = defaultdict(float)
        self.total_ledger = defaultdict(float)
        self.groups_by_dept = defaultdict(set)

    def check_only(self, df_clean, allowed_depts=None):
        self.unmatched_subjects = {}
        self.unmatched_depts = {}
        self.month_dept = defaultdict(lambda: [0.0, 0])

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
                continue
            big_group, team = dept_info
            if allowed_depts is not None and big_group not in allowed_depts:
                continue

            bsubj = str(row.get('_budget_subj', '')).strip()
            bcode = str(row.get('_budget_code', '')).strip()
            sc_key = (expense, bsubj, bcode)
            if sc_key in subj_cache:
                subj_info = subj_cache[sc_key]
            else:
                subj_info = self.index.classify_subject(expense, bsubj, bcode)
                subj_cache[sc_key] = subj_info

            if subj_info is None:
                info = self.unmatched_subjects.setdefault(
                    expense, {'count': 0, 'amount': 0.0, 'depts': set(),
                              'by_month': defaultdict(lambda: [0.0, 0])})
                info['count'] += 1
                info['amount'] += amount
                info['depts'].add(big_group)
                info['by_month'][month][0] += amount
                info['by_month'][month][1] += 1

            self.month_dept[(month, big_group)][0] += amount
            self.month_dept[(month, big_group)][1] += 1

        return not self.unmatched_subjects

    def classify_all(self, df_clean, allowed_depts=None):
        self.matched_rows = []
        self.unmatched_subjects = {}
        self.unmatched_depts = {}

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

            if allowed_depts is not None and big_group not in allowed_depts:
                continue

            bsubj = str(row.get('_budget_subj', '')).strip()
            bcode = str(row.get('_budget_code', '')).strip()
            sc_key = (expense, bsubj, bcode)
            if sc_key in subj_cache:
                subj_info = subj_cache[sc_key]
            else:
                subj_info = self.index.classify_subject(expense, bsubj, bcode)
                subj_cache[sc_key] = subj_info

            if subj_info is None:
                info = self.unmatched_subjects.setdefault(
                    expense, {'count': 0, 'amount': 0.0, 'depts': set(),
                              'by_month': defaultdict(lambda: [0.0, 0])})
                info['count'] += 1
                info['amount'] += amount
                info['depts'].add(big_group)
                info['by_month'][month][0] += amount
                info['by_month'][month][1] += 1
                continue

            l1, l2, l3, code, note, ctrl = subj_info
            self.matched_rows.append((idx, big_group, team, l1, l2, l3, code))

        return (not self.unmatched_subjects and not self.unmatched_depts)

    @property
    def has_unmatched(self):
        return bool(self.unmatched_subjects or self.unmatched_depts)

    def build_ledger(self, df_clean):
        self.group_ledger = defaultdict(float)
        self.dept_ledger = defaultdict(float)
        self.total_ledger = defaultdict(float)
        self.groups_by_dept = defaultdict(set)
        for (idx, big, team, l1, l2, l3, code) in self.matched_rows:
            row = df_clean.loc[idx]
            month = str(row['_month'])
            amount = float(row['_amount'])
            info = self.index.subject_info(l3) or ('', '', '', '', '', '')
            note = info[4] if len(info) > 4 else ''
            ctrl = info[5] if len(info) > 5 else ''

            self.group_ledger[(month, big, team, l1, l2, l3)] += amount
            self.dept_ledger[(month, big, l1, l2, l3)] += amount
            self.total_ledger[(month, l1, l2, l3)] += amount
            self.groups_by_dept[big].add(team)

COL_L1, COL_L2, COL_L3, COL_NO = 0, 1, 2, 3
COL_BUDGET_START = 4
COL_BUDGET_TOTAL = 16
COL_RATIO = 17
COL_CTRL, COL_NOTE, COL_REMARK = 18, 19, 20
COL_DEC_START = 21
ROW_TITLE = 0
ROW_INCOME = 3
ROW_DEC_HDR = 4
ROW_HDR1 = 5
ROW_HDR2 = 6
ROW_DATA0 = 7

class ReportGenerator:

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

    def _fiscal_months_from(self, earliest_ym):
        y, mo = int(earliest_ym[:4]), int(earliest_ym[4:])
        y0 = y if mo == 12 else y - 1
        self.MONTH_LABELS = [(f"{y0}12", f"{y0 % 100}年12月")]
        self.MONTH_LABELS += [(f"{y0 + 1}{m:02d}", f"{m}月") for m in range(1, 12)]
        self.MONTH_COLS = {ym: (COL_BUDGET_START + i, COL_DEC_START + i * 2)
                           for i, (ym, _) in enumerate(self.MONTH_LABELS)}

    def __init__(self, output_dir=None, budget_dir=None):
        self.output_dir = output_dir
        self.budget_dir = budget_dir or BUDGET_DIR
        self._batch_dir = None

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

    def _find_budget_file(self, dept_name, dept_code=''):
        if not os.path.isdir(self.budget_dir):
            return None
        code_norm = str(dept_code).strip().lstrip('0') if dept_code else ''
        for f in os.listdir(self.budget_dir):
            if not (f.endswith('.xlsx') and not f.startswith('~$')):
                continue
            name = f[:-5]
            if dept_name in name:
                return os.path.join(self.budget_dir, f)
            if code_norm:
                head = name.split('-')[0].strip()
                if head.lstrip('0') == code_norm:
                    return os.path.join(self.budget_dir, f)
        return None

    def _read_budget(self, budget_file):
        wb = CalamineWorkbook.from_path(budget_file)
        sheet = wb.get_sheet_by_index(0)
        data = sheet.to_python(skip_empty_area=False)
        budget = {}
        subjects = []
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
        l1_ratio = {}
        l2_ratio = {}
        sum_budget = {'l1': {}, 'l2': {}, 'total': None, 'sales': None, 'flat': {}}
        if data and len(data) >= 8:
            for row in data[6:]:
                if not any(row):
                    continue
                l1 = str(row[0]).strip() if row[0] else ''
                l2 = str(row[1]).strip() if len(row) > 1 and row[1] else ''
                l3 = str(row[2]).strip() if len(row) > 2 and row[2] else ''
                code = str(row[3]).strip() if len(row) > 3 and row[3] else ''
                if l1:
                    cur_l1 = l1
                    cur_l2 = ''
                else:
                    l1 = cur_l1
                if l2:
                    cur_l2 = l2
                else:
                    l2 = cur_l2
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
                        sum_budget['l2'][(l1, l2)] = vs
                    elif not l3 and l1 and not l2 and l1 != '费用占收入比':
                        sum_budget['flat'][l1] = vs
                    continue
                vals = []
                for c in range(COL_BUDGET_START, COL_BUDGET_TOTAL + 1):
                    v = row[c] if c < len(row) else None
                    try:
                        vals.append(float(v) if v is not None and str(v).strip() != '' else None)
                    except (ValueError, TypeError):
                        vals.append(None)
                if l3 not in budget:
                    budget[l3] = vals
                if l3 == l2 and l2 and l1 and l2 != l1 and (l1, l2) not in sum_budget['l2']:
                    svs = []
                    for c in range(COL_BUDGET_START, COL_BUDGET_TOTAL + 1):
                        v = row[c] if c < len(row) else None
                        try:
                            svs.append(float(v) if v is not None and str(v).strip() != '' else None)
                        except (ValueError, TypeError):
                            svs.append(None)
                    sum_budget['l2'][(l1, l2)] = svs
                if l3 not in seen:
                    seen.add(l3)
                    subjects.append((l1, l2, l3, code))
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
        return budget, subjects, income, budget_ratio, l1_ratio, l2_ratio, sum_budget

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
        if analyzer.dept_ledger:
            self._fiscal_months_from(min(analyzer.dept_ledger)[0])
        os.makedirs(self._ensure_output_dir(year_month), exist_ok=True)
        dept_code = self._dept_code(analyzer, dept_name)
        filepath = os.path.join(
            self._ensure_output_dir(year_month),
            dept_file_name(dept_name, year_month, dept_code))
        if os.path.exists(filepath):
            base, ext = os.path.splitext(filepath)
            n = 1
            while os.path.exists(f"{base}({n}){ext}"):
                n += 1
            filepath = f"{base}({n}){ext}"

        wb = xlsxwriter.Workbook(filepath, {'strings_to_numbers': False})

        fmts = self._build_formats(wb)

        actual = defaultdict(float)
        for (m, d, l1, l2, l3), amt in analyzer.dept_ledger.items():
            if d == dept_name:
                actual[(m, l1, l2, l3)] += amt / 10000

        budget = {}
        budget_subjects = []
        income = None
        budget_ratio = [None] * 13
        l1_ratio = {}
        l2_ratio = {}
        sum_budget = {'l1': {}, 'l2': {}, 'total': None, 'sales': None, 'flat': {}}
        bf = self._find_budget_file(dept_name, dept_code)
        if bf:
            try:
                (budget, budget_subjects, income, budget_ratio,
                 l1_ratio, l2_ratio, sum_budget) = self._read_budget(bf)
            except Exception as e:
                print(f"  [预算] {dept_name} 读取失败: {e}")
        else:
            print(f"  [预算] 未找到 {dept_name} 预算文件（{self.budget_dir}）")

        ws1 = wb.add_worksheet("2026费用执行")
        self._write_sheet1(ws1, dept_name, year_month, analyzer, actual,
                           budget, budget_subjects, income, budget_ratio,
                           l1_ratio, l2_ratio, sum_budget, fmts)

        ws2 = wb.add_worksheet("费用汇总")
        self._write_sheet2(ws2, dept_name, analyzer, budget, fmts)

        ws3 = wb.add_worksheet("费用明细")
        self._write_sheet3(ws3, df_detail, fmts)

        wb.close()
        return filepath

    def _build_formats(self, wb):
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
        fmt_num = wb.add_format({'font_size': 12, 'align': 'right', 'valign': 'vcenter',
                                  'border': 1, 'num_format': '0.00', 'font_name': 'Times New Roman'})
        fmt_rate = wb.add_format({'font_size': 12, 'align': 'center', 'valign': 'vcenter',
                                   'border': 1, 'num_format': '0%', 'font_name': 'Times New Roman'})
        fmt_text = wb.add_format({'font_size': 12, 'align': 'left', 'valign': 'vcenter',
                                   'border': 1, 'font_name': '宋体'})
        fmt_h_nb = wb.add_format({'bold': True, 'font_size': 12, 'align': 'center',
                                  'valign': 'vcenter', 'border': 1, 'font_name': '宋体'})
        fmt_text_nb = wb.add_format({'font_size': 12, 'align': 'left', 'valign': 'vcenter',
                                     'font_name': '宋体'})
        fmt_num_nb = wb.add_format({'font_size': 12, 'align': 'right', 'valign': 'vcenter',
                                    'num_format': '0', 'font_name': 'Times New Roman'})
        GRAY = '#D9D9D9'
        fmt_gray = wb.add_format({'font_size': 12, 'align': 'left', 'valign': 'vcenter',
                                   'border': 1, 'bg_color': GRAY, 'font_name': '宋体'})
        fmt_gray_num = wb.add_format({'font_size': 12, 'align': 'right', 'valign': 'vcenter',
                                       'border': 1, 'bg_color': GRAY, 'num_format': '0.00',
                                       'font_name': 'Times New Roman'})
        fmt_gray_rate = wb.add_format({'font_size': 12, 'align': 'center', 'valign': 'vcenter',
                                        'border': 1, 'bg_color': GRAY, 'num_format': '0%',
                                        'font_name': 'Times New Roman'})
        fmt_gray_ratio = wb.add_format({'font_size': 12, 'align': 'center', 'valign': 'vcenter',
                                        'border': 1, 'bg_color': GRAY, 'num_format': '0.00',
                                        'font_name': 'Times New Roman'})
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
        fmt_note = wb.add_format({'font_size': 12, 'bold': True, 'align': 'left',
                                  'valign': 'vcenter', 'font_name': '宋体'})
        fmt_acct = wb.add_format({'font_size': 12, 'align': 'right', 'valign': 'vcenter',
                                  'border': 1, 'num_format': '_(* #,##0.00_);_(* (#,##0.00);_(* "-"_);_(@_)',
                                  'font_name': 'Times New Roman'})
        fmt_acct_gray = wb.add_format({'font_size': 12, 'align': 'right', 'valign': 'vcenter',
                                       'border': 1, 'bg_color': GRAY,
                                       'num_format': '_(* #,##0.00_);_(* (#,##0.00);_(* "-"_);_(@_)',
                                       'font_name': 'Times New Roman'})
        fmt_rate0 = wb.add_format({'font_size': 12, 'align': 'center', 'valign': 'vcenter',
                                   'border': 1, 'num_format': '0.00%;-0.00%;"-"',
                                   'font_name': 'Times New Roman'})
        fmt_rate0_gray = wb.add_format({'font_size': 12, 'align': 'center', 'valign': 'vcenter',
                                        'border': 1, 'bg_color': GRAY,
                                        'num_format': '0.00%;-0.00%;"-"',
                                        'font_name': 'Times New Roman'})
        fmt_border = wb.add_format({'border': 1})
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
        fmt_acct_blue = wb.add_format({'font_size': 12, 'align': 'right', 'valign': 'vcenter',
                                       'border': 1, 'bg_color': BLUE,
                                       'num_format': '_(* #,##0.00_);_(* (#,##0.00);_(* "-"_);_(@_)',
                                       'font_name': 'Times New Roman'})
        fmt_acct_yellow = wb.add_format({'font_size': 12, 'align': 'right', 'valign': 'vcenter',
                                         'border': 1, 'bg_color': YELLOW,
                                         'num_format': '_(* #,##0.00_);_(* (#,##0.00);_(* "-"_);_(@_)',
                                         'font_name': 'Times New Roman'})
        fmt_border_blue = wb.add_format({'border': 1, 'bg_color': BLUE})
        fmt_border_yellow = wb.add_format({'border': 1, 'bg_color': YELLOW})
        fmt_num_yuan = wb.add_format({'font_size': 12, 'align': 'right', 'valign': 'vcenter',
                                      'border': 1, 'num_format': '#,##0.00',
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
        }

    def _write_sheet2(self, ws2, dept_name, analyzer, budget, fmts):
        subj_group_month = defaultdict(lambda: defaultdict(float))
        for (m, d, g, l1, l2, l3), amt in analyzer.group_ledger.items():
            if d == dept_name:
                subj_group_month[l3][(g, m)] += amt

        groups = sorted(analyzer.groups_by_dept.get(dept_name, set()))
        dept_group = dept_name if dept_name in groups else None
        team_groups = [g for g in groups if g != dept_group]

        team_code = {}
        ddf = analyzer.index.dept_df
        if ddf is not None and not ddf.empty:
            for team, code in zip(sc(ddf['小组']),
                                  sc(ddf['编号'])):
                if team and code:
                    team_code.setdefault(team, code)

        all_ms = sorted({m for vals in subj_group_month.values() for (gg, m) in vals})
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

        col_groups = []
        if dept_group:
            col_groups.append((dept_group, team_code.get(dept_group, dept_group), month_range))
        for g in team_groups:
            col_groups.append((g, team_code.get(g, g), month_range))

        has_sum = len(col_groups) >= 2
        sum_w = 1 if has_sum else 0

        col_color = {}
        col2 = 2
        for bi, (g, code, ms) in enumerate(col_groups):
            n = len(ms) if ms else 1
            f = fmts['border_blue'] if bi % 2 == 0 else fmts['border_yellow']
            for c in range(col2, col2 + n + sum_w):
                col_color[c] = f
            col2 += n + sum_w

        w2 = set()
        ROW_OFF = 1

        def wr2(r, c, v, fmt):
            w2.add((r + ROW_OFF, c))
            ws2.write(r + ROW_OFF, c, v, fmt)

        def mr2(r1, c1, r2, c2, v, fmt):
            for i in range(r1, r2 + 1):
                for j in range(c1, c2 + 1):
                    w2.add((i + ROW_OFF, j))
            ws2.merge_range(r1 + ROW_OFF, c1, r2 + ROW_OFF, c2, v, fmt)

        col = 2
        for bi, (g, code, ms) in enumerate(col_groups):
            n = len(ms) if ms else 1
            hfmt = fmts['h_blue'] if bi % 2 == 0 else fmts['h_yellow']
            if n + sum_w > 1:
                mr2(0, col, 0, col + n - 1 + sum_w, code, hfmt)
            else:
                wr2(0, col, code, hfmt)
            if has_sum:
                wr2(1, col, f"{code}汇总", hfmt)
            for i, m in enumerate(ms):
                wr2(1, col + sum_w + i, m, hfmt)
            col += n + sum_w
        wr2(1, 0, '费用名称', fmts['h'])
        wr2(1, 1, '总计', fmts['h'])

        subj_totals = {l3: sum(v.values()) for l3, v in subj_group_month.items()}
        l3_order = {}
        sdf = analyzer.index.subj_df
        if sdf is not None and not sdf.empty and '三级科目' in sdf.columns:
            for i, r in sdf.iterrows():
                nm = str(r.get('三级科目', '')).strip()
                if nm and nm not in l3_order:
                    l3_order[nm] = i
        month_idx = {ym: i for i, (ym, _) in enumerate(self.MONTH_LABELS)}
        rr = 2
        for l3 in sorted(subj_totals, key=lambda x: l3_order.get(x, 10 ** 9)):
            wr2(rr, 0, l3, fmts['text'])
            total = 0.0
            col = 2
            bvals = budget.get(l3)
            for bi, (g, code, ms) in enumerate(col_groups):
                nfmt = fmts['num_blue'] if bi % 2 == 0 else fmts['num_yellow']
                zfmt = fmts['acct_blue'] if bi % 2 == 0 else fmts['acct_yellow']
                if has_sum:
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
                        mi = month_idx.get(m)
                        b = (bvals[mi] if bvals and mi is not None
                             and len(bvals) > mi else 0.0) or 0.0
                        if b:
                            wr2(rr, col, 0, zfmt)
                    col += 1
            wr2(rr, 1, round(total, 2), fmts['num_yuan'])
            rr += 1

        ncols = col
        col_totals = [0.0] * ncols
        month_sum = 0.0
        for l3 in subj_totals:
            col = 2
            for g, code, ms in col_groups:
                if has_sum:
                    col_totals[col] += sum(
                        round(subj_group_month[l3].get((g, m), 0), 2) for m in ms)
                    col += 1
                for m in ms:
                    v = round(subj_group_month[l3].get((g, m), 0), 2)
                    col_totals[col] += v
                    month_sum += v
                    col += 1
        wr2(rr, 0, '总计', fmts['h'])
        t1 = round(month_sum, 2)
        wr2(rr, 1, t1, fmts['num_yuan'] if t1 else fmts['acct'])
        for c in range(2, ncols):
            tv = round(col_totals[c], 2)
            wr2(rr, c, tv, fmts['num_yuan'] if tv else fmts['acct'])
        rr += 1

        for r2 in range(ROW_OFF, rr + 1):
            for c2 in range(0, ncols):
                if (r2, c2) not in w2:
                    ws2.write(r2, c2, '', col_color.get(c2, fmts['border']))

        ws2.set_column(0, 0, 24)
        ws2.set_column(1, 1, 14)
        for c in range(2, ncols):
            ws2.set_column(c, c, 13)
        ws2.set_default_row(18)

    def _write_sheet3(self, ws3, df_detail, fmts):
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
        active = [(ym, label) for ym, label in self.MONTH_LABELS if ym <= year_month]
        n_act = len(active)
        DEC_START = COL_DEC_START
        cum_c = DEC_START + n_act * 2
        cum_r_c = cum_c + 1
        last_col = cum_r_c

        written_cells = set()

        def wr(r, c, v, fmt):
            written_cells.add((r, c))
            ws.write(r, c, v, fmt)

        def mr(r1, c1, r2, c2, v, fmt):
            for i in range(r1, r2 + 1):
                for j in range(c1, c2 + 1):
                    written_cells.add((i, j))
            ws.merge_range(r1, c1, r2, c2, v, fmt)

        def month_amt(keys, m):
            return sum(actual.get((m, k[0], k[1], k[2]), 0.0) for k in keys)

        def budget_amt(keys, m):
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
            b_total = (bvals[12] if len(bvals) > 12 else None) if bvals is not None \
                else budget_total(keys)
            a_total = 0.0

            def bval(i, ym):
                if bvals is not None:
                    return bvals[i] if i < len(bvals) else None
                return budget_amt(keys, ym)

            for i, (ym, _) in enumerate(self.MONTH_LABELS):
                bc = self.MONTH_COLS[ym][0]
                b = bval(i, ym)
                if b is None:
                    if gray:
                        wr(r, bc, '', fmts['gray_num'])
                    continue
                if b:
                    wr(r, bc, round(b, 10), num_fmt)
                else:
                    wr(r, bc, 0, acct0)
            for i, (ym, _) in enumerate(active):
                ac = DEC_START + i * 2
                b = bval(i, ym)
                a = month_amt(keys, ym)
                if a:
                    wr(r, ac, round(a, 10), num_fmt)
                    wr(r, ac + 1, round(a / b, 4) if b else '', rate_fmt)
                elif b:
                    wr(r, ac, 0, acct0)
                    wr(r, ac + 1, 0, rate_fmt)
                elif fill_zero:
                    wr(r, ac, 0, acct0)
                    wr(r, ac + 1, 0, rate0)
                elif gray:
                    wr(r, ac, '', fmts['gray_num'])
                    wr(r, ac + 1, '', fmts['gray_rate'])
                a_total += a
            if b_total is None:
                wr(r, COL_BUDGET_TOTAL, '', fmts['gray_num'])
            elif b_total:
                wr(r, COL_BUDGET_TOTAL, round(b_total, 10), fmts['gray_num'])
            else:
                wr(r, COL_BUDGET_TOTAL, 0, fmts['acct_gray'])
            if ratio is not None:
                wr(r, COL_RATIO, ratio, fmts['gray_ratio'])
            elif fill_zero:
                wr(r, COL_RATIO, 0, fmts['acct_gray'])
            else:
                wr(r, COL_RATIO, '', fmts['gray_num'])
            if a_total:
                wr(r, cum_c, round(a_total, 10), num_fmt)
                wr(r, cum_r_c, round(a_total / b_total, 4) if b_total else '', rate_fmt)
            elif b_total:
                wr(r, cum_c, 0, acct0)
                wr(r, cum_r_c, 0, rate_fmt)
            else:
                wr(r, cum_c, 0, acct0)
                if fill_zero:
                    wr(r, cum_r_c, 0, rate0)
                elif gray:
                    wr(r, cum_r_c, '', fmts['gray_rate'])

        def gray_fill(r):
            for c in range(COL_BUDGET_START, COL_DEC_START):
                if (r, c) not in written_cells:
                    wr(r, c, '', fmts['gray_num_bold'])
            for i in range(len(active)):
                c = DEC_START + i * 2
                if (r, c) not in written_cells:
                    wr(r, c, '', fmts['gray_num_bold'])
                if (r, c + 1) not in written_cells:
                    wr(r, c + 1, '', fmts['gray_rate_bold'])
            if (r, COL_BUDGET_TOTAL) not in written_cells:
                wr(r, COL_BUDGET_TOTAL, 0, fmts['acct_gray_bold'])
            if (r, cum_c) not in written_cells:
                wr(r, cum_c, 0, fmts['acct_gray_bold'])
            if (r, cum_r_c) not in written_cells:
                wr(r, cum_r_c, '', fmts['gray_rate_bold'])
            if (r, COL_RATIO) not in written_cells:
                wr(r, COL_RATIO, '', fmts['gray_num_bold'])
            wr(r, COL_RATIO, '', fmts['gray_num_bold'])

        budget, budget_subjects, actual = self._merge_budget_by_code(
            analyzer, budget, budget_subjects, actual)
        line_items, l2_keys, l1_keys, all_keys = self._sheet1_line_items(
            analyzer, budget, budget_subjects)
        self._sheet1_write_headers(ws, year_month, income, active, n_act, DEC_START,
                                   cum_c, cum_r_c, wr, mr, fmts)
        state = self._sheet1_write_data_rows(
            ws, dept_name, line_items, l2_keys, l1_keys, all_keys, income,
            budget_ratio, l1_ratio, l2_ratio, sum_budget, write_row, gray_fill,
            budget_amt, budget_total, wr, mr, fmts)
        self._sheet1_finalize(ws, state, last_col, n_act, DEC_START, cum_c, cum_r_c,
                              written_cells, mr, fmts)
        r = state['last_r']
        wr(r, COL_L1, '注：特别情况请在备注中进行说明', fmts['note'])
        wr(r + 1, COL_L1, '前提条件说明：', fmts['note'])
    def _merge_budget_by_code(self, analyzer, budget, budget_subjects, actual=None):
        if not budget:
            return budget, budget_subjects, actual
        code_def = {}
        for (l1, l2, l3, code, note, ctrl) in analyzer.index.all_subjects():
            if code and code not in code_def:
                code_def[code] = (l1, l2, l3)
        new_subjects = []
        seen = set()
        for (l1, l2, l3, code) in budget_subjects:
            if code in code_def:
                il1, il2, il3 = code_def[code]
                disp, row = il3, (il1, il2, il3, code)
            else:
                disp, row = l3, (l1, l2, l3, code)
            if disp not in seen:
                seen.add(disp)
                new_subjects.append(row)
        nb = {}
        for (l1, l2, l3, code) in budget_subjects:
            disp = code_def[code][2] if code in code_def else l3
            vals = budget.get(l3)
            if not vals:
                continue
            out = nb.setdefault(disp, [None] * len(vals))
            for i, v in enumerate(vals):
                if v is not None:
                    out[i] = (out[i] or 0.0) + v
        if actual:
            name_code = {}
            for (l1, l2, l3, code) in budget_subjects:
                if code:
                    name_code.setdefault((l1, l2, l3), code)
            new_actual = defaultdict(float)
            for (m, l1, l2, l3), v in actual.items():
                code = name_code.get((l1, l2, l3))
                if code and code in code_def:
                    il1, il2, il3 = code_def[code]
                    new_actual[(m, il1, il2, il3)] += v
                else:
                    new_actual[(m, l1, l2, l3)] += v
            actual = new_actual
        return nb, new_subjects, actual

    def _sheet1_line_items(self, analyzer, budget, budget_subjects):
        subj_map = analyzer.index.all_subjects()
        rmap = {}
        sdf = analyzer.index.subj_df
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
        l2_code = {}
        for (l1, l2, l3, code) in budget_subjects:
            if not l1:
                continue
            info = analyzer.index.subject_info(l3) or ('', '', '', '', '', '')
            note = info[4] if len(info) > 4 else ''
            ctrl = info[5] if len(info) > 5 else ''
            if l3 == l2 and l2 != l1:
                if code:
                    l2_code[(l1, l2)] = code
                l1_map.setdefault(l1, {}).setdefault(l2, [])
                continue
            key = l2 if l2 else l1
            items = l1_map.setdefault(l1, {}).setdefault(key, [])
            if not any(it[0] == l3 for it in items):
                items.append((l3, code, note, ctrl, rmap.get(l3, '')))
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
            has_l2 = any(l2 and l2 != l1 for l2 in l2s.keys())
            if not has_l2:
                for l2, items in l2s.items():
                    for (l3, code, note, ctrl, remark) in items:
                        key = (l1, l2, l3)
                        line_items.append(('direct', l1, l3, code, note, ctrl, remark))
                        l1_keys.setdefault(l1, []).append(key)
                        all_keys.append(key)
                continue
            l1_lines = []
            n_detail = 0
            for l2 in sorted(l2s.keys(), key=lambda x: l2_order.get((l1, x), 10 ** 9)):
                items = l2s[l2]
                if l2 == l1:
                    for (l3, code, note, ctrl, remark) in sorted(items, key=lambda x: l3_key(x, l1, l2)):
                        key = (l1, l2, l3)
                        l1_lines.append(('detail', l1, l2, l3, code, note, ctrl, remark, [key]))
                        l2_keys.setdefault((l1, l2), []).append(key)
                        l1_keys.setdefault(l1, []).append(key)
                        all_keys.append(key)
                        n_detail += 1
                    continue
                self_key = (l1, l2, l2)
                has_sub_total = len(items) > 1
                if not items:
                    has_sub_total = True
                if has_sub_total:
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

    def _sheet1_write_headers(self, ws, year_month, income, active, n_act, DEC_START,
                              cum_c, cum_r_c, wr, mr, fmts):

        ws.merge_range(ROW_TITLE, COL_L1, ROW_TITLE, COL_BUDGET_TOTAL,
                       f"{year_month[:4]}费用执行表", fmts['title'])
        ws.set_row(ROW_TITLE, 40)
        ws.write(ROW_INCOME, COL_L1, "本年预计收入", fmts['text_nb'])
        if income is not None:
            ws.write(ROW_INCOME, COL_L2, income, fmts['num_nb'])
        ws.write(ROW_INCOME, COL_BUDGET_TOTAL, "单位：万元", fmts['text_nb'])
        ws.merge_range(ROW_DEC_HDR, DEC_START, ROW_DEC_HDR, cum_r_c,
                       "决算金额", fmts['h_nb'])

        for c, h in [(COL_L1, '一级科目'), (COL_L2, '二级科目'), (COL_L3, '三级科目'), (COL_NO, '序号'),
                     (COL_RATIO, '费用占\n收入比'), (COL_CTRL, '管控部门'), (COL_NOTE, '科目说明'),
                     (COL_REMARK, '备注'), (cum_c, '本年累计'), (cum_r_c, '累计\n完成率')]:
            mr(ROW_HDR1, c, ROW_HDR2, c, h, fmts['h'])
        mr(ROW_HDR1, COL_BUDGET_START, ROW_HDR1, COL_BUDGET_TOTAL, '预算金额', fmts['h'])
        for i, (ym, label) in enumerate(self.MONTH_LABELS):
            wr(ROW_HDR2, COL_BUDGET_START + i, label, fmts['h'])
        wr(ROW_HDR2, COL_BUDGET_TOTAL, '本年累计', fmts['h'])
        for i, (ym, label) in enumerate(active):
            mr(ROW_HDR1, DEC_START + i * 2, ROW_HDR1, DEC_START + i * 2 + 1, label, fmts['h'])
        for i, (ym, label) in enumerate(active):
            wr(ROW_HDR2, DEC_START + i * 2, '实际金额', fmts['h'])
            wr(ROW_HDR2, DEC_START + i * 2 + 1, '完成率', fmts['h'])
        ws.set_row(ROW_HDR1, 30)
        ws.set_row(ROW_HDR2, 18)

    def _sheet1_write_data_rows(self, ws, dept_name, line_items, l2_keys, l1_keys, all_keys,
                                income, budget_ratio, l1_ratio, l2_ratio, sum_budget,
                                write_row, gray_fill, budget_amt, budget_total, wr, mr, fmts):
        r = ROW_DATA0
        l1_start, l1_end = {}, {}
        prev_l1 = ''
        l2_rows = {}
        gray_rows = set()
        tail_start = None

        for item in line_items:
            typ = item[0]
            if typ == 'l1_tot':
                l1 = item[1]
                l1_start[l1] = r
                if prev_l1:
                    l1_end[prev_l1] = r - 1
                prev_l1 = l1
                gray_rows.add(r)
                wr(r, COL_L1, l1, fmts['l1'])
                mr(r, COL_L2, r, COL_L3, f"{l1}合计", fmts['l1'])
                wr(r, COL_NO, '', fmts['l1'])
                wr(r, COL_CTRL, '', fmts['gray'])
                wr(r, COL_NOTE, '', fmts['gray'])
                wr(r, COL_REMARK, '', fmts['gray'])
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
                wr(r, COL_L3, '' if pure else '小计', fmts['l3'])
                wr(r, COL_NO, code, fmts['code'])
                wr(r, COL_CTRL, '', fmts['gray'])
                wr(r, COL_NOTE, '', fmts['gray'])
                wr(r, COL_REMARK, '', fmts['gray'])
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
                wr(r, COL_CTRL, ctrl, fmts['gray'])
                wr(r, COL_NOTE, note, fmts['gray'])
                wr(r, COL_REMARK, remark, fmts['gray'])
                dkeys = item[8] if len(item) > 8 else [(l1, l2, l3)]
                bv = sum_budget['l2'].get((l1, l2)) if not l3 else None
                write_row(r, dkeys, fill_zero=len(dkeys) > 1, bvals=bv)
                if (l1, l2) in l2_rows:
                    l2_rows[(l1, l2)][1] = r
                r += 1
            elif typ == 'direct':
                l1, l3, code, note, ctrl = item[1], item[2], item[3], item[4], item[5]
                remark = item[6] if len(item) > 6 else ''
                if l1 != prev_l1:
                    l1_start[l1] = r
                    if prev_l1:
                        l1_end[prev_l1] = r - 1
                    wr(r, COL_L1, l1, fmts['l1'])
                    prev_l1 = l1
                else:
                    wr(r, COL_L1, '', fmts['l1'])
                wr(r, COL_L3, l3, fmts['l3'])
                wr(r, COL_NO, code, fmts['code'])
                wr(r, COL_CTRL, ctrl, fmts['gray'])
                wr(r, COL_NOTE, note, fmts['gray'])
                wr(r, COL_REMARK, remark, fmts['gray'])
                write_row(r, [(l1, l3, l3)], bvals=sum_budget['flat'].get(l3))
                r += 1
            elif typ == 'total':
                if tail_start is None:
                    tail_start = r
                gray_rows.add(r)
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
                sales_budget = sum_budget['sales']
                if sales_budget:
                    for i, (ym, label) in enumerate(self.MONTH_LABELS):
                        bc, ac = self.MONTH_COLS[ym]
                        v = sales_budget[i] if i < len(sales_budget) else None
                        if v is not None:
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
                gray_fill(r)
                r += 1
            else:
                gray_rows.add(r)
                mr(r, COL_L1, r, COL_L3, '费用占收入比', fmts['l1_bold'])
                wr(r, COL_NO, '', fmts['l1_bold'])
                wr(r, COL_CTRL, '', fmts['gray_bold'])
                wr(r, COL_NOTE, '', fmts['gray_bold'])
                wr(r, COL_REMARK, '', fmts['gray_bold'])
                for i, (ym, label) in enumerate(self.MONTH_LABELS):
                    bc, ac = self.MONTH_COLS[ym]
                    v = budget_ratio[i] if budget_ratio and i < len(budget_ratio) else None
                    if v is not None:
                        wr(r, bc, v, fmts['gray_ratio_bold'])
                if budget_ratio and len(budget_ratio) > 12 and budget_ratio[12] is not None:
                    wr(r, COL_BUDGET_TOTAL, budget_ratio[12], fmts['gray_ratio_bold'])
                gray_fill(r)
                r += 1
        l1_end[prev_l1] = (tail_start - 1) if tail_start is not None else (r - 1)
        return {'l1_start': l1_start, 'l1_end': l1_end, 'prev_l1': prev_l1,
                'l2_rows': l2_rows, 'tail_start': tail_start, 'last_r': r}

    def _sheet1_finalize(self, ws, state, last_col, n_act, DEC_START, cum_c, cum_r_c,
                         written_cells, mr, fmts):
        l1_start = state['l1_start']
        l1_end = state['l1_end']
        prev_l1 = state['prev_l1']
        l2_rows = state['l2_rows']
        tail_start = state['tail_start']
        r = state['last_r']

        for l1_name, s in l1_start.items():
            e = l1_end.get(l1_name, s)
            if e > s:
                mr(s, COL_L1, e, COL_L1, l1_name, fmts['l1'])
        for (l1, l2), (s, e) in l2_rows.items():
            if e > s:
                mr(s, COL_L2, e, COL_L2, l2, fmts['l2'])

        for rr in range(ROW_HDR1, r):
            for cc in range(0, last_col + 1):
                if (rr, cc) not in written_cells:
                    ws.write(rr, cc, '', fmts['border'])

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
        orgs = set()
        for (m, d, g, l1, l2, l3) in analyzer.group_ledger:
            if d == dept_name:
                orgs.add(g)
        if not orgs:
            return None
        mask = df_clean['_org'].isin(orgs)
        return df_clean[mask].copy()

    def generate_all(self, analyzer, df_clean, months, target_month=None):
        if not months:
            return []
        if target_month is None:
            target_month = months[-1][0]

        self._batch_dir = None
        results = []
        depts = sorted(analyzer.groups_by_dept.keys())
        for dept in depts:
            if any(k in dept for k in SKIP_ORG_KEYWORDS):
                continue
            detail = self.dept_detail(dept, analyzer, df_clean)
            fp = self.generate(dept, target_month, analyzer, detail)
            results.append((dept, fp))
        return results

class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("财务费用分析")
        self.setMinimumSize(1067, 683)
        QTimer.singleShot(0, self._shrink_window)

        self.index = IndexManager()
        self.analyzer = Analyzer(self.index)
        self.cleaner = DataCleaner()
        self.budget_dir = None
        self.output_dir = None
        self.generator = ReportGenerator(budget_dir=self.budget_dir,
                                         output_dir=self.output_dir)

        self.df_clean = None
        self.df_active = None
        self.months = []
        self.current_file = None
        self.missing_budget = []

        self._build_ui()
        self._load_last_file()
        self._load_budget_dir()
        self._load_output_dir()
        self.refresh_trees()
        self._write_startup_log()

        self.statusBar().showMessage("就绪")
        self._write_startup_log()

    def _write_startup_log(self):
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
            log_path = os.path.join(CONFIG_DIR, "启动日志.txt")
            with open(log_path, 'w', encoding='utf-8') as f:
                f.write('\n'.join(lines))
        except Exception as e:
            print(f"[自检] 写日志失败: {e}")

    def refresh_trees(self):

        subj_sel = self._item_meta(self.tree_subject)
        dept_sel = self._item_meta(self.tree_dept)
        subj_exp = self._expanded_state(self.tree_subject)
        dept_exp = self._expanded_state(self.tree_dept)

        self.lbl_subj_empty.setVisible(
            self.index.subj_df is None or self.index.subj_df.empty)
        self.lbl_dept_empty.setVisible(
            self.index.dept_df is None or self.index.dept_df.empty)

        def mk_item(text, meta=None):
            item = QTreeWidgetItem([text])
            item.setFlags(item.flags() | Qt.ItemIsEditable)
            if meta is not None:
                item.setData(0, Qt.UserRole, meta)
            return item

        self.tree_subject.clear()
        subj_df = self.index.subj_df
        l1_nodes = {}
        if subj_df is not None and not subj_df.empty:
            for _, r in subj_df.iterrows():
                l1 = str(r.get('一级科目', '')).strip()
                l2 = str(r.get('二级科目', '')).strip()
                l3 = str(r.get('三级科目', '')).strip()
                code = self.index._subj_code(r)
                if not (l1 and l2 and l3):
                    continue
                groups = l1_nodes.setdefault(l1, [])
                g = next((x for x in groups if x[0] == l2), None)
                if g is None:
                    g = [l2, '', []]
                    groups.append(g)
                if l3 == l2:
                    if code:
                        g[1] = code
                else:
                    g[2].append((code, l3))

        for l1 in l1_nodes.keys():
            item_l1 = mk_item(l1, {'level': 'l1', 'name': l1})
            self.tree_subject.addTopLevelItem(item_l1)
            for l2, l2code, children in l1_nodes[l1]:
                text2 = f"{l2code} {l2}".strip() if l2code else l2
                item_l2 = mk_item(text2, {'level': 'l2', 'name': l2, 'code': l2code})
                item_l1.addChild(item_l2)
                for l3code, l3 in children:
                    text3 = f"{l3code} {l3}".strip() if l3code else l3
                    item_l3 = mk_item(text3, {'level': 'l3', 'name': l3, 'code': l3code})
                    item_l2.addChild(item_l3)

        self.tree_dept.blockSignals(True)
        try:
            self.tree_dept.clear()
            dept_nodes = {}
            for (big, code, team) in self.index.dept_df[['部门', '编号', '小组']].itertuples(index=False):
                big = str(big).strip()
                code = str(code).strip()
                team = str(team).strip()
                if not big:
                    continue
                node = dept_nodes.setdefault(big, {'code': '', 'teams': []})
                if team == big:
                    if code:
                        node['code'] = code
                elif team:
                    node['teams'].append((code, team))

            remembered = self._load_depts_selection()
            for big, node in sorted(dept_nodes.items(),
                    key=lambda kv: (0 if kv[1]['code'] else 1, self._natural_key(kv[1]['code']))):
                text = f"{node['code']} {big}".strip()
                item_big = mk_item(text, {'level': 'big', 'name': big, 'code': node['code']})
                item_big.setFlags(item_big.flags() | Qt.ItemIsUserCheckable)
                item_big.setCheckState(0,
                    Qt.Checked if (remembered is None or big in remembered) else Qt.Unchecked)
                self.tree_dept.addTopLevelItem(item_big)
                for code, team in sorted(node['teams'], key=lambda x: self._natural_key(x[0])):
                    text = f"{code} {team}" if code and code != team else (team or code)
                    item_tm = mk_item(text, {'level': 'team', 'name': team, 'code': code})
                    item_big.addChild(item_tm)
        finally:
            self.tree_dept.blockSignals(False)

        self._restore_expanded(self.tree_subject, subj_exp)
        self._restore_expanded(self.tree_dept, dept_exp)

        self._restore_selection(self.tree_subject, subj_sel)
        self._restore_selection(self.tree_dept, dept_sel)

    @staticmethod
    def _item_meta(tree):
        it = tree.currentItem()
        if it is None:
            return None
        return it.data(0, Qt.UserRole)

    @staticmethod
    def _expanded_state(tree):
        states = {}
        for i in range(tree.topLevelItemCount()):
            it = tree.topLevelItem(i)
            m = it.data(0, Qt.UserRole)
            key = (m.get('level'), m.get('name'), m.get('code')) if m else it.text(0)
            states[key] = it.isExpanded()
        return states

    def _restore_expanded(self, tree, states):
        if not states:
            return
        for i in range(tree.topLevelItemCount()):
            it = tree.topLevelItem(i)
            m = it.data(0, Qt.UserRole)
            key = (m.get('level'), m.get('name'), m.get('code')) if m else it.text(0)
            if states.get(key):
                it.setExpanded(True)

    @staticmethod
    def _find_tree_item(tree, name, code):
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
        if not meta:
            return
        r = self._find_tree_item(tree, meta.get('name'), meta.get('code'))
        if r:
            tree.setCurrentItem(r)
            tree.scrollToItem(r)
            QTimer.singleShot(0, tree.setFocus)

    @staticmethod
    def _natural_key(s):
        return [int(t) if t.isdigit() else t.lower()
                for t in re.split(r'(\d+)', str(s))]

    def _subject_item_changed(self, item, col):
        return

    def _commit_changes(self, msg):
        self.index.save_indexes()
        self.refresh_trees()
        self.statusBar().showMessage(msg)

    def _subject_edit(self, item, col):
        meta = item.data(0, Qt.UserRole)
        if not meta:
            return
        level = meta.get('level')
        old_name = meta.get('name', '')
        old_code = meta.get('code', '')
        title = {'l1': '编辑一级科目', 'l2': '编辑二级科目', 'l3': '编辑三级科目'}.get(level)
        if not title:
            return
        df = self.index.subj_df
        if df is None or df.empty:
            return
        try:
            if level == 'l3':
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
                occ = self._code_taken(vals['code'], exclude_mask=mask)
                if occ:
                    QMessageBox.warning(self, "编号重复",
                        f"编号 {vals['code']} 已被科目使用：\n{occ}\n请更换编号后再保存")
                    return
                df.loc[mask, '科目编号'] = vals['code']
                df.loc[mask, '三级科目'] = vals['name'] or old_name
                df.loc[mask, '费用名称'] = vals['fees']
                df.loc[mask, '科目说明'] = vals['note']
                df.loc[mask, '管控部门'] = vals['ctrl']
                df.loc[mask, '备注'] = vals['remark']
            else:
                code, name = self._input_code_name(title, old_code, old_name)
                if name is None or not name.strip():
                    return
                name = name.strip()
                if level == 'l1':
                    selfrow = (sc(df['二级科目']) == old_name) & \
                              (sc(df['三级科目']) == old_name)
                    occ = self._code_taken(code, exclude_mask=selfrow)
                    if occ:
                        QMessageBox.warning(self, "编号重复",
                            f"编号 {code} 已被科目使用：\n{occ}\n请更换编号后再保存")
                        return
                    df.loc[sc(df['一级科目']) == old_name, '一级科目'] = name
                    if code:
                        df.loc[selfrow, '科目编号'] = code
                elif level == 'l2':
                    selfrow = sc(df['三级科目']) == old_name
                    occ = self._code_taken(code, exclude_mask=selfrow)
                    if occ:
                        QMessageBox.warning(self, "编号重复",
                            f"编号 {code} 已被科目使用：\n{occ}\n请更换编号后再保存")
                        return
                    df.loc[sc(df['二级科目']) == old_name, '二级科目'] = name
                    df.loc[selfrow, '三级科目'] = name
                    if code:
                        df.loc[selfrow, '科目编号'] = code
            self._commit_changes(f"已修改: {old_name}")
        except Exception as e:
            QMessageBox.critical(self, "保存失败", str(e))

    def _dept_item_changed(self, item, col):
        meta = item.data(0, Qt.UserRole)
        if not meta:
            return
        if meta.get('level') != 'big':
            return
        self._save_depts_selection(self._selected_depts())
        if self.df_clean is not None:
            self.statusBar().showMessage(
                "部门勾选已保存，点【预览】按新勾选重新清洗")

    def _dept_edit(self, item, col):
        meta = item.data(0, Qt.UserRole)
        if not meta:
            return
        level = meta.get('level')
        old_name = meta.get('name', '')
        old_code = meta.get('code', '')
        title = '编辑部门' if level == 'big' else ('编辑小组' if level == 'team' else '')
        if not title:
            return
        code, name = self._input_code_name(title, old_code, old_name)
        if name is None:
            return
        name = name.strip()
        if not name and code:
            name = code
        if not name:
            return

        df = self.index.dept_df
        if df is None:
            return
        try:
            if level == 'big':
                big_mask = sc(df['部门']) == old_name
                selfrow = big_mask & (sc(df['小组']) == old_name)
                if name != old_name:
                    df.loc[big_mask, '部门'] = name
                    df.loc[selfrow, '小组'] = name
                if code:
                    if selfrow.any():
                        df.loc[selfrow, '编号'] = code
                    else:
                        df.loc[len(df)] = {'部门': name, '编号': code, '小组': name}
            elif level == 'team':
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

    def _input_code_name(self, title, default_code='', default_name='', code_editable=True):
        from PySide6.QtWidgets import QDialog, QFormLayout, QLineEdit, QDialogButtonBox
        dlg = QDialog(self)
        dlg.setWindowTitle(title)
        dlg.setMinimumWidth(320)
        layout = QFormLayout(dlg)
        code_edit = QLineEdit(default_code)
        if not code_editable:
            code_edit.setEnabled(False)
        name_edit = QLineEdit(default_name)
        layout.addRow("编号:", code_edit)
        layout.addRow("名称:", name_edit)
        btns = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        btns.accepted.connect(dlg.accept)
        btns.rejected.connect(dlg.reject)
        layout.addRow(btns)
        if dlg.exec() == QDialog.Accepted:
            return code_edit.text().strip(), name_edit.text().strip()
        return None, None

    def _input_subject_full(self, title, defaults):
        from PySide6.QtWidgets import QDialog, QFormLayout, QLineEdit, QDialogButtonBox
        dlg = QDialog(self)
        dlg.setWindowTitle(title)
        dlg.setMinimumWidth(440)
        layout = QFormLayout(dlg)
        edits = {}
        for key, label in [('code', '编号:'), ('name', '名称:'),
                           ('fees', '费用名称:'), ('note', '科目说明:'),
                           ('ctrl', '管控部门:'), ('remark', '备注:')]:
            e = QLineEdit(defaults.get(key, ''))
            edits[key] = e
            layout.addRow(label, e)
        btns = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        btns.accepted.connect(dlg.accept)
        btns.rejected.connect(dlg.reject)
        layout.addRow(btns)
        if dlg.exec() == QDialog.Accepted:
            return {k: e.text().strip() for k, e in edits.items()}
        return None

    def _code_taken(self, code, exclude_mask=None):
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

    def _subject_add(self, mode):
        df = self.index.subj_df
        if df is None:
            return
        if mode == 'l1':
            code, name = self._input_code_name("新增一级科目", code_editable=False)
            if name is None or not name:
                return
            df.loc[len(df)] = {'一级科目': name, '二级科目': name, '三级科目': name,
                               '科目编号': '',
                               '中英文对照': '', '英文名': '', '科目说明': '',
                               '管控部门': '', '备注': ''}
            self._commit_changes(f"已新增一级科目: {name}")
            return

        item = self.tree_subject.currentItem()
        if item is None:
            QMessageBox.warning(self, "提示", "请先选中一个科目节点，再点'新增子级'")
            return
        meta = item.data(0, Qt.UserRole)
        if not meta:
            return
        level = meta.get('level')

        if level == 'l1':
            default_code = ''
            default_name = ''
        elif level in ('l2', 'l3'):
            default_code = meta.get('code', '')
            default_name = ''
        else:
            return
        code, name = self._input_code_name("新增子级", default_code, default_name)
        if name is None or not name:
            return
        occ = self._code_taken(code)
        if occ:
            QMessageBox.warning(self, "编号重复",
                f"编号 {code} 已被科目使用：\n{occ}\n请更换编号后再新增")
            return

        if level == 'l1':
            l1 = meta['name']
            df.loc[len(df)] = {'一级科目': l1, '二级科目': name, '三级科目': name,
                               '科目编号': code,
                               '中英文对照': '', '英文名': '', '科目说明': '',
                               '管控部门': '', '备注': ''}
        elif level == 'l2':
            l1 = self._node_l1(item)
            l2code = meta.get('code', '')
            l2 = meta['name']
            df.loc[len(df)] = {'一级科目': l1, '二级科目': l2, '三级科目': name,
                               '科目编号': code,
                               '中英文对照': '', '英文名': '', '科目说明': '',
                               '管控部门': '', '备注': ''}
        elif level == 'l3':
            QMessageBox.information(self, "提示",
                "三级科目下不能再新增子级\n\n"
                "要添加新的三级科目，请选中它所属的二级科目，再点'新增子级'")
            return
        else:
            return
        self._commit_changes(f"已新增: {code} {name}")

    def _node_l1(self, item):
        while item.parent() is not None:
            item = item.parent()
        meta = item.data(0, Qt.UserRole)
        return meta.get('name', '') if meta else ''

    def _node_l2(self, item):
        p = item.parent()
        if p is None:
            return ''
        if p.parent() is None:
            meta = p.data(0, Qt.UserRole)
            return meta.get('name', '') if meta else ''
        meta = p.data(0, Qt.UserRole)
        return meta.get('name', '') if meta else ''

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
                code = meta.get('code', '')
                mask = sc(df['三级科目']) == name
                if code:
                    mask &= sc(df['科目编号']) == code
                df.drop(df[mask].index, inplace=True)
            df.reset_index(drop=True, inplace=True)
            self._commit_changes(f"已删除: {name}")
        except Exception as e:
            QMessageBox.critical(self, "删除失败", str(e))

    def _subject_menu(self, pos):
        from PySide6.QtWidgets import QMenu
        item = self.tree_subject.itemAt(pos)
        if item is None:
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
        from PySide6.QtWidgets import QDialog, QFormLayout, QDialogButtonBox
        dlg = QDialog(self)
        dlg.setWindowTitle(title)
        dlg.setMinimumWidth(280)
        layout = QFormLayout(dlg)
        combo = PopupComboBox()
        combo.addItems(items)
        if default in items:
            combo.setCurrentText(default)
        layout.addRow("目标一级科目:", combo)
        btns = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        btns.accepted.connect(dlg.accept)
        btns.rejected.connect(dlg.reject)
        layout.addRow(btns)
        if dlg.exec() == QDialog.Accepted:
            return combo.currentText()
        return None

    def _subject_move_level(self, direction):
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
        df = self.index.subj_df
        if df is None or df.empty:
            return

        l1 = self._node_l1(item)
        l2 = self._node_l2(item) if level == 'l3' else ''

        def col(c):
            return sc(df[c])

        all_l1 = sorted({x for x in col('一级科目') if x})

        try:
            if direction == 'up':
                if level == 'l1':
                    QMessageBox.information(self, "提示", "一级科目已经是最顶级，不能升级")
                    return
                if level == 'l2':
                    mask = (col('一级科目') == l1) & (col('二级科目') == name)
                    m_self = mask & (col('三级科目') == name)
                    m_kids = mask & (col('三级科目') != name)
                    df.loc[m_self, '一级科目'] = name
                    df.loc[m_kids, '一级科目'] = name
                    df.loc[m_kids, '二级科目'] = df.loc[m_kids, '三级科目'].values
                elif level == 'l3':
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
                    df.loc[m_self, '一级科目'] = target
                    df.loc[m_kids, '一级科目'] = target
                    df.loc[m_kids, '二级科目'] = name
                elif level == 'l2':
                    seen = {}
                    for _, r in df.iterrows():
                        a = str(r.get('一级科目', '')).strip()
                        b2 = str(r.get('二级科目', '')).strip()
                        if a == l1 and b2 and b2 != name:
                            c3 = str(r.get('三级科目', '')).strip()
                            code2 = self.index._subj_code(r) if c3 == b2 else ''
                            if b2 not in seen:
                                seen[b2] = code2
                            elif code2 and not seen[b2]:
                                seen[b2] = code2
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
                    tl2 = target
                    for b2, bcode in seen.items():
                        disp = f"{bcode} {b2}".strip() if bcode else b2
                        if disp == target:
                            tl2 = b2
                            break
                    mask = (col('一级科目') == l1) & (col('二级科目') == name)
                    df.loc[mask, '二级科目'] = tl2
            self._commit_changes(f"科目已{'升级' if direction == 'up' else '降级'}: {name}")
        except Exception as e:
            QMessageBox.critical(self, "保存失败", str(e))

    def _dept_add(self, mode):
        df = self.index.dept_df
        if df is None:
            return
        if mode == 'big':
            code, name = self._input_code_name("新增部门")
            if name is None or not name:
                return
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
            code, team = self._input_code_name("新增小组")
            if team is None:
                return
            team = team.strip()
            if not team:
                team = code
            if not team:
                QMessageBox.warning(self, "提示", "编号和小组名不能都为空")
                return
            df.loc[len(df)] = {'部门': meta['name'], '编号': code, '小组': team}
        elif level == 'team':
            QMessageBox.information(self, "提示",
                "小组下不能再新增子级\n\n"
                "要添加新的小组，请选中它所属的部门，再点'新增子级'")
            return
        else:
            return
        self._commit_changes("已新增小组")

    def _dept_node_big(self, item):
        while item.parent() is not None:
            item = item.parent()
        meta = item.data(0, Qt.UserRole)
        return meta.get('name', '') if meta else ''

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

    def _build_ui(self):
        central = QWidget()
        self.setCentralWidget(central)
        root = QVBoxLayout(central)
        root.setSpacing(8)
        root.setContentsMargins(10, 10, 10, 10)

        top = QFrame()
        top.setStyleSheet("QFrame{background:#e8f3ef; border-radius:6px;}")
        top_layout = QHBoxLayout(top)
        top_layout.setContentsMargins(12, 10, 12, 10)

        self.lbl_budget = QLabel("预算:未选择")
        self.lbl_budget.setStyleSheet("color:#4a5568;")
        self.lbl_budget.setToolTip("点击选择预算文件夹")
        top_layout.addWidget(self.lbl_budget)
        self.btn_budget = QPushButton("预算")
        self.btn_budget.setMinimumHeight(38)
        self.btn_budget.setStyleSheet(self._btn_style("#7fb8a8"))
        self.btn_budget.clicked.connect(self._pick_budget_dir)
        top_layout.addWidget(self.btn_budget)

        self.lbl_output = QLabel("输出:未指定（默认 output/）")
        self.lbl_output.setStyleSheet("color:#4a5568;")
        self.lbl_output.setToolTip("点击选择输出文件夹（生成结果保存到该文件夹）")
        top_layout.addWidget(self.lbl_output)
        self.btn_output = QPushButton("输出")
        self.btn_output.setMinimumHeight(38)
        self.btn_output.setStyleSheet(self._btn_style("#7fb8a8"))
        self.btn_output.clicked.connect(self._pick_output_dir)
        top_layout.addWidget(self.btn_output)

        self.lbl_file = QLabel("未选择文件")
        self.lbl_file.setStyleSheet("color:#4a5568;")
        top_layout.addWidget(self.lbl_file, 1)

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

        splitter = QSplitter(Qt.Horizontal)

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
        self.tree_subject.setContextMenuPolicy(Qt.CustomContextMenu)
        self.tree_subject.customContextMenuRequested.connect(self._subject_menu)
        self.tree_subject.itemDoubleClicked.connect(self._subject_edit)
        self.tree_subject.itemChanged.connect(self._subject_item_changed)
        subj_layout.addWidget(self.tree_subject)

        self.lbl_subj_empty = QLabel("科目索引为空\n请点击上方 新增一级 手动添加")
        self.lbl_subj_empty.setAlignment(Qt.AlignCenter)
        self.lbl_subj_empty.setStyleSheet("color:#b0b6c0; font-size:13px; padding:6px;")
        self.lbl_subj_empty.setVisible(False)
        subj_layout.addWidget(self.lbl_subj_empty)

        splitter.addWidget(subj_box)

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
        self.tree_dept.itemDoubleClicked.connect(self._dept_edit)
        self.tree_dept.itemChanged.connect(self._dept_item_changed)
        dept_layout.addWidget(self.tree_dept)

        self.lbl_dept_empty = QLabel("部门索引为空\n请点击上方 新增部门 手动添加")
        self.lbl_dept_empty.setAlignment(Qt.AlignCenter)
        self.lbl_dept_empty.setStyleSheet("color:#b0b6c0; font-size:13px; padding:6px;")
        self.lbl_dept_empty.setVisible(False)
        dept_layout.addWidget(self.lbl_dept_empty)
        splitter.addWidget(dept_box)

        left_box = QGroupBox("月度费用汇总预览")
        left_layout = QVBoxLayout(left_box)
        self.tree_month = QTreeWidget()
        self.tree_month.setColumnCount(2)
        self.tree_month.setHeaderHidden(True)
        hdr = self.tree_month.header()
        hdr.setStretchLastSection(False)
        hdr.setSectionResizeMode(0, QHeaderView.Stretch)
        hdr.setSectionResizeMode(1, QHeaderView.Fixed)
        self.tree_month.setColumnWidth(1, 90)
        self.tree_month.setAlternatingRowColors(True)
        self.tree_month.setIndentation(14)
        left_layout.addWidget(self.tree_month)

        self.list_issues = QListWidget()
        self.list_issues.setMaximumHeight(80)
        self.list_issues.itemDoubleClicked.connect(self._on_issue_dblclick)
        left_layout.addWidget(self.list_issues)

        self.lbl_stats = QLabel("等待上传数据...")
        self.lbl_stats.setStyleSheet("color:#4a5568;")
        self.lbl_stats.setWordWrap(True)
        left_layout.addWidget(self.lbl_stats)

        lbl_unit = QLabel("单位：万元")
        lbl_unit.setAlignment(Qt.AlignRight)
        lbl_unit.setStyleSheet("color:#8a94a3; font-size:12px;")
        left_layout.addWidget(lbl_unit)
        splitter.addWidget(left_box)

        subj_w = 160
        dept_w = subj_w
        splitter.setStretchFactor(0, 0)
        splitter.setStretchFactor(1, 0)
        splitter.setStretchFactor(2, 1)
        splitter.setSizes([subj_w, dept_w, 1000])

        root.addWidget(splitter, 1)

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
        self.clean_and_analyze()

    def _depts_file(self):
        return os.path.join(CONFIG_DIR, "计算部门.txt")

    def _load_depts_selection(self):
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
        depts = set()
        for i in range(self.tree_dept.topLevelItemCount()):
            item = self.tree_dept.topLevelItem(i)
            if item.checkState(0) == Qt.Checked:
                m = item.data(0, Qt.UserRole)
                depts.add(m.get('name', '') if m else item.text(0))
        return depts

    def _set_all_depts(self, checked):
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

    def _fill_month_tree(self):
        self.tree_month.clear()
        if self.df_active is None or not self.months:
            return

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

    def _resolve_unmatched_subjects(self):
        um = self.analyzer.unmatched_subjects
        if not um:
            return

        from PySide6.QtWidgets import QDialog, QInputDialog

        sdf = self.index.subj_df
        NEW_L1, NEW_L2, NEW_L3 = "＋新建一级科目", "＋新建二级科目", "＋新建三级科目"

        def l1_list():
            out = []
            for v in sc(sdf['一级科目']):
                if v and v not in out:
                    out.append(v)
            return out

        def l2_list(l1):
            out = []
            sub = sdf[sc(sdf['一级科目']) == l1]
            for v in sc(sub['二级科目']):
                if v and v not in out:
                    out.append(v)
            return out

        def l3_list(l1, l2):
            out = []
            sub = sdf[(sc(sdf['一级科目']) == l1) &
                      (sc(sdf['二级科目']) == l2)]
            for v in sc(sub['三级科目']):
                if v and v not in out:
                    out.append(v)
            return out

        dlg = QDialog(self)
        dlg.setWindowTitle("未匹配费用 - 选择归属科目")
        dlg.setMinimumSize(680, 500)
        layout = QVBoxLayout(dlg)

        tip = QLabel(
            "以下费用匹配不到科目（未匹配的行已照常计入上方预览统计）。\n"
            "选中左侧费用名，按 一级 → 二级 → 三级 选择归属科目：\n"
            "二级只显示当前一级下的，三级只显示当前二级下的；\n"
            "每个下拉框末尾都有【新建科目】，输入名称后自动归属并写回索引。")
        tip.setWordWrap(True)
        layout.addWidget(tip)

        h = QHBoxLayout()
        lst = QListWidget()
        for name, info in um.items():
            depts = '、'.join(sorted(info['depts'])) if info['depts'] else ''
            it = QListWidgetItem(
                f"{name}    {info['count']}笔 / {info['amount']:.2f}元    （{depts}）")
            it.setData(Qt.UserRole, name)
            lst.addItem(it)
        h.addWidget(lst, 1)

        right = QVBoxLayout()
        right.addWidget(QLabel("一级科目:"))
        combo_l1 = PopupComboBox()
        combo_l1.setEditable(True)
        combo_l1.setInsertPolicy(PopupComboBox.NoInsert)
        right.addWidget(combo_l1)

        right.addWidget(QLabel("二级科目:"))
        combo_l2 = PopupComboBox()
        combo_l2.setEditable(True)
        combo_l2.setInsertPolicy(PopupComboBox.NoInsert)
        right.addWidget(combo_l2)

        right.addWidget(QLabel("三级科目:"))
        combo_l3 = PopupComboBox()
        combo_l3.setEditable(True)
        combo_l3.setInsertPolicy(PopupComboBox.NoInsert)
        right.addWidget(combo_l3)
        right.addStretch(1)
        h.addLayout(right, 1)
        layout.addLayout(h)

        btns = QHBoxLayout()
        btns.addStretch(1)
        btn_ok = QPushButton("归属")
        btn_done = QPushButton("完成")
        btns.addWidget(btn_ok)
        btns.addWidget(btn_done)
        layout.addLayout(btns)

        def rebuild(combo, items, current=None):
            combo.blockSignals(True)
            combo.clear()
            combo.addItems(items)
            if current and current in items:
                combo.setCurrentText(current)
            combo.blockSignals(False)

        def reveal_subject(name, code):
            it = self._find_tree_item(self.tree_subject, name, code)
            if it:
                p = it.parent()
                while p:
                    p.setExpanded(True)
                    p = p.parent()
                self.tree_subject.setCurrentItem(it)
                self.tree_subject.scrollToItem(it)
                QTimer.singleShot(0, self.tree_subject.setFocus)

        def cur_fee():
            row = lst.currentRow()
            if row < 0:
                return None
            return lst.item(row).data(Qt.UserRole)

        def solve(fee, l1, l2, l3):
            self.index.remember_expense(fee, l1, l2, l3)
            um.pop(fee, None)
            for i in range(lst.count()):
                if lst.item(i).data(Qt.UserRole) == fee:
                    lst.takeItem(i)
                    break
            self.statusBar().showMessage(f"已记住: {fee} → {l3}")
            if lst.count() == 0:
                QMessageBox.information(dlg, "完成", "所有未匹配费用都已归属！")
                dlg.accept()

        def create_subject(level, fee):
            if fee is None:
                QMessageBox.information(dlg, "提示", "请先选中左侧的费用名称")
                return
            code = ''
            if level == 1:
                name, ok = QInputDialog.getText(dlg, "新建一级科目", "请输入新科目名称:")
                name = name.strip() if ok else ''
                if not name:
                    return
                l1, l2 = '', ''
            elif level == 2:
                l1 = combo_l1.currentText().strip()
                if not l1 or l1 == NEW_L1:
                    QMessageBox.warning(dlg, "提示", "请先选择归属的一级科目")
                    return
                code, name = self._input_code_name("新建二级科目", default_name='')
                if name is None or not name:
                    return
                occ = self._code_taken(code)
                if occ:
                    QMessageBox.warning(dlg, "编号重复",
                        f"编号 {code} 已被科目使用：\n{occ}\n请更换编号后再新建")
                    return
                l2 = ''
            else:
                l1 = combo_l1.currentText().strip()
                l2 = combo_l2.currentText().strip()
                if (not l1 or l1 == NEW_L1 or not l2 or l2 == NEW_L2):
                    QMessageBox.warning(dlg, "提示", "请先选择归属的一级/二级科目")
                    return
                code, name = self._input_code_name("新建三级科目", default_name='')
                if name is None or not name:
                    return
                occ = self._code_taken(code)
                if occ:
                    QMessageBox.warning(dlg, "编号重复",
                        f"编号 {code} 已被科目使用：\n{occ}\n请更换编号后再新建")
                    return
            new_l1 = name if level == 1 else (l1 or name)
            new_l2 = name if level <= 2 else l2
            new_l3 = name
            sdf.loc[len(sdf)] = {'一级科目': new_l1, '二级科目': new_l2,
                                 '三级科目': new_l3, '科目编号': code,
                                 '费用名称': fee,
                                 '中英文对照': '', '英文名': '', '科目说明': '',
                                 '管控部门': '', '备注': ''}
            self.index.save_indexes()
            try:
                self.refresh_trees()
            except Exception as e:
                QMessageBox.critical(self, "刷新失败",
                    f"主窗口科目树刷新出错：{e}")
                return
            reveal_subject(new_l3, code)
            solve(fee, new_l1, new_l2, new_l3)
            rebuild(combo_l1, l1_list() + [NEW_L1], current=new_l1)
            if level <= 2:
                rebuild(combo_l2, l2_list(new_l1) + [NEW_L2],
                        current=new_l2 if level == 2 else '')
            if level == 1:
                rebuild(combo_l3, [])
            else:
                rebuild(combo_l3, l3_list(new_l1, new_l2) + [NEW_L3],
                        current=new_l3)

        def on_l1(text):
            text = text.strip()
            if text == NEW_L1:
                create_subject(1, cur_fee())
                return
            if not text:
                rebuild(combo_l2, [])
                rebuild(combo_l3, [])
                return
            rebuild(combo_l2, l2_list(text) + [NEW_L2])
            rebuild(combo_l3, [])

        def on_l2(text):
            text = text.strip()
            if text == NEW_L2:
                create_subject(2, cur_fee())
                return
            l1 = combo_l1.currentText().strip()
            if not text or not l1 or l1 == NEW_L1:
                rebuild(combo_l3, [])
                return
            rebuild(combo_l3, l3_list(l1, text) + [NEW_L3])

        def on_l3(text):
            text = text.strip()
            if text == NEW_L3:
                create_subject(3, cur_fee())

        combo_l1.currentTextChanged.connect(on_l1)
        combo_l2.currentTextChanged.connect(on_l2)
        combo_l3.currentTextChanged.connect(on_l3)

        rebuild(combo_l1, l1_list() + [NEW_L1])

        def assign():
            fee = cur_fee()
            if fee is None:
                QMessageBox.information(dlg, "提示", "请先选中左侧的费用名称")
                return
            l1 = combo_l1.currentText().strip()
            l2 = combo_l2.currentText().strip()
            l3 = combo_l3.currentText().strip()
            if (not (l1 and l2 and l3)
                    or l1 == NEW_L1 or l2 == NEW_L2 or l3 == NEW_L3):
                QMessageBox.warning(dlg, "提示",
                    "请依次选择 一级科目 → 二级科目 → 三级科目")
                return
            solve(fee, l1, l2, l3)

        btn_ok.clicked.connect(assign)
        btn_done.clicked.connect(dlg.accept)
        dlg.exec()

        if self.df_active is not None:
            self.analyzer.check_only(self.df_active,
                                     allowed_depts=self._selected_depts())
        self._fill_month_tree()
        self._refresh_issues()

    def _on_issue_dblclick(self, item):
        if item.text().startswith('未找到预算文件'):
            QMessageBox.information(
                self, "预算文件缺失", "请将预算文件放入预算文件夹，命名规则：编号-部门名称.xlsx")
            return
        self._resolve_unmatched_subjects()

    def _refresh_issues(self):
        um = self.analyzer.unmatched_subjects
        self.list_issues.clear()
        for d in self.missing_budget:
            it = QListWidgetItem(f"未找到预算文件：{d}（请放入 编号-部门名称.xlsx）")
            it.setForeground(QColor('#c0392b'))
            self.list_issues.addItem(it)
        if um:
            for name in sorted(um, key=lambda n: -um[n]['amount']):
                info = um[name]
                self.list_issues.addItem(QListWidgetItem(
                    f"{name}    {info['count']}笔 / {info['amount'] / 10000:.2f}万元"
                    f"    （{'、'.join(sorted(info['depts']))}）"))
            self.statusBar().showMessage(
                f"{len(um)} 个费用名称匹配不到科目，请双击下方问题条目处理")
        elif not self.missing_budget:
            it = QListWidgetItem("（全部费用已匹配科目）")
            it.setForeground(QColor('#8a94a3'))
            self.list_issues.addItem(it)
        self.btn_gen.setEnabled(not um)

    def clean_and_analyze(self):
        if not self.current_file:
            return
        try:
            self.progress.setVisible(True)
            self.progress.setValue(10)
            self.statusBar().showMessage("清洗中...")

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
                    f"清洗完成：{len(self.analyzer.unmatched_subjects)} 个费用名称"
                    f"匹配不到科目，请双击下方问题条目处理")
            else:
                self.statusBar().showMessage("清洗完成，全部费用已匹配科目")
        except Exception as e:
            self.progress.setVisible(False)
            QMessageBox.critical(self, "错误", str(e))

    def _clean_and_refresh(self, selected):
        orgs = self.index.orgs_of_depts(selected)

        df, months, stats = self.cleaner.load_and_clean(
            self.current_file, known_orgs=orgs)
        self.df_clean = df
        self.df_active = df
        self.months = months
        self.progress.setValue(40)

        self.lbl_stats.setText(
            f"原始 {stats['raw_rows']} 行\n"
            f"去除: SAP项号 {stats['removed_sap']} 行"
            f" / 不在选中部门 {stats['removed_unknown_org']} 行"
            f" → 保留 {stats['kept']} 行"
        )

        self.combo_month.clear()
        for ym, label in months:
            self.combo_month.addItem(label, ym)
        if months:
            self.combo_month.setCurrentIndex(len(months) - 1)
        self.combo_month.setEnabled(True)

        self.analyzer.check_only(df, allowed_depts=selected)
        self.missing_budget = []
        for d in sorted(selected):
            dc = self.generator._dept_code(self.analyzer, d)
            if not self.generator._find_budget_file(d, dc):
                self.missing_budget.append(d)
        self._fill_month_tree()
        self._refresh_issues()

    def generate(self):
        try:
            if self.df_active is None:
                QMessageBox.warning(self, "提示", "请先清洗数据")
                return

            target_month = self.combo_month.currentData()
            if not target_month:
                QMessageBox.warning(self, "提示", "请选择生成月份")
                return

            self.progress.setVisible(True)
            self.progress.setValue(10)
            self.btn_gen.setEnabled(False)
            self.statusBar().showMessage(f"生成中（{target_month}）...")

            selected = self._selected_depts()
            self.analyzer.classify_all(self.df_active, allowed_depts=selected)
            if self.analyzer.has_unmatched:
                self._refresh_issues()
                QMessageBox.warning(
                    self, "仍有未匹配",
                    f"{len(self.analyzer.unmatched_subjects)} 个费用名称、"
                    f"{len(self.analyzer.unmatched_depts)} 个部门未匹配，"
                    f"未匹配的明细不参与计算。\n\n"
                    f"请先在预览下方的问题窗口双击处理后再生成。")
                return

            self.analyzer.build_ledger(self.df_active)
            self.progress.setValue(50)

            results = self.generator.generate_all(
                self.analyzer, self.df_active, self.months, target_month)
            self.progress.setValue(100)
            self.progress.setVisible(False)

            out_folder = os.path.dirname(results[0][1]) if results else OUTPUT_DIR
            msg = f"已生成 {len(results)} 个部门文件:\n{out_folder}\n\n"
            for dept, fp in results[:20]:
                msg += f"  {os.path.basename(fp)}\n"
            if len(results) > 20:
                msg += f"  ... 共 {len(results)} 个\n"
            QMessageBox.information(self, "生成完成", msg)
            self.statusBar().showMessage(f"生成完成: {len(results)} 个文件")
        except Exception as e:
            self.progress.setVisible(False)
            QMessageBox.critical(self, "错误", str(e))
        finally:
            self.btn_gen.setEnabled(not self.analyzer.unmatched_subjects)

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
    """)

    app.setFont(QFont("微软雅黑", 10))

    w = MainWindow()
    w.show()
    sys.exit(app.exec())
