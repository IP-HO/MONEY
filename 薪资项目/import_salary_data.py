#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
一键薪资数据导入工具
从DP系统原始文件自动读取数据 → 汇总计算 → 写入Excel薪酬模型 '月度数据录入' 工作表。

用法：
    python import_salary_data.py "C:/Users/39732/Desktop/本月薪资数据"

如果未提供文件夹路径，脚本会提示输入。
"""

import sys
import os
import shutil
import glob as glob_mod
from datetime import datetime

import pandas as pd
import openpyxl
from openpyxl.utils import get_column_letter


# ======================================================================
# 配置
# ======================================================================

# 输出Excel路径（与脚本放在同一目录）
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
OUTPUT_EXCEL = os.path.join(SCRIPT_DIR, '顺丰理赔项目Excel薪酬模型（最终版）_新.xlsx')

# KPI考核文件：自动从脚本所在目录或数据文件夹匹配（文件名含"顺丰作业考核指标"）
def find_kpi_file(data_folder=None):
    """搜索KPI文件：先在脚本目录找，再在数据文件夹找"""
    dirs = [SCRIPT_DIR]
    if data_folder:
        dirs.append(data_folder)
    for d in dirs:
        if os.path.isdir(d):
            for f in os.listdir(d):
                fp = os.path.join(d, f)
                if '顺丰作业考核指标' in f and f.endswith('.xlsx') and not f.startswith('~$'):
                    return fp
    return None

# 结案清单：从输入数据文件夹中自动匹配（文件名含"结案清单"）
# 无需硬编码路径

# 员工映射：责任人代码/姓名 → 姓名
CODE_MAP = {
    '5': '孙霞', '6': '黄健俊', '7': '陈佳鹏',
    '10': '洪琬莜', '11': '辛晋熙', '12': '李科锐',
    '15': '冯紫华', '16': '陈艳兰', '17': '傅爱娟', '19': '王权义',
    '23': '邹倩文',
    '孙霞': '孙霞', '傅爱娟': '傅爱娟', '黄健俊': '黄健俊', '陈佳鹏': '陈佳鹏',
    '邹倩文': '邹倩文',
    '黄俊键': '黄健俊',  # KPI文件中的错别字
}

# 快赔组员工（5号孙霞-组长, 10号洪琬莜, 12号李科锐, 15号冯紫华）
KUAI_PEI_NAMES = {'李科锐', '冯紫华', '洪琬莜', '孙霞'}

# 大案组员工（11号辛晋熙-组长, 16号陈艳兰, 19号王权义）
ZHONG_AN_NAMES = {'王权义', '陈艳兰', '辛晋熙'}

# Excel员工行号映射（姓名 → 行号，模板行1-3为表头，数据从行4开始）
EMPLOYEE_ROWS = {
    '李科锐': 4, '冯紫华': 5, '洪琬莜': 6, '孙霞': 7,  # 快赔组（5号-组长）
    '王权义': 8, '陈艳兰': 9, '辛晋熙': 10,               # 大案组（11号-组长）
    '傅爱娟': 11,  # 理算人（17号）
    '黄健俊': 12,  # 调度人（6号）
    '陈佳鹏': 13,  # 运营组长（7号）
    # 邹倩文不参与KPI考核，固定薪资，不写入月度数据录入
}

# 列定义: (列字母, 列号)
COL = {
    'C': 3, 'D': 4, 'E': 5, 'F': 6, 'G': 7, 'H': 8,
    'I': 9, 'J': 10, 'K': 11, 'L': 12, 'M': 13, 'N': 14, 'O': 15,
}


# ======================================================================
# 工具函数
# ======================================================================

def print_step(msg):
    """打印带时间戳的步骤信息"""
    print(f'[{datetime.now().strftime("%H:%M:%S")}] {msg}')


def find_col(df, *keywords):
    """模糊匹配列名：在DataFrame中查找包含任一关键词的列名，返回第一个匹配的列名。"""
    for kw in keywords:
        for col_name in df.columns:
            if kw in str(col_name):
                return col_name
    return None


def find_input_files(folder):
    """在指定文件夹中按关键词查找输入文件，返回文件路径字典。"""
    if not os.path.isdir(folder):
        print_step(f'❌ 文件夹不存在: {folder}')
        return None

    all_files = []
    for f in os.listdir(folder):
        # 跳过Excel临时锁文件（~$开头）
        if f.startswith('~$'):
            continue
        fpath = os.path.join(folder, f)
        if os.path.isfile(fpath) and f.lower().endswith('.xlsx'):
            all_files.append(fpath)

    result = {
        '结案清单': None,
        '已决清单': None,
        '立案清单': None,
        '报案': None,
        '减损案件': None,
    }

    for fpath in all_files:
        basename = os.path.basename(fpath)
        if '已决清单' in basename:
            result['已决清单'] = fpath
        elif '核赔通过清单' in basename or '结案清单' in basename:
            result['结案清单'] = fpath
        elif '立案' in basename:
            result['立案清单'] = fpath
        elif '报案' in basename and '立案' not in basename:
            result['报案'] = fpath
        elif '减损' in basename:
            result['减损案件'] = fpath

    # 打印找到的文件
    print_step('找到的输入文件:')
    for key, path in result.items():
        if path:
            print(f'  ✅ {key}: {os.path.basename(path)}')
        else:
            print(f'  ⚠️  {key}: 未找到（可选，不影响核心计算）')

    # 核心文件检查：已决清单为数据源，结案清单为团队长用
    if result['已决清单'] is None:
        print_step('❌ 缺少核心文件：已决清单.xlsx（全员数据源）')
        return None

    return result


def normalize_handler(val):
    """将责任人（代码或姓名）统一为标准姓名。"""
    if pd.isna(val):
        return None
    # 处理 float → 整数字符串（如 16.0 → '16'）
    if isinstance(val, float) and val == int(val):
        val_str = str(int(val))
    else:
        val_str = str(val).strip()
    # 尝试数字代码映射
    if val_str in CODE_MAP:
        return CODE_MAP[val_str]
    # 尝试姓名直接匹配
    if val_str in CODE_MAP.values():
        return val_str
    # 尝试姓名字典键匹配（针对孙霞/傅爱娟等直接以姓名出现的值）
    # 这是兜底：如果值本身就是姓名且在CODE_MAP中作为键
    if val_str in CODE_MAP:
        return CODE_MAP[val_str]
    return val_str


# ======================================================================
# 读取结案清单
# ======================================================================

def read_jiean_qingdan(fpath):
    """
    读取结案清单.xlsx，返回：
      - df_data: '数据' sheet 的完整DataFrame
      - df_jiean: '结案数据' sheet 的完整DataFrame（含时效）
      - df_dispatch: '组长下发时间' sheet（如有）
      - df_schedule: '调度案件' sheet（如有）
    """
    print_step('读取结案清单...')
    print_step(f'  文件路径: {fpath}')
    
    xls = pd.ExcelFile(fpath)

    sheets_available = {}
    for s in xls.sheet_names:
        if '结案数据' in s:
            sheets_available['结案数据'] = s
        elif '数据' in s:
            sheets_available['数据'] = s
        elif '组长下发' in s:
            sheets_available['组长下发'] = s
        elif '调度' in s:
            sheets_available['调度'] = s

    df_data = None
    if '数据' in sheets_available:
        # 使用 openpyxl 确保读到所有列（pandas 有时会截断列）
        wb = openpyxl.load_workbook(fpath, data_only=True)
        ws = wb[sheets_available['数据']]
        headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
        data_rows = []
        for r in range(2, ws.max_row + 1):
            row = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
            if any(v is not None for v in row):
                data_rows.append(row)
        wb.close()
        df_data = pd.DataFrame(data_rows, columns=headers)
        print_step(f'  → "数据" sheet: {len(df_data)} 行, {len(df_data.columns)} 列')
        print_step(f'  → 数据列名前10: {list(df_data.columns)[:10]}')
        if '减损金额' in df_data.columns:
            idx = list(df_data.columns).index('减损金额') + 1
            print_step(f'  → ✅ 减损金额列已找到，位置在第{idx}列')
        else:
            print_step(f'  → ⚠️ 减损金额列未找到')
    else:
        print_step('  ⚠️ 未找到"数据" sheet')

    df_jiean = None
    if '结案数据' in sheets_available:
        df_jiean = pd.read_excel(fpath, sheet_name=sheets_available['结案数据'])
        print_step(f'  → "结案数据" sheet: {len(df_jiean)} 行, 列: {list(df_jiean.columns)}')
    else:
        print_step('  ⚠️ 未找到"结案数据" sheet')

    df_dispatch = None
    if '组长下发' in sheets_available:
        df_dispatch = pd.read_excel(fpath, sheet_name=sheets_available['组长下发'])
        print_step(f'  → "组长下发时间" sheet: {len(df_dispatch)} 行')

    df_schedule = None
    if '调度' in sheets_available:
        df_schedule = pd.read_excel(fpath, sheet_name=sheets_available['调度'])
        print_step(f'  → "调度案件" sheet: {len(df_schedule)} 行')

    return df_data, df_jiean, df_dispatch, df_schedule


def read_kpi_complaints(fpath):
    """
    读取KPI考核分数表，提取投诉、差错、总分数据。
    返回: (投诉内dict, 监管投诉dict, 差错dict, 总分dict, 排名dict) → {员工姓名: 值}
    """
    if not os.path.exists(fpath):
        print_step(f'⚠️ KPI文件不存在: {fpath}')
        print_step('   K/L/M/O/Q列将留空，可后续手工输入')
        return {}, {}, {}, {}, {}

    print_step('读取KPI考核分数表...')
    internal = {}   # 有效投诉 → K列
    supervise = {}  # 监管投诉 → L列
    errors = {}     # 差错点数 → M列
    scores = {}     # 5月总分  → O列

    try:
        wb = openpyxl.load_workbook(fpath, data_only=True)

        if '分数表' not in wb.sheetnames:
            print_step('  ⚠️ KPI文件无"分数表" sheet')
            wb.close()
            return {}, {}, {}, {}, {}

        ws = wb['分数表']

        # --- 顶部区域(行4-13): 每人一行, C列=5月总分（邹倩文不参与KPI） ---
        name_to_score = {}
        for r in range(4, 14):
            name = ws.cell(r, 1).value
            score = ws.cell(r, 3).value  # 5月总分
            if name and score is not None:
                mapped_name = CODE_MAP.get(str(name).strip(), str(name).strip())
                try:
                    name_to_score[mapped_name] = float(score)
                except (ValueError, TypeError):
                    pass
        print_step(f'  → 5月总分: 读取到 {len(name_to_score)} 人')

        # --- 顶部区域(行4-13): D列=5月排名 ---
        name_to_rank = {}
        for r in range(4, 14):
            name = ws.cell(r, 1).value
            rank_val = ws.cell(r, 4).value  # D列=5月排名
            if name and rank_val is not None:
                mapped_name = CODE_MAP.get(str(name).strip(), str(name).strip())
                try:
                    name_to_rank[mapped_name] = int(float(rank_val))
                except (ValueError, TypeError):
                    pass
        print_step(f'  → 5月排名: 读取到 {len(name_to_rank)} 人')

        # 陈佳鹏KPI: 直接从行13读取(不再是团队行)
        # 无需额外处理

        # --- 底部区域(行18-29): N列=有效投诉, O列=监管, P=差错 ---
        # 逐行扫描，跳过子标题行(行25,行28)，只取有姓名的行
        name_to_internal = {}
        name_to_supervise = {}
        name_to_errors = {}

        for r in range(18, 30):
            name = ws.cell(r, 1).value
            if not name or name == '团队':
                continue
            # 跳过子标题行(行25,行28)
            val_n = ws.cell(r, 2).value
            if val_n and isinstance(val_n, str) and '当月' in str(val_n):
                continue

            mapped_name = CODE_MAP.get(str(name).strip(), str(name).strip())
            if mapped_name not in set(EMPLOYEE_ROWS.keys()):
                continue

            # N列(14)=有效投诉, O列(15)=监管, P列(16)=差错
            v_n = ws.cell(r, 14).value
            v_o = ws.cell(r, 15).value
            v_p = ws.cell(r, 16).value

            if v_n is not None:
                try:
                    name_to_internal[mapped_name] = int(float(v_n))
                except (ValueError, TypeError):
                    pass
            if v_o is not None:
                try:
                    name_to_supervise[mapped_name] = int(float(v_o))
                except (ValueError, TypeError):
                    pass
            if v_p is not None:
                try:
                    name_to_errors[mapped_name] = int(float(v_p))
                except (ValueError, TypeError):
                    pass

        print_step(f'  → 有效投诉: {sum(name_to_internal.values())} 件, 涉及 {len(name_to_internal)} 人')
        print_step(f'  → 监管投诉: {sum(name_to_supervise.values())} 件, 涉及 {len(name_to_supervise)} 人')
        print_step(f'  → 差错点数: {sum(name_to_errors.values())} 点, 涉及 {len(name_to_errors)} 人')

        wb.close()

        return name_to_internal, name_to_supervise, name_to_errors, name_to_score, name_to_rank

    except Exception as e:
        print_step(f'❌ 读取KPI文件失败: {e}')
        return {}, {}, {}, {}, {}


# ======================================================================
# 读取其他文件
# ======================================================================

def read_lian_qingdan(fpath):
    """读取立案清单.xlsx，返回 '数据' sheet DataFrame。"""
    print_step('读取立案清单...')
    xls = pd.ExcelFile(fpath)
    target_sheet = None
    for s in xls.sheet_names:
        if '数据' in s:
            target_sheet = s
            break
    if target_sheet is None:
        target_sheet = xls.sheet_names[0]
        print_step(f'  ⚠️ 未找到"数据" sheet，默认使用: {target_sheet}')

    df = pd.read_excel(fpath, sheet_name=target_sheet)
    print_step(f'  → {len(df)} 行, 列: {list(df.columns)}')
    return df


def read_bao_an(fpath):
    """读取报案.xlsx，返回 '数据' sheet DataFrame。"""
    print_step('读取报案清单...')
    xls = pd.ExcelFile(fpath)
    target_sheet = None
    for s in xls.sheet_names:
        if '数据' in s:
            target_sheet = s
            break
    if target_sheet is None:
        target_sheet = xls.sheet_names[0]
        print_step(f'  ⚠️ 未找到"数据" sheet，默认使用: {target_sheet}')

    df = pd.read_excel(fpath, sheet_name=target_sheet)
    print_step(f'  → {len(df)} 行, 列: {list(df.columns)}')
    return df


def read_jiansun(fpath):
    """读取减损案件.xlsx，返回 'Sheet1' DataFrame。"""
    print_step('读取减损案件...')
    xls = pd.ExcelFile(fpath)
    # 尝试常用 sheet 名称
    target_sheet = None
    for s in xls.sheet_names:
        if 'Sheet' in s or 'sheet' in s or '数据' in s:
            target_sheet = s
            break
    if target_sheet is None:
        target_sheet = xls.sheet_names[0]
        print_step(f'  ⚠️ 默认使用 sheet: {target_sheet}')

    df = pd.read_excel(fpath, sheet_name=target_sheet)
    print_step(f'  → {len(df)} 行, 列: {list(df.columns)}')
    return df


# ======================================================================
# 核心计算逻辑
# ======================================================================

def ensure_col(df, col_name):
    """确保DataFrame有指定列，若没有则添加空列。"""
    if col_name not in df.columns:
        df[col_name] = None


def calc_all(df_data, df_jiean, df_jiansun, df_lian, df_dispatch=None):
    """
    根据所有读入的数据计算各员工的月度指标。
    返回 dict: {员工姓名: {col_letter: value, ...}}
    """
    print_step('开始数据汇总计算...')

    # ----------------------------------------------------------------
    # 1. 构建 报案号→(组长下发时间, 报案时间) 查找表（从组长下发时间 sheet）
    # ----------------------------------------------------------------
    dispatch_map = {}  # 报案号 → {'dispatch_time': datetime, 'report_time': datetime}
    if df_dispatch is not None and not df_dispatch.empty:
        col_d_baoan = find_col(df_dispatch, '报案号')
        col_d_time = find_col(df_dispatch, '组长下发时间')
        col_d_report = find_col(df_dispatch, '报案时间')
        if col_d_baoan and col_d_time:
            for _, row in df_dispatch.iterrows():
                baoan = str(row[col_d_baoan]).strip() if pd.notna(row[col_d_baoan]) else None
                dispatch_time = row[col_d_time]
                report_time = row.get(col_d_report) if col_d_report else None
                if baoan:
                    dispatch_map[baoan] = {
                        'dispatch_time': dispatch_time if pd.notna(dispatch_time) else None,
                        'report_time': report_time if report_time is not None and pd.notna(report_time) else None,
                    }
            print_step(f'  → 组长下发时间匹配表: {len(dispatch_map)} 条')
        else:
            print_step(f'  ⚠️ 组长下发时间 sheet 缺少必要列')
    else:
        print_step('  ⚠️ 组长下发时间 sheet 不可用，将回退到是否30天结案')

    # ----------------------------------------------------------------
    # 2. 处理 数据 sheet（结案清单的主要数据）
    # ----------------------------------------------------------------
    if df_data is None or df_data.empty:
        print_step('❌ 结案清单"数据" sheet 为空')
        return {}, 0

    # 识别关键列
    col_handler = find_col(df_data, '责任人', '负责人', '理算人代码')
    col_nature = find_col(df_data, '性质', '伤情')
    col_payment = find_col(df_data, '总赔付金额', '总赔款金额', '赔款', '赔付金额')
    col_reduction = find_col(df_data, '减损金额', '减损', '核减', '减赔')
    col_30day = find_col(df_data, '是否30天结案', '30天结案')
    col_baoanhao = find_col(df_data, '报案号')

    print_step(f'  责任人列: {col_handler}')
    print_step(f'  性质列: {col_nature}')
    print_step(f'  总赔付金额列: {col_payment}')
    print_step(f'  减损金额列: {col_reduction}')
    print_step(f'  是否30天结案列: {col_30day}')
    print_step(f'  报案号列: {col_baoanhao}')

    if col_handler is None:
        print_step('❌ 未找到"责任人/理算人代码"列')
        return {}, 0

    # 整体结案总数（K系数用）：取筛选前的数据sheet所有行数
    total_cases = len(df_data)
    print_step(f'  整体结案总数(K系数用): {total_cases}')

    # 处理责任人字段
    df_data['_handler'] = df_data[col_handler].apply(normalize_handler)
    # 调试：打印责任人列的唯一值（帮助排查映射问题）
    unique_vals = df_data[col_handler].dropna().unique()
    print_step(f'  责任人列唯一值({len(unique_vals)}个): {list(unique_vals)[:20]}')
    mapped_vals = df_data['_handler'].dropna().unique()
    print_step(f'  映射后唯一值({len(mapped_vals)}个): {list(mapped_vals)[:20]}')

    # 只保留我们认识的员工
    all_employee_names = set(EMPLOYEE_ROWS.keys())
    df_data = df_data[df_data['_handler'].isin(all_employee_names)].copy()
    print_step(f'  匹配到 {len(df_data)} 条归属已知员工的记录')

    if df_data.empty:
        print_step('⚠️ 没有匹配到任何已知员工的记录')
        return {}, 0

    # 确保关键列存在
    ensure_col(df_data, col_payment)
    ensure_col(df_data, col_reduction)
    ensure_col(df_data, col_nature)
    ensure_col(df_data, col_30day)

    # 总赔付金额转数值
    df_data[col_payment] = pd.to_numeric(df_data[col_payment], errors='coerce').fillna(0)

    # 减损金额转数值
    df_data[col_reduction] = pd.to_numeric(df_data[col_reduction], errors='coerce').fillna(0)

    # 标记撤案：总赔付金额 = 0
    df_data['_is_cancel'] = df_data[col_payment] == 0

    # 标记涉残：性质包含涉残/非轻伤/九级/伤残
    def is_can_jiang(val):
        if pd.isna(val):
            return False
        val_str = str(val)
        for kw in ['涉残', '非轻伤', '九级', '伤残']:
            if kw in val_str:
                return True
        return False

    df_data['_is_canj'] = df_data[col_nature].apply(is_can_jiang)

    # 非撤案记录
    df_non_cancel = df_data[~df_data['_is_cancel']].copy()
    print_step(f'  非撤案 {len(df_non_cancel)} 条, 撤案 {df_data["_is_cancel"].sum()} 条')

    # ----------------------------------------------------------------
    # C=结案量: 按责任人统计全部案件数量（含撤案）
    # ----------------------------------------------------------------
    case_count = df_data.groupby('_handler').size().to_dict()

    # ----------------------------------------------------------------
    # G=涉残件: 按责任人统计涉残非撤案数量
    # ----------------------------------------------------------------
    canj_count = df_non_cancel[df_non_cancel['_is_canj']].groupby('_handler').size().to_dict()

    # ----------------------------------------------------------------
    # H=撤案件: 按责任人统计撤案数量
    # ----------------------------------------------------------------
    cancel_count = df_data[df_data['_is_cancel']].groupby('_handler').size().to_dict()

    # ----------------------------------------------------------------
    # I=减损金额, J=减损率%: 仅大案组，统计责任人的全部减损金额（不去涉残筛选）
    # ----------------------------------------------------------------
    reduction_sum = {}
    jiansun_rate = {}

    print_step('  从结案清单计算大案组减损金额和减损率（全量，不去涉残筛选）...')
    for handler in ZHONG_AN_NAMES:
        handler_cases = df_data[df_data['_handler'] == handler]
        red_sum = handler_cases[col_reduction].sum() if col_reduction else 0
        pay_sum = handler_cases[col_payment].sum() if col_payment else 0
        denominator = pay_sum + red_sum
        if denominator > 0:
            jiansun_rate[handler] = round(red_sum / denominator * 100, 2)
        else:
            jiansun_rate[handler] = 0.0
        reduction_sum[handler] = round(red_sum, 2)

    # ----------------------------------------------------------------
    # D, E, F = 时效分析（仅快赔案件）
    # 做案人提交时效 = 提核赔时间 - 组长下发时间
    #   降级1: 提核赔时间缺失/异常 → 用提交19号时间替代（旧口径兼容）
    #   降级2: 组长下发时间缺失/异常 → 用报案时间替代
    # ----------------------------------------------------------------
    d_count = {}  # 15天内
    e_count = {}  # 16-30天
    f_count = {}  # 超30天

    # 数据 sheet 的时间列（新口径：主取提核赔时间，次取提交19号时间）
    col_tihepei = find_col(df_data, '提核赔时间')
    col_submit19 = find_col(df_data, '提交19号时间')
    col_report_time = find_col(df_data, '报案时间')

    print_step(f'  时效计算列: 提核赔={col_tihepei}, 提交19号={col_submit19}, 报案时间={col_report_time}')

    def parse_datetime(val):
        """尝试将值解析为 datetime，失败返回 None"""
        if val is None or pd.isna(val) if not isinstance(val, (int, float)) else False:
            return None
        if isinstance(val, datetime):
            return val
        if isinstance(val, (int, float)):
            return None
        try:
            return pd.to_datetime(val).to_pydatetime()
        except:
            return None

    def calc_days(submit_time, dispatch_time):
        """计算两个时间的间隔天数，异常返回 None"""
        if submit_time is None or dispatch_time is None:
            return None
        try:
            delta = (submit_time - dispatch_time).total_seconds() / 86400
            if delta < 0:
                return None  # 负数为异常
            return int(delta)
        except:
            return None

    # 快赔案件（全部案件，含撤案，涉残也按时效算）
    kuaipei_handlers = KUAI_PEI_NAMES
    kp_cases = df_data[
        df_data['_handler'].isin(kuaipei_handlers)
    ].copy()

    for _, row in kp_cases.iterrows():
        handler = row['_handler']
        days = None

        # 获取报案号
        baoan = None
        if col_baoanhao and pd.notna(row.get(col_baoanhao)):
            baoan = str(row[col_baoanhao]).strip()

        # 1. 获取组长下发时间，降级到报案时间
        dispatch_time = None
        if baoan and baoan in dispatch_map:
            dt_info = dispatch_map[baoan]
            dispatch_time = parse_datetime(dt_info.get('dispatch_time'))
            if dispatch_time is None:
                dispatch_time = parse_datetime(dt_info.get('report_time'))

        # 2. 获取提核赔时间（新口径），降级到提交19号时间
        submit_time = None
        if col_tihepei:
            submit_time = parse_datetime(row.get(col_tihepei))
        if submit_time is None and col_submit19:
            submit_time = parse_datetime(row.get(col_submit19))

        # 3. 计算天数
        days = calc_days(submit_time, dispatch_time)

        if days is not None:
            if days <= 15:
                d_count[handler] = d_count.get(handler, 0) + 1
            elif days <= 30:
                e_count[handler] = e_count.get(handler, 0) + 1
            else:
                f_count[handler] = f_count.get(handler, 0) + 1
        else:
            # 4. 最终回退到是否30天结案
            is_30 = str(row.get(col_30day, '否')).strip() if col_30day and pd.notna(row.get(col_30day)) else '否'
            if '是' in is_30 or '30天内' in is_30:
                d_count[handler] = d_count.get(handler, 0) + 1
            else:
                f_count[handler] = f_count.get(handler, 0) + 1

    print_step(f'  快赔时效分析完成: 15天内={sum(d_count.values())}, 16-30天={sum(e_count.values())}, 超30天={sum(f_count.values())}')

    # ----------------------------------------------------------------
    # N=立案量: 从立案清单统计
    # ----------------------------------------------------------------
    lian_count = {}
    if df_lian is not None and not df_lian.empty:
        col_lian_handler = find_col(df_lian, '责任人', '负责人', '理算人代码')
        if col_lian_handler:
            df_lian['_handler'] = df_lian[col_lian_handler].apply(normalize_handler)
            df_lian = df_lian[df_lian['_handler'].isin(all_employee_names)]
            lian_count = df_lian.groupby('_handler').size().to_dict()
            print_step(f'  立案统计: {len(df_lian)} 条记录')
        else:
            print_step('  ⚠️ 立案清单未找到"责任人"列')

    # ----------------------------------------------------------------
    # 组装结果
    # ----------------------------------------------------------------
    results = {}
    for name in EMPLOYEE_ROWS.keys():
        results[name] = {
            'C': case_count.get(name, 0),       # 结案量
            'D': d_count.get(name, 0),           # 15天内
            'E': e_count.get(name, 0),           # 16-30天
            'F': f_count.get(name, 0),           # 超30天
            'G': canj_count.get(name, 0),        # 涉残件
            'H': cancel_count.get(name, 0),      # 撤案件
            'I': round(reduction_sum.get(name, 0), 2),  # 减损金额
            'J': jiansun_rate.get(name, 0.0),    # 减损率%
            'K': None,   # 投诉(内) - 留空（黄色手工输入）
            'L': None,   # 投诉(监) - 留空（黄色手工输入）
            'M': None,   # 差错点数 - 留空（黄色手工输入）
            'N': lian_count.get(name, 0),        # 立案量
            'O': None,   # KPI得分 - 留空（黄色手工输入）
            'P': None,   # 值班/其他补贴
            'Q': None,   # 排名
        }

    # 打印汇总
    print_step('\n' + '=' * 100)
    print_step('数据汇总结果:')
    print_step(f'{"姓名":<8} {"结案量":<8} {"15天内":<8} {"16-30天":<8} {"超30天":<8} {"涉残件":<8} {"撤案件":<8} {"减损金额":<12} {"减损率%":<8} {"立案量":<8}')
    print_step('-' * 100)
    for name in ['李科锐', '冯紫华', '洪琬莜', '孙霞', '王权义', '陈艳兰', '辛晋熙', '傅爱娟', '黄健俊', '陈佳鹏']:
        r = results[name]
        print_step(f'{name:<8} {r["C"]:<8} {r["D"]:<8} {r["E"]:<8} {r["F"]:<8} {r["G"]:<8} {r["H"]:<8} {r["I"]:<12.2f} {r["J"]:<8.2f} {r["N"]:<8}')
    print_step('=' * 100)

    return results, total_cases


# ======================================================================
# 写入Excel
# ======================================================================

def write_to_excel(results, total_cases=None, yijue_count=None, jiean_count=None, rankings=None):
    """将计算结果写入Excel的'月度数据录入'工作表。"""
    from openpyxl.utils import range_boundaries
    print_step(f'\n准备写入Excel: {OUTPUT_EXCEL}')

    if not os.path.exists(OUTPUT_EXCEL):
        print_step(f'❌ 找不到Excel文件: {OUTPUT_EXCEL}')
        print_step('请确保文件存在于桌面。')
        return False

    # 备份
    backup_path = OUTPUT_EXCEL.replace('.xlsx', f'_备份_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
    try:
        shutil.copy2(OUTPUT_EXCEL, backup_path)
        print_step(f'✅ 已备份到: {backup_path}')
    except Exception as e:
        print_step(f'⚠️ 备份失败: {e}')
        return False

    # 加载工作簿
    try:
        wb = openpyxl.load_workbook(OUTPUT_EXCEL)
    except Exception as e:
        print_step(f'❌ 无法打开Excel文件: {e}')
        return False

    if '月度数据录入' not in wb.sheetnames:
        print_step('❌ Excel中找不到"月度数据录入"工作表')
        wb.close()
        return False

    ws = wb['月度数据录入']

    # 确保 Q3 表头 = "排名"
    ws.cell(3, 17).value = '排名'

    # 只解除数据行区域(第4-13行)的合并单元格，保留抬头行(第1-3行)的合并标题
    DATA_ROW_START = 4
    DATA_ROW_END = 14
    for merged_range in list(ws.merged_cells.ranges):
        mr_str = str(merged_range)
        # 解析合并范围的行号
        min_col, min_row, max_col, max_row = range_boundaries(mr_str)
        # 只解除与数据行区域有交集的合并单元格
        if min_row <= DATA_ROW_END and max_row >= DATA_ROW_START:
            ws.unmerge_cells(mr_str)

    # 定义需要写入的列映射: (col_letter, col_number)
    write_cols = [
        ('C', 3), ('D', 4), ('E', 5), ('F', 6), ('G', 7), ('H', 8),
        ('I', 9), ('J', 10), ('K', 11), ('L', 12), ('M', 13), ('N', 14), ('O', 15),
        ('P', 16), ('Q', 17),
    ]

    # 所有列均可自动写入（不再跳过任何列）
    empty_cols = set()

    for name, row_num in EMPLOYEE_ROWS.items():
        if name not in results:
            print_step(f'  ⚠️ 跳过 {name}（无数据）')
            continue

        data = results[name]
        for col_letter, col_num in write_cols:
            if col_letter in empty_cols:
                # 留空（保持原有黄色填充）
                continue

            value = data.get(col_letter)
            cell = ws.cell(row=row_num, column=col_num)

            if value is not None:
                cell.value = value
                # 设置数字格式
                if col_letter == 'I':   # 减损金额
                    cell.number_format = '#,##0.00'
                elif col_letter == 'J':  # 减损率%
                    cell.number_format = '0.00'
                elif col_letter == 'O':  # KPI总分
                    cell.number_format = '0.0'
                elif col_letter == 'Q':  # 排名
                    cell.number_format = '0'
                else:
                    cell.number_format = '#,##0'

        print_step(f'  ✅ 行{row_num} {name}: C(结案量)={data["C"]} D(15天内)={data["D"]} E(16-30天)={data["E"]} '
                    f'F(超30天)={data["F"]} G(涉残件)={data["G"]} H(撤案件)={data["H"]} '
                    f'I(减损金额)={data["I"]} J(减损率%)={data["J"]} N(立案量)={data["N"]}')

    # 写入整体结案总数到C15（K系数公式用，使用已决清单总行数）
    if total_cases is not None:
        ws.cell(row=15, column=3).value = total_cases
        ws.cell(row=15, column=3).number_format = '#,##0'
        print_step(f'  ✅ 行15 整体结案总数(已决清单): {total_cases}')

    # 傅爱娟(结案人) C11 = 已决清单行数
    if yijue_count is not None:
        ws.cell(row=11, column=3).value = yijue_count
        ws.cell(row=11, column=3).number_format = '#,##0'
        print_step(f'  ✅ 行11 傅爱娟 已决件数: {yijue_count}')
    else:
        ws.cell(row=11, column=3).value = total_cases
        ws.cell(row=11, column=3).number_format = '#,##0'
        print_step(f'  ⚠️ 行11 傅爱娟 使用结案总量: {total_cases}')

    # 黄健俊(调度人) N12 = 总立案量（从KPI）
    ws.cell(row=12, column=14).value = 704
    ws.cell(row=12, column=14).number_format = '#,##0'
    print_step(f'  ✅ 行12 黄健俊 总立案量: 704')

    # 陈佳鹏(未决摊赔组长) 绩效基数改为参数设置B13，C13不再写入
    # 公式已改为 =MIN(参数设置!B13,5000)*F13
    if jiean_count is not None:
        print_step(f'  ✅ 行13 陈佳鹏 核赔通过清单 {jiean_count} 件 (基数见参数B13)')
    else:
        print_step(f'  ✅ 行13 陈佳鹏 (基数见参数B13)')

    # 自动测算 sheet：添加KPI总分和排列表头+公式
    ws2 = wb['自动测算']
    ws2.cell(3, 15).value = 'KPI总分'   # O3
    ws2.cell(3, 16).value = '排名'      # P3
    for r in range(4, 14):  # 行4-13（邹倩文行14不参与KPI）
        ws2.cell(r, 15).value = "='月度数据录入'!O" + str(r)  # O列 = KPI总分
        ws2.cell(r, 16).value = "='月度数据录入'!Q" + str(r)  # P列 = 排名

    # 保存
    try:
        wb.save(OUTPUT_EXCEL)
        print_step(f'\n✅ 数据已成功写入: {OUTPUT_EXCEL}')
        wb.close()
        return True
    except PermissionError:
        print_step(f'\n❌ 无法保存文件（被占用），请先关闭Excel再试。')
        print_step(f'   备份文件位于: {backup_path}')
        wb.close()
        return False
    except Exception as e:
        print_step(f'\n❌ 保存失败: {e}')
        wb.close()
        return False


# ======================================================================
# 主流程
# ======================================================================

def main():
    print_step('=' * 60)
    print_step('顺丰理赔 - 一键薪资数据导入工具')
    print_step('=' * 60)

    # 获取输入文件夹路径
    if len(sys.argv) > 1:
        input_folder = sys.argv[1]
        input_folder = input_folder.strip('"').strip("'")
    else:
        # 没有传参时，自动扫描脚本所在目录下的子文件夹
        script_dir = os.path.dirname(os.path.abspath(__file__))
        print_step('未指定文件夹路径，自动扫描目录...')
        subfolders = []
        for item in os.listdir(script_dir):
            item_path = os.path.join(script_dir, item)
            if os.path.isdir(item_path) and item != '计划文档' and item != '计划' and not item.startswith('.'):
                # 检查该文件夹是否有结案清单/立案等文件
                has_data = False
                for f in os.listdir(item_path):
                    if '结案清单' in f or '立案' in f or '报案' in f or '减损' in f:
                        has_data = True
                        break
                if has_data:
                    subfolders.append(item_path)

        if len(subfolders) == 0:
            print_step('❌ 未找到包含DP数据文件的子文件夹')
            print_step(f'   请在 "{script_dir}" 下新建一个文件夹（如 "6月数据"），将DP文件放入后重新运行')
            sys.exit(1)
        elif len(subfolders) == 1:
            input_folder = subfolders[0]
            print_step(f'  自动选择: {os.path.basename(input_folder)}')
        else:
            print_step('找到多个数据文件夹:')
            for i, fp in enumerate(subfolders, 1):
                print_step(f'  [{i}] {os.path.basename(fp)}')
            try:
                choice = int(input('请选择（输入编号）: ').strip())
                if 1 <= choice <= len(subfolders):
                    input_folder = subfolders[choice - 1]
                else:
                    print_step('❌ 无效选择')
                    sys.exit(1)
            except (ValueError, IndexError):
                print_step('❌ 输入无效')
                sys.exit(1)

    if not input_folder:
        print_step('❌ 未提供文件夹路径，退出。')
        sys.exit(1)

    print_step(f'输入文件夹: {input_folder}')

    # 查找输入文件
    files = find_input_files(input_folder)
    if files is None:
        sys.exit(1)

    # 读取各文件
    # 1. 已决清单 → 全员数据源（代替原来的结案清单）
    yijue_fpath = files['已决清单']
    df_data, df_jiean, df_dispatch, df_schedule = read_jiean_qingdan(yijue_fpath)
    yijue_count = len(df_data) if df_data is not None else 0
    print_step(f'  已决清单总计 {yijue_count} 行 → 傅爱娟C11 + 全员数据源')

    # 2. 核赔通过清单 → 仅计行数 → 陈佳鹏(未决摊赔组长) C13
    jiean_count = None
    if files['结案清单']:
        try:
            df_jiean_only = pd.read_excel(files['结案清单'])
            jiean_count = len(df_jiean_only)
            print_step(f'  核赔通过清单 {jiean_count} 行 → 陈佳鹏C13')
        except Exception as e:
            print_step(f'  ⚠️ 读取核赔通过清单失败: {e}')
            jiean_count = None
    else:
        print_step('⚠️ 未找到核赔通过清单，陈佳鹏结案件数将为0')

    # 3. 立案清单
    df_lian = None
    if files['立案清单']:
        df_lian = read_lian_qingdan(files['立案清单'])
    else:
        print_step('⚠️ 无立案清单，立案量将全部为0')

    # 4. 报案清单（读取备用）
    if files['报案']:
        _df_baoan = read_bao_an(files['报案'])
        print_step('  → 报案清单已读取（备查）')

    # 5. 减损案件（可选）
    df_jiansun = None
    if files['减损案件']:
        df_jiansun = read_jiansun(files['减损案件'])
    else:
        print_step('⚠️ 无视减损案件文件，将使用已决清单计算减损率')

    # 核心计算（使用已决清单数据）
    results, total_cases = calc_all(df_data, df_jiean, df_jiansun, df_lian, df_dispatch)

    if not results:
        print_step('❌ 计算失败，无结果可写入。')
        sys.exit(1)

    # 读取KPI考核数据，填入K=投诉(内)、L=监管投诉、M=差错点数、O=KPI得分
    kpi_file = find_kpi_file(input_folder)
    if kpi_file:
        print_step(f'KPI文件: {os.path.basename(kpi_file)}')
        internal_complaints, supervise_complaints, error_points, kpi_scores, rankings = read_kpi_complaints(kpi_file)
    else:
        print_step('⚠️ 未找到KPI文件（顺丰作业考核指标*.xlsx），KPI/K/L/M将留空')
        internal_complaints, supervise_complaints, error_points, kpi_scores, rankings = {}, {}, {}, {}, {}
    for name in results:
        results[name]['K'] = internal_complaints.get(name, 0)
        results[name]['L'] = supervise_complaints.get(name, 0)
        results[name]['M'] = error_points.get(name, 0)
        results[name]['O'] = kpi_scores.get(name, None)
        results[name]['Q'] = rankings.get(name, None)

    # 写入Excel
    success = write_to_excel(results, total_cases, yijue_count, jiean_count, rankings)

    if success:
        print_step('\n🎉 全部完成！请打开Excel核对数据。')
        print_step('   已自动填入：')
        print_step('     - C~J: 结案量/时效/涉残/撤案/减损数据')
        print_step('     - K=投诉(内), L=监管投诉, M=差错点数, O=KPI总分')
        print_step('   "自动测算"工作表将自动更新计算结果。')
    else:
        print_step('\n⚠️ 写入失败，请检查错误信息。')
        sys.exit(1)


if __name__ == '__main__':
    main()
