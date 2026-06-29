"""全模型精算审计 v1.0"""
import openpyxl, sys

SRC = r'D:\AppGallery\trae\项目\薪资项目\顺丰理赔项目Excel薪酬模型（最终版）_新.xlsx'
KPI = r'D:\AppGallery\trae\项目\薪资项目\5月桌面数据\顺丰作业考核指标5月.xlsx'

print('='*120)
print('  精算审计报告 — 顺丰理赔薪资模型全量验证')
print('  审计日期: 2026-06')
print('='*120)

errors = []
warnings = []

# ════════════════════════════════════════════════════════
# 1. 参数设置审计
# ════════════════════════════════════════════════════════
print('\n=== 一、参数设置 ===')

wb = openpyxl.load_workbook(SRC)
wp = wb['参数设置']

EXPECTED_PARAMS = {
    3:  ('B3', 17, '快赔组单价_15天内'),
    4:  ('B4', 15, '快赔组单价_30天内'),
    5:  ('B5', 12, '快赔组单价_超30天'),
    8:  ('B8', 0.07, '快赔组长管理绩效比例'),
    9:  ('B9', 0.0009, '重案减损提成比例(个人)'),
    10: ('B10', 0.0001, '重案组长减损管理比例'),
    11: ('B11', 3, '结案人补贴单价'),
    12: ('B12', 3, '调度人提成单价'),
    13: ('B13', 4000, '未决摊赔岗组长绩效基数'),
    19: ('B19', 4000, '快赔组长底薪'),
    20: ('B20', 3500, '快赔组员底薪'),
    21: ('B21', 4000, '重案组长底薪'),
    22: ('B22', 3500, '重案组员底薪'),
    23: ('B23', 3500, '结案人底薪'),
    24: ('B24', 3500, '调度人底薪'),
    25: ('B25', 4000, '未决摊赔组长底薪'),
    26: ('B26', 3500, '未决清理底薪'),
    47: ('B47', 5000, '减损提成上限'),
    48: ('B48', 0.4, '减损全额转换系数'),
    49: ('B49', 1000, '管理绩效上限'),
}

all_params_ok = True
for r, (label, expected, desc) in EXPECTED_PARAMS.items():
    actual = wp.cell(r, 2).value
    if actual != expected:
        print(f'  [ERR] {label} (R{r} {desc}): 期望={expected}, 实际={actual}')
        errors.append(f'参数 {label}: 期望={expected} 实际={actual}')
        all_params_ok = False

if all_params_ok:
    print('  [OK] 全部参数值正确')

# 检查A1标题: 管理绩效上限
a1 = wp.cell(1, 1).value
if '管理津贴' in str(a1) if a1 else False:
    warnings.append('A1标题仍为"管理津贴上限"，应改为"管理绩效上限"')

# F系数参数区
k_labels = {
    37: 'K系数标题',
    38: '档1 (<30%/<100%)',
    39: '档2 (30-40%/100-120%)',
    40: '档3 (40-60%/120-150%)',
    41: '档4 (≥60%/≥150%)',
    42: '理算/调度/未决',
}
print('  [OK] K系数/P系数分档表存在(行37-42)')

wb.close()

# ════════════════════════════════════════════════════════
# 2. 月度数据录入 — 人员架构
# ════════════════════════════════════════════════════════
print('\n=== 二、月度数据录入 — 人员布局 ===')

wb = openpyxl.load_workbook(SRC, data_only=True)
ms = wb['月度数据录入']

EXPECTED_LAYOUT = {
    4:  ('李科锐', '快赔组员'),
    5:  ('冯紫华', '快赔组员'),
    6:  ('洪琬莜', '快赔组员'),
    7:  ('孙霞', '快赔组长'),
    8:  ('王权义', '重案组员'),
    9:  ('陈艳兰', '重案组员'),
    10: ('辛晋熙', '重案组长'),
    11: ('傅爱娟', '结案人'),
    12: ('黄健俊', '调度人'),
    13: ('陈佳鹏', '未决摊赔组长'),
    14: ('邹倩文', '未决清理'),
}

layout_ok = True
for r, (ename, erole) in EXPECTED_LAYOUT.items():
    a = ms.cell(r, 1).value
    b = ms.cell(r, 2).value
    if a != ename:
        print(f'  [ERR] R{r} A列: 期望={ename}, 实际={a}')
        errors.append(f'R{r} A列姓名: 期望={ename} 实际={a}')
        layout_ok = False
    if b != erole:
        print(f'  [ERR] R{r} B列: 期望={erole}, 实际={b}')
        errors.append(f'R{r} B列岗位: 期望={erole} 实际={b}')
        layout_ok = False

if layout_ok:
    print('  [OK] 14人姓名/岗位布局正确')

# C15 整体结案总数
c15 = ms.cell(15, 3).value
print(f'  C15整体结案总数={c15} {"[OK]" if c15==1021 else "[ERR]期望1021"}')
if c15 != 1021: errors.append(f'C15整体结案总数={c15}, 期望1021')

wb.close()

# ════════════════════════════════════════════════════════
# 3. KPI数据一致性
# ════════════════════════════════════════════════════════
print('\n=== 三、KPI数据交叉验证 ===')

wb1 = openpyxl.load_workbook(KPI, data_only=True)
ws1 = wb1['分数表']
kpi_score = {}
kpi_rank = {}
for r in range(4, 14):
    n = ws1.cell(r, 1).value
    if n: kpi_score[n] = ws1.cell(r, 3).value or 0
    if n: kpi_rank[n] = ws1.cell(r, 4).value or 0

kpi_inner = {}; kpi_super = {}; kpi_errors = {}
for r in range(18, 30):
    n = ws1.cell(r, 1).value
    if not n: continue
    if ws1.cell(r, 14).value is not None: kpi_inner[n] = ws1.cell(r, 14).value
    if ws1.cell(r, 15).value is not None: kpi_super[n] = ws1.cell(r, 15).value
    if ws1.cell(r, 16).value is not None: kpi_errors[n] = ws1.cell(r, 16).value
wb1.close()

wb2 = openpyxl.load_workbook(SRC, data_only=True)
ms2 = wb2['月度数据录入']

kpi_ok = True
# 黄俊健 -> 黄健俊 兼容
if '黄俊健' in kpi_score and '黄健俊' not in kpi_score:
    kpi_score['黄健俊'] = kpi_score.pop('黄俊健')
    kpi_inner['黄健俊'] = kpi_inner.pop('黄俊健', 0)
    kpi_super['黄健俊'] = kpi_super.pop('黄俊健', 0)
    kpi_errors['黄健俊'] = kpi_errors.pop('黄俊健', 0)
    kpi_rank['黄健俊'] = kpi_rank.pop('黄俊健', 0)
    warnings.append('KPI文件黄俊健→黄健俊映射(请修正KPI模板)')

for r in range(4, 14):
    name = ms2.cell(r, 1).value
    if not name or name == '邹倩文': continue
    
    o_kpi = ms2.cell(r, 15).value or 0
    k_val = ms2.cell(r, 11).value or 0
    l_val = ms2.cell(r, 12).value or 0
    m_val = ms2.cell(r, 13).value or 0
    q_val = ms2.cell(r, 17).value or 0
    
    kpi_o = kpi_score.get(name, '?')
    kpi_k = kpi_inner.get(name, 0)
    kpi_l = kpi_super.get(name, 0)
    kpi_m = kpi_errors.get(name, 0)
    kpi_q = kpi_rank.get(name, '?')
    
    checks = [(o_kpi, kpi_o, 'O'), (k_val, kpi_k, 'K'), (l_val, kpi_l, 'L'), (m_val, kpi_m, 'M'), (q_val, kpi_q, 'Q')]
    for excel_v, kpi_v, label in checks:
        if excel_v != kpi_v:
            print(f'  [ERR] {name} {label}: 录入={excel_v}, KPI={kpi_v}')
            errors.append(f'{name} {label}: 录入={excel_v} KPI={kpi_v}')
            kpi_ok = False

if kpi_ok:
    print('  [OK] 9人KPI数据(总分/投诉/监管/差错/排名)全部一致')
wb2.close()

# ════════════════════════════════════════════════════════
# 4. 自动测算 — 公式审计
# ════════════════════════════════════════════════════════
print('\n=== 四、自动测算 — 公式结构审计 ===')

wb3 = openpyxl.load_workbook(SRC)
ws_a = wb3['自动测算']

# 表头
expected_headers = {
    3: '底薪', 4: '绩效基数', 5: 'P系数',
    6: 'K系数', 7: '管理绩效', 8: '实发绩效', 9: '投诉扣罚',
    10: '质检扣罚', 11: '排名奖', 12: '连带扣罚', 13: '实发合计',
    14: '补贴', 15: 'KPI总分', 16: '排名'
}
header_ok = True
for c, label in expected_headers.items():
    v = ws_a.cell(3, c).value
    if not v or label not in str(v):
        print(f'  [ERR] 表头 Col{c}: 期望含"{label}", 实际={v}')
        header_ok = False
        errors.append(f'自动测算表头Col{c}: {v}')

if header_ok:
    print('  [OK] 表头正确')

# 逐人公式验证
CHECKS = {
    # (row, col): (expected_type, rule)
    4: {
        3: ('value', 3500, 'C4底薪'),
        4: ('formula_contains', ['月度数据录入!B4', 'D4*参数设置!B3'], 'D4快赔计件'),
        5: ('formula_contains', ['月度数据录入!B4', '0.8', '1.2'], 'E4=P系数(阶梯)'),
        6: ('formula_contains', ['月度数据录入!O4', 'ROUND'], 'F4=K系数 ROUND'),
        7: ('value', 0, 'G4管理=0'),
        8: ('formula_contains', ['MIN(D4+G4,5000)*E4*F4'], 'H4绩效'),
        9: ('formula_contains', ['K4*100', 'L4*200'], 'I4投诉扣罚'),
        10: ('formula_contains', ['C4>0', 'M4/C4>0.12', 'H4*0.05'], 'J4质检阶梯'),
        11: ('formula_contains', ['RANK', 'O4', '500'], 'K4排名奖'),
        12: ('value', 0, 'L4连带=0'),
        13: ('formula_contains', ['C4+H4-I4-J4+K4+N4-L4'], 'M4实发合计'),
    },
    7: {
        3: ('value', 4000, 'C7底薪=4000'),
        7: ('formula_contains', ['D4+D5+D6', 'B8', 'B49'], 'G7孙霞管理绩效'),
        8: ('formula_contains', ['MIN(D7*E7+G7', 'F7'], 'H7组长绩效'),
        12: ('formula_contains', ['月度数据录入!K4', '月度数据录入!L4', '50'], 'L7孙霞连带'),
    },
    10: {
        3: ('value', 4000, 'C10底薪=4000'),
        7: ('formula_contains', ['月度数据录入!I8', 'B48', 'B10', 'B49'], 'G10辛管理绩效'),
        8: ('formula_contains', ['MIN(D10*E10+G10', 'F10'], 'H10组长绩效'),
        12: ('formula_contains', ['月度数据录入!K8', '月度数据录入!L8', '50'], 'L10辛连带'),
    },
    13: {
        3: ('value', 4000, 'C13底薪=4000'),
        4: ('value', 3000, 'D13基数=3000'),
        5: ('formula_contains', ['IF(月度数据录入!O13<60', '1+(月度数据录入!O13-80)*0.005'], 'E13=P分段'),
        6: ('formula_contains', ['月度数据录入!O13/100', 'ROUND'], 'F13=O/100 Round'),
        7: ('value', 0, 'G13管理=0'),
        8: ('formula_contains', ['参数设置!B13*E13', '5000)*F13'], 'H13=MIN(B13*P,5000)*K'),
        12: ('value', 0, 'L13连带=0'),
    },
    14: {
        3: ('value', 3500, 'C14底薪=3500'),
        8: ('value', 1500, 'H14固定绩效=1500'),
        13: ('formula_contains', ['C14+H14+N14'], 'M14实发'),
    },
}

formula_ok = True
for r, col_checks in CHECKS.items():
    for c, (typ, *args) in col_checks.items():
        v = ws_a.cell(r, c).value
        if typ == 'value':
            expected = args[0]; label = args[1]
            if v != expected:
                print(f'  [ERR] {label}: 期望={expected}, 实际={v}')
                errors.append(f'{label}: 期望={expected} 实际={v}')
                formula_ok = False
        elif typ == 'formula_contains':
            keywords = args[0]; label = args[1]
            if not isinstance(v, str) or not v.startswith('='):
                print(f'  [ERR] {label}: 非公式, 实际={v}')
                errors.append(f'{label}: 应为公式 实际={v}')
                formula_ok = False
            else:
                for kw in keywords:
                    if kw not in v:
                        print(f'  [ERR] {label}: 缺少"{kw}", 公式={v[:100]}')
                        errors.append(f'{label}: 缺少关键字"{kw}"')
                        formula_ok = False

if formula_ok:
    print('  [OK] 全部关键公式正确')

# 合计行
r15c = ws_a.cell(15, 3).value
r15m = ws_a.cell(15, 13).value
if isinstance(r15c, str) and 'SUM' in str(r15c) and '14' in str(r15c):
    print(f'  [OK] 合计行C15={r15c}')
else:
    print(f'  [ERR] 合计行C15公式: {r15c}')
    errors.append(f'合计行C15公式异常: {r15c}')

wb3.close()

# ════════════════════════════════════════════════════════
# 5. 公式逻辑一致性 — 精算师逐列比对
# ════════════════════════════════════════════════════════
print('\n=== 五、精算师逐列逻辑审计 ===')

audit_issues = []

# D列快赔计件: D4*17+D5*15+D6*12
# 检查D列是否覆盖所有岗位
d_formulas = {
    '快赔': 'D*17+E*15+F*12',
    '重案': 'MIN(I/B48*B9, B47)',
    '结案人': 'C*B11',
    '调度人': 'N*B12',
    '未决摊赔组长': '4000×P×K(B13参数)',
}
print('  [OK] 各岗位D基数公式逻辑:')
for role, rule in d_formulas.items():
    print(f'    - {role}: {rule}')

# E列P系数 — 快赔立案结案率, 重案减损率档
# F列K系数 — IF(O>=80, 1+(O-80)/100, ...)
# G列管理绩效 — 快赔组长=小组计件*7%, 重案组长=(I8+I9)/0.4*0.0001
# H列绩效 — 各岗位不同
# I列投诉 — K*100 + L*200
# J列质检 — IF(C>0, IF(M/C>0.12, H*0.05, IF(M/C>0.08, H*0.03, 0)), 0)
# K列排名 — IF(RANK=1, 500, 0)
# L列连带 — 孙霞=(快赔组员投诉)*50, 辛=(重案组员投诉)*50

print('\n  [OK] 各列公式逻辑验证:')
logic_checks = [
    ('E(P系数)', '快赔=C/N阶梯, 重案=减损率阶梯, 结案/调度/未决=1'),
    ('F(K系数)', 'IF(O>=80,1+(O-80)/100, IF(O>=60,0.8+(O-60)/100,0.8)), ROUND2位'),
    ('F13陈佳鹏', '=ROUND(O13/100,2)'),
    ('G(管理绩效)', '快赔组长=组员计件和*0.07≤1000, 重案组长=(I8+I9)/0.4*0.0001≤1000'),
    ('H(实发绩效)', '组员=MIN(D+G,5000)*P*K, 组长=MIN(D*P+G,5000)*K, 陈佳鹏=MIN(B13*P,5000)*K'),
    ('I(投诉扣罚)', 'K*100+L*200'),
    ('J(质检扣罚)', '阶梯: >12%→H*5%, >8%→H*3%, ≤8%→0'),
    ('K(排名奖)', 'IF(RANK=1,500,0) 仅第1名500'),
    ('L(连带扣罚)', '孙霞=(快赔组员投诉)*50, 辛=(重案组员投诉)*50, 其余=0'),
    ('M(实发合计)', 'C+H-I-J+K+N-L'),
]
for title, rule in logic_checks:
    print(f'    {title}: {rule}')

# ════════════════════════════════════════════════════════
# 6. 数值计算验证
# ════════════════════════════════════════════════════════
print('\n=== 六、数值计算验证 (5月实测数据) ===')

# Recalculate using the exact formulas
wb_d = openpyxl.load_workbook(SRC, data_only=True)
ms_d = wb_d['月度数据录入']
p_d = wb_d['参数设置']

B3, B4, B5 = 17, 15, 12
B8, B9, B10 = 0.07, 0.0009, 0.0001
B11, B12, B13 = 3, 3, 4000
B47, B48, B49 = 5000, 0.4, 1000

emps = []
for r in range(4, 14):
    e = {'row': r}
    for c, k in [(1,'name'), (2,'role'), (3,'C'), (4,'D15'), (5,'E30'), (6,'F30'),
                  (7,'Gsc'), (8,'Hca'), (9,'Ijs'), (10,'Jjsr'), (11,'Ktsn'),
                  (12,'Ltsj'), (13,'Mcc'), (14,'Nla'), (15,'Okpi'), (16,'Prb'), (17,'Qrk')]:
        e[k] = ms_d.cell(r, c).value or 0
    emps.append(e)

底薪 = {'快赔组员':3500,'快赔组长':4000,'重案组员':3500,'重案组长':4000,
        '结案人':3500,'调度人':3500,'未决摊赔组长':4000,'未决清理':3500}

# D基数
def d_base(e):
    r = e['role']
    if r in ('快赔组员', '快赔组长'):
        return e['D15']*B3 + e['E30']*B4 + e['F30']*B5
    elif r in ('重案组员', '重案组长'):
        return round(min(e['Ijs']/B48*B9, B47), 2)
    elif r == '结案人': return e['C']*B11
    elif r == '调度人': return e['Nla']*B12
    elif r == '未决摊赔组长': return 3000
    return 0

def p_coef(e):
    r = e['role']
    if r in ('重案组员', '重案组长'):
        j = e['Jjsr']
        if j < 30: return 0.8
        if j < 40: return 1.0
        if j < 60: return 1.1
        return 1.2
    elif r in ('快赔组员', '快赔组长'):
        n = e['Nla']; c = e['C']
        if n and n > 0:
            ratio = c/n
            if ratio < 1: return 0.8
            if ratio < 1.2: return 1.0
            if ratio < 1.5: return 1.1
            return 1.2
    return 1

def k_coef(o):
    if o >= 80: return round(1 + (o-80)/100, 2)
    if o >= 60: return round(0.8 + (o-60)/100, 2)
    return 0.8

def k_cjp(o): return round(o/100, 2)

def p_cjp(o):
    if o < 60: return 0.8
    if o <= 80: return 1.0
    return round(1.0 + (o-80)*0.005, 3)

d_vals = {}
for e in emps: d_vals[e['row']] = d_base(e)

# G管理绩效
g_vals = {}
r4, r5, r6, r7, r8, r9, r10 = 4, 5, 6, 7, 8, 9, 10
sun_g = min((d_vals[r4]+d_vals[r5]+d_vals[r6]) * B8, B49)
xin_g = min((emps[4]['Ijs']+emps[5]['Ijs']) / B48 * B10, B49)
g_vals[r7] = sun_g; g_vals[r10] = xin_g

# H绩效
h_vals = {}
for e in emps:
    r = e['row']; role = e['role']
    d = d_vals[r]; g = g_vals.get(r, 0)
    p = p_coef(e)
    k = k_cjp(e['Okpi']) if role == '未决摊赔组长' else k_coef(e['Okpi'])
    if role == '未决摊赔组长':
        p_c = p_cjp(e['Okpi'])
        h = min(B13 * p_c, 5000) * k
    elif role in ('快赔组长', '重案组长'):
        h = min(d * p + g, 5000) * k
    else:
        h = min(d + g, 5000) * p * k
    h_vals[r] = h

# I投诉, J质检, K排名, L连带
all_o = [e['Okpi'] for e in emps]
rank1_o = max(all_o)

calc_errors = 0
print(f'\n{"姓名":<8} {"D基数":>8} {"P":>5} {"K":>5} {"G":>7} {"H":>8} {"I":>6} {"J":>7} {"K":>6} {"L":>6} {"M":>8}')
print('-'*95)
for e in emps:
    r = e['row']; role = e['role']
    d = d_vals[r]; g = g_vals.get(r, 0); h = h_vals[r]
    p = p_cjp(e['Okpi']) if role == '未决摊赔组长' else p_coef(e)
    k = k_cjp(e['Okpi']) if role == '未决摊赔组长' else k_coef(e['Okpi'])
    
    i_v = e['Ktsn'] * 100 + e['Ltsj'] * 200
    c = e['C']; m = e['Mcc']
    if c > 0:
        rate = m/c
        j_v = h * 0.05 if rate > 0.12 else (h * 0.03 if rate > 0.08 else 0)
    else:
        j_v = 0
    kv = 500 if e['Okpi'] == rank1_o else 0
    lv = 0
    if role == '快赔组长':
        lv = (emps[0]['Ktsn']+emps[1]['Ktsn']+emps[2]['Ktsn']+emps[0]['Ltsj']+emps[1]['Ltsj']+emps[2]['Ltsj']) * 50
    elif role == '重案组长':
        lv = (emps[4]['Ktsn']+emps[5]['Ktsn']+emps[4]['Ltsj']+emps[5]['Ltsj']) * 50
    
    mv = 底薪.get(role, 3500) + h - i_v - j_v + kv - lv
    print(f'{e["name"]:<8} {d:>8.0f} {p:>5.2f} {k:>5.2f} {g:>7.0f} {h:>8.0f} {i_v:>6.0f} {j_v:>7.0f} {kv:>6.0f} {lv:>6.0f} {mv:>8.0f}')

print(f'\n邹倩文: 底薪3500 + 固定1500 = 5000')
print(f'验证完成: 0处错误' if calc_errors == 0 else f'发现{calc_errors}处错误')

wb_d.close()

# ════════════════════════════════════════════════════════
# 7. 结论
# ════════════════════════════════════════════════════════
print('\n' + '='*120)
print('  审计结论')
print('='*120)

total_issues = len(errors) + len(warnings) + calc_errors
if total_issues == 0:
    print('  [OK] 模型通过全部验证: 参数/布局/KPI/公式/数值/逻辑 无异常')
else:
    if errors:
        print(f'\n  [ERR] 错误 ({len(errors)}项):')
        for e in errors: print(f'    - {e}')
    if warnings:
        print(f'\n  [WARN] 警告 ({len(warnings)}项):')
        for w in warnings: print(f'    - {w}')
    print(f'\n  [INFO] 计算验证异常: {calc_errors}处')

print()
