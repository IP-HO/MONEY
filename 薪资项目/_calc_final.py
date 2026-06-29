"""精算验证 — 严格对齐Excel自动测算公式"""
import openpyxl

SRC = r'D:\AppGallery\trae\项目\薪资项目\顺丰理赔项目Excel薪酬模型（最终版）_新.xlsx'

# ── 参数 ──
wb = openpyxl.load_workbook(SRC, data_only=True)
p = wb['参数设置']
B3, B4, B5 = p['B3'].value, p['B4'].value, p['B5'].value    # 快赔计件: 17/15/12
B8  = p['B8'].value  or 0.07    # 快赔组长管理绩效%
B9  = p['B9'].value  or 0.0009  # 重案减损提成%
B10 = p['B10'].value or 0.0001  # 重案组长减损管理%
B11 = p['B11'].value or 3       # 结案人单价
B12 = p['B12'].value or 3       # 调度人单价
B13 = p['B13'].value or 4000   # 未决摊赔组长绩效基数
B13 = 4000  # 方案B — Excel待更新后删除此行
B47 = p['B47'].value or 5000    # 减损上限
B48 = p['B48'].value or 0.4     # 转换系数
B49 = p['B49'].value or 1000    # 管理绩效上限

print(f'参数: B47减损上限={B47}, B48转换={B48}, B49管理绩效上限={B49}')
print(f'      B13未决绩效基数={B13}')

# ── 月度数据 ──
ms = wb['月度数据录入']
emps = []
for r in range(4, 14):
    name = ms.cell(r, 2).value or ms.cell(r, 1).value or f'R{r}'
    role = ms.cell(r, 2).value or ''
    e = {'row': r, 'name': name, 'role': role}
    for c, k in [(3,'C'),(4,'D15'),(5,'E30'),(6,'F30'),(7,'Gsc'),(8,'Hca'),
                  (9,'Ijs'),(10,'Jjsr'),(11,'Ktsn'),(12,'Ltsj'),(13,'Mcc'),
                  (14,'Nla'),(15,'Okpi'),(16,'Prb'),(17,'Qrk')]:
        v = ms.cell(r, c).value
        e[k] = v if v is not None else 0
    emps.append(e)
wb.close()

# ── 底薪 ──
底薪 = {'快赔组员':3500,'快赔组长':4000,'重案组员':3500,'重案组长':4000,
        '结案人':3500,'调度人':3500,'未决摊赔组长':4000,'未决清理':3500}
for e in emps:
    e['底'] = 底薪.get(e['role'], 3500)

# ── 公式 (严格对齐Excel) ──

# K系数: IF(O>=80, ROUND(1+(O-80)/100,2), IF(O>=60, ROUND(0.8+(O-60)/100,2), 0.8))
def k_coef(o):
    if o >= 80: return round(1 + (o - 80) / 100, 2)
    if o >= 60: return round(0.8 + (o - 60) / 100, 2)
    return 0.8

# K系数_陈佳鹏: =ROUND(O/100, 2)
def k_cjp(o):
    return round(o / 100, 2)

# P系数 (快赔/重案阶梯, ROUND 2位)
def p_coef(e, role):
    if role in ('重案组员', '重案组长'):
        j = e['Jjsr']
        if j < 30: return round(0.8, 2)
        if j < 40: return round(1.0, 2)
        if j < 60: return round(1.1, 2)
        return round(1.2, 2)
    elif role in ('快赔组员', '快赔组长'):
        n = e['Nla']; c = e['C']
        if n and n > 0:
            ratio = c / n
            if ratio < 1: return round(0.8, 2)
            if ratio < 1.2: return round(1.0, 2)
            if ratio < 1.5: return round(1.1, 2)
            return round(1.2, 2)
# P系数_陈佳鹏: IF(O<60,0.8,IF(O<=80,1,1+(O-80)*0.005))
def p_cjp(o):
    if o < 60: return 0.8
    if o <= 80: return 1.0
    return round(1.0 + (o - 80) * 0.005, 3)

# D基数
def d_base(e):
    role = e['role']
    if role in ('快赔组员', '快赔组长'):
        return e['D15'] * B3 + e['E30'] * B4 + e['F30'] * B5
    elif role in ('重案组员', '重案组长'):
        return min(e['Ijs'] / B48 * B9, B47)
    elif role == '结案人':
        return e['C'] * B11
    elif role == '调度人':
        return e['Nla'] * B12
    elif role == '未决摊赔组长':
        return 3000
    return 0

# G管理绩效
def g_mgmt(e, d_vals, row_to_emp):
    role = e['role']; r = e['row']
    if role == '快赔组长':
        # 孙霞 row7: MIN((D4+D5+D6)*B8, B49)
        total = d_vals[4] + d_vals[5] + d_vals[6]
        return min(total * B8, B49)
    elif role == '重案组长':
        # 辛晋熙 row10: MIN((I8+I9)/B48*B10, B49)
        i8 = row_to_emp[8]['Ijs']; i9 = row_to_emp[9]['Ijs']
        return min((i8 + i9) / B48 * B10, B49)
    return 0

# I投诉扣罚: =K*100 + L*200
def i_complaint(e):
    return e['Ktsn'] * 100 + e['Ltsj'] * 200

# J质检扣罚: =IF(C>0, IF(M/C>0.12, H*0.05, IF(M/C>0.08, H*0.03, 0)), 0)
def j_quality(c, m, h):
    if c is None or c == 0: return 0
    rate = m / c
    if rate > 0.12: return h * 0.05
    if rate > 0.08: return h * 0.03
    return 0

# K排名奖: =IF(RANK(O,$O$4:$O$13)=1, 500, 0)
def k_rank(o, all_o):
    rank1 = max(all_o)
    return 500 if o == rank1 else 0

# L连带扣罚
def l_lian(e, row_to_emp):
    role = e['role']; r = e['row']
    if role == '快赔组长':
        # 孙霞: =(K4+K5+K6+L4+L5+L6)*50
        rows = [4, 5, 6]
        total = sum(row_to_emp[r]['Ktsn'] + row_to_emp[r]['Ltsj'] for r in rows)
        return total * 50
    elif role == '重案组长':
        # 辛晋熙: =(K8+K9+L8+L9)*50
        rows = [8, 9]
        total = sum(row_to_emp[r]['Ktsn'] + row_to_emp[r]['Ltsj'] for r in rows)
        return total * 50
    return 0

# ── 计算 ──
row_to_emp = {e['row']: e for e in emps}
d_vals = {e['row']: d_base(e) for e in emps}

# 先算H (绩效) 因为J需要H
h_vals = {}
for e in emps:
    r = e['row']; role = e['role']
    d = d_vals[r]; g = g_mgmt(e, d_vals, row_to_emp)
    k = k_cjp(e['Okpi']) if role == '未决摊赔组长' else k_coef(e['Okpi'])
    p = p_coef(e, role) if role not in ('结案人','调度人','未决摊赔组长','未决清理') else 1
    
    if role == '未决摊赔组长':
        # H = MIN(B13 * P, 5000) * K   (B13=4000, P分段)
        p_c = p_cjp(e['Okpi'])
        h = min(B13 * p_c, 5000) * k
    elif role in ('快赔组长', '重案组长'):
        # 组长: H = MIN(D*P + G, 5000) * K
        h = min(d * p + g, 5000) * k
    else:
        h = min(d + g, 5000) * p * k
    h_vals[r] = h

# 排名
all_o = [e['Okpi'] for e in emps]

# 打印
print(f'\n{"姓名":<8} {"岗位":<10} {"底薪":>5} {"D基数":>8} {"P系":>5} {"K系":>5} {"管G":>7} {"绩效H":>8} {"-投诉":>6} {"-质检":>7} {"+排名":>6} {"-连带":>6} {"实发M":>8}')
print('-' * 110)

totals = {'底薪':0, '绩效':0, '实发':0, '投诉':0, '质检':0, '排名':0, '连带':0}
for e in emps:
    r = e['row']; role = e['role']; o = e['Okpi']
    d = d_vals[r]; g = g_mgmt(e, d_vals, row_to_emp)
    h = h_vals[r]
    k = k_cjp(o) if role == '未决摊赔组长' else k_coef(o)
    if role == '未决摊赔组长':
        p = p_cjp(o)
    elif role not in ('结案人','调度人','未决清理'):
        p = p_coef(e, role)
    else:
        p = 1
    
    i_v = round(i_complaint(e), 2)
    j_v = round(j_quality(e['C'], e['Mcc'], h), 2)
    k_v = k_rank(o, all_o)
    l_v = round(l_lian(e, row_to_emp), 2)
    
    m_v = e['底'] + h - i_v - j_v + k_v + 0 - l_v  # N补贴=0
    
    print(f'{e["name"]:<8} {role:<10} {e["底"]:>5.0f} {d:>8.0f} {p:>5.2f} {k:>5.2f} {g:>7.0f} {h:>8.0f} {i_v:>6.0f} {j_v:>7.0f} {k_v:>6.0f} {l_v:>6.0f} {m_v:>8.0f}')
    
    totals['底薪'] += e['底']
    totals['绩效'] += h
    totals['实发'] += m_v
    totals['投诉'] += i_v
    totals['质检'] += j_v
    totals['排名'] += k_v
    totals['连带'] += l_v

print('-' * 110)
print(f'{"合计(10人)":<18} {totals["底薪"]:>5.0f} {"":>8} {"":>5} {"":>5} {"":>7} {totals["绩效"]:>8.0f} {totals["投诉"]:>6.0f} {totals["质检"]:>7.0f} {totals["排名"]:>6.0f} {totals["连带"]:>6.0f} {totals["实发"]:>8.0f}')

# 邹倩文
zwf = 3500 + 1500
print(f'\n邹倩文(未决清理): 底薪3500 + 固定绩效1500 = {zwf}')
total_11 = totals['实发'] + zwf
print(f'11人总计: {total_11:.0f}')
print(f'11人人均: {total_11/11:.0f}')
