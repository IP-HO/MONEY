# -*- coding: utf-8 -*-
"""全面对比三个文件对的详细差异"""

import os
import json
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from docx import Document
from docx.shared import Inches, Pt, RGBColor

BASE_DIR = r"D:\AppGallery\trae\项目\薪资项目"

def cell_key(cell):
    """返回单元格的列字母+行号作为key"""
    return f"{get_column_letter(cell.column)}{cell.row}"

def compare_excel_salary_model():
    """对比Excel薪酬模型：修改版 vs 最终版"""
    print("=" * 80)
    print("【1】顺丰理赔项目Excel薪酬模型 对比")
    print("=" * 80)
    
    modified_path = os.path.join(BASE_DIR, "顺丰理赔项目Excel薪酬模型（修改）_新.xlsx")
    original_path = os.path.join(BASE_DIR, "顺丰理赔项目Excel薪酬模型（最终版）_新.xlsx")
    
    wb_m = load_workbook(modified_path, data_only=False)   # 保留公式
    wb_o = load_workbook(original_path, data_only=False)
    wb_mv = load_workbook(modified_path, data_only=True)   # 保留计算值
    wb_ov = load_workbook(original_path, data_only=True)
    
    sheets_m = set(wb_m.sheetnames)
    sheets_o = set(wb_o.sheetnames)
    
    all_diffs = []
    
    # 检查sheet名称差异
    only_m = sheets_m - sheets_o
    only_o = sheets_o - sheets_m
    if only_m:
        print(f"\n[Sheet差异] 仅修改版有的Sheet: {only_m}")
        all_diffs.append(f"仅修改版有的Sheet: {only_m}")
    if only_o:
        print(f"[Sheet差异] 仅原版有的Sheet: {only_o}")
        all_diffs.append(f"仅原版有的Sheet: {only_o}")
    
    common = sheets_m & sheets_o
    print(f"共同Sheet: {common}")
    
    for sname in sorted(common):
        print(f"\n{'='*60}")
        print(f"  Sheet: 【{sname}】")
        print(f"{'='*60}")
        
        ws_m = wb_m[sname]
        ws_o = wb_o[sname]
        ws_mv = wb_mv[sname]
        ws_ov = wb_ov[sname]
        
        mr_m = ws_m.max_row or 0
        mc_m = ws_m.max_column or 0
        mr_o = ws_o.max_row or 0
        mc_o = ws_o.max_column or 0
        
        max_row = max(mr_m, mr_o)
        max_col = max(mc_m, mc_o)
        
        if mr_m != mr_o or mc_m != mc_o:
            print(f"  [维度差异] 修改版: {mr_m}行 x {mc_m}列, 原版: {mr_o}行 x {mc_o}列")
            all_diffs.append(f"Sheet[{sname}] 维度差异: 修改版 {mr_m}x{mc_m}, 原版 {mr_o}x{mc_o}")
        
        sheet_diffs = []
        
        for r in range(1, max_row + 1):
            for c in range(1, max_col + 1):
                cell_m = ws_m.cell(row=r, column=c)
                cell_o = ws_o.cell(row=r, column=c)
                cell_mv = ws_mv.cell(row=r, column=c)
                cell_ov = ws_ov.cell(row=r, column=c)
                
                val_m = cell_m.value
                val_o = cell_o.value
                val_mv = cell_mv.value
                val_ov = cell_ov.value
                
                # 空值归一化：None vs "" vs 0
                def normalize(v):
                    if v is None:
                        return None
                    if isinstance(v, str) and v.strip() == "":
                        return None
                    if isinstance(v, (int, float)):
                        # 容忍微小浮点差异
                        return round(v, 10)
                    return v
                
                n_val_m = normalize(val_m)
                n_val_o = normalize(val_o)
                n_val_mv = normalize(val_mv)
                n_val_ov = normalize(val_ov)
                
                is_formula_m = isinstance(val_m, str) and str(val_m).startswith("=")
                is_formula_o = isinstance(val_o, str) and str(val_o).startswith("=")
                
                changed = False
                change_type = ""
                detail = ""
                
                # 情况1: 公式不同
                if is_formula_m or is_formula_o:
                    if val_m != val_o:
                        changed = True
                        change_type = "公式差异"
                        detail = f"修改版公式={val_m}, 原版公式={val_o}"
                # 情况2: 值不同
                elif n_val_m != n_val_o:
                    changed = True
                    change_type = "值差异"
                    detail = f"修改版值={n_val_m}, 原版值={n_val_o}"
                # 情况3: 一个是公式，一个不是
                if is_formula_m != is_formula_o:
                    changed = True
                    change_type = "公式/值类型差异"
                    detail = f"修改版={'公式' if is_formula_m else '值'}={val_m}, 原版={'公式' if is_formula_o else '值'}={val_o}"
                
                # 也检查计算后的值
                if not changed and n_val_mv != n_val_ov and n_val_m == n_val_o:
                    # 公式相同但计算结果不同（可能引用的数据不同）
                    changed = True
                    change_type = "计算结果差异"
                    detail = f"公式相同({val_m})，但计算结果不同: 修改版={n_val_mv}, 原版={n_val_ov}"
                
                if changed:
                    cell_ref = cell_key(cell_m)
                    sheet_diffs.append(f"      {cell_ref}: [{change_type}] {detail}")
        
        if sheet_diffs:
            print(f"  共 {len(sheet_diffs)} 处差异:")
            for d in sheet_diffs:
                print(d)
            all_diffs.extend(sheet_diffs)
        else:
            print(f"  ✓ 无差异")
    
    print(f"\n\n{'='*80}")
    print(f"Excel薪酬模型总差异数: {len([d for d in all_diffs if not d.startswith('仅') and not '维度差异' in d])}")
    print(f"{'='*80}")
    
    return all_diffs


def compare_excel_huibao():
    """对比汇报表：修改版 vs 原版"""
    print("\n\n")
    print("=" * 80)
    print("【2】薪酬绩效汇报表 对比")
    print("=" * 80)
    
    modified_path = os.path.join(BASE_DIR, "薪酬绩效汇报表修改.xlsx")
    original_path = os.path.join(BASE_DIR, "薪酬绩效汇报表.xlsx")
    
    wb_m = load_workbook(modified_path, data_only=False)
    wb_o = load_workbook(original_path, data_only=False)
    wb_mv = load_workbook(modified_path, data_only=True)
    wb_ov = load_workbook(original_path, data_only=True)
    
    sheets_m = set(wb_m.sheetnames)
    sheets_o = set(wb_o.sheetnames)
    
    print(f"修改版Sheet: {sheets_m}")
    print(f"原版Sheet: {sheets_o}")
    
    all_diffs = []
    
    only_m = sheets_m - sheets_o
    only_o = sheets_o - sheets_m
    if only_m:
        print(f"\n[Sheet差异] 仅修改版有的Sheet: {only_m}")
        all_diffs.append(f"仅修改版有的Sheet: {only_m}")
    if only_o:
        print(f"[Sheet差异] 仅原版有的Sheet: {only_o}")
        all_diffs.append(f"仅原版有的Sheet: {only_o}")
    
    common = sheets_m & sheets_o
    
    for sname in sorted(common, key=lambda x: (x not in sheets_m, x not in sheets_o, x)):
        print(f"\n{'='*60}")
        print(f"  Sheet: 【{sname}】")
        print(f"{'='*60}")
        
        ws_m = wb_m[sname]
        ws_o = wb_o[sname]
        ws_mv = wb_mv[sname]
        ws_ov = wb_ov[sname]
        
        mr_m = ws_m.max_row or 0
        mc_m = ws_m.max_column or 0
        mr_o = ws_o.max_row or 0
        mc_o = ws_o.max_column or 0
        
        max_row = max(mr_m, mr_o)
        max_col = max(mc_m, mc_o)
        
        if mr_m != mr_o or mc_m != mc_o:
            print(f"  [维度差异] 修改版: {mr_m}行 x {mc_m}列, 原版: {mr_o}行 x {mc_o}列")
            all_diffs.append(f"Sheet[{sname}] 维度差异: 修改版 {mr_m}x{mc_m}, 原版 {mr_o}x{mc_o}")
        
        sheet_diffs = []
        
        for r in range(1, max_row + 1):
            for c in range(1, max_col + 1):
                cell_m = ws_m.cell(row=r, column=c)
                cell_o = ws_o.cell(row=r, column=c)
                cell_mv = ws_mv.cell(row=r, column=c)
                cell_ov = ws_ov.cell(row=r, column=c)
                
                val_m = cell_m.value
                val_o = cell_o.value
                val_mv = cell_mv.value
                val_ov = cell_ov.value
                
                def normalize(v):
                    if v is None:
                        return None
                    if isinstance(v, str) and v.strip() == "":
                        return None
                    if isinstance(v, (int, float)):
                        return round(v, 10)
                    return v
                
                n_val_m = normalize(val_m)
                n_val_o = normalize(val_o)
                n_val_mv = normalize(val_mv)
                n_val_ov = normalize(val_ov)
                
                is_formula_m = isinstance(val_m, str) and str(val_m).startswith("=")
                is_formula_o = isinstance(val_o, str) and str(val_o).startswith("=")
                
                changed = False
                change_type = ""
                detail = ""
                
                if is_formula_m or is_formula_o:
                    if val_m != val_o:
                        changed = True
                        change_type = "公式差异"
                        detail = f"修改版公式={val_m}, 原版公式={val_o}"
                elif n_val_m != n_val_o:
                    changed = True
                    change_type = "值差异"
                    detail = f"修改版值={n_val_m}, 原版值={n_val_o}"
                
                if is_formula_m != is_formula_o:
                    changed = True
                    change_type = "公式/值类型差异"
                    detail = f"修改版={'公式' if is_formula_m else '值'}={val_m}, 原版={'公式' if is_formula_o else '值'}={val_o}"
                
                if not changed and n_val_mv != n_val_ov and n_val_m == n_val_o:
                    changed = True
                    change_type = "计算结果差异"
                    detail = f"公式相同({val_m})，但计算结果不同: 修改版={n_val_mv}, 原版={n_val_ov}"
                
                if changed:
                    cell_ref = cell_key(cell_m)
                    sheet_diffs.append(f"      {cell_ref}: [{change_type}] {detail}")
        
        if sheet_diffs:
            print(f"  共 {len(sheet_diffs)} 处差异:")
            for d in sheet_diffs:
                print(d)
            all_diffs.extend(sheet_diffs)
        else:
            print(f"  ✓ 无差异")
    
    print(f"\n\n{'='*80}")
    print(f"汇报表总差异数: {len([d for d in all_diffs if not d.startswith('仅') and not '维度差异' in d])}")
    print(f"{'='*80}")
    
    return all_diffs


def compare_docx():
    """对比Word文档：修改版 vs v3"""
    print("\n\n")
    print("=" * 80)
    print("【3】顺丰理赔团队薪资绩效考核方案 Word文档 对比")
    print("=" * 80)
    
    modified_path = os.path.join(BASE_DIR, "顺丰理赔团队薪资绩效考核方案（2026版）_修改.docx")
    original_path = os.path.join(BASE_DIR, "顺丰理赔团队薪资绩效考核方案（2026版）_v3.docx")
    
    doc_m = Document(modified_path)
    doc_o = Document(original_path)
    
    all_diffs = []
    
    # 1. 对比段落文字
    print(f"\n{'='*60}")
    print("  段落文字对比")
    print(f"{'='*60}")
    
    max_para = max(len(doc_m.paragraphs), len(doc_o.paragraphs))
    para_diffs = 0
    
    for i in range(max_para):
        text_m = doc_m.paragraphs[i].text if i < len(doc_m.paragraphs) else "(缺失)"
        text_o = doc_o.paragraphs[i].text if i < len(doc_o.paragraphs) else "(缺失)"
        
        if text_m != text_o:
            para_diffs += 1
            diff_msg = f"  段落 {i+1}:"
            if text_m == "(缺失)":
                diff_msg += f" 修改版缺失此段落 | 原版: {text_o[:200]}"
            elif text_o == "(缺失)":
                diff_msg += f" 原版缺失此段落 | 修改版: {text_m[:200]}"
            else:
                diff_msg += f"\n      修改版: {text_m[:300]}\n      原版: {text_o[:300]}"
            
            # 检查样式差异
            if i < len(doc_m.paragraphs) and i < len(doc_o.paragraphs):
                style_m = doc_m.paragraphs[i].style.name if doc_m.paragraphs[i].style else "None"
                style_o = doc_o.paragraphs[i].style.name if doc_o.paragraphs[i].style else "None"
                if style_m != style_o:
                    diff_msg += f"\n      [样式差异] 修改版:{style_m}, 原版:{style_o}"
            
            all_diffs.append(diff_msg)
            print(diff_msg)
    
    if para_diffs == 0:
        print("  ✓ 段落文字无差异")
    else:
        print(f"  共 {para_diffs} 处段落差异")
    
    # 2. 对比表格
    print(f"\n{'='*60}")
    print("  表格内容对比")
    print(f"{'='*60}")
    
    max_tables = max(len(doc_m.tables), len(doc_o.tables))
    table_diffs = 0
    
    for ti in range(max_tables):
        table_m = doc_m.tables[ti] if ti < len(doc_m.tables) else None
        table_o = doc_o.tables[ti] if ti < len(doc_o.tables) else None
        
        if table_m is None:
            print(f"  表格 {ti+1}: 修改版缺失此表格")
            all_diffs.append(f"表格 {ti+1}: 修改版缺失此表格")
            table_diffs += 1
            continue
        if table_o is None:
            print(f"  表格 {ti+1}: 原版缺失此表格")
            all_diffs.append(f"表格 {ti+1}: 原版缺失此表格")
            table_diffs += 1
            continue
        
        print(f"\n  --- 表格 {ti+1} (修改版: {len(table_m.rows)}行 x {len(table_m.columns)}列, "
              f"原版: {len(table_o.rows)}行 x {len(table_o.columns)}列) ---")
        
        if len(table_m.rows) != len(table_o.rows):
            print(f"    [行数差异] 修改版:{len(table_m.rows)}, 原版:{len(table_o.rows)}")
            all_diffs.append(f"表格 {ti+1} 行数差异: 修改版{len(table_m.rows)}, 原版{len(table_o.rows)}")
        if len(table_m.columns) != len(table_o.columns):
            print(f"    [列数差异] 修改版:{len(table_m.columns)}, 原版:{len(table_o.columns)}")
            all_diffs.append(f"表格 {ti+1} 列数差异: 修改版{len(table_m.columns)}, 原版{len(table_o.columns)}")
        
        max_rows = max(len(table_m.rows), len(table_o.rows))
        max_cols = max(len(table_m.columns), len(table_o.columns))
        
        this_table_diffs = 0
        for r in range(max_rows):
            for c in range(max_cols):
                try:
                    cell_m = table_m.cell(r, c).text if r < len(table_m.rows) and c < len(table_m.columns) else "(空)"
                except Exception:
                    cell_m = "(出错)"
                try:
                    cell_o = table_o.cell(r, c).text if r < len(table_o.rows) and c < len(table_o.columns) else "(空)"
                except Exception:
                    cell_o = "(出错)"
                
                if cell_m.strip() != cell_o.strip():
                    this_table_diffs += 1
                    diff_msg = f"    表格{ti+1} [{r+1},{c+1}]: 修改版='{cell_m.strip()[:100]}' | 原版='{cell_o.strip()[:100]}'"
                    print(diff_msg)
                    all_diffs.append(diff_msg)
        
        if this_table_diffs == 0:
            print(f"    ✓ 表格内容无差异")
        else:
            print(f"    共 {this_table_diffs} 处单元格差异")
            table_diffs += this_table_diffs
    
    if table_diffs == 0:
        print("  ✓ 所有表格无差异")
    
    # 3. 对比文档样式/页眉页脚
    print(f"\n{'='*60}")
    print("  文档结构和样式对比")
    print(f"{'='*60}")
    
    # Check sections
    for si in range(max(len(doc_m.sections), len(doc_o.sections))):
        if si < len(doc_m.sections) and si < len(doc_o.sections):
            sec_m = doc_m.sections[si]
            sec_o = doc_o.sections[si]
            
            # 页面设置
            if sec_m.page_width != sec_o.page_width:
                print(f"  节{si+1} 页面宽度不同: 修改版={sec_m.page_width}, 原版={sec_o.page_width}")
                all_diffs.append(f"节{si+1} 页面宽度不同")
            if sec_m.page_height != sec_o.page_height:
                print(f"  节{si+1} 页面高度不同: 修改版={sec_m.page_height}, 原版={sec_o.page_height}")
                all_diffs.append(f"节{si+1} 页面高度不同")
            
            # 页边距
            for margin in ['top_margin', 'bottom_margin', 'left_margin', 'right_margin']:
                val_m = getattr(sec_m, margin, None)
                val_o = getattr(sec_o, margin, None)
                if val_m != val_o:
                    print(f"  节{si+1} {margin}不同: 修改版={val_m}, 原版={val_o}")
                    all_diffs.append(f"节{si+1} {margin}不同")
    
    # 检查页眉页脚
    for si in range(max(len(doc_m.sections), len(doc_o.sections))):
        if si < len(doc_m.sections) and si < len(doc_o.sections):
            for part in ['header', 'footer']:
                try:
                    hf_m = getattr(doc_m.sections[si], part, None)
                    hf_o = getattr(doc_o.sections[si], part, None)
                    if hf_m and hf_o:
                        text_m = "".join([p.text for p in hf_m.paragraphs]) if hasattr(hf_m, 'paragraphs') else ""
                        text_o = "".join([p.text for p in hf_o.paragraphs]) if hasattr(hf_o, 'paragraphs') else ""
                        if text_m != text_o:
                            print(f"  节{si+1} {part}文字不同: 修改版='{text_m[:100]}' | 原版='{text_o[:100]}'")
                            all_diffs.append(f"节{si+1} {part}文字不同")
                except Exception:
                    pass
    
    # 检查字体/格式差异
    print(f"\n  --- 段落格式差异（前50段）---")
    format_diffs = 0
    limit = min(50, max(len(doc_m.paragraphs), len(doc_o.paragraphs)))
    for i in range(limit):
        if i < len(doc_m.paragraphs) and i < len(doc_o.paragraphs):
            p_m = doc_m.paragraphs[i]
            p_o = doc_o.paragraphs[i]
            
            # 对齐方式
            align_m = p_m.alignment
            align_o = p_o.alignment
            if align_m != align_o:
                print(f"    段落{i+1} 对齐不同: 修改版={align_m}, 原版={align_o}")
                all_diffs.append(f"段落{i+1} 对齐不同")
                format_diffs += 1
            
            # 检查run级别的字体
            if p_m.runs and p_o.runs and len(p_m.runs) == len(p_o.runs):
                for ri in range(len(p_m.runs)):
                    r_m = p_m.runs[ri]
                    r_o = p_o.runs[ri]
                    if r_m.text != r_o.text:
                        continue  # 文字差异已经报告过了
                    font_m = r_m.font
                    font_o = r_o.font
                    
                    font_changes = []
                    if font_m.name != font_o.name:
                        font_changes.append(f"字体名:{font_m.name} vs {font_o.name}")
                    if font_m.size != font_o.size:
                        font_changes.append(f"字号:{font_m.size} vs {font_o.size}")
                    if font_m.bold != font_o.bold:
                        font_changes.append(f"加粗:{font_m.bold} vs {font_o.bold}")
                    if font_m.italic != font_o.italic:
                        font_changes.append(f"斜体:{font_m.italic} vs {font_o.italic}")
                    if font_m.underline != font_o.underline:
                        font_changes.append(f"下划线:{font_m.underline} vs {font_o.underline}")
                    
                    if font_changes:
                        print(f"    段落{i+1} run{ri} 字体不同: {'; '.join(font_changes)}")
                        all_diffs.append(f"段落{i+1} run{ri} 字体不同: {'; '.join(font_changes)}")
                        format_diffs += 1
    
    if format_diffs == 0:
        print("    ✓ 前50段段落格式无差异")
    
    print(f"\n\n{'='*80}")
    total_docx_diffs = len(all_diffs) - len([d for d in all_diffs if d.startswith("Sheet") or d.startswith("仅") or "维度差异" in d])
    print(f"Word文档总差异条目数: {len(all_diffs)}")
    print(f"{'='*80}")
    
    return all_diffs


# ===== 主流程 =====
if __name__ == "__main__":
    print("开始全面对比...")
    print(f"时间: {__import__('datetime').datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print()
    
    # 1. Excel薪酬模型
    excel_model_diffs = compare_excel_salary_model()
    
    # 2. 汇报表
    huibao_diffs = compare_excel_huibao()
    
    # 3. Word文档
    docx_diffs = compare_docx()
    
    # 汇总
    print("\n\n")
    print("#" * 80)
    print("#  汇总")
    print("#" * 80)
    
    model_count = len([d for d in excel_model_diffs if type(d) == str and not d.startswith("仅") and "维度差异" not in d])
    huibao_count = len([d for d in huibao_diffs if type(d) == str and not d.startswith("仅") and "维度差异" not in d])
    # docx_diffs already counted
    
    print(f"\nExcel薪酬模型差异: {model_count} 处")
    print(f"汇报表差异: {huibao_count} 处")
    print(f"Word文档差异: {len(docx_diffs)} 条")
    print(f"\n总计差异条目: {model_count + huibao_count + len(docx_diffs)}")
    
    # 保存结果到文件
    output_path = os.path.join(BASE_DIR, "对比结果.txt")
    with open(output_path, "w", encoding="utf-8") as f:
        f.write("=" * 80 + "\n")
        f.write("全面对比结果\n")
        f.write(f"时间: {__import__('datetime').datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
        f.write("=" * 80 + "\n\n")
        
        f.write("-" * 40 + "\n")
        f.write("【1】Excel薪酬模型对比\n")
        f.write("-" * 40 + "\n")
        for d in excel_model_diffs:
            if type(d) == str:
                f.write(d + "\n")
            else:
                f.write(str(d) + "\n")
        
        f.write("\n" + "-" * 40 + "\n")
        f.write("【2】汇报表对比\n")
        f.write("-" * 40 + "\n")
        for d in huibao_diffs:
            if type(d) == str:
                f.write(d + "\n")
            else:
                f.write(str(d) + "\n")
        
        f.write("\n" + "-" * 40 + "\n")
        f.write("【3】Word文档对比\n")
        f.write("-" * 40 + "\n")
        for d in docx_diffs:
            if type(d) == str:
                f.write(d + "\n")
            else:
                f.write(str(d) + "\n")
    
    print(f"\n详细对比结果已保存至: {output_path}")
