#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
SourceToDoc - C++ 소스 분석 기반 SDD 문서 자동 생성 도구

사용법:
    py source_to_doc.py <프로젝트_소스_폴더> [옵션]

옵션:
    --plan-dir   SourceToDoc_Plan 폴더 경로 (기본: 스크립트와 같은 위치)
    --output-dir 출력 폴더 경로 (기본: ./output)
    --csci-name  CSCI 이름 (Excel에서 읽어오지 못할 경우 사용)
"""

import os
import re
import sys
import argparse
from datetime import datetime
import openpyxl
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from copy import deepcopy

DEFAULT_FOLDER = 'Default'   # 매핑 불가 파일의 대상 폴더명


# ============================================================
# 유틸리티
# ============================================================

def set_cell_shading(cell, fill_color):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), fill_color)
    existing = tcPr.find(qn('w:shd'))
    if existing is not None:
        tcPr.remove(existing)
    tcPr.append(shd)


def set_cell_vAlign(cell, align='center'):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    vAlign = OxmlElement('w:vAlign')
    vAlign.set(qn('w:val'), align)
    existing = tcPr.find(qn('w:vAlign'))
    if existing is not None:
        tcPr.remove(existing)
    tcPr.append(vAlign)


def set_cell_width(cell, width_dxa):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcW = OxmlElement('w:tcW')
    tcW.set(qn('w:w'), str(width_dxa))
    tcW.set(qn('w:type'), 'dxa')
    existing = tcPr.find(qn('w:tcW'))
    if existing is not None:
        tcPr.remove(existing)
    tcPr.append(tcW)


def add_grid_span(cell, span):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcW = tcPr.find(qn('w:tcW'))
    gs = OxmlElement('w:gridSpan')
    gs.set(qn('w:val'), str(span))
    existing = tcPr.find(qn('w:gridSpan'))
    if existing is not None:
        tcPr.remove(existing)
    if tcW is not None:
        tcW.addnext(gs)
    else:
        tcPr.insert(0, gs)


def remove_extra_cells(row, keep_count):
    tr = row._tr
    tcs = tr.findall(qn('w:tc'))
    for tc in tcs[keep_count:]:
        tr.remove(tc)


def set_table_borders(table, outer_sz=12, inner_sz=6):
    tbl = table._tbl
    tblPr = tbl.find(qn('w:tblPr'))
    if tblPr is None:
        tblPr = OxmlElement('w:tblPr')
        tbl.insert(0, tblPr)
    tblBorders = OxmlElement('w:tblBorders')
    for side in ['top', 'left', 'bottom', 'right']:
        el = OxmlElement(f'w:{side}')
        el.set(qn('w:val'), 'single')
        el.set(qn('w:sz'), str(outer_sz))
        el.set(qn('w:space'), '0')
        el.set(qn('w:color'), 'auto')
        tblBorders.append(el)
    for side in ['insideH', 'insideV']:
        el = OxmlElement(f'w:{side}')
        el.set(qn('w:val'), 'single')
        el.set(qn('w:sz'), str(inner_sz))
        el.set(qn('w:space'), '0')
        el.set(qn('w:color'), 'auto')
        tblBorders.append(el)
    existing = tblPr.find(qn('w:tblBorders'))
    if existing is not None:
        tblPr.remove(existing)
    tblPr.append(tblBorders)


def set_table_layout_fixed(table):
    tbl = table._tbl
    tblPr = tbl.find(qn('w:tblPr'))
    if tblPr is None:
        tblPr = OxmlElement('w:tblPr')
        tbl.insert(0, tblPr)
    layout = OxmlElement('w:tblLayout')
    layout.set(qn('w:type'), 'fixed')
    existing = tblPr.find(qn('w:tblLayout'))
    if existing is not None:
        tblPr.remove(existing)
    tblPr.append(layout)


def set_table_col_widths(table, widths_dxa):
    tbl = table._tbl
    tblGrid = tbl.find(qn('w:tblGrid'))
    if tblGrid is None:
        tblGrid = OxmlElement('w:tblGrid')
        tbl.insert(1, tblGrid)
    else:
        for gc in tblGrid.findall(qn('w:gridCol')):
            tblGrid.remove(gc)
    for w in widths_dxa:
        gc = OxmlElement('w:gridCol')
        gc.set(qn('w:w'), str(w))
        tblGrid.append(gc)


def set_para_style(paragraph, doc, style_name):
    try:
        paragraph.style = doc.styles[style_name]
    except KeyError:
        pass


def set_cell_text(cell, doc, text, style_name, shading=None):
    p = cell.paragraphs[0]
    p.clear()
    p.add_run(text)
    set_para_style(p, doc, style_name)
    if shading:
        set_cell_shading(cell, shading)
    set_cell_vAlign(cell)


# ============================================================
# 1. CSCI 구조 파싱
# ============================================================

def parse_csci_structure(excel_path):
    """
    CSCI 구조 Excel 파일 파싱.
    Returns:
        csci_map  : {req_id: {'csci', 'csc', 'csu'}}
        csci_name : CSCI 이름 문자열
        all_csu_keys : {(csc, csu), ...}  ← CSCI 구조에 정의된 전체 CSU 집합
    """
    wb = openpyxl.load_workbook(excel_path)
    ws = wb.active

    csci_name = ws.title

    # 열 A 에서 CSCI 이름 탐색 (헤더 위 행)
    for row in ws.iter_rows(max_row=5):
        val = row[0].value
        if val and str(val).strip() not in ('', 'CSC', 'CSU', '요구사항식별자'):
            csci_name = str(val).strip()
            break

    csci_map = {}
    all_csu_keys = set()
    csc_cur = ''
    csu_cur = ''
    header_found = False

    for row in ws.iter_rows():
        sv = [str(c.value).strip() if c.value else '' for c in row]

        if 'CSC' in sv:
            header_found = True
            continue
        if not header_found:
            continue
        if all(not v for v in sv):
            continue

        if len(sv) >= 2 and sv[1]:
            csc_cur = sv[1]
        if len(sv) >= 3 and sv[2]:
            csu_cur = sv[2]

        # CSC/CSU 쌍 등록 (요구사항 없어도)
        if csc_cur and csu_cur:
            all_csu_keys.add((csc_cur, csu_cur))

        if len(sv) >= 4 and sv[3]:
            req_id = sv[3]
            csci_map[req_id] = {
                'csci': csci_name,
                'csc': csc_cur,
                'csu': csu_cur,
            }

    return csci_map, csci_name, all_csu_keys


# ============================================================
# 2. C++ 소스 파싱
# ============================================================

def read_cpp_file(path):
    for enc in ('euc-kr', 'cp949', 'utf-8', 'utf-8-sig'):
        try:
            with open(path, 'r', encoding=enc, errors='strict') as f:
                return f.read()
        except (UnicodeDecodeError, LookupError):
            continue
    with open(path, 'r', encoding='euc-kr', errors='replace') as f:
        return f.read()


def extract_req_ids(content):
    ids = re.findall(r'//\s*요구사항식별자\s*:\s*(\S+)', content)
    tags = re.findall(r'^//@\[([^\]]+)\]', content, re.MULTILINE)
    return ids, tags


def parse_function_blocks(cpp_content):
    func_info = {}
    blocks = re.findall(r'//#\[\s*ignore\s*(.*?)//#\]', cpp_content, re.DOTALL | re.IGNORECASE)
    for block in blocks:
        info = {}
        field_map = {
            '요구사항식별자': 'req_id',
            '파일명': 'filename',
            '함수명': 'func_name',
            '설명': 'description',
            '입력값': 'input',
            '리턴값': 'return_value',
            '비고': 'note',
        }
        all_keys = '|'.join(field_map.keys())
        for kor, eng in field_map.items():
            pat = rf'//\s*{kor}\s*:\s*(.*?)(?=//\s*(?:{all_keys})\s*:|\*{{4,}}|$)'
            m = re.search(pat, block, re.DOTALL)
            if m:
                lines = []
                for ln in m.group(1).split('\n'):
                    ln = ln.strip()
                    if ln.startswith('//'):
                        ln = ln[2:].strip()
                    if ln and not ln.startswith('*'):
                        lines.append(ln)
                info[eng] = '\n'.join(lines).strip()
        fname = info.get('func_name', '').strip()
        if fname:
            func_info[fname] = info
    return func_info


def extract_body_comment(cpp_content, func_name):
    pat = re.compile(
        rf'\w[\w\s*&:<>]*::{re.escape(func_name)}\s*\([^)]*\)\s*(?:const\s*)?\{{',
        re.DOTALL
    )
    m = pat.search(cpp_content)
    if not m:
        return ''
    body_start = cpp_content[m.end():m.end() + 3000]
    for cpat in [r'/\*\*(.*?)\*\*/', r'/\*(.*?)\*/']:
        cm = re.search(cpat, body_start, re.DOTALL)
        if cm:
            lines = [ln.strip().lstrip('*').strip() for ln in cm.group(1).strip().split('\n')]
            return '\n'.join(ln for ln in lines if ln)
    return ''


def parse_header_class(header_content):
    classes = []
    class_pat = re.compile(
        r'class\s+(\w+)(?:\s*:\s*(?:(?:public|protected|private)\s+[\w:]+\s*,?\s*)+)?\s*\{([^}]*)\}\s*;',
        re.DOTALL
    )
    for cm in class_pat.finditer(header_content):
        class_name = cm.group(1)
        body = cm.group(2)
        variables, functions = [], []
        access_sections = re.split(r'\b(public|protected|private)\s*:', body)
        cur_access = 'private'
        for part in access_sections:
            if part.strip() in ('public', 'protected', 'private'):
                cur_access = part.strip()
                continue
            for line in part.split('\n'):
                line = line.strip()
                if not line or line.startswith('//') or line in ('{', '}', '};'):
                    continue
                comment = ''
                cm2 = re.search(r'//+\s*(.+)$', line)
                if cm2:
                    comment = cm2.group(1).strip()
                    line = line[:cm2.start()].strip()
                line = line.rstrip(';').strip()
                if not line:
                    continue
                if '(' in line:
                    fm = re.match(
                        r'((?:(?:afx_msg|virtual|static|explicit|inline|override)\s+)*'
                        r'(?:[\w:*&<>\[\]~]+\s+)+?)(~?\w+)\s*\(([^)]*)\)',
                        line
                    )
                    if fm:
                        functions.append({
                            'access': cur_access,
                            'return_type': fm.group(1).strip(),
                            'name': fm.group(2).strip(),
                            'params': fm.group(3).strip(),
                            'description': comment,
                        })
                else:
                    vm = re.match(
                        r'([\w:*&<>\[\]]+(?:\s+[\w:*&<>\[\]]+)*)\s+(\w+)', line
                    )
                    if vm:
                        variables.append({
                            'access': cur_access,
                            'type': vm.group(1).strip(),
                            'name': vm.group(2).strip(),
                            'description': comment,
                        })
        classes.append({'name': class_name, 'variables': variables, 'functions': functions})
    return classes


def parse_source_pair(header_path, cpp_path=None):
    header_content = read_cpp_file(header_path)
    cpp_content = read_cpp_file(cpp_path) if cpp_path and os.path.exists(str(cpp_path)) else ''

    req_ids, file_tags = extract_req_ids(cpp_content or header_content)
    func_blocks = parse_function_blocks(cpp_content)
    classes = parse_header_class(header_content)

    for cls in classes:
        cls['req_ids'] = req_ids
        cls['file_tags'] = file_tags
        cls['header_file'] = os.path.basename(header_path)
        cls['cpp_file'] = os.path.basename(cpp_path) if cpp_path else ''
        for func in cls['functions']:
            fname = func['name']
            if fname in func_blocks:
                fb = func_blocks[fname]
                func['description'] = fb.get('description', func['description'])
                func['input_detail'] = fb.get('input', '')
                func['return_detail'] = fb.get('return_value', '')
                func['note'] = fb.get('note', '')
            else:
                func['input_detail'] = func.get('params', '')
                func['return_detail'] = ''
                func['note'] = ''
            func['processing'] = extract_body_comment(cpp_content, fname) if cpp_content else ''
    return classes


# ============================================================
# 3. 문서 생성
# ============================================================

LABEL_SHADING = 'D6D6D6'
COL_W = [1304, 3062, 1304, 3062]


def make_table_4col(doc):
    table = doc.add_table(rows=0, cols=4)
    set_table_borders(table)
    set_table_layout_fixed(table)
    set_table_col_widths(table, COL_W)
    return table


def add_header_row(table, doc, headers, col_widths=None):
    col_widths = col_widths or COL_W
    row = table.add_row()
    for i, (cell, text) in enumerate(zip(row.cells, headers)):
        set_cell_text(cell, doc, text, '05_도표내용_항목제목', LABEL_SHADING)
        set_cell_width(cell, col_widths[i])


def add_member_row(table, doc, kind, type_str, name, description):
    row = table.add_row()
    cells = row.cells
    set_cell_text(cells[0], doc, kind,        '05_도표내용_항목제목', LABEL_SHADING)
    set_cell_text(cells[1], doc, type_str,    '06_도표내용_본문')
    set_cell_text(cells[2], doc, name,        '06_도표내용_본문')
    set_cell_text(cells[3], doc, description, '06_도표내용_본문')
    for i, c in enumerate(cells):
        set_cell_width(c, COL_W[i])


def add_func_detail_table(doc, func, cpp_file):
    table = make_table_4col(doc)

    r0 = table.add_row()
    set_cell_text(r0.cells[0], doc, '기능', '05_도표내용_항목제목', LABEL_SHADING)
    set_cell_width(r0.cells[0], COL_W[0])
    set_cell_text(r0.cells[1], doc, func.get('description', ''), '06_도표내용_본문')
    add_grid_span(r0.cells[1], 3)
    set_cell_width(r0.cells[1], COL_W[1] + COL_W[2] + COL_W[3])
    remove_extra_cells(r0, 2)

    r1 = table.add_row()
    set_cell_text(r1.cells[0], doc, '함수명',    '05_도표내용_항목제목', LABEL_SHADING)
    set_cell_text(r1.cells[1], doc, f"{func['name']}()", '06_도표내용_본문')
    set_cell_text(r1.cells[2], doc, '소스파일명', '05_도표내용_항목제목', LABEL_SHADING)
    set_cell_text(r1.cells[3], doc, cpp_file or '', '06_도표내용_본문')
    for i, c in enumerate(r1.cells):
        set_cell_width(c, COL_W[i])

    r2 = table.add_row()
    input_text = func.get('input_detail', '') or func.get('params', '')
    set_cell_text(r2.cells[0], doc, '입력', '05_도표내용_항목제목', LABEL_SHADING)
    set_cell_width(r2.cells[0], COL_W[0])
    set_cell_text(r2.cells[1], doc, input_text, '06_도표내용_본문')
    add_grid_span(r2.cells[1], 3)
    set_cell_width(r2.cells[1], COL_W[1] + COL_W[2] + COL_W[3])
    remove_extra_cells(r2, 2)

    r3 = table.add_row()
    return_text = func.get('return_detail', '') or func.get('return_type', '')
    set_cell_text(r3.cells[0], doc, '출력', '05_도표내용_항목제목', LABEL_SHADING)
    set_cell_width(r3.cells[0], COL_W[0])
    set_cell_text(r3.cells[1], doc, return_text, '06_도표내용_본문')
    add_grid_span(r3.cells[1], 3)
    set_cell_width(r3.cells[1], COL_W[1] + COL_W[2] + COL_W[3])
    remove_extra_cells(r3, 2)

    r4 = table.add_row()
    set_cell_text(r4.cells[0], doc, '처리', '05_도표내용_항목제목', LABEL_SHADING)
    set_cell_width(r4.cells[0], sum(COL_W))
    add_grid_span(r4.cells[0], 4)
    remove_extra_cells(r4, 1)

    r5 = table.add_row()
    set_cell_text(r5.cells[0], doc, func.get('processing', ''), '06_도표내용_본문')
    set_cell_width(r5.cells[0], sum(COL_W))
    add_grid_span(r5.cells[0], 4)
    remove_extra_cells(r5, 1)

    return table


def create_class_document(template_path, class_info, output_path):
    """클래스 SDD 문서 생성"""
    doc = Document(template_path)
    class_name = class_info['name']
    variables  = class_info.get('variables', [])
    functions  = class_info.get('functions', [])
    cpp_file   = class_info.get('cpp_file', '')

    p = doc.add_paragraph(f'{class_name} 클래스')
    set_para_style(p, doc, '02_본문_항목제목5')

    p2 = doc.add_paragraph(f'표 1. {class_name} 클래스의 변수 및 함수목록')
    set_para_style(p2, doc, '04_도표그림_제목')

    tbl1 = make_table_4col(doc)
    add_header_row(tbl1, doc, ['구분', '형식\n(반환 값)', '이름', '기능'])
    for var in variables:
        add_member_row(tbl1, doc, '변수', var['type'], var['name'], var['description'])
    for func in functions:
        add_member_row(tbl1, doc, '함수', func['return_type'], func['name'], func['description'])

    tbl_num = 2
    for func in functions:
        fname = func['name']
        p_fn = doc.add_paragraph(f'{fname}()')
        set_para_style(p_fn, doc, '02_본문_항목제목6')
        p_cap = doc.add_paragraph(f'표 {tbl_num}. {fname}() 함수 내역')
        set_para_style(p_cap, doc, '04_도표그림_제목')
        tbl_num += 1
        add_func_detail_table(doc, func, cpp_file)

    p_result = doc.add_paragraph('MakeSDD 함수산출 결과')
    set_para_style(p_result, doc, '02_본문_항목제목5')

    cpp_defined = {f['name'] for f in functions if f.get('processing')}
    summary_col_w = [900, 3500, 3500]
    tbl_s = doc.add_table(rows=0, cols=3)
    set_table_borders(tbl_s)
    set_table_layout_fixed(tbl_s)
    set_table_col_widths(tbl_s, summary_col_w)

    r_hdr = tbl_s.add_row()
    for i, (cell, text) in enumerate(zip(r_hdr.cells, ['구분', 'Header 함수', 'Cpp 함수'])):
        set_cell_text(cell, doc, text, '05_도표내용_항목제목', LABEL_SHADING)
        set_cell_width(cell, summary_col_w[i])

    for idx, func in enumerate(sorted(functions, key=lambda f: f['name']), 1):
        r = tbl_s.add_row()
        r.cells[0].text = f'{idx:02d}'
        r.cells[1].text = func['name']
        r.cells[2].text = func['name'] if func['name'] in cpp_defined else '-'
        for i, c in enumerate(r.cells):
            set_para_style(c.paragraphs[0], doc, '06_도표내용_본문')
            set_cell_width(c, summary_col_w[i])

    r_tot = tbl_s.add_row()
    set_cell_text(r_tot.cells[0], doc, '함수 개수', '05_도표내용_항목제목', LABEL_SHADING)
    set_cell_text(r_tot.cells[1], doc, str(len(functions)), '06_도표내용_본문')
    set_cell_text(r_tot.cells[2], doc, str(len(cpp_defined)), '06_도표내용_본문')
    for i, c in enumerate(r_tot.cells):
        set_cell_width(c, summary_col_w[i])

    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    doc.save(output_path)
    return output_path


def create_csu_index_document(template_path, csu_name, csc_name, csci_name,
                               class_list, output_path):
    """CSU 파일 목록 문서 생성 ({CSU명}_CSU_{날짜}.docx)"""
    doc = Document(template_path)

    p_title = doc.add_paragraph(f'{csu_name} CSU 파일 목록')
    set_para_style(p_title, doc, '02_본문_항목제목5')

    p_info = doc.add_paragraph(
        f'CSCI: {csci_name}    CSC: {csc_name}    CSU: {csu_name}'
    )
    set_para_style(p_info, doc, '03_본문_내용')

    p_cap = doc.add_paragraph(f'표 1. {csu_name} CSU 포함 파일 목록')
    set_para_style(p_cap, doc, '04_도표그림_제목')

    col_w = [600, 2200, 1800, 1800, 2400]   # 순번, 클래스명, 헤더, CPP, 요구사항
    tbl = doc.add_table(rows=0, cols=5)
    set_table_borders(tbl)
    set_table_layout_fixed(tbl)
    set_table_col_widths(tbl, col_w)

    add_header_row(tbl, doc, ['순번', '클래스명', '헤더 파일', 'CPP 파일', '요구사항식별자'],
                   col_widths=col_w)

    if not class_list:
        r = tbl.add_row()
        for i, text in enumerate(['-', '(해당 없음)', '-', '-', '-']):
            set_cell_text(r.cells[i], doc, text, '06_도표내용_본문')
            set_cell_width(r.cells[i], col_w[i])
    else:
        for idx, cls in enumerate(class_list, 1):
            r = tbl.add_row()
            req_str = ', '.join(cls.get('req_ids', [])) or '-'
            for i, text in enumerate([
                f'{idx:02d}',
                cls['name'],
                cls.get('header_file', ''),
                cls.get('cpp_file', '') or '-',
                req_str,
            ]):
                set_cell_text(r.cells[i], doc, text, '06_도표내용_본문')
                set_cell_width(r.cells[i], col_w[i])

    # 합계 행
    r_tot = tbl.add_row()
    set_cell_text(r_tot.cells[0], doc, '합계', '05_도표내용_항목제목', LABEL_SHADING)
    set_cell_width(r_tot.cells[0], col_w[0])
    set_cell_text(r_tot.cells[1], doc, f'{len(class_list)}개', '06_도표내용_본문')
    add_grid_span(r_tot.cells[1], 4)
    set_cell_width(r_tot.cells[1], sum(col_w[1:]))
    remove_extra_cells(r_tot, 2)

    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    doc.save(output_path)
    return output_path


# ============================================================
# 4. 전체 생성 프로세스 (CLI / GUI 공용)
# ============================================================

def run_generation(csci_excel, project_dir, output_dir, template_docx,
                   csci_name_override='', log_fn=None):
    """
    문서 생성 전체 프로세스.
    log_fn(message, tag): 로그 출력 콜백. tag = '' | 'info' | 'success' | 'warn' | 'error' | 'header'
    Returns: {'generated': [...], 'errors': [...], 'csci_name': str}
    """
    if log_fn is None:
        log_fn = lambda msg, tag='': print(msg)

    date_str = datetime.now().strftime('%Y%m%d')
    generated = []
    errors = []

    # ── 1단계: CSCI 구조 파싱 ────────────────────────────
    log_fn('━' * 52, 'header')
    log_fn('1단계: CSCI 구조 파싱', 'header')
    log_fn('━' * 52, 'header')

    csci_map, csci_name, all_csu_keys = parse_csci_structure(csci_excel)
    if csci_name_override:
        csci_name = csci_name_override

    log_fn(f'  CSCI: {csci_name}', 'info')
    for req_id, loc in csci_map.items():
        log_fn(f'  {req_id}  →  {loc["csc"]} / {loc["csu"]}', 'info')
    log_fn(f'  전체 CSU: {len(all_csu_keys)}개', 'info')

    # ── 2단계: 소스 파일 스캔 ────────────────────────────
    log_fn('', '')
    log_fn('━' * 52, 'header')
    log_fn('2단계: 소스 파일 스캔', 'header')
    log_fn('━' * 52, 'header')

    pairs = find_source_pairs(project_dir)
    log_fn(f'  발견된 헤더 파일: {len(pairs)}개', 'info')

    # ── 3단계: 파싱 및 CSU 배정 ──────────────────────────
    log_fn('', '')
    log_fn('━' * 52, 'header')
    log_fn('3단계: 파싱 및 CSU 배정', 'header')
    log_fn('━' * 52, 'header')

    # key: (csc, csu) 또는 'Default'
    csu_class_map = {}

    for header_path, cpp_path in pairs:
        h_name = os.path.basename(header_path)
        log_fn(f'\n  처리: {h_name}', 'info')
        try:
            classes = parse_source_pair(header_path, cpp_path)
        except Exception as e:
            msg = f'    [오류] 파싱 실패: {e}'
            log_fn(msg, 'error')
            errors.append(msg)
            continue

        for cls in classes:
            req_ids = cls.get('req_ids', [])
            csc, csu = None, None
            for req_id in req_ids:
                if req_id in csci_map:
                    csc = csci_map[req_id]['csc']
                    csu = csci_map[req_id]['csu']
                    break

            if csc is None:
                # 주석 누락 또는 매핑 불가 → Default
                key = DEFAULT_FOLDER
                log_fn(f'    → Default (요구사항식별자 없음)', 'warn')
            else:
                key = (csc, csu)
                log_fn(f'    → {csc} / {csu}', 'info')

            csu_class_map.setdefault(key, []).append(cls)

    # ── 4단계: 폴더 구조 생성 ────────────────────────────
    log_fn('', '')
    log_fn('━' * 52, 'header')
    log_fn('4단계: 폴더 구조 생성', 'header')
    log_fn('━' * 52, 'header')

    # CSCI 구조에 정의된 모든 CSU 폴더 (파일 없어도 생성)
    for (csc, csu) in all_csu_keys:
        folder = os.path.join(output_dir, csci_name, csc, csu)
        os.makedirs(folder, exist_ok=True)
        log_fn(f'  [폴더] {csci_name}/{csc}/{csu}', 'info')

    # Default 폴더 (해당 파일이 있을 때만)
    if DEFAULT_FOLDER in csu_class_map:
        folder = os.path.join(output_dir, csci_name, DEFAULT_FOLDER)
        os.makedirs(folder, exist_ok=True)
        log_fn(f'  [폴더] {csci_name}/{DEFAULT_FOLDER}', 'warn')

    # ── 5단계: 문서 생성 ─────────────────────────────────
    log_fn('', '')
    log_fn('━' * 52, 'header')
    log_fn('5단계: 문서 생성', 'header')
    log_fn('━' * 52, 'header')

    # 클래스 SDD 문서
    for key, class_list in csu_class_map.items():
        if key == DEFAULT_FOLDER:
            folder = os.path.join(output_dir, csci_name, DEFAULT_FOLDER)
            csc_disp, csu_disp = DEFAULT_FOLDER, DEFAULT_FOLDER
        else:
            csc_disp, csu_disp = key
            folder = os.path.join(output_dir, csci_name, csc_disp, csu_disp)

        for cls in class_list:
            out_file = os.path.join(folder, f'{cls["name"]}_{date_str}.docx')
            try:
                create_class_document(template_docx, cls, out_file)
                rel = os.path.relpath(out_file, output_dir)
                log_fn(f'  ✔  {rel}', 'success')
                generated.append(out_file)
            except Exception as e:
                import traceback
                msg = f'  [오류] {cls["name"]}: {e}'
                log_fn(msg, 'error')
                log_fn(traceback.format_exc(), 'error')
                errors.append(msg)

    # ── 6단계: CSU 목록 문서 생성 ────────────────────────
    log_fn('', '')
    log_fn('━' * 52, 'header')
    log_fn('6단계: CSU 파일 목록 문서 생성', 'header')
    log_fn('━' * 52, 'header')

    # 파일이 배정된 CSU
    assigned_keys = set()
    for key, class_list in csu_class_map.items():
        if key == DEFAULT_FOLDER:
            folder = os.path.join(output_dir, csci_name, DEFAULT_FOLDER)
            csc_disp, csu_disp = DEFAULT_FOLDER, DEFAULT_FOLDER
        else:
            csc_disp, csu_disp = key
            folder = os.path.join(output_dir, csci_name, csc_disp, csu_disp)
            assigned_keys.add(key)

        safe_csu = csu_disp.replace(' ', '_').rstrip('_')
        index_file = os.path.join(folder, f'{safe_csu}_CSU_{date_str}.docx')
        try:
            create_csu_index_document(
                template_docx, csu_disp, csc_disp, csci_name, class_list, index_file
            )
            rel = os.path.relpath(index_file, output_dir)
            log_fn(f'  ✔  [목록] {rel}', 'success')
            generated.append(index_file)
        except Exception as e:
            msg = f'  [오류] CSU 목록({csu_disp}): {e}'
            log_fn(msg, 'error')
            errors.append(msg)

    # 파일이 없는 빈 CSU → 빈 목록 문서 생성
    for (csc, csu) in all_csu_keys:
        if (csc, csu) in assigned_keys:
            continue
        folder = os.path.join(output_dir, csci_name, csc, csu)
        safe_csu = csu.replace(' ', '_').rstrip('_')
        index_file = os.path.join(folder, f'{safe_csu}_CSU_{date_str}.docx')
        try:
            create_csu_index_document(
                template_docx, csu, csc, csci_name, [], index_file
            )
            rel = os.path.relpath(index_file, output_dir)
            log_fn(f'  ✔  [빈 CSU 목록] {rel}', 'info')
            generated.append(index_file)
        except Exception as e:
            msg = f'  [오류] 빈 CSU 목록({csu}): {e}'
            log_fn(msg, 'error')
            errors.append(msg)

    return {'generated': generated, 'errors': errors, 'csci_name': csci_name}


# ============================================================
# 5. 소스 파일 탐색
# ============================================================

def find_source_pairs(project_dir):
    pairs = []
    for root, _, files in os.walk(project_dir):
        for fname in files:
            if fname.endswith('.h'):
                h_path = os.path.join(root, fname)
                base = os.path.splitext(fname)[0]
                cpp_path = next(
                    (os.path.join(root, base + ext)
                     for ext in ('.cpp', '.CPP', '.Cpp')
                     if os.path.exists(os.path.join(root, base + ext))),
                    None
                )
                pairs.append((h_path, cpp_path))
    return pairs


# ============================================================
# 6. CLI 진입점
# ============================================================

def main():
    import io
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')

    script_dir = os.path.dirname(os.path.abspath(__file__))
    parser = argparse.ArgumentParser(description='C++ 소스 -> SDD 문서 자동 생성')
    parser.add_argument('project_dir')
    parser.add_argument('--plan-dir',
                        default=os.path.join(script_dir, 'SourceToDoc_Plan'))
    parser.add_argument('--output-dir',
                        default=os.path.join(script_dir, 'output'))
    parser.add_argument('--csci-name', default='')
    args = parser.parse_args()

    plan_dir = args.plan_dir
    result = run_generation(
        csci_excel=os.path.join(plan_dir, 'CSCI구조.xlsx'),
        project_dir=args.project_dir,
        output_dir=args.output_dir,
        template_docx=os.path.join(plan_dir, 'sdd_template.docx'),
        csci_name_override=args.csci_name,
    )

    print(f'\n완료: 생성 {len(result["generated"])}개 / 오류 {len(result["errors"])}개')


if __name__ == '__main__':
    main()
