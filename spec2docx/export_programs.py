#!/usr/bin/env python3
"""프로그램 목록 출력기: programs.json → xlsx

  새로 만들기 : python3 export_programs.py programs.json -o out.xlsx
  양식 채우기 : python3 export_programs.py programs.json -o out.xlsx --template 양식.xlsx [--sheet 시트명]
                (양식의 헤더 행을 자동 탐지하고, 헤더명을 동의어 사전으로 programs 필드에 연결한다.
                 양식의 서식/열 순서/수식 외 영역은 그대로 두고 데이터 행만 채운다.)
프로파일(profiles/program-list.yaml)의 columns 가 '필드 ↔ 기본 헤더명' 사전 역할을 한다.
"""
import argparse
import copy
import json
import os
import sys

import yaml
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from suggest_mapping import sim  # noqa: E402

THIN = Side(style='thin', color='999999')
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def cell_value(p, field, no):
    if field == 'no':
        return no
    v = p.get(field)
    if isinstance(v, list):
        return ', '.join(v)
    return '' if v is None else v


def style_header(c):
    c.font = Font(name='맑은 고딕', bold=True, size=10)
    c.fill = PatternFill('solid', fgColor='D9E2F3')
    c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    c.border = BORDER


def build_new(programs, prof, out):
    cols = prof['columns']
    wb = Workbook(); ws = wb.active; ws.title = prof.get('sheet_name', '프로그램목록')
    for j, c in enumerate(cols, 1):
        style_header(ws.cell(1, j, c['header']))
    for i, p in enumerate(programs, 1):
        for j, c in enumerate(cols, 1):
            cell = ws.cell(i + 1, j, cell_value(p, c['field'], i))
            cell.font = Font(name='맑은 고딕', size=10)
            cell.border = BORDER
            cell.alignment = Alignment(vertical='top', wrap_text=True)
    for j, c in enumerate(cols, 1):
        width = max([len(str(ws.cell(r, j).value or '')) for r in range(1, ws.max_row + 1)] + [6])
        ws.column_dimensions[get_column_letter(j)].width = min(width * 1.25 + 2, 60)
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = ws.dimensions
    extra_sheets(wb, programs)
    wb.save(out)


def extra_sheets(wb, programs):
    # 유형별 집계
    ws = wb.create_sheet('유형별집계')
    for j, h in enumerate(['업무구분', '프로그램유형', '건수'], 1):
        style_header(ws.cell(1, j, h))
    cnt = {}
    for p in programs:
        cnt[(p['biz'], p['type'])] = cnt.get((p['biz'], p['type']), 0) + 1
    for i, ((b, t), n) in enumerate(sorted(cnt.items()), 2):
        for j, v in enumerate([b, t, n], 1):
            ws.cell(i, j, v).border = BORDER
    ws.cell(len(cnt) + 2, 1, '합계').font = Font(bold=True)
    ws.cell(len(cnt) + 2, 3, sum(cnt.values())).font = Font(bold=True)
    for col, w in zip('ABC', (12, 16, 8)):
        ws.column_dimensions[col].width = w
    # 확인 필요
    ws = wb.create_sheet('확인필요')
    for j, h in enumerate(['프로그램ID', '유형', '확인 사유'], 1):
        style_header(ws.cell(1, j, h))
    r = 2
    for p in programs:
        reasons = []
        if p['name_source'] == 'derived':
            reasons.append('프로그램명이 ID·유형에서 유도한 값 (실제 한글명 확인)')
        if p.get('path_inferred'):
            reasons.append('경로가 같은 패키지로 추정한 값')
        if p['type'] == 'Factor' and not p['screens']:
            reasons.append('분석된 화면 중 이 프로그램을 쓰는 화면 없음 (분석 범위 밖일 수 있음)')
        for why in reasons:
            for j, v in enumerate([p['program_id'], p['type'], why], 1):
                ws.cell(r, j, v).border = BORDER
            r += 1
    for col, w in zip('ABC', (24, 12, 70)):
        ws.column_dimensions[col].width = w


def detect_header(ws, labels):
    best = (0, 1)
    for r in range(1, min(ws.max_row, 15) + 1):
        vals = [str(c.value).strip() for c in ws[r] if c.value is not None]
        if len(vals) < 3:
            continue
        sc = sum(1 for v in vals if max(sim(v, l) for l in labels) >= 0.7)
        if sc > best[0]:
            best = (sc, r)
    return best[1], best[0]


def fill_template(programs, prof, tpl, out, sheet=None):
    keep = tpl.lower().endswith('.xlsm')
    wb = load_workbook(tpl, keep_vba=keep)
    ws = wb[sheet] if sheet else wb.worksheets[0]
    labels = {c['field']: c['header'] for c in prof['columns']}
    hr, score = detect_header(ws, list(labels.values()))
    colmap, unmapped = {}, []
    for c in ws[hr]:
        if c.value is None:
            continue
        h = str(c.value).strip()
        f, s = max(((f, sim(h, l)) for f, l in labels.items()), key=lambda x: x[1])
        if s >= 0.7:
            colmap[c.column] = f
        else:
            unmapped.append(h)
    # 데이터 행: 헤더 아래 첫 행의 서식을 견본으로
    proto = {c.column: copy.copy(c._style) for c in ws[hr + 1]} if ws.max_row > hr else {}
    for r in range(hr + 1, ws.max_row + 1):          # 기존 예시 값 제거
        for c in ws[r]:
            c.value = None
    for i, p in enumerate(programs, 1):
        for col, f in colmap.items():
            c = ws.cell(hr + i, col, cell_value(p, f, i))
            if col in proto:
                c._style = copy.copy(proto[col])
    extra_sheets(wb, programs) if '확인필요' not in wb.sheetnames else None
    wb.save(out)
    used = set(colmap.values())
    return {"sheet": ws.title, "header_row": hr, "mapped": {get_column_letter(k): v for k, v in colmap.items()},
            "template_columns_unmapped": unmapped,
            "fields_not_in_template": [f for f in labels if f not in used]}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('programs')
    ap.add_argument('-o', '--out', required=True)
    ap.add_argument('--profile', default=os.path.join(HERE, 'profiles', 'program-list.yaml'))
    ap.add_argument('--template')
    ap.add_argument('--sheet')
    a = ap.parse_args()
    prof = yaml.safe_load(open(a.profile, encoding='utf-8'))
    programs = json.load(open(a.programs, encoding='utf-8'))['programs']
    if a.template:
        rep = fill_template(programs, prof, a.template, a.out, a.sheet)
        print(json.dumps(rep, ensure_ascii=False, indent=2))
    else:
        build_new(programs, prof, a.out)
        print(f'{len(programs)}건 → {a.out}')


if __name__ == '__main__':
    main()
