#!/usr/bin/env python3
"""검증용 임의 '프로그램 목록' 양식 xlsx (제목 행 + 다른 열 이름/순서 + 예시 행)"""
import os
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

OUT = os.path.dirname(os.path.abspath(__file__))
wb = Workbook(); ws = wb.active; ws.title = '프로그램 목록'
ws['A1'] = '프로그램 목록'; ws['A1'].font = Font(name='맑은 고딕', size=16, bold=True)
ws['A2'] = '사업명: (입력)'; ws['A3'] = '작성일: (입력)'
heads = ['No', '시스템', '소스ID', '소스명', '구분', '소스 위치', '사용 화면', '비고']
thin = Side(style='thin'); b = Border(left=thin, right=thin, top=thin, bottom=thin)
for j, h in enumerate(heads, 1):
    c = ws.cell(5, j, h); c.font = Font(name='맑은 고딕', bold=True, color='FFFFFF')
    c.fill = PatternFill('solid', fgColor='375623'); c.alignment = Alignment(horizontal='center'); c.border = b
for j, v in enumerate([1, '예시', 'EXAMPLE001', '예시 프로그램', '화면', 'path/to/file', 'SCR001', ''], 1):
    c = ws.cell(6, j, v); c.font = Font(name='맑은 고딕', size=10); c.border = b
    c.alignment = Alignment(wrap_text=True, vertical='top')
for col, w in zip('ABCDEFGH', (6, 10, 22, 30, 12, 50, 26, 24)):
    ws.column_dimensions[col].width = w
wb.save(os.path.join(OUT, 'program-template.xlsx'))
print('created program-template.xlsx')
