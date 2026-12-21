#!/usr/bin/env python3
"""검증용 임의 양식 2종 생성 (실제 프로젝트 양식이 들어오면 이 파일은 필요 없다)

  template-A.docx : 표 중심 양식  (1. / 1.1 번호, 컬럼명이 md와 약간 다름)
  template-B.docx : 카드형 양식   (Ⅰ. / 1) 번호, 컬럼명·순서·구성이 A와 다름)
"""
import os
import sys

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

OUT = os.path.dirname(os.path.abspath(__file__))


def shade(cell, color):
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear'); shd.set(qn('w:color'), 'auto'); shd.set(qn('w:fill'), color)
    cell._element.get_or_add_tcPr().append(shd)


def setf(run, size=10, bold=False, color=None, italic=False):
    run.font.name = '맑은 고딕'
    run._element.get_or_add_rPr().rFonts.set(qn('w:eastAsia'), '맑은 고딕')
    run.font.size = Pt(size); run.bold = bold; run.italic = italic
    if color:
        run.font.color.rgb = RGBColor.from_string(color)


def cell(c, text, bold=False, size=9, italic=False, color=None):
    c.text = ''
    r = c.paragraphs[0].add_run(text); setf(r, size, bold, color, italic)


def base(color):
    d = Document()
    s = d.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.left_margin = s.right_margin = Cm(2.2)
    for lv, sz in ((1, 15), (2, 12)):
        h = d.styles[f'Heading {lv}']
        h.font.name = '맑은 고딕'; h.font.size = Pt(sz); h.font.bold = True
        h.font.color.rgb = RGBColor.from_string(color)
        h.element.rPr.rFonts.set(qn('w:eastAsia'), '맑은 고딕')
    return d


def grid(d, headers, example, hdr_color):
    t = d.add_table(rows=2, cols=len(headers)); t.style = 'Table Grid'
    for i, h in enumerate(headers):
        cell(t.rows[0].cells[i], h, True); shade(t.rows[0].cells[i], hdr_color)
        t.rows[0].cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        cell(t.rows[1].cells[i], example[i] if i < len(example) else '')
    d.add_paragraph()
    return t


def kv(d, pairs, lab_color, cols=2):
    """pairs: 라벨 목록. cols=2 → 라벨|값, cols=4 → 라벨|값|라벨|값"""
    per = cols // 2
    rows = (len(pairs) + per - 1) // per
    t = d.add_table(rows=rows, cols=cols); t.style = 'Table Grid'
    for i, lab in enumerate(pairs):
        r, c = i // per, (i % per) * 2
        cell(t.rows[r].cells[c], lab, True); shade(t.rows[r].cells[c], lab_color)
        cell(t.rows[r].cells[c + 1], '')
    d.add_paragraph()


def guide(d, text):
    p = d.add_paragraph(); setf(p.add_run(text), 9, False, '808080', True)


def fig_placeholder(d):
    pass  # 그림은 매핑이 삽입한다 (자리에 아무것도 두지 않음)


def template_a():
    C = 'D9E2F3'
    d = base('1F3864')
    p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    setf(p.add_run('현행시스템분석서'), 24, True)
    kv(d, ['프로젝트명', '문서버전', '작성일', '작성자'], C, cols=4)
    d.add_page_break()
    d.add_heading('1. 개요', 1)
    d.add_heading('1.1 기능 개요', 2)
    kv(d, ['기능ID', '기능명', '기능유형', '소스파일', '관련화면', '추출일', '업무설명'], C)
    d.add_heading('1.2 업무 개요', 2)
    guide(d, '[업무 배경 및 주 사용자를 작성하십시오]')
    d.add_heading('2. 화면 분석', 1)
    d.add_heading('2.1 화면 항목', 2)
    grid(d, ['구분', '컴포넌트ID', '항목명', '입력유형', '비고'], ['예시', 'edt_xxx', '예시명', 'Edit', ''], C)
    d.add_heading('2.2 목록 컬럼', 2)
    grid(d, ['순번', '헤더명', '컬럼ID', '폭', '비고'], ['0', '예시', 'col_x', '50', ''], C)
    d.add_heading('2.3 버튼 및 이벤트', 2)
    grid(d, ['버튼ID', '표시명', '이벤트', '동작'], ['btn_x', '예시', 'OnClick', ''], C)
    d.add_heading('3. 처리 흐름', 1)
    d.add_heading('4. 데이터 분석', 1)
    d.add_heading('4.1 서비스 호출', 2)
    grid(d, ['서비스명', 'URL', '입력 파라미터', '출력', '호출 시점'], ['예시', '', '', '', ''], C)
    d.add_heading('4.2 사용 테이블', 2)
    grid(d, ['테이블명', '컬럼명', '한글명'], ['tb_x', 'col', '예시'], C)
    d.add_heading('4.3 ERD', 2)
    d.add_heading('5. 인터페이스 현황', 1)
    grid(d, ['연동대상', '호출방식', '요청데이터', '응답데이터', '비고'], [''] * 5, C)
    d.add_heading('6. 예외 처리', 1)
    grid(d, ['예외 상황', '처리 방식', '메시지'], ['예시', '', ''], C)
    d.add_heading('7. 업무 규칙', 1)
    grid(d, ['항목', '내용', '비고'], ['예시', '', ''], C)
    d.add_heading('8. 현행 문제점', 1)
    grid(d, ['번호', '구분', '항목', '내용', '확인상태'], ['1', '', '', '', ''], C)
    d.add_heading('9. 시사점', 1)
    guide(d, '[TO-BE 반영 사항을 작성하십시오]')
    d.save(os.path.join(OUT, 'template-A.docx'))


def template_b():
    C = 'E2EFD9'
    d = base('375623')
    p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    setf(p.add_run('시스템 현행 분석 보고서'), 22, True)
    p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    setf(p.add_run('대상: {{화면명}} ({{화면ID}})'), 12)
    kv(d, ['프로젝트', '버전'], C, cols=4)
    d.add_heading('Ⅰ. 기능 요약', 1)
    kv(d, ['기능 ID', '기능명', '기능 유형', '추출일', '소스 파일', '관련 화면'], C, cols=4)
    d.add_heading('Ⅱ. 상세 명세', 1)
    d.add_heading('1) 입력 항목', 2)
    grid(d, ['항목ID', '항목명', '유형', '설명'], ['예시', '', '', ''], C)
    d.add_heading('2) 출력 목록', 2)
    grid(d, ['순번', '컬럼명', '컬럼ID', '길이'], ['0', '', '', ''], C)
    d.add_heading('3) 데이터셋', 2)
    grid(d, ['데이터셋', '용도', '컬럼', '입/출력'], ['', '', '', ''], C)
    d.add_heading('Ⅲ. 흐름도', 1)
    d.add_heading('Ⅳ. 시퀀스', 1)
    d.add_heading('Ⅴ. 사용 데이터', 1)
    grid(d, ['테이블', '컬럼', '설명'], ['', '', ''], C)
    d.add_heading('Ⅵ. 오류 처리', 1)
    grid(d, ['구분', '상황', '처리', '메시지'], ['', '', '', ''], C)
    d.add_heading('Ⅶ. 확인 필요 사항', 1)
    grid(d, ['순번', '분류', '내용'], ['1', '', ''], C)
    d.add_heading('Ⅷ. 검토 의견', 1)
    guide(d, '[검토자 의견을 입력하십시오]')
    d.save(os.path.join(OUT, 'template-B.docx'))


if __name__ == '__main__':
    template_a(); template_b()
    print('created', os.path.join(OUT, 'template-A.docx'), os.path.join(OUT, 'template-B.docx'))
