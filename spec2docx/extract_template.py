#!/usr/bin/env python3
"""① 양식 추출기: 양식 docx → template-structure.json (재사용 코드, 프로젝트 무관)

뽑는 것
  headings : 제목 계층 (스타일 Heading/제목 기준) — 번호 접두어를 뗀 title 포함
  tables   : 각 표의 위치(어느 제목 아래), 종류(grid/kv), 헤더 또는 라벨 목록, 헤더 행 수
  tokens   : {{토큰}} 자리표시
  guides   : "[작성 요령]" 류 안내 문구 (채울 때 제거 대상)
  labels   : 제목 이전(표지)에 있는 라벨 셀 (프로젝트명 / 버전 등)

사용: python3 extract_template.py 양식.docx [out.json]
"""
import json
import re
import sys

from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph
from docx.oxml.ns import qn

sys.path.insert(0, __import__('os').path.dirname(__import__('os').path.abspath(__file__)))
from common import strip_num, is_shaded, unique_cells  # noqa: E402

GUIDE = re.compile(r'^\s*[\[<（(【].*(작성|입력|기재|삽입|요령).*[\]>)）】]\s*$')
TOKEN = re.compile(r'\{\{\s*([^{}]+?)\s*\}\}')


def heading_level(p):
    name = p.style.name if p.style is not None else ''
    m = re.match(r'(?:Heading|제목)\s*(\d+)', name)
    return int(m.group(1)) if m else None


def classify_table(tbl):
    """grid(헤더+데이터 행) / kv(라벨 셀 + 값 셀)"""
    rows = [unique_cells(r) for r in tbl.rows]
    if not rows:
        return 'grid', 1, [], []
    # 헤더 행 수 = 앞에서부터 모든 셀이 음영인 행
    hdr = 0
    for r in rows:
        if all(is_shaded(c) for c in r) and any(c.text.strip() for c in r):
            hdr += 1
        else:
            break
    body = rows[hdr:] if hdr else rows
    ncols = max(len(r) for r in rows)
    if ncols in (2, 4) and body:
        ok = 0
        for r in body:
            if len(r) == ncols and all(is_shaded(r[i]) and r[i].text.strip() for i in range(0, ncols, 2)) \
                    and not any(is_shaded(r[i]) for i in range(1, ncols, 2)):
                ok += 1
        if ok >= max(1, int(len(body) * 0.8)):
            labels = [c.text.strip() for r in body for c in r[0:ncols:2]]
            return 'kv', hdr, [], labels
    headers = [c.text.strip() for c in rows[max(hdr, 1) - 1]]
    return 'grid', max(hdr, 1), headers, []


def extract(path):
    doc = Document(path)
    body = doc.element.body
    headings, tables, tokens, guides, labels = [], [], [], [], []
    cur_h = None
    seen_heading = False
    t_idx = 0
    for el in body.iterchildren():
        if el.tag == qn('w:p'):
            p = Paragraph(el, doc)
            lv = heading_level(p)
            txt = p.text.strip()
            if lv and txt:
                cur_h = {"id": f"h{len(headings)+1}", "level": lv, "text": txt, "title": strip_num(txt)}
                headings.append(cur_h); seen_heading = True
                continue
            for m in TOKEN.finditer(txt):
                tokens.append(m.group(1))
            if txt and GUIDE.match(txt):
                guides.append({"text": txt, "after": cur_h["id"] if cur_h else None})
        elif el.tag == qn('w:tbl'):
            tbl = Table(el, doc)
            kind, hdr_rows, headers, lbls = classify_table(tbl)
            data_rows = len(tbl.rows) - hdr_rows if kind == 'grid' else 0
            tables.append({"id": f"t{t_idx+1}", "index": t_idx, "after": cur_h["id"] if cur_h else None,
                           "kind": kind, "header_rows": hdr_rows, "headers": headers,
                           "labels": lbls, "data_rows": data_rows})
            if not seen_heading and kind == 'kv':
                labels.extend(lbls)
            for r in tbl.rows:
                for c in unique_cells(r):
                    for m in TOKEN.finditer(c.text):
                        tokens.append(m.group(1))
            t_idx += 1
    page = doc.sections[0]
    return {"file": path, "headings": headings, "tables": tables,
            "tokens": sorted(set(tokens)), "guides": guides, "cover_labels": labels,
            "page_width_cm": round((page.page_width - page.left_margin - page.right_margin) / 360000, 2)}


if __name__ == '__main__':
    s = extract(sys.argv[1])
    out = json.dumps(s, ensure_ascii=False, indent=2)
    if len(sys.argv) > 2:
        open(sys.argv[2], 'w', encoding='utf-8').write(out)
    else:
        print(out)
