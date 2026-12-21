#!/usr/bin/env python3
"""③ 채움 엔진: 원본 양식 docx + mapping.yaml + 분석서 md → 산출물 docx (재사용 코드, 프로젝트 무관)

양식 파일의 서식(머리글, 표 스타일, 음영, 폰트)을 그대로 두고 '값만' 채운다.

mode
  kv        라벨 셀 오른쪽 값 셀 채움       labels: {양식라벨: md키 | '@@' | '=상수' | '{meta.추출일}'}
  table     grid 표 데이터 행 채움          columns: {양식헤더: md헤더 | '$no' | '$section' | '=상수' | '@@'}
  checklist md 체크박스 목록 → 표           (columns 는 table 과 동일, md헤더: 번호/구분/항목/내용/확인상태)
  figure    mermaid 이미지 삽입             source: [md 섹션...], kind: 종류 필터
  text      md 문단 삽입
  manual    '@@ 작성 필요' 표시
전역: fields(라벨→값, 표지 등), tokens({{토큰}}→값), path_rewrite(정규식 마스킹)

사용: python3 fill_docx.py --template 양식.docx --mapping mapping.yaml --spec 분석서.md --out out/
"""
import argparse
import copy
import datetime
import json
import os
import re
import shutil
import struct
import sys
import tempfile

import yaml
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from docx.table import Table
from docx.text.paragraph import Paragraph

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from common import norm, strip_num, clean_md, unique_cells, render_mermaid  # noqa: E402
from extract_template import GUIDE, heading_level, classify_table, TOKEN  # noqa: E402
from parse_spec import parse, find  # noqa: E402
from suggest_mapping import md_catalog, CHECKLIST_HEADERS  # noqa: E402


class Filler:
    def __init__(self, tpl, mapping, spec, work):
        self.doc = Document(tpl)
        self.m, self.spec, self.work = mapping, spec, work
        self.body = self.doc.element.body
        self.rewrites = [(re.compile(r['pattern']), r['replace']) for r in mapping.get('path_rewrite') or []]
        self.used_h, self.filled_tbl = set(), set()
        self.fig_no = 0
        self.log = {"sections": [], "warnings": [], "placeholders": 0}
        sec = self.doc.sections[0]
        self.page_w = (sec.page_width - sec.left_margin - sec.right_margin) / 360000

    # ───────── 값 가공 ─────────
    def clean(self, s):
        s = clean_md(s)
        for pat, rep in self.rewrites:
            s = pat.sub(rep, s)
        return s

    def fmt(self, s):
        """{screen.name} {screen.id} {meta.키} 치환"""
        def rep(m):
            k = m.group(1)
            if k.startswith('screen.'):
                return self.spec['screen'].get(k[7:], '')
            if k.startswith('meta.'):
                return self.clean(self.spec['meta'].get(k[5:], ''))
            return m.group(0)
        return re.sub(r'\{([^{}]+)\}', rep, s)

    def sec_title(self, key):
        s = find(self.spec, key)
        t = s['title'] if s else key
        sid = re.escape(self.spec['screen']['id'])
        t = re.sub(r'\s*\(' + sid + r'(?:\s*[—-]\s*[^)]*)?\)', '', t).strip()
        return '화면' if re.fullmatch(sid + r'(\s*\(화면\))?', t) else t

    # ───────── 셀/문단 쓰기 ─────────
    def set_text(self, par, text):
        runs = par.runs
        rpr = None
        if runs and runs[0]._r.rPr is not None:
            rpr = copy.deepcopy(runs[0]._r.rPr)
        elif par._p.pPr is not None and par._p.pPr.find(qn('w:rPr')) is not None:
            rpr = copy.deepcopy(par._p.pPr.find(qn('w:rPr')))
        for ch in list(par._p):
            if ch.tag != qn('w:pPr'):
                par._p.remove(ch)
        lines = text.split('\n')
        for i, ln in enumerate(lines):
            r = par.add_run(ln)
            if rpr is not None:
                old = r._r.rPr
                if old is not None:
                    r._r.remove(old)
                r._r.insert(0, copy.deepcopy(rpr))
            if '@@' in ln:
                r.font.highlight_color = WD_COLOR_INDEX.YELLOW
                self.log['placeholders'] += ln.count('@@')
            if i < len(lines) - 1:
                r.add_break()

    def set_cell(self, cell, text):
        for p in cell.paragraphs[1:]:
            p._p.getparent().remove(p._p)
        self.set_text(cell.paragraphs[0], text)

    # ───────── 위치 탐색 ─────────
    def find_heading(self, title):
        for el in self.body.iterchildren():
            if el.tag != qn('w:p') or el in self.used_h:
                continue
            p = Paragraph(el, self.doc)
            if heading_level(p) and norm(strip_num(p.text)) == norm(title):
                self.used_h.add(el)
                return el
        return None

    def region(self, h_el):
        out, el = [], h_el.getnext()
        while el is not None and el.tag != qn('w:sectPr'):
            if el.tag == qn('w:p') and heading_level(Paragraph(el, self.doc)):
                break
            out.append(el); el = el.getnext()
        return out

    def drop_guides(self, reg):
        guide = None
        for el in reg:
            if el.tag == qn('w:p') and GUIDE.match(Paragraph(el, self.doc).text.strip()):
                guide = Paragraph(el, self.doc).text.strip()
                el.getparent().remove(el)
        return guide

    # ───────── 원천 데이터 ─────────
    def rows_from(self, source, tidx, checklist=False):
        srcs = source if isinstance(source, list) else [source]
        rows = []
        for key in srcs:
            s = find(self.spec, key)
            if not s:
                self.log['warnings'].append(f'md 섹션 {key} 없음'); continue
            title = self.sec_title(key)
            if checklist:
                for b in s['blocks']:
                    if b['type'] == 'list':
                        rows += self.checklist_rows(b['items'], title)
                continue
            tbls = [b for b in s['blocks'] if b['type'] == 'table']
            if tidx >= len(tbls):
                self.log['warnings'].append(f'md 섹션 {key} 에 표 #{tidx} 없음'); continue
            t = tbls[tidx]
            hd = [re.sub(r'\*\*|`', '', h) for h in t['headers']]
            for r in t['rows']:
                d = dict(zip(hd, r)); d['$section'] = title
                rows.append(d)
        return rows

    def checklist_rows(self, items, title):
        cfg = self.m.get('checklist') or {}
        rows = []
        for i, it in enumerate(items, 1):
            mm = re.match(r'^\*\*(.+?)\*\*[:：]?\s*(.*)$', it['text'])
            head, body = (mm.group(1), mm.group(2)) if mm else ('', it['text'])
            label = cfg.get('default_label', '확인 필요')
            for c in cfg.get('categories', []):
                if any(k in it['text'] for k in c['keywords']):
                    label = c['label']; break
            rows.append({"번호": str(i), "구분": label, "항목": head, "내용": body,
                         "확인상태": '확인' if it['checked'] else '미확인', "$section": title})
        return rows

    def kv_source(self, source):
        if source == 'meta':
            return dict(self.spec['meta'])
        d = {}
        for key in (source if isinstance(source, list) else [source]):
            s = find(self.spec, key)
            for b in (s['blocks'] if s else []):
                if b['type'] == 'table' and len(b['headers']) == 2:
                    for r in b['rows']:
                        d[re.sub(r'\*\*|`', '', r[0]).strip()] = r[1]
        return d

    @staticmethod
    def lookup(rec, key):
        if key in rec:
            return rec[key]
        nk = norm(key)
        for k, v in rec.items():
            if norm(k) == nk:
                return v
        return None

    # ───────── 모드별 채움 ─────────
    def fill_table(self, sec, tbl_el, checklist=False):
        tbl = Table(tbl_el, self.doc)
        kind, hdr, headers, _ = classify_table(tbl)
        if kind != 'grid':
            self.log['warnings'].append(f"[{sec['heading']}] 양식 표가 grid 가 아님"); return 0
        if sec.get('source') in (None, '', '@@'):
            self.log['warnings'].append(f"[{sec['heading']}] source 미지정 — 표를 비워 둠"); return 0
        rows = self.rows_from(sec['source'], sec.get('table_index', 0), checklist)
        cols = sec.get('columns') or {}
        rows_el = list(tbl_el.findall(qn('w:tr')))
        data = rows_el[hdr:]
        proto = copy.deepcopy(data[0]) if data else None
        if proto is None:
            proto = copy.deepcopy(rows_el[hdr - 1])
            for shd in proto.iter(qn('w:shd')):
                shd.getparent().remove(shd)
            for b in proto.iter(qn('w:b')):
                b.getparent().remove(b)
        for r in data:
            tbl_el.remove(r)
        unmapped = [h for h in headers if cols.get(h, '@@') in ('@@', '', None)]
        for no, rec in enumerate(rows, 1):
            tr = copy.deepcopy(proto); tbl_el.append(tr)
            row = tbl.rows[-1]
            for ci, c in enumerate(unique_cells(row)):
                h = headers[ci] if ci < len(headers) else ''
                expr = cols.get(h, '@@')
                if expr in ('@@', '', None):
                    v = ''
                elif expr == '$no':
                    v = str(no)
                elif expr == '$section':
                    v = rec.get('$section', '')
                elif isinstance(expr, str) and expr.startswith('='):
                    v = self.fmt(expr[1:])
                else:
                    v = self.clean(self.lookup(rec, expr) or '')
                self.set_cell(c, v)
        self.filled_tbl.add(tbl_el)
        self.log['sections'].append({"heading": sec['heading'], "mode": sec['mode'], "rows": len(rows),
                                     "unmapped_columns": unmapped})
        return len(rows)

    def fill_kv(self, sec, tbl_el):
        tbl = Table(tbl_el, self.doc)
        src = self.kv_source(sec.get('source', 'meta'))
        labels = {norm(k): v for k, v in (sec.get('labels') or {}).items()}
        n = 0
        for row in tbl.rows:
            cs = unique_cells(row)
            for i in range(0, len(cs) - 1, 2):
                expr = labels.get(norm(cs[i].text))
                if expr is None:
                    continue
                if expr in ('@@', '', None):
                    v = '@@ 작성 필요'
                elif expr.startswith('='):
                    v = self.fmt(expr[1:])
                elif '{' in expr:
                    v = self.fmt(expr)
                else:
                    raw = self.lookup(src, expr)
                    v = self.clean(raw) if raw is not None else '@@ 확인 필요'
                self.set_cell(cs[i + 1], v); n += 1
        self.filled_tbl.add(tbl_el)
        self.log['sections'].append({"heading": sec['heading'], "mode": "kv", "cells": n})

    def insert_after(self, anchor, el):
        anchor.addnext(el)
        return el

    def figure(self, sec, h_el):
        anchor = h_el
        n = 0
        for key in sec.get('source') or []:
            s = find(self.spec, key)
            for b in (s['blocks'] if s else []):
                if b['type'] != 'mermaid' or (sec.get('kind') and b['kind'] != sec['kind']):
                    continue
                png = render_mermaid(b['code'], self.work)
                title = self.sec_title(key)
                if png is None:
                    p = self.doc.add_paragraph(); self.set_text(p, '@@ 다이어그램 렌더링 실패: ' + title)
                    anchor = self.insert_after(anchor, p._p); continue
                with open(png, 'rb') as f:
                    f.read(16); w, h = struct.unpack('>II', f.read(8))
                wcm = self.page_w if w / h >= self.page_w / 21 else 21 * w / h
                p = self.doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.add_run().add_picture(png, width=Cm(wcm))
                anchor = self.insert_after(anchor, p._p)
                self.fig_no += 1
                c = self.doc.add_paragraph(); c.alignment = WD_ALIGN_PARAGRAPH.CENTER
                r = c.add_run(f'[그림 {self.fig_no}] {title}'); r.font.size = Pt(9)
                anchor = self.insert_after(anchor, c._p); n += 1
        if not n:
            self.log['warnings'].append(f"[{sec['heading']}] 삽입할 다이어그램 없음")
        self.log['sections'].append({"heading": sec['heading'], "mode": "figure", "figures": n})

    def manual(self, sec, h_el, guide):
        p = self.doc.add_paragraph()
        self.set_text(p, '@@ 작성 필요: ' + (sec.get('note') or guide or '사람이 작성'))
        self.insert_after(h_el, p._p)
        self.log['sections'].append({"heading": sec['heading'], "mode": "manual"})

    def text(self, sec, h_el):
        anchor = h_el
        for key in (sec.get('source') or []):
            s = find(self.spec, key)
            for b in (s['blocks'] if s else []):
                if b['type'] in ('para', 'quote'):
                    p = self.doc.add_paragraph(); self.set_text(p, self.clean(b['text']))
                    anchor = self.insert_after(anchor, p._p)
        self.log['sections'].append({"heading": sec['heading'], "mode": "text"})

    # ───────── 전역: 라벨 필드 / 토큰 ─────────
    def apply_fields(self):
        fields = {norm(k): v for k, v in (self.m.get('fields') or {}).items()}
        if not fields:
            return
        for tbl in self.doc.tables:
            for row in tbl.rows:
                cs = unique_cells(row)
                for i in range(len(cs) - 1):
                    expr = fields.get(norm(cs[i].text))
                    if expr is not None and (not cs[i + 1].text.strip() or '@@' in cs[i + 1].text):
                        self.set_cell(cs[i + 1], self.fmt(expr))

    def apply_tokens(self):
        toks = self.m.get('tokens') or {}
        def do(par):
            if '{{' not in par.text:
                return
            txt = TOKEN.sub(lambda mm: self.fmt(toks.get(mm.group(1).strip(), mm.group(0))), par.text)
            self.set_text(par, txt)
        def walk(container):
            for p in container.paragraphs:
                do(p)
            for t in container.tables:
                for r in t.rows:
                    for c in unique_cells(r):
                        walk(c)
        walk(self.doc)
        for s in self.doc.sections:
            walk(s.header); walk(s.footer)

    # ───────── 실행 ─────────
    def run(self):
        self.apply_fields()
        for sec in self.m.get('sections', []):
            h_el = self.find_heading(sec['heading'])
            if h_el is None:
                self.log['warnings'].append(f"양식에서 제목 '{sec['heading']}' 을 찾지 못함"); continue
            reg = self.region(h_el)
            guide = self.drop_guides(reg)
            reg = [e for e in reg if e.getparent() is not None]
            mode = sec.get('mode')
            tbls = [e for e in reg if e.tag == qn('w:tbl')]
            if mode in ('table', 'checklist', 'kv'):
                nth = sec.get('nth', 0)
                if nth >= len(tbls):
                    self.log['warnings'].append(f"[{sec['heading']}] 아래에 표 #{nth} 없음"); continue
                if mode == 'kv':
                    self.fill_kv(sec, tbls[nth])
                else:
                    self.fill_table(sec, tbls[nth], checklist=(mode == 'checklist'))
            elif mode == 'figure':
                self.figure(sec, h_el)
            elif mode == 'text':
                self.text(sec, h_el)
            else:
                self.manual(sec, h_el, guide)
        self.apply_tokens()
        # 채워지지 않은 양식 표 / 양식에 자리 없는 md 점검
        for tb in self.doc.tables:
            kind, *_ = classify_table(tb)
            if tb._tbl not in self.filled_tbl and kind == 'grid':
                self.log['warnings'].append(f"미매핑 양식 표: 헤더 {[c.text.strip() for c in unique_cells(tb.rows[0])]}")
        used = set()
        for s in self.m.get('sections', []):
            src = s.get('source')
            used.update(src if isinstance(src, list) else [src])
        cat = md_catalog(self.spec)
        unused = sorted({f"{x['sec']} {self.sec_title(x['sec'])}" for x in cat['tables'] + cat['figs'] + cat['lists']
                         if x['sec'] not in used and x['sec'] != '1.1'})
        self.log['md_not_in_template'] = unused
        return self.doc


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--template', required=True)
    ap.add_argument('--mapping', required=True)
    ap.add_argument('--spec', required=True)
    ap.add_argument('--out', required=True)
    ap.add_argument('--name', help='출력 파일명(확장자 제외)')
    a = ap.parse_args()
    os.makedirs(a.out, exist_ok=True)
    spec = parse(open(a.spec, encoding='utf-8').read())
    mapping = yaml.safe_load(open(a.mapping, encoding='utf-8'))
    work = tempfile.mkdtemp(prefix='fill_')
    f = Filler(a.template, mapping, spec, work)
    doc = f.run()
    name = a.name or f"{spec['screen']['id']}_{os.path.splitext(os.path.basename(a.template))[0]}"
    out = os.path.join(a.out, name + '.docx')
    doc.save(out)
    f.log['output'] = out
    json.dump(f.log, open(os.path.join(a.out, name + '.report.json'), 'w', encoding='utf-8'),
              ensure_ascii=False, indent=2)
    print(json.dumps(f.log, ensure_ascii=False, indent=2))
    shutil.rmtree(work, ignore_errors=True)


if __name__ == '__main__':
    main()
