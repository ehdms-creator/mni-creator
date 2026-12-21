#!/usr/bin/env python3
"""구조화된 분석서(JSON/md) + 양식 프로파일(YAML) → docx 생성.

사용:
  python3 build_docx.py --spec spec-XXX.md --profile profiles/sample-profile.yaml --out out/

환경변수:
  MMDC                       mermaid-cli 실행 경로 (기본: PATH의 mmdc)
  PUPPETEER_EXECUTABLE_PATH  mermaid 렌더링용 chromium 경로 (필요 시)
"""
import argparse
import datetime
import hashlib
import json
import os
import re
import shutil
import struct
import subprocess
import sys
import tempfile

import yaml
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from parse_spec import parse, find, strip_md  # noqa: E402

FONT = '맑은 고딕'
MONO = 'Consolas'
HEAD_BG = 'D9E2F3'
NOTE_BG = 'F2F2F2'
INLINE = re.compile(r'(`[^`]+`|\*\*[^*]+\*\*|<br\s*/?>)')


# ───────────────────────── 공통 유틸 ─────────────────────────
def set_font(run, name=FONT, size=None, bold=None, color=None):
    run.font.name = name
    rpr = run._element.get_or_add_rPr()
    rf = rpr.find(qn('w:rFonts'))
    if rf is None:
        rf = OxmlElement('w:rFonts'); rpr.append(rf)
    for a in ('w:ascii', 'w:hAnsi', 'w:eastAsia', 'w:cs'):
        rf.set(qn(a), name)
    if size:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if color:
        run.font.color.rgb = RGBColor.from_string(color)


def shade(cell, hex_color):
    tcpr = cell._element.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear'); shd.set(qn('w:color'), 'auto'); shd.set(qn('w:fill'), hex_color)
    tcpr.append(shd)


def add_field(paragraph, instr, size=9):
    def r(kind):
        run = paragraph.add_run(); set_font(run, size=size)
        fc = OxmlElement('w:fldChar'); fc.set(qn('w:fldCharType'), kind)
        run._element.append(fc); return run
    r('begin')
    run = paragraph.add_run(); set_font(run, size=size)
    it = OxmlElement('w:instrText'); it.set(qn('xml:space'), 'preserve'); it.text = instr
    run._element.append(it)
    r('separate')
    run = paragraph.add_run('1'); set_font(run, size=size)
    r('end')


def fix_widths(table, widths_cm):
    """Word/LibreOffice 모두에서 열 너비가 적용되도록 고정 레이아웃 + tblGrid 설정"""
    tbl = table._tbl
    tblPr = tbl.tblPr
    lay = OxmlElement('w:tblLayout'); lay.set(qn('w:type'), 'fixed'); tblPr.append(lay)
    tw = tblPr.find(qn('w:tblW'))
    if tw is None:
        tw = OxmlElement('w:tblW'); tblPr.append(tw)
    tw.set(qn('w:type'), 'dxa'); tw.set(qn('w:w'), str(int(sum(widths_cm) * 567)))
    grid = tbl.tblGrid
    for gc in list(grid):
        grid.remove(gc)
    for w in widths_cm:
        gc = OxmlElement('w:gridCol'); gc.set(qn('w:w'), str(int(w * 567))); grid.append(gc)
    for row in table.rows:
        for i, c in enumerate(row.cells):
            c.width = Cm(widths_cm[i])


def repeat_header(row):
    trpr = row._tr.get_or_add_trPr()
    el = OxmlElement('w:tblHeader'); el.set(qn('w:val'), 'true'); trpr.append(el)


def no_split(row):
    trpr = row._tr.get_or_add_trPr()
    el = OxmlElement('w:cantSplit'); el.set(qn('w:val'), 'true'); trpr.append(el)


# ───────────────────────── 빌더 ─────────────────────────
class Builder:
    def __init__(self, spec_doc, profile, workdir):
        self.spec, self.prof, self.work = spec_doc, profile, workdir
        self.doc = Document()
        self.fig_no = 0
        self.placeholders = []     # 사람 입력 필요 항목
        self.warnings = []
        self.cls_counts = {}
        self.rewrites = [(re.compile(r['pattern']), r['replace']) for r in profile.get('path_rewrite', [])]
        self._setup_styles()
        self._mmdc = os.environ.get('MMDC') or shutil.which('mmdc')

    # ── 스타일/페이지 ──
    def _setup_styles(self):
        d = self.doc
        sec = d.sections[0]
        sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
        sec.left_margin = sec.right_margin = Cm(2.0)
        sec.top_margin, sec.bottom_margin = Cm(2.2), Cm(2.0)
        st = d.styles['Normal']
        st.font.name = FONT; st.font.size = Pt(10)
        st.element.rPr.rFonts.set(qn('w:eastAsia'), FONT)
        st.paragraph_format.space_after = Pt(4)
        sizes = {1: 16, 2: 13, 3: 11}
        for lv, sz in sizes.items():
            h = d.styles[f'Heading {lv}']
            h.font.name = FONT; h.font.size = Pt(sz); h.font.bold = True
            h.font.color.rgb = RGBColor.from_string('1F3864' if lv < 3 else '2F5496')
            h.element.rPr.rFonts.set(qn('w:eastAsia'), FONT)
            h.element.rPr.rFonts.set(qn('w:ascii'), FONT)
            h.element.rPr.rFonts.set(qn('w:hAnsi'), FONT)
            h.paragraph_format.space_before = Pt(14 if lv == 1 else 10)
            h.paragraph_format.space_after = Pt(6)
            h.paragraph_format.keep_with_next = True

    # ── 텍스트 가공 ──
    def clean(self, text):
        for pat, rep in self.rewrites:
            text = pat.sub(rep, text)
        return text

    def rich(self, par, text, size=None, bold=False):
        """`code`, **bold**, <br/> 를 run으로 변환"""
        text = self.clean(text)
        for tok in INLINE.split(text):
            if not tok:
                continue
            if tok.startswith('`') and tok.endswith('`') and len(tok) > 1:
                set_font(par.add_run(tok[1:-1]), MONO, (size or 10) - 0.5, bold, '7B2C2C')
            elif tok.startswith('**') and tok.endswith('**') and len(tok) > 3:
                self._text(par, tok[2:-2], size, True)
            elif re.match(r'<br\s*/?>', tok):
                par.add_run().add_break(WD_BREAK.LINE)
            else:
                self._text(par, tok, size, bold)

    def _text(self, par, text, size, bold):
        # @@ 로 시작하는 구간은 형광펜 + 수집
        parts = re.split(r'(@@[^\s,)]*)', text)
        for p in parts:
            if not p:
                continue
            run = par.add_run(p); set_font(run, size=size, bold=bold)
            if p.startswith('@@'):
                run.font.highlight_color = WD_COLOR_INDEX.YELLOW
                self.placeholders.append(p)

    def para(self, text, size=10, align=None, bold=False, style=None):
        p = self.doc.add_paragraph(style=style)
        if align:
            p.alignment = align
        self.rich(p, text, size, bold)
        return p

    # ── 표지 / 이력 / 목차 ──
    def cover(self):
        d, dc = self.doc, self.prof['document']
        for _ in range(5):
            d.add_paragraph()
        p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        self.rich(p, dc['project_name'], 14)
        p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        self.rich(p, dc['title'], 28, True)
        for _ in range(2):
            d.add_paragraph()
        p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        scr = self.spec['screen']
        self.rich(p, f"{scr['name']} ({scr['id']})", 16, True)
        for _ in range(8):
            d.add_paragraph()
        rows = [('문서 버전', dc['version']), ('작성일', self.doc_date()),
                ('작성자', dc['author']), ('검토자', dc['reviewer'])]
        t = d.add_table(rows=len(rows), cols=2); t.style = 'Table Grid'
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        for r, (k, v) in zip(t.rows, rows):
            shade(r.cells[0], HEAD_BG)
            self.cell_text(r.cells[0], k, 10, True, center=True)
            self.cell_text(r.cells[1], v, 10)
        fix_widths(t, [3.5, 7.0])
        p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(30)
        self.rich(p, dc['organization'], 12, True)
        d.add_page_break()

    def doc_date(self):
        if self.prof['document'].get('date'):
            return str(self.prof['document']['date'])
        return self.spec['meta'].get('추출일') or datetime.date.today().isoformat()

    def history_and_toc(self):
        d = self.doc
        p = d.add_paragraph(); self.rich(p, '문서 이력', 14, True)
        hist = self.prof['document'].get('history') or [
            {'version': self.prof['document']['version'], 'date': self.doc_date(),
             'author': self.prof['document']['author'], 'desc': '최초 작성 (AI 자동 분석 결과 기반)'}]
        self.simple_table(['버전', '일자', '작성자', '변경 내용'],
                          [[h['version'], str(h['date']), h['author'], h['desc']] for h in hist],
                          [2.0, 3.0, 3.0, 9.0])
        d.add_paragraph()
        p = d.add_paragraph(); self.rich(p, '목  차', 14, True)
        p = d.add_paragraph()
        add_field(p, 'TOC \\o "1-3" \\h \\z \\u', 10)
        n = d.add_paragraph()
        r = n.add_run('※ Word에서 목차를 우클릭 → [필드 업데이트]로 갱신하십시오.')
        set_font(r, size=8, color='808080')
        # 열 때 필드 자동 갱신 안내
        st = d.settings.element
        uf = OxmlElement('w:updateFields'); uf.set(qn('w:val'), 'true'); st.append(uf)
        d.add_page_break()

    def header_footer(self):
        sec = self.doc.sections[0]
        sec.different_first_page_header_footer = True
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        r = hp.add_run(f"{self.prof['document']['project_name']}  |  {self.prof['document']['title']}")
        set_font(r, size=8, color='808080')
        fp = sec.footer.paragraphs[0]; fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = fp.add_run('- '); set_font(r, size=9)
        add_field(fp, 'PAGE'); r = fp.add_run(' / '); set_font(r, size=9)
        add_field(fp, 'NUMPAGES'); r = fp.add_run(' -'); set_font(r, size=9)

    # ── 표 ──
    def cell_text(self, cell, text, size=9, bold=False, center=False):
        cell.text = ''
        p = cell.paragraphs[0]
        p.paragraph_format.space_after = Pt(1)
        if center:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        self.rich(p, text, size, bold)

    def widths(self, headers, rows, total=17.0):
        w = []
        for ci, h in enumerate(headers):
            ml = max([len(strip_md(re.sub(r'<br\s*/?>', ' ', r[ci]))) for r in rows] + [len(h) * 1.6, 3])
            w.append(min(ml, 34) ** 0.85)
        s = sum(w)
        out = [max(1.8, total * x / s) for x in w]
        k = total / sum(out)
        return [x * k for x in out]

    def simple_table(self, headers, rows, widths=None):
        t = self.doc.add_table(rows=1, cols=len(headers)); t.style = 'Table Grid'
        t.alignment = WD_TABLE_ALIGNMENT.CENTER; t.autofit = False
        widths = widths or self.widths(headers, rows)
        for i, h in enumerate(headers):
            c = t.rows[0].cells[i]; shade(c, HEAD_BG)
            self.cell_text(c, h, 9, True, center=True)
        repeat_header(t.rows[0])
        for r in rows:
            cells = t.add_row().cells
            for i, v in enumerate(r):
                self.cell_text(cells[i], v, 9)
        for row in t.rows:
            no_split(row)
        fix_widths(t, widths)
        self.doc.add_paragraph().paragraph_format.space_after = Pt(2)
        return t

    # ── mermaid ──
    def render_mermaid(self, code):
        key = hashlib.sha1(code.encode()).hexdigest()[:12]
        png = os.path.join(self.work, f'mmd_{key}.png')
        if os.path.exists(png):
            return png
        if not self._mmdc:
            return None
        src = os.path.join(self.work, f'mmd_{key}.mmd')
        open(src, 'w', encoding='utf-8').write(code)
        pup = os.path.join(self.work, 'puppeteer.json')
        cfg = {"args": ["--no-sandbox", "--disable-setuid-sandbox"]}
        if os.environ.get('PUPPETEER_EXECUTABLE_PATH'):
            cfg['executablePath'] = os.environ['PUPPETEER_EXECUTABLE_PATH']
        json.dump(cfg, open(pup, 'w'))
        mc = os.path.join(self.work, 'mermaid.json')
        json.dump({"theme": "default", "themeVariables": {"fontFamily": "Malgun Gothic, NanumGothic, sans-serif"}},
                  open(mc, 'w'))
        r = subprocess.run([self._mmdc, '-i', src, '-o', png, '-p', pup, '-c', mc, '-s', '2', '-b', 'white'],
                           capture_output=True, text=True, timeout=120)
        if r.returncode != 0 or not os.path.exists(png):
            self.warnings.append(f'mermaid 렌더 실패: {r.stderr.strip()[:200]}')
            return None
        return png

    def figure(self, code, caption):
        png = self.render_mermaid(code)
        if png is None:
            p = self.doc.add_paragraph(); self.rich(p, '@@ 다이어그램 렌더링 실패 – mermaid 원문', 9)
            for ln in code.splitlines():
                q = self.doc.add_paragraph(); q.paragraph_format.space_after = Pt(0)
                set_font(q.add_run(ln), MONO, 8)
            return
        with open(png, 'rb') as f:
            f.read(16); w, h = struct.unpack('>II', f.read(8))
        max_w, max_h = 16.5, 21.0
        wcm = max_w if w / h >= max_w / max_h else max_h * w / h
        wcm = min(wcm, w / 192 * 2.54 * 1.0 + 4) if w < 700 else wcm   # 작은 도형은 확대 제한
        p = self.doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.keep_with_next = True
        p.add_run().add_picture(png, width=Cm(wcm))
        self.fig_no += 1
        c = self.doc.add_paragraph(); c.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = c.add_run(f'[그림 {self.fig_no}] {caption}'); set_font(r, size=9, color='404040')

    # ── 블록 렌더 ──
    def blocks(self, blocks, caption_hint):
        for b in blocks:
            t = b['type']
            if t == 'table':
                self.simple_table([strip_md(h) for h in b['headers']], b['rows'])
            elif t == 'mermaid':
                self.figure(b['code'], caption_hint)
            elif t == 'para':
                self.para(b['text'], 10)
            elif t == 'quote':
                tb = self.doc.add_table(rows=1, cols=1); tb.style = 'Table Grid'
                c = tb.rows[0].cells[0]; shade(c, NOTE_BG)
                self.cell_text(c, '※ ' + b['text'], 9)
                fix_widths(tb, [17.0])
                self.doc.add_paragraph().paragraph_format.space_after = Pt(2)
            elif t == 'list':
                if b['items'] and b['items'][0]['checked'] is not None and self.prof.get('checklist', {}).get('as_table'):
                    self.checklist_table(b['items'])
                else:
                    for it in b['items']:
                        self.para('• ' + it['text'], 10)
            elif t == 'code':
                for ln in b['text'].splitlines():
                    q = self.doc.add_paragraph(); q.paragraph_format.space_after = Pt(0)
                    set_font(q.add_run(ln), MONO, 8)

    def classify(self, text):
        cfg = self.prof['checklist']
        for c in cfg['categories']:
            if any(k in text for k in c['keywords']):
                return c['label']
        return cfg['default_label']

    def checklist_table(self, items):
        rows = []
        for i, it in enumerate(items, 1):
            m = re.match(r'^\*\*(.+?)\*\*[:：]?\s*(.*)$', it['text'])
            title, body = (m.group(1), m.group(2)) if m else ('', it['text'])
            label = self.classify(it['text'])
            self.cls_counts[label] = self.cls_counts.get(label, 0) + 1
            rows.append([str(i), label, title, body, '미확인' if not it['checked'] else '확인'])
        self.simple_table(['번호', '구분(AI 분류)', '항목', '내용', '확인상태'], rows,
                          [1.1, 2.3, 3.6, 8.5, 1.5])
        self.para('※ 구분은 키워드 기반 자동 분류 초안이며, 담당자 검토 후 확정한다.', 8)

    # ── 챕터 렌더 ──
    def title_of(self, sec):
        t = sec['title']
        t = re.sub(r'\s*\(' + re.escape(self.spec['screen']['id']) + r'(?:\s*[—-]\s*[^)]*)?\)', '', t)
        t = re.sub(r'\s*\((?:Flowchart|Class Diagram|Entity Relationship|Sequence Diagram)\)', '', t)
        t = t.strip()
        sid = re.escape(self.spec['screen']['id'])
        if re.fullmatch(sid + r'(\s*\(화면\))?', t):    # ID만 있는 소제목은 '화면'으로
            return '화면'
        return t

    def heading(self, level, number, text):
        self.doc.add_heading(f'{number} {text}', level=min(level, 3))

    def render_node(self, node, level, number):
        src = find(self.spec, node['source']) if node.get('source') else None
        if node.get('source') and not src:
            self.warnings.append(f"md 섹션 {node['source']} 없음")
        title = node.get('title') or (self.title_of(src) if src else '')
        self.heading(level, number, title)
        if node.get('generated'):
            getattr(self, 'gen_' + node['generated'])()
        if node.get('manual'):
            p = self.doc.add_paragraph()
            self.rich(p, f"@@ 작성 필요: {node['manual']}", 10)
        if src:
            self.blocks(src['blocks'], title)
            for i, ch in enumerate(src['children'], 1):
                self.heading(level + 1, f'{number}.{i}', self.title_of(ch))
                self.blocks(ch['blocks'], self.title_of(ch))
                for j, g in enumerate(ch['children'], 1):  # 4단계는 굵은 문단으로
                    self.para(f'{self.title_of(g)}', 10, bold=True)
                    self.blocks(g['blocks'], self.title_of(g))
        for i, ch in enumerate(node.get('children', []), 1):
            self.render_node(ch, level + 1, f'{number}.{i}')

    # ── 자동 생성 블록 ──
    def gen_purpose(self):
        s, pj = self.spec['screen'], self.prof['document']['project_name']
        self.para(f"본 문서는 {pj} 사업의 현행 시스템 중 「{s['name']}」({s['id']}) 기능에 대해 "
                  f"화면, 서버 프로그램, 데이터, 인터페이스, 예외·권한 처리 현황을 분석한 결과를 기술한다. "
                  f"분석 결과는 신규 시스템(TO-BE) 요구사항 도출 및 설계의 기초 자료로 활용한다.")

    def gen_scope(self):
        m = self.spec['meta']
        n_src = len(re.findall(r'`[^`]+`', m.get('소스 파일', '')))
        rows = [['분석 대상', f"{self.spec['screen']['name']} ({self.spec['screen']['id']}) / 기능 ID {m.get('기능 ID', '-')}"],
                ['기능 유형', m.get('기능 유형', '-')],
                ['분석 대상 소스', f'{n_src}개 파일 (화면 XML, Handler, COM, 인터페이스, Factor)'],
                ['분석 방법', '소스 정적 분석(AI 자동 분석) 후 담당자 검토'],
                ['분석 기준일', m.get('추출일', '-')]]
        self.simple_table(['항목', '내용'], rows, [3.5, 13.5])

    # ── 전체 ──
    def build(self):
        self.cover()
        self.history_and_toc()
        self.header_footer()
        for i, ch in enumerate(self.prof['chapters'], 1):
            self.render_node(ch, 1, str(i))
        return self.doc


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--spec', required=True)
    ap.add_argument('--profile', required=True)
    ap.add_argument('--out', required=True)
    ap.add_argument('--keep-work', action='store_true')
    a = ap.parse_args()
    os.makedirs(a.out, exist_ok=True)
    spec = parse(open(a.spec, encoding='utf-8').read())
    prof = yaml.safe_load(open(a.profile, encoding='utf-8'))
    work = tempfile.mkdtemp(prefix='spec2docx_')
    b = Builder(spec, prof, work)
    doc = b.build()
    out = os.path.join(a.out, f"{spec['screen']['id']}_{prof['document']['title']}.docx")
    doc.save(out)
    uniq = sorted(set(b.placeholders))
    report = {
        'output': out,
        'figures': b.fig_no,
        'manual_placeholders': uniq,
        'checklist_by_category': b.cls_counts,
        'warnings': b.warnings,
    }
    rp = os.path.join(a.out, f"{spec['screen']['id']}_변환리포트.json")
    json.dump(report, open(rp, 'w', encoding='utf-8'), ensure_ascii=False, indent=2)
    print(json.dumps(report, ensure_ascii=False, indent=2))
    if not a.keep_work:
        shutil.rmtree(work, ignore_errors=True)


if __name__ == '__main__':
    main()
