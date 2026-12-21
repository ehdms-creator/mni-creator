"""추출기/매핑/채움 엔진이 공유하는 유틸."""
import hashlib
import json
import os
import re
import shutil
import subprocess

from docx.oxml.ns import qn

NUM_PREFIX = re.compile(r'^\s*(?:제\s*\d+\s*[장절항]|[\dⅠ-Ⅻ]+(?:\.\d+)*\s*[\.\)]?|[가-힣A-Za-z]\s*[\.\)]|[①-⑩])\s*')


def norm(s):
    """비교용 정규화: 공백/기호 제거, 소문자"""
    return re.sub(r'[\s\.\-_/·:()\[\]]+', '', (s or '')).lower()


def strip_num(title):
    t = NUM_PREFIX.sub('', title or '', count=1).strip()
    return t or (title or '').strip()


def clean_md(text):
    """md 인라인 표기 제거 → 순수 텍스트 (<br/> 는 줄바꿈)"""
    t = re.sub(r'<br\s*/?>', '\n', text or '')
    t = re.sub(r'\*\*(.+?)\*\*', r'\1', t)
    t = t.replace('`', '')
    return t.strip()


def is_shaded(cell):
    tcpr = cell._element.tcPr
    if tcpr is None:
        return False
    shd = tcpr.find(qn('w:shd'))
    if shd is None:
        return False
    fill = (shd.get(qn('w:fill')) or '').lower()
    return fill not in ('', 'auto', 'ffffff')


def unique_cells(row):
    seen, out = set(), []
    for c in row.cells:
        if id(c._tc) not in seen:
            seen.add(id(c._tc)); out.append(c)
    return out


def render_mermaid(code, workdir, mmdc=None):
    """mermaid → PNG. 실패하면 None"""
    mmdc = mmdc or os.environ.get('MMDC') or shutil.which('mmdc')
    if not mmdc:
        return None
    os.makedirs(workdir, exist_ok=True)
    key = hashlib.sha1(code.encode()).hexdigest()[:12]
    png = os.path.join(workdir, f'mmd_{key}.png')
    if os.path.exists(png):
        return png
    src = os.path.join(workdir, f'mmd_{key}.mmd')
    open(src, 'w', encoding='utf-8').write(code)
    pup = os.path.join(workdir, 'puppeteer.json')
    cfg = {"args": ["--no-sandbox", "--disable-setuid-sandbox"]}
    if os.environ.get('PUPPETEER_EXECUTABLE_PATH'):
        cfg['executablePath'] = os.environ['PUPPETEER_EXECUTABLE_PATH']
    json.dump(cfg, open(pup, 'w'))
    mc = os.path.join(workdir, 'mermaid.json')
    json.dump({"theme": "default",
               "themeVariables": {"fontFamily": "Malgun Gothic, NanumGothic, sans-serif"}}, open(mc, 'w'))
    r = subprocess.run([mmdc, '-i', src, '-o', png, '-p', pup, '-c', mc, '-s', '2', '-b', 'white'],
                       capture_output=True, text=True, timeout=120)
    return png if r.returncode == 0 and os.path.exists(png) else None
