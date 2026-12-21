#!/usr/bin/env python3
"""현행 기능 상세 분석서(md) → 구조화 JSON 파서.

양식(docx 등)과 무관한 '중간 표준 모델'을 만든다.

출력 구조:
{
  "screen": {"name": ..., "id": ...},
  "meta":   {"기능 ID": ..., "추출일": ..., ...},      # 1.1 기능 개요 표
  "sections": [ {key, level, title, blocks:[...], children:[...]} ]
}

block 종류:
  {"type":"table","headers":[..],"rows":[[..]]}
  {"type":"mermaid","kind":"flowchart","code":"..."}
  {"type":"para","text":"..."}
  {"type":"quote","text":"..."}
  {"type":"list","items":[{"checked":bool|None,"text":"..."}]}
"""
import json
import re
import sys

HEADING = re.compile(r'^(#{1,4})\s+(.*?)\s*$')
NUMBERED = re.compile(r'^(\d+(?:\.\d+)*)\.?\s+(.*)$')
APPENDIX_SUB = re.compile(r'^(B-\d+)\.?\s+(.*)$')
TITLE = re.compile(r'^(.*?)\s*[—\-–]\s*(.+?)\s*\((\w+)\)\s*$')
LIST_ITEM = re.compile(r'^\s*[-*]\s+(?:\[( |x|X)\]\s+)?(.*)$')


def split_row(line):
    line = line.strip()
    if line.startswith('|'):
        line = line[1:]
    if line.endswith('|'):
        line = line[:-1]
    line = line.replace('\\|', '\x00')
    return [c.strip().replace('\x00', '|') for c in line.split('|')]


def is_sep(line):
    return bool(re.match(r'^\s*\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)*\|?\s*$', line))


def parse_blocks(lines):
    blocks, i, n = [], 0, len(lines)
    para = []

    def flush():
        if para:
            blocks.append({"type": "para", "text": ' '.join(s.strip() for s in para)})
            para.clear()

    while i < n:
        ln = lines[i]
        s = ln.strip()
        if not s:
            flush(); i += 1; continue
        if s == '---':
            flush(); i += 1; continue
        if s.startswith('```'):
            flush()
            lang = s[3:].strip()
            j, buf = i + 1, []
            while j < n and not lines[j].strip().startswith('```'):
                buf.append(lines[j]); j += 1
            code = '\n'.join(buf)
            if lang == 'mermaid':
                kind = code.strip().split('\n', 1)[0].strip().split()[0] if code.strip() else ''
                blocks.append({"type": "mermaid", "kind": kind, "code": code})
            else:
                blocks.append({"type": "code", "lang": lang, "text": code})
            i = j + 1; continue
        if s.startswith('|') and i + 1 < n and is_sep(lines[i + 1]):
            flush()
            headers = split_row(s)
            j, rows = i + 2, []
            while j < n and lines[j].strip().startswith('|'):
                row = split_row(lines[j])
                row += [''] * (len(headers) - len(row))
                rows.append(row[:len(headers)])
                j += 1
            blocks.append({"type": "table", "headers": headers, "rows": rows})
            i = j; continue
        if s.startswith('>'):
            flush()
            buf = []
            while i < n and lines[i].strip().startswith('>'):
                buf.append(lines[i].strip().lstrip('>').strip()); i += 1
            blocks.append({"type": "quote", "text": ' '.join(buf)})
            continue
        m = LIST_ITEM.match(ln)
        if m:
            flush()
            items = []
            while i < n:
                m = LIST_ITEM.match(lines[i])
                if not m:
                    break
                chk = None if m.group(1) is None else (m.group(1).lower() == 'x')
                items.append({"checked": chk, "text": m.group(2).strip()})
                i += 1
            blocks.append({"type": "list", "items": items})
            continue
        para.append(ln); i += 1
    flush()
    return blocks


def parse(md_text):
    lines = md_text.splitlines()
    screen = {"name": "", "id": ""}
    flat = []  # (level, key, title, [lines])
    cur = None
    for ln in lines:
        m = HEADING.match(ln)
        if m:
            level, text = len(m.group(1)), m.group(2)
            if level == 1:
                t = TITLE.match(text)
                if t:
                    screen = {"name": t.group(2).strip(), "id": t.group(3)}
                else:
                    screen = {"name": text, "id": ""}
                cur = None
                continue
            key, title = None, text
            nm = NUMBERED.match(text)
            if nm:
                key, title = nm.group(1), nm.group(2)
            else:
                am = APPENDIX_SUB.match(text)
                if am:
                    key, title = am.group(1), am.group(2)
                elif text.startswith('부록'):
                    key = 'appendix'
            cur = [level, key, title, []]
            flat.append(cur)
            continue
        if cur is not None:
            cur[3].append(ln)

    sections, stack = [], []
    for level, key, title, body in flat:
        sec = {"key": key, "level": level, "title": title,
               "blocks": parse_blocks(body), "children": []}
        while stack and stack[-1]["level"] >= level:
            stack.pop()
        (stack[-1]["children"] if stack else sections).append(sec)
        stack.append(sec)

    doc = {"screen": screen, "meta": {}, "sections": sections}
    sec11 = find(doc, "1.1")
    if sec11:
        for b in sec11["blocks"]:
            if b["type"] == "table" and len(b["headers"]) >= 2:
                for r in b["rows"]:
                    doc["meta"][strip_md(r[0])] = r[1]
    return doc


def strip_md(s):
    return re.sub(r'\*\*|`', '', s).strip()


def find(doc_or_secs, key):
    secs = doc_or_secs["sections"] if isinstance(doc_or_secs, dict) else doc_or_secs
    for s in secs:
        if s["key"] == key:
            return s
        r = find(s["children"], key)
        if r:
            return r
    return None


if __name__ == '__main__':
    src = sys.argv[1]
    out = parse(open(src, encoding='utf-8').read())
    json.dump(out, sys.stdout if len(sys.argv) < 3 else open(sys.argv[2], 'w', encoding='utf-8'),
              ensure_ascii=False, indent=2)
