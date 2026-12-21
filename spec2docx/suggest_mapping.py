#!/usr/bin/env python3
"""② 매핑 초안 생성기: 양식 구조(JSON) + 분석서 md → mapping.yaml 초안

AI/사람이 검토·확정하는 단계의 입력물을 만든다. 신뢰도(confidence)가 낮은 항목은
'@@' 로 비워 두고, 양식 어디에도 안 쓰인 md 섹션은 report 에 남긴다.

사용: python3 suggest_mapping.py 양식.structure.json 분석서.md [mapping.yaml]
"""
import difflib
import os
import re
import sys

import yaml

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from common import norm  # noqa: E402
from parse_spec import parse  # noqa: E402

SYN = yaml.safe_load(open(os.path.join(HERE, 'synonyms.yaml'), encoding='utf-8'))
GROUPS = [{norm(x) for x in g} for g in SYN['groups']]
FIG_KW = {k: [norm(x) for x in v] for k, v in SYN['figure_keywords'].items()}

CHECKLIST_HEADERS = ['번호', '구분', '항목', '내용', '확인상태']
DEFAULT_CATEGORIES = [
    {"label": "결함 의심", "keywords": ["바인딩 오류", "Injection", "불일치", "중복 조건"]},
    {"label": "참고(영향 낮음)", "keywords": ["잔재", "미사용", "선언만", "주석처리"]},
    {"label": "업무규칙 확인", "keywords": ["하드코딩", "고정 조건", "표시식"]},
]


def sim(a, b):
    na, nb = norm(a), norm(b)
    if not na or not nb:
        return 0.0
    if na == nb:
        return 1.0
    if any(na in g and nb in g for g in GROUPS):
        return 0.95
    if min(len(na), len(nb)) >= 2 and (na in nb or nb in na):
        return 0.8
    return difflib.SequenceMatcher(None, na, nb).ratio() * 0.7


def md_catalog(spec):
    cat = {"tables": [], "figs": [], "lists": [], "meta_keys": list(spec['meta'].keys())}

    def walk(secs):
        for s in secs:
            k = s['key'] or ''
            if k.startswith('B-') or k == 'appendix':
                continue
            ti = 0
            for b in s['blocks']:
                if b['type'] == 'table':
                    cat['tables'].append({"sec": k, "title": s['title'], "idx": ti,
                                          "headers": [re.sub(r'\*\*|`', '', h) for h in b['headers']],
                                          "kv": len(b['headers']) == 2 and norm(b['headers'][0]) in ('항목', '구분')})
                    ti += 1
                elif b['type'] == 'mermaid':
                    cat['figs'].append({"sec": k, "title": s['title'], "kind": b['kind']})
                elif b['type'] == 'list' and b['items'] and b['items'][0]['checked'] is not None:
                    cat['lists'].append({"sec": k, "title": s['title']})
            walk(s['children'])
    walk(spec['sections'])
    return cat


def best_col(h, md_headers):
    best, bs = None, 0
    for m in md_headers:
        sc = sim(h, m)
        if sc > bs:
            best, bs = m, sc
    return best, bs


def match_grid(t, cat, title):
    cands = [{"sec": x['sec'], "idx": x['idx'], "headers": x['headers'], "title": x['title']}
             for x in cat['tables'] if not x['kv']]
    for l in cat['lists']:
        cands.append({"sec": l['sec'], "idx": 0, "headers": CHECKLIST_HEADERS, "title": l['title'], "checklist": True})
    best = None
    for c in cands:
        cols = [best_col(h, c['headers'])[1] for h in t['headers']]
        score = 0.85 * (sum(cols) / max(len(cols), 1)) + 0.15 * sim(title, c['title'])
        if not best or score > best[0]:
            best = (score, c)
    return best


def match_kv(labels, cat):
    best = (0, None)
    # md 1.1 메타
    sets = [("meta", cat['meta_keys'])]
    for x in cat['tables']:
        if x['kv']:
            sets.append((x['sec'], None))
    return sets, best


def suggest(struct, spec):
    cat = md_catalog(spec)
    hs = {h['id']: h for h in struct['headings']}
    # 제목별 표 / 하위 제목 여부
    tables_by_h = {}
    for t in struct['tables']:
        tables_by_h.setdefault(t['after'], []).append(t)
    has_child = set()
    for i, h in enumerate(struct['headings'][:-1]):
        if struct['headings'][i + 1]['level'] > h['level']:
            has_child.add(h['id'])

    mapping = {"template": os.path.basename(struct['file']),
               "path_rewrite": [], "fields": {}, "tokens": {},
               "checklist": {"categories": DEFAULT_CATEGORIES, "default_label": "확인 필요"},
               "sections": []}
    report = {"low_confidence": [], "unmatched_template": []}
    used = set()

    # 표지 라벨
    for lab in struct['cover_labels']:
        n = norm(lab)
        if '작성일' in n or '일자' in n:
            mapping['fields'][lab] = '{meta.추출일}'
        else:
            mapping['fields'][lab] = '@@'
    for tok in struct['tokens']:
        n = norm(tok)
        mapping['tokens'][tok] = '{screen.id}' if 'id' in n else ('{screen.name}' if '명' in n else '@@')

    for h in struct['headings']:
        title = h['title']
        tbls = tables_by_h.get(h['id'], [])
        if tbls:
            for ni, t in enumerate(tbls):
                sec = {"heading": title}
                if ni:
                    sec['nth'] = ni
                if t['kind'] == 'kv':
                    keys = cat['meta_keys']
                    labels = {}
                    hit = 0
                    for lab in t['labels']:
                        k, s = best_col(lab, keys)
                        if s >= 0.7:
                            labels[lab] = k; hit += 1
                        else:
                            labels[lab] = '@@'
                    conf = hit / max(len(t['labels']), 1)
                    sec.update({"mode": "kv", "source": "meta", "labels": labels, "confidence": round(conf, 2)})
                    used.add('1.1')
                else:
                    sc, c = match_grid(t, cat, title)
                    if sc < 0.45:
                        sec.update({"mode": "table", "source": None, "confidence": round(sc, 2),
                                    "note": "일치하는 md 표 없음 — 직접 지정 필요"})
                        report['unmatched_template'].append(title)
                    else:
                        sources = [c['sec']]
                        if not c.get('checklist'):
                            same = [x for x in cat['tables'] if not x['kv'] and x['sec'] != c['sec']
                                    and [norm(v) for v in x['headers']] == [norm(v) for v in c['headers']]]
                            sources += [x['sec'] for x in same]
                        cols = {}
                        for hd in t['headers']:
                            m, s = best_col(hd, c['headers'])
                            if s >= 0.5:
                                cols[hd] = m
                            elif len(sources) > 1 and norm(hd) in ('구분', '분류', '대상'):
                                cols[hd] = '$section'
                            else:
                                cols[hd] = '@@'
                        sec.update({"mode": "table", "source": sources if len(sources) > 1 else sources[0],
                                    "table_index": c['idx'], "columns": cols, "confidence": round(sc, 2)})
                        if c.get('checklist'):
                            sec['mode'] = 'checklist'
                        used.update(sources)
                    if sec['confidence'] < 0.7:
                        report['low_confidence'].append(f"{title} ({sec['confidence']})")
                mapping['sections'].append(sec)
            continue
        if h['id'] in has_child:
            continue  # 장 제목(컨테이너)
        # 표 없는 말단 제목: 그림 자리 또는 수기 작성
        kind = None
        nt = norm(title)
        for k, kws in FIG_KW.items():
            if any(kw in nt for kw in kws):
                kind = k; break
        if kind:
            srcs = [f['sec'] for f in cat['figs'] if f['kind'] == kind]
            mapping['sections'].append({"heading": title, "mode": "figure", "kind": kind,
                                        "source": srcs, "confidence": 0.9 if srcs else 0.3})
            used.update(srcs)
        else:
            g = next((x['text'] for x in struct['guides'] if x['after'] == h['id']), None)
            mapping['sections'].append({"heading": title, "mode": "manual",
                                        "note": g or "사람이 작성", "confidence": 1.0})

    # 양식에 자리가 없는 md 데이터
    top = set()
    for x in cat['tables']:
        top.add((x['sec'], x['title']))
    for x in cat['figs'] + cat['lists']:
        top.add((x['sec'], x['title']))
    report['md_unused'] = sorted([f"{k} {t}" for k, t in top if k not in used and k not in ('1.1',)])
    mapping['_report'] = report
    return mapping


def main():
    struct = yaml.safe_load(open(sys.argv[1], encoding='utf-8'))
    spec = parse(open(sys.argv[2], encoding='utf-8').read())
    m = suggest(struct, spec)
    out = yaml.safe_dump(m, allow_unicode=True, sort_keys=False, width=110)
    if len(sys.argv) > 3:
        open(sys.argv[3], 'w', encoding='utf-8').write(out)
        r = m['_report']
        print(f"저장: {sys.argv[3]}")
        print(f"- 신뢰도 낮은 항목 : {r['low_confidence'] or '없음'}")
        print(f"- 매핑 못 한 양식항목: {r['unmatched_template'] or '없음'}")
        print(f"- 양식에 자리 없는 md: {len(r['md_unused'])}건 → {r['md_unused']}")
    else:
        print(out)


if __name__ == '__main__':
    main()
