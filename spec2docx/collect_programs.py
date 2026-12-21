#!/usr/bin/env python3
"""프로그램 목록 수집기: 분석서 md(N개) → programs.json (양식 독립 중간 모델)

화면 1개 md 에서 뽑는 것
  1.1 '소스 파일'      → 화면 XML / Handler / COM / Interface / Factor 경로 → 프로그램 1행씩
  부록 B-1 Factor 표   → 모듈의 다른 Factor(예: T01Factor)와 Factor별 메서드 수, 이 화면의 사용 메서드
  부록 B-3 COM 체인 표 → COM 메서드 수
여러 md 를 합칠 때 같은 프로그램(Handler/COM/Factor)은 한 행으로 병합하고
'관련 화면/기능 ID' 만 누적한다.

사용: python3 collect_programs.py spec1.md spec2.md ... [-o programs.json] [--profile profiles/program-list.yaml]
      (디렉터리를 주면 그 안의 spec-*.md 를 모두 읽는다)
"""
import argparse
import glob
import json
import os
import re
import sys

import yaml

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from parse_spec import parse, find  # noqa: E402

TYPE_BY_LABEL = {'화면': '화면', 'handler': 'Handler', 'com': 'COM', '인터페이스': 'Interface',
                 'interface': 'Interface', 'factor': 'Factor'}
TYPE_ORDER = {'화면': 0, 'Handler': 1, 'COM': 2, 'Interface': 3, 'Factor': 4}


def basename_noext(path):
    return re.split(r'[\\/]', path)[-1].rsplit('.', 1)[0]


def module_of(program_id):
    m = re.match(r'^([A-Za-z]+\d+)(?:Handler|COM|[RT]\d+Factor|Factor)?$', program_id)
    return m.group(1).upper() if m else ''


def biz_of(module):
    m = re.match(r'^([A-Za-z]+)', module or '')
    return m.group(1).upper() if m else ''


def derived_name(ptype, module, program_id):
    if ptype == 'Handler':
        return f'{module} 요청 처리(Handler)'
    if ptype == 'COM':
        return f'{module} 업무 조합(COM)'
    if ptype == 'Interface':
        return f'{module} 인터페이스'
    if ptype == 'Factor':
        kind = {'R': '조회', 'T': '변경'}.get((re.search(r'([RT])\d+Factor', program_id) or [None, ''])[1], '')
        return f'{module} 데이터 처리' + (f'({kind})' if kind else '')
    return ''


def tables_of(sec):
    return [b for b in (sec['blocks'] if sec else []) if b['type'] == 'table']


def collect_one(spec, rewrites, src_name=''):
    meta, screen = spec['meta'], spec['screen']
    fid = re.sub(r'\*\*|`', '', meta.get('기능 ID', '')).strip()
    fname = meta.get('기능명', screen['name'])
    ftype = meta.get('기능 유형', '')
    progs = {}

    def rw(p):
        for pat, rep in rewrites:
            p = pat.sub(rep, p)
        return p

    # 1) 소스 파일
    for part in re.split(r'<br\s*/?>', meta.get('소스 파일', '')):
        m = re.match(r'^\s*([^:：]+)[:：]\s*(.+)$', part.strip())
        if not m:
            continue
        ptype = TYPE_BY_LABEL.get(m.group(1).strip().lower())
        if not ptype:
            continue
        for path in re.findall(r'`([^`]+)`', m.group(2)):
            pid = basename_noext(path)
            progs[(pid, ptype)] = {"program_id": pid, "type": ptype, "path": rw(path),
                                   "path_inferred": False}
    # Handler 로 모듈 결정 (화면 행의 모듈로 사용)
    handler = next((p for p in progs.values() if p['type'] == 'Handler'), None)
    module = module_of(handler['program_id']) if handler else ''

    # 2) 부록 B-1: Factor 표 → 다른 Factor + 메서드
    methods, used = {}, {}
    b1 = find(spec, 'B-1')
    for t in tables_of(b1):
        h = t['headers']
        if 'Factor' in h and any('메서드' in x for x in h) and any('사용' in x for x in h):
            ci, mi = h.index('Factor'), next(i for i, x in enumerate(h) if '메서드' in x)
            ui = next(i for i, x in enumerate(h) if '사용' in x)
            for r in t['rows']:
                methods.setdefault(r[ci], []).append(r[mi])
                if '✅' in r[ui]:
                    used.setdefault(r[ci], []).append(r[mi])
    factor_dir = None
    for p in progs.values():
        if p['type'] == 'Factor':
            factor_dir = re.split(r'(?<=[\\/])', p['path'])
            factor_dir = ''.join(factor_dir[:-1])
    for fac in methods:
        if (fac, 'Factor') not in progs:
            progs[(fac, 'Factor')] = {"program_id": fac, "type": "Factor",
                                      "path": (factor_dir + fac + '.java') if factor_dir else '',
                                      "path_inferred": bool(factor_dir)}
    # 3) 부록 B-3: COM 메서드 수 (가장 큰 표)
    com_n = 0
    for t in tables_of(find(spec, 'B-3')):
        if t['headers'] and t['headers'][0].startswith('COM'):
            com_n = max(com_n, len(t['rows']))

    out = []
    for (pid, ptype), p in progs.items():
        p.update({"module": module, "biz": biz_of(module),
                  "function_ids": [fid] if fid else [],
                  "method_count": None, "used_methods": [], "note": '', "source_md": [src_name]})
        if ptype == '화면':
            p['program_name'], p['name_source'] = fname, 'md'
            p['note'] = f'기능유형: {ftype}' if ftype else ''
        else:
            p['program_name'], p['name_source'] = derived_name(ptype, module, pid), 'derived'
        if ptype == 'Factor':
            p['method_count'] = len(methods.get(pid, [])) or None
            p['used_methods'] = used.get(pid, [])
            if p['path_inferred']:
                p['note'] = '경로: 동일 패키지로 추정'
        if ptype == 'COM' and com_n:
            p['method_count'] = com_n
        # 이 화면이 실제로 쓰는 프로그램만 '관련 화면'에 연결 (이 화면이 쓰지 않는 Factor 는 비움)
        uses = ptype != 'Factor' or bool(p['used_methods'])
        p['screens'] = [screen['id']] if uses else []
        if not uses:
            p['function_ids'] = []
        out.append(p)
    return out


def merge(all_progs):
    merged = {}
    for p in all_progs:
        k = (p['program_id'], p['type'])
        if k not in merged:
            merged[k] = p; continue
        q = merged[k]
        for f in ('screens', 'function_ids', 'used_methods', 'source_md'):
            q[f] = sorted(set(q[f]) | set(p[f]))
        if p['method_count'] and not q['method_count']:
            q['method_count'] = p['method_count']
        if q['path_inferred'] and not p['path_inferred']:
            q['path'], q['path_inferred'] = p['path'], False
            if q['note'].startswith('경로: 동일'):
                q['note'] = ''
    res = sorted(merged.values(), key=lambda p: (p['biz'], p['module'], TYPE_ORDER.get(p['type'], 9), p['program_id']))
    return res


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('inputs', nargs='+')
    ap.add_argument('-o', '--out', default='programs.json')
    ap.add_argument('--profile', default=os.path.join(HERE, 'profiles', 'program-list.yaml'))
    a = ap.parse_args()
    prof = yaml.safe_load(open(a.profile, encoding='utf-8')) if os.path.exists(a.profile) else {}
    rewrites = [(re.compile(r['pattern']), r['replace']) for r in prof.get('path_rewrite') or []]
    files = []
    for x in a.inputs:
        files += sorted(glob.glob(os.path.join(x, 'spec-*.md'))) if os.path.isdir(x) else [x]
    allp = []
    for f in files:
        spec = parse(open(f, encoding='utf-8').read())
        allp += collect_one(spec, rewrites, os.path.basename(f))
    res = merge(allp)
    json.dump({"inputs": [os.path.basename(f) for f in files], "programs": res},
              open(a.out, 'w', encoding='utf-8'), ensure_ascii=False, indent=2)
    print(f'{len(files)}개 md → 프로그램 {len(res)}건 → {a.out}')


if __name__ == '__main__':
    main()
