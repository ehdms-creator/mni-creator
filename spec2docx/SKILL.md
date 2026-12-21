---
name: spec2docx
description: iteration-asis-spec 등이 만든 현행 기능 상세 분석서(.md, 화면 1개 = md 1개)를 프로젝트별 양식 docx에 맞춰 산출물(현행시스템분석서 등)로 변환한다. 양식에서 구조를 추출하고, md 항목과의 매핑(mapping.yaml)만 프로젝트마다 확정하면 나머지 코드는 재사용된다. '현행시스템분석서 만들어줘', 'md를 양식에 맞춰 docx로', '새 프로젝트 양식 매핑' 요청에 사용.
---

# spec2docx — 분석서 md → 프로젝트 양식 docx

## 핵심 아이디어

프로젝트마다 양식이 달라도 **코드는 그대로**, 바뀌는 것은 `mapping.yaml` 하나뿐이다.

```
①양식 추출 ──▶ ②매핑 초안 ──(AI/사람 확정)──▶ ③양식 채우기
extract_template   suggest_mapping            fill_docx
(재사용 코드)       (재사용 + synonyms.yaml)    (재사용 코드)
                   └ 프로젝트마다 확정하는 유일한 산출물: mapping.yaml
```

## 절차 (새 프로젝트/새 양식)

```bash
pip install python-docx pyyaml pillow
npm i -g @mermaid-js/mermaid-cli && export MMDC=$(which mmdc)
# 서버/컨테이너: export PUPPETEER_EXECUTABLE_PATH=<chromium 경로>

# ① 양식 구조 추출 — 제목 계층, 표(grid/kv), 헤더, 라벨, {{토큰}}, 안내문구
python3 extract_template.py 양식.docx 양식.structure.json

# ② 매핑 초안 — 양식 표 헤더 ↔ md 표 헤더 유사도(동의어 사전 포함)로 자동 연결
python3 suggest_mapping.py 양식.structure.json spec-XXX.md mapping.yaml
#   → 터미널에 '신뢰도 낮은 항목 / 매핑 못한 양식 항목 / 양식에 자리 없는 md' 가 출력된다

# (사람/AI 확정) mapping.yaml 검토·수정: @@ 항목, confidence < 0.7, path_rewrite, fields

# ③ 채우기 — 원본 양식 서식 그대로, 값만 주입
python3 fill_docx.py --template 양식.docx --mapping mapping.yaml --spec spec-XXX.md --out out/
#   → out/<이름>.docx + <이름>.report.json (채운 행 수, 미매핑 컬럼, 경고, 양식에 못 담은 md 섹션)
```

같은 프로젝트의 다른 화면은 ①②를 다시 하지 않고 ③만 실행한다 (mapping.yaml 재사용).

## mapping.yaml 요약

| 키 | 의미 |
|---|---|
| `fields` | 라벨 셀 오른쪽 채움 (표지: 프로젝트명, 버전…). 값 `{meta.추출일}` `{screen.name}` `@@` `=상수` |
| `tokens` | 양식의 `{{토큰}}` 치환 |
| `path_rewrite` | 로컬 절대경로·추출자 문구 등 정규식 마스킹 |
| `checklist` | md 10장 체크박스 → 구분 분류 키워드 |
| `sections[].heading` | 양식 제목(번호 제외) |
| `sections[].mode` | `kv` / `table` / `checklist` / `figure` / `text` / `manual` |
| `sections[].source` | md 섹션 번호 (리스트면 표를 이어 붙임), `meta` = md 1.1 표 |
| `sections[].columns` | 양식 헤더 → md 헤더. 특수값: `$no`(번호) `$section`(출처 섹션명) `=상수` `@@`(미매핑) |

## 규칙

- md에 없는 값은 **지어내지 않는다**. 양식에는 있는데 원천이 없으면 `@@ 작성 필요` (노란 형광)로 남긴다.
- 리포트의 **`md_not_in_template`** 은 '양식에 자리가 없어 산출물에서 빠진 md 섹션'이다. 누락이 아닌지 반드시 확인한다.
- 구분(AI 분류)은 키워드 기반 초안이다. 담당자가 검토해 확정한다.
- 동의어 사전 `synonyms.yaml` 은 프로젝트를 거치며 계속 추가한다 (매핑 정확도가 올라간다).
- 한계: 병합 셀이 많은 표, 텍스트 상자로 만든 양식, 다단 헤더(2행 이상은 감지하나 미검증), xlsx/hwp 양식은 미지원.

## 프로그램 목록 (집계형 산출물)

화면 md **여러 개**를 모아 프로그램(화면 XML / Handler / COM / Interface / Factor) 단위로 한 줄씩 만든다.
같은 Handler·COM·Factor 는 한 행으로 병합하고 관련 화면/기능 ID 만 누적한다.

```bash
# ① 수집·병합 → programs.json (양식 독립)   디렉터리를 주면 spec-*.md 전부 읽음
python3 collect_programs.py samples/ -o programs.json
# ② 출력 — 새로 만들기 (profiles/program-list.yaml 의 columns 순서/헤더)
python3 export_programs.py programs.json -o 프로그램목록.xlsx
#    또는 기존 양식 xlsx 채우기 (헤더 행 자동 탐지 + 동의어 사전으로 열 연결, 서식 유지)
python3 export_programs.py programs.json -o 프로그램목록.xlsx --template 양식.xlsx [--sheet 시트명]
```

- md 에서 뽑는 곳: 1.1 `소스 파일`, 부록 B-1(Factor 메서드), B-3(COM 메서드). **프로그램 한글명은 md 에 없어** 화면은 기능명, 나머지는 ID·유형에서 유도한 값(`name_source: derived`)이며 `확인필요` 시트에 모아 준다.
- 이 화면이 쓰지 않는 Factor(예: T01)는 경로가 '동일 패키지 추정'이고 관련 화면이 비어 있다 → `확인필요` 시트.
- 양식 채움 결과는 `fields_not_in_template`(양식에 칸이 없어 빠진 필드), `template_columns_unmapped`(채울 값을 못 찾은 양식 열)를 출력한다.
- YAML 주의: `no`, `No`, `yes` 등은 불리언으로 읽힌다. 프로파일/사전에서는 반드시 따옴표로 감싼다.

## 파일

| 파일 | 역할 |
|---|---|
| `parse_spec.py` | md → 구조화 JSON (섹션/표/mermaid/체크리스트) |
| `extract_template.py` | ① 양식 추출기 |
| `suggest_mapping.py` + `synonyms.yaml` | ② 매핑 초안 생성기 |
| `fill_docx.py` | ③ 채움 엔진 |
| `common.py` | 공용 유틸 (정규화, mermaid 렌더) |
| `collect_programs.py` / `export_programs.py` + `profiles/program-list.yaml` | 프로그램 목록 수집·병합 / xlsx 출력(새로 또는 양식 채움) |
| `build_docx.py` + `profiles/sample-profile.yaml` | (보조) 양식 파일이 아직 없을 때 임의 양식으로 처음부터 생성 |
| `samples/` | 검증용 양식 2종(A/B), 추출·매핑·결과 예시 |
