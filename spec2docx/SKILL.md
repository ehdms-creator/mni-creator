---
name: spec2docx
description: iteration-asis-spec 등이 만든 현행 기능 상세 분석서(.md, 화면 1개 = md 1개)를 프로젝트 양식 프로파일(YAML)에 맞춰 「현행시스템분석서」 docx로 변환한다. Mermaid 다이어그램은 이미지로 렌더링하고, md에 없는 항목은 @@ 로 표시해 리포트에 집계한다. '현행시스템분석서 만들어줘', 'md를 docx 산출물로', '분석서 양식 변환' 요청에 사용.
---

# spec2docx — 분석서 md → 산출물 docx

## 구조 (양식과 변환 로직 분리)

```
spec-*.md ──parse_spec.py──▶ 구조화 모델(JSON, 양식 독립)
                                   │
profiles/<프로젝트>.yaml ─────────▶ build_docx.py ──▶ *.docx + 변환리포트.json
 (표지·목차 매핑·마스킹·분류규칙)        └ mermaid → PNG (mmdc)
```

**프로젝트마다 양식이 달라지면 `profiles/*.yaml` 만 복제·수정한다.** 파서와 빌더는 그대로 쓴다.

## 실행

```bash
pip install python-docx pyyaml pillow
npm i -g @mermaid-js/mermaid-cli          # Mermaid 이미지용 (없으면 원문 코드블록으로 대체)
export MMDC=$(which mmdc)
# 서버/컨테이너에서는: export PUPPETEER_EXECUTABLE_PATH=<chromium 경로>

python3 build_docx.py --spec samples/spec-WILPLNQIS104_01M.md \
                      --profile profiles/sample-profile.yaml --out samples/out
```

산출: `<화면ID>_<문서제목>.docx`, `<화면ID>_변환리포트.json`

## 프로파일(YAML)로 바꿀 수 있는 것

| 키 | 용도 |
|---|---|
| `document` | 표지(프로젝트명·기관·버전·작성자·검토자·작성일) |
| `path_rewrite` | 로컬 절대경로·추출자 문구 등 **정규식 마스킹** |
| `checklist` | 10장 체크박스 → 표 변환, 구분(결함 의심/참고/업무규칙 확인) 키워드 분류 |
| `chapters` | 출력 목차와 md 섹션 매핑. `source`(md 섹션), `generated`(자동문), `manual`(사람 입력, @@) |

md 부록(B-*, 스킬 내부 검증용)은 `chapters`에 매핑하지 않아 산출물에서 제외된다.

## 규칙

- md에 없는 내용은 **지어내지 않는다.** 양식에는 있는데 원천이 없으면 `@@ 작성 필요: …` 로 남긴다.
- 구분(AI 분류)은 키워드 기반 **초안**이다. 담당자가 검토해 확정한다.
- 목차는 필드로 삽입된다. Word에서 열 때 필드 갱신 안내가 나오면 '예'를 누르거나 목차 우클릭 → 필드 업데이트.

## 실제 양식 docx를 받았을 때

1. 목차·표 컬럼·표지 항목을 보고 `chapters` 와 `document` 를 새 프로파일로 작성한다.
2. 서식(머리글, 표 스타일, 도장란)까지 원본 그대로 유지해야 하면 `build_docx.py` 의 생성 방식을
   **원본 양식에 `{{placeholder}}` 를 심고 docxtpl 로 채우는 방식**으로 교체한다 (파서·프로파일은 재사용).
