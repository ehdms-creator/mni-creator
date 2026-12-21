# 현행 기능 상세 분석서 — 지사별 시행종목 조회 (WILPLNQIS104_01M)

## 1. 기능 개요

### 1.1 기능 개요

| 항목 | 내용 |
|------|------|
| **기능 ID** | FN-PLN104-01M-001 |
| **기능명** | 지사별 시행종목 조회 |
| **소스 파일** | 화면: `C:\NQNet.Project\Workspace\qis-was\WebRoot\QIS\PLN\WILPLNQIS104_01M.xml`<br/>Handler: `C:\NQNet.Project\Workspace\qis-was\src\com\qis\pln\pln104\PLN104Handler.java`<br/>COM: `C:\NQNet.Project\Workspace\qis-was\src\com\qis\pln\pln104\PLN104COM.java`<br/>인터페이스: `C:\NQNet.Project\Workspace\qis-was\src\com\qis\pln\pln104\PLN104.java`<br/>Factor: `C:\NQNet.Project\Workspace\qis-was\src\com\qis\pln\pln104\PLN104R01Factor.java` |
| **관련 화면** | `WILPLNQIS104_01M` (메인). 시험선택 팝업은 공통함수 `fnc_selectExam`(pub_js::pub_function.js)이 호출하며 해당 팝업 XML은 이 워크스페이스에 없음 → 10. 특이사항 참조 |
| **기능 유형** | 조회 |
| **추출일** | 2026-12-10 |
| **추출자** | AI 자동분석 (IntelliCen) |

### 1.2 조회조건 (WILPLNQIS104_01M)

| 구분 | 컴포넌트 ID | 화면 표시명 | 입력 유형 | 비고 |
|------|------------|-----------|----------|------|
| 조회조건 | `edt_impl_plan_nm` | 시험명 | Edit (Enable=FALSE) | 직접입력 불가. 시험선택 팝업에서 설정 |
| 조회조건 | `btn_popup` | 시험선택 | Button | `fnc_selectExam(this, edt_impl_plan_nm)` 공통 팝업 호출 |
| 조회조건 | `cob_Brch` | 지사 | Combo | `fnc_setBrchLst(cob_Brch, GBL_BRCHCD)` 로 초기화 |
| 조회조건 | `cob_Silpilans` | 시험일자 | Combo | `ds_exam_dttm` 바인딩 (CodeColumn=EXAM_DT, DataColumn=EXAM_DT_LABEL). 변경 시 목록 클리어 후 재조회 |

### 1.3 그리드 컬럼 (WILPLNQIS104_01M)

그리드: `grid_Brchimpljm` (BindDataset=`ds_brchimpljm`, MultiSelect=TRUE, OnHeadClick=`grid_Brchimpljm_OnHeadClick` → `fnc_GridSort`)

| 컬럼순번 | 헤더명 | colid | 폭 | 비고 |
|---------|--------|-------|-----|------|
| 0 | No | `row_num` | 35 | SQL ROWNUM |
| 1 | 종목코드 | `jm_cd` | 71 | |
| 2 | 종목명 | `jm_fld_nm` | 170 | |
| 3 | 선택 분야 | `selfld_cd` | 66 | |
| 4 | 선택 분야명 | `selfld_nm` | 83 | |
| 5 | 작업 구분 | `exam_dtl_typ_nm` | 60 | |
| 6 | 부 | `sect` | 30 | |
| 7 | 시험일정 공개여부 | `emschd_pub_gb_nm` | 64 | 표시 expr: `decode(EMSCHD_PUB_GB_CCD,'1','선공개','2','후공개')` |

### 1.4 버튼 (WILPLNQIS104_01M)

| 버튼 ID | 표시명 | 이벤트 | 동작 |
|---------|--------|--------|------|
| `btn_popup` | 시험선택 | OnClick=`btn_popup_OnClick` | `fnc_selectExam` 공통 팝업 호출 → 시험일자 재조회(`searchExamDtList`) → 목록 클리어 |

공통 버튼 제어: `fnc_SetButtonList(this, "TFFFFTFT")` — R/W 권한 모두 동일 값 적용. 스크립트에 구현된 공통 버튼 함수: `fn_search`(조회), `fn_excel`(엑셀: `grid_Brchimpljm.ExportExcelEx("doc")`), `fn_end`(종료: Close). `fn_save`/`fn_delete`/`fn_cancel`/`fn_print`는 빈 함수(미구현).

### 1.5 Dataset 정의 (WILPLNQIS104_01M)

| Dataset ID | 용도 | 컬럼 | 입출력 |
|-----------|------|------|--------|
| `ds_brchimpljm` | 지사별 시행종목 목록 (그리드 바인딩) | row_num, jm_cd, jm_fld_nm, impl_brch_cd, brch_nm, selfld_cd, selfld_nm, sect, emschd_pub_gb_ccd, emschd_pub_gb_nm, exam_dtl_typ_ccd, exam_dtl_typ_nm | 출력 (`svc_ds_brchimpljm`) |
| `ds_exam_dttm` | 시험일자 콤보 | EXAM_DT_LABEL, EXAM_DT | 출력 (`svc_ds_exam_dttm`) |
| `ds_brch` | 지사 콤보용 | CHK, IMPL_BRCH_CD, BRCH_NM, BRCH_TRTH_NM | 선언만 존재 (`fnc_setBrchLst` 내부 사용 추정) |
| `ds_sworkgb` | 전문작업구분 | COM_CD, COM_CD_NM | 출력 (`svc_ds_sworkgb`) — 화면 컴포넌트 바인딩 없음 |

### 1.6 처리 목록 (WILPLNQIS104_01M)

| MethodName | URL | 입력 파라미터 | 출력 Dataset | 호출 시점 |
|-----------|-----|--------------|-------------|----------|
| `searchExamDtList` | `QIS_SVC::pln104.app?cmd=searchExamDtList` | impl_plan_id, seq_no | `ds_exam_dttm=svc_ds_exam_dttm` | 화면 로드 시(기선택 시험 존재 시), 시험선택 팝업 호출 후 |
| `searchSWorkGb` | `QIS_SVC::pln104.app?cmd=searchSWorkGb` | (없음) | `ds_sworkgb=svc_ds_sworkgb` | 화면 로드 시 무조건 |
| `searchBrchImplJmList` | `QIS_SVC::pln104.app?cmd=searchBrchImplJmList` | impl_plan_id, seq_no, impl_brch_cd, exam_dt | `ds_brchimpljm=svc_ds_brchimpljm` | 조회(`fn_search`), 시험일자 콤보 변경(`cob_Silpilans_OnChanged`) 시 |

---

## 2. 화면 기능 흐름도 (Flowchart)

```mermaid
flowchart TD
    Start([시작]) --> Load["화면 로드"]
    Load --> Auth["권한 확인 fnc_getFormAuth"]
    Auth --> BrchInit["지사 콤보 초기화 fnc_setBrchLst"]
    BrchInit --> ExamKey["시험키 설정 fnc_setExamKeyVal"]
    ExamKey --> Cond{"기선택 시험 존재 여부"}
    Cond -->|"선택됨"| DtList["시험일자 조회 searchExamDtList"]
    Cond -->|"미선택"| WorkGb["전문작업구분 조회 searchSWorkGb"]
    DtList --> WorkGb
    WorkGb --> Ready["조회 대기"]
    Ready -->|"시험선택 버튼 클릭"| Popup["시험선택 팝업 fnc_selectExam"]
    Popup --> DtList2["시험일자 재조회 searchExamDtList"]
    DtList2 --> Clear["목록 클리어 ds_brchimpljm.ClearData"]
    Clear --> Ready
    Ready -->|"조회 클릭"| Valid{"유효성 검사"}
    Valid -->|"시험명 없음"| Msg1["시험을 먼저 선택하여 주십시오"]
    Valid -->|"시험일자 미선택"| Msg2["시험일자를 먼저 선택하여 주십시오"]
    Valid -->|"통과"| Search["지사별 시행종목 조회 searchBrchImplJmList"]
    Search --> Grid["그리드 표시 grid_Brchimpljm"]
    Grid -->|"시험일자 콤보 변경"| Clear2["목록 클리어 후 재조회"]
    Clear2 --> Search
    Grid -->|"엑셀 버튼"| Excel["ExportExcelEx"]
    Grid -->|"그리드 헤더 클릭"| Sort["fnc_GridSort 정렬"]
```

---

## 3. 클래스 다이어그램 (Class Diagram)

> 본 모듈은 VO 클래스를 사용하지 않고 MiPlatform Dataset(`com.tobesoft.platform.data.Dataset`)으로 데이터를 주고받는다.

```mermaid
classDiagram
    class PLN104Handler {
        +void execute()
    }

    class PLN104 {
        <<interface>>
        +DatasetListEx searchExamDtList()
        +DatasetListEx searchSWorkGb()
        +DatasetListEx searchBrchImplJmList()
    }

    class PLN104COM {
        +DatasetListEx searchExamDtList()
        +DatasetListEx searchSWorkGb()
        +DatasetListEx searchBrchImplJmList()
    }

    class PLN104R01Factor {
        +DatasetListEx searchExamDtList()
        +DatasetListEx searchSWorkGb()
        +DatasetListEx searchBrchImplJmList()
    }

    PLN104Handler --> PLN104COM : 생성 및 copyResource 후 호출
    PLN104COM ..|> PLN104 : implements
    PLN104COM --> PLN104R01Factor : addFactor + invokerAll
```

---

## 4. ER 다이어그램 (Entity Relationship)

### 4.1 ER 다이어그램

```mermaid
erDiagram
    kh_brch_impl_exam {
        string impl_plan_id
        string seq_no
        string impl_brch_cd
        string jm_cd
        string selfld_cd
        string jm_exam_dtl_cd
        string emschd_pub_gb_ccd
    }

    kh_impl_exam_dt_plan {
        string impl_plan_id
        string seq_no
        string jm_cd
        string selfld_cd
        string jm_exam_dtl_cd
        string exam_dt
        string sect
        string brch_plan_yn_ccd
        string exam_dtl_typ_ccd
    }

    kh_jm_exam_dtl_typ {
        string seq_no
        string jm_cd
        string selfld_cd
        string jm_exam_dtl_cd
        string exam_dtl_typ_ccd
    }

    kh_jm_cd {
        string jm_cd
        string jm_fld_nm
        string qualgb_cd
    }

    kh_selfld_cd {
        string selfld_cd
        string selfld_nm
    }

    kh_brch_cd {
        string brch_cd
        string brch_nm
    }

    kh_com_cd {
        string grup_cd
        string com_cd
        string com_cd_nm
    }

    kh_exam_tm_plan {
        string impl_plan_id
        string seq_no
        string exam_dt
        string exam_dtl_typ_ccd
        string sect
        string exam_start_tm
        string entr_tm
        string suhm_tm_mi
    }

    kh_hday_mng {
        string dt
        string hday_yn
        string rmk
    }

    kh_impl_schd {
        string impl_plan_id
        string seq_no
        string schd_item_ccd
        string start_dt
        string end_dt
    }

    kh_copy_t {
        number no
    }

    kh_brch_impl_exam ||--o{ kh_impl_exam_dt_plan : "impl_plan_id seq_no jm_cd selfld_cd jm_exam_dtl_cd"
    kh_brch_impl_exam }o--|| kh_brch_cd : "impl_brch_cd = brch_cd"
    kh_brch_impl_exam }o--|| kh_jm_cd : "jm_cd"
    kh_brch_impl_exam }o--|| kh_selfld_cd : "selfld_cd"
    kh_impl_exam_dt_plan ||--o{ kh_jm_exam_dtl_typ : "seq_no jm_cd selfld_cd jm_exam_dtl_cd"
    kh_jm_exam_dtl_typ }o--|| kh_com_cd : "exam_dtl_typ_ccd = com_cd"
    kh_exam_tm_plan }o--|| kh_hday_mng : "exam_dt = dt"
    kh_impl_schd ||--o{ kh_copy_t : "접수기간 일수만큼 no 생성"
```

### 4.2 물리적 ERD — 컬럼 매핑표

| 테이블 | 컬럼명 | 한글명 |
|--------|--------|--------|
| kh_brch_impl_exam | impl_plan_id | 시험계획번호 |
| kh_brch_impl_exam | seq_no | 차수 |
| kh_brch_impl_exam | impl_brch_cd | 시행지사코드 |
| kh_brch_impl_exam | jm_cd | 종목코드 |
| kh_brch_impl_exam | selfld_cd | 선택분야코드 |
| kh_brch_impl_exam | jm_exam_dtl_cd | 종목시험상세코드 |
| kh_brch_impl_exam | emschd_pub_gb_ccd | 시험일정공개구분코드 |
| kh_impl_exam_dt_plan | impl_plan_id | 시험계획번호 |
| kh_impl_exam_dt_plan | seq_no | 차수 |
| kh_impl_exam_dt_plan | jm_cd | 종목코드 |
| kh_impl_exam_dt_plan | selfld_cd | 선택분야코드 |
| kh_impl_exam_dt_plan | jm_exam_dtl_cd | 종목시험상세코드 |
| kh_impl_exam_dt_plan | exam_dt | 시험일자 |
| kh_impl_exam_dt_plan | sect | 부 |
| kh_impl_exam_dt_plan | brch_plan_yn_ccd | 지사계획여부코드 |
| kh_impl_exam_dt_plan | exam_dtl_typ_ccd | 시험상세유형코드 |
| kh_jm_exam_dtl_typ | seq_no | 차수 |
| kh_jm_exam_dtl_typ | jm_cd | 종목코드 |
| kh_jm_exam_dtl_typ | selfld_cd | 선택분야코드 |
| kh_jm_exam_dtl_typ | jm_exam_dtl_cd | 종목시험상세코드 |
| kh_jm_exam_dtl_typ | exam_dtl_typ_ccd | 시험상세유형코드 |
| kh_jm_cd | jm_cd | 종목코드 |
| kh_jm_cd | jm_fld_nm | 종목명(분야명) |
| kh_jm_cd | qualgb_cd | 자격구분코드 |
| kh_selfld_cd | selfld_cd | 선택분야코드 |
| kh_selfld_cd | selfld_nm | 선택분야명 |
| kh_brch_cd | brch_cd | 지사코드 |
| kh_brch_cd | brch_nm | 지사명 |
| kh_com_cd | grup_cd | 그룹코드 |
| kh_com_cd | com_cd | 공통코드 |
| kh_com_cd | com_cd_nm | 공통코드명 |
| kh_exam_tm_plan | impl_plan_id | 시험계획번호 |
| kh_exam_tm_plan | seq_no | 차수 |
| kh_exam_tm_plan | exam_dt | 시험일자 |
| kh_exam_tm_plan | exam_dtl_typ_ccd | 시험상세유형코드 |
| kh_exam_tm_plan | sect | 부 |
| kh_exam_tm_plan | exam_start_tm | 시험시작시간 |
| kh_exam_tm_plan | entr_tm | 입실시간 |
| kh_exam_tm_plan | suhm_tm_mi | 수험시간(분) |
| kh_hday_mng | dt | 일자 |
| kh_hday_mng | hday_yn | 휴무여부 |
| kh_hday_mng | rmk | 비고 |
| kh_impl_schd | impl_plan_id | 시험계획번호 |
| kh_impl_schd | seq_no | 차수 |
| kh_impl_schd | schd_item_ccd | 일정항목코드 |
| kh_impl_schd | start_dt | 시작일자 |
| kh_impl_schd | end_dt | 종료일자 |
| kh_copy_t | no | 순번 |

---

## 5. 시퀀스 다이어그램 (Sequence Diagram)

### 5.1 시험일자 조회 (searchExamDtList — 화면 로드 시 기선택 시험 존재 / 시험선택 팝업 호출 후)

```mermaid
sequenceDiagram
    participant Browser as 브라우저 WILPLNQIS104_01M
    participant Handler as PLN104Handler
    participant COM as PLN104COM
    participant Factor as PLN104R01Factor
    participant DB as Database

    Browser->>Handler: POST pln104.app cmd=searchExamDtList
    Note over Browser: 파라미터 impl_plan_id seq_no
    Handler->>COM: searchExamDtList
    COM->>Factor: addFactor searchExamDtList 후 invokerAll
    Factor->>DB: SELECT kh_exam_tm_plan JOIN kh_hday_mng
    DB-->>Factor: 시험일자 목록
    Factor->>DB: SELECT MIN start_dt FROM kh_impl_schd WHERE schd_item_ccd=10
    DB-->>Factor: 접수시작일자
    Factor->>DB: SELECT kh_impl_schd JOIN kh_copy_t 접수일자 전개
    DB-->>Factor: 접수일자 목록
    Factor-->>COM: DatasetListEx
    COM-->>Handler: DatasetListEx
    Handler-->>Browser: svc_ds_exam_dttm + ds_recptDt + 변수 sRecptStartDt
```

### 5.2 전문작업구분 조회 (searchSWorkGb — 화면 로드 시 무조건)

```mermaid
sequenceDiagram
    participant Browser as 브라우저 WILPLNQIS104_01M
    participant Handler as PLN104Handler
    participant COM as PLN104COM
    participant Factor as PLN104R01Factor
    participant DB as Database

    Browser->>Handler: POST pln104.app cmd=searchSWorkGb
    Handler->>COM: searchSWorkGb
    COM->>Factor: addFactor searchSWorkGb 후 invokerAll
    Factor->>DB: SELECT kh_com_cd WHERE grup_cd=EXAM_DTL_TYP_CCD AND com_cd=10
    DB-->>Factor: 공통코드 목록
    Factor-->>COM: DatasetListEx
    COM-->>Handler: DatasetListEx
    Handler-->>Browser: svc_ds_sworkgb
```

### 5.3 지사별 시행종목 조회 (searchBrchImplJmList — 조회 버튼 / 시험일자 변경 시)

```mermaid
sequenceDiagram
    participant Browser as 브라우저 WILPLNQIS104_01M
    participant Handler as PLN104Handler
    participant COM as PLN104COM
    participant Factor as PLN104R01Factor
    participant DB as Database

    Browser->>Browser: 사전검증 시험명/시험일자 필수
    Browser->>Handler: POST pln104.app cmd=searchBrchImplJmList
    Note over Browser: 파라미터 impl_plan_id seq_no impl_brch_cd exam_dt
    Handler->>COM: searchBrchImplJmList
    COM->>Factor: addFactor searchBrchImplJmList 후 invokerAll
    Factor->>DB: SELECT 8개 테이블 조인 WHERE impl_plan_id seq_no impl_brch_cd exam_dt
    DB-->>Factor: 지사별 시행종목 목록
    Factor-->>COM: DatasetListEx
    COM-->>Handler: DatasetListEx
    Handler-->>Browser: svc_ds_brchimpljm
    Browser->>Browser: 그리드 표시 및 그리드 메시지 처리 ifn_ProcGrdMsg
```

---

## 6. 인터페이스 연동

### 6.1 WILPLNQIS104_01M

| 연동 대상 | 호출 방식 | 요청 데이터 | 응답 데이터 | 비고 |
|----------|----------|-----------|-----------|------|
| 해당 없음 (외부 시스템 연동 없음) | - | - | - | 서버 호출은 모두 자체 모듈 pln104.app |

---

## 7. 예외 처리

### 7.1 WILPLNQIS104_01M (화면)

| 예외 상황 | 처리 방식 | 에러코드/메시지 |
|----------|----------|---------------|
| 시험명 미선택 상태에서 조회 시도 | `fn_search`에서 즉시 return (조회 중단) | `fnc_Message("cmm-info", "", "before", "시험을 먼저 선택하여 주십시오")` |
| 시험일자 미선택 상태에서 조회 시도 | `fn_search`에서 즉시 return (조회 중단) | `fnc_Message("cmm-info", "", "before", "시험일자를 먼저 선택하여 주십시오")` |
| 트랜잭션 오류(nErrorCode != 0) | `fn_callback`에서 세션종료 여부 선체크(`fnc_IsSessionTimeOut`) 후 alert 표시 | `alert(nErrorCode + "\n\n" + strErrorMsg)` |
| 세션 타임아웃 | `fnc_IsSessionTimeOut(nErrorCode) == true`이면 alert 없이 return | - |

### 7.2 PLN104R01Factor (서버)

| 예외 상황 | 처리 방식 | 에러코드/메시지 |
|----------|----------|---------------|
| SQLException 발생 | catch 후 재던짐 (`throw ce`) | - |
| 기타 Exception 발생 | `UserException("-1", ce.getMessage(), ce)` 변환 후 던짐 | 코드 "-1" |
| ResultSet/PreparedStatement 자원 | finally 블록에서 close (Exception 무시) | - |

> 본 화면이 사용하는 3개 command는 모두 조회(R01Factor)이므로 Handler 레벨 트랜잭션(setAutoCommit/commit/rollback) 래핑은 적용되지 않는다.

---

## 8. 비즈니스 로직

### 8.1 데이터 처리 로직 (WILPLNQIS104_01M)

| Command명 | 처리 내용 | 사용 테이블 | SQL 유형 | 비고 |
|-----------|-----------|------------|----------|------|
| `searchExamDtList` | 시험일자 목록 조회 (요일·휴무여부 포함) | kh_exam_tm_plan, kh_hday_mng | SELECT | exam_dt를 yyyy-mm-dd 라벨로 가공, translate로 요일 한글 표시 |
| `searchExamDtList` (부가) | 접수시작일자 조회 | kh_impl_schd | SELECT | `schd_item_ccd='10'` 고정, 결과를 변수 `sRecptStartDt`로 반환 |
| `searchExamDtList` (부가) | 접수일자 목록 전개 조회 | kh_impl_schd, kh_copy_t | SELECT | 접수기간 일수만큼 `no`를 이용해 일자 전개 |
| `searchSWorkGb` | 전문작업구분(시험상세유형) 공통코드 조회 | kh_com_cd | SELECT | `grup_cd='EXAM_DTL_TYP_CCD' AND com_cd='10'` 고정 |
| `searchBrchImplJmList` | 지사별 시행종목 목록 조회 | kh_brch_impl_exam, kh_impl_exam_dt_plan, kh_com_cd, kh_selfld_cd, kh_brch_cd, kh_jm_cd, kh_jm_exam_dtl_typ | SELECT | 8개 테이블 조인 후 ROWNUM으로 row_num 부여 |

### 8.2 비즈니스 로직 특이사항 (WILPLNQIS104_01M)

| 항목 | 내용 | 비고 |
|------|------|------|
| 선공개 종목만 조회 | `searchBrchImplJmList`에서 `kbie.emschd_pub_gb_ccd = '1'` 고정 조건 — 선공개 구분 종목만 표시 | 하드코딩 값. 사유 확인 필요 |
| 기술자격만 조회 | `kjc.qualgb_cd = 'T'` 고정 조건 (T: 기술자격) | 하드코딩 값. 화면 변수 `sys_gb` 주석(T:기술자격, S:전문자격, A:모두)과 관련 추정 |
| 지사계획 확정 종목만 조회 | `kiedp.brch_plan_yn_ccd = 'Y'`(SQL 54행)과 `NVL(kiedp.brch_plan_yn_ccd, 'Y') = 'Y'`(SQL 61행) 동시 적용 — 54행에서 NULL이 이미 제외되므로 실질적으로 Y인 건만 조회 | 중복 조건 (10. 특이사항 참조) |
| 공개구분·유형명 외부조인 | `kcc1/kcc2` 공통코드 조인에 `(+)` 외부조인 사용 — 코드 미등록 시에도 목록 표시 | Oracle 구문 |
| 시험일자 요일 가공 | `translate(to_char(to_date(exam_dt,'yyyymmdd'),'d'),'1234567','일월화수목금토')` | Oracle translate 활용. 원본 매핑 그대로 (1=일, 2=월, ..., 7=일) |
| 접수일자 전개 | `no <= to_date(end_dt)-to_date(start_dt)+1` — kh_copy_t의 순번 컬럼으로 기간 일수만큼 행 생성 | kh_copy_t는 순번 생성용 유틸 테이블 성격 |

---

## 9. 권한/보안

### 9.1 WILPLNQIS104_01M

| 항목 | 내용 |
|------|------|
| **접근 권한** | `sFrmAuth = fnc_getFormAuth(this)` 로 폼 권한(R/W) 획득. R과 W 모두 `fnc_SetButtonList(this, "TFFFFTFT")` 동일 적용 — 권한에 따른 버튼 차등 없음 |
| **데이터 필터링** | 지사 콤보(`cob_Brch`)를 `fnc_setBrchLst(cob_Brch, GBL_BRCHCD)` 로 초기화 — 전역변수 GBL_BRCHCD 기반. 공통함수 내부 로직은 이 워크스페이스에 없어 상세 필터링 범위 확인 필요 |
| **민감 데이터 처리** | 해당 없음 (개인정보·마스킹 대상 없음) |

---

## 10. 특이사항 / 확인 필요 사항

### 10.1 WILPLNQIS104_01M

- [ ] **OnLoadCompleted 이벤트 바인딩 오류 의심**: Form 태그(3행)가 `OnLoadCompleted="form_OnUnloadCompleted"` 로 선언됨 — 로드 이벤트가 언로드 핸들러에 바인딩되어 있어 `form_OnLoadCompleted`(권한체크·지사콤보·시험일자·작업구분 초기화)가 로드 시 실행되는지 확인 필요. MiPlatform 프레임워크 동작 특성 확인 필요
- [ ] **시험선택 팝업 XML 부재**: `fnc_selectExam(this, edt_impl_plan_nm)` 공통함수가 호출하는 팝업 XML이 이 워크스페이스에 없음 (pub_js::pub_function.js는 프레임워크 외부 파일). 팝업 화면명·전달인자·반환 키 형식(sKey 파싱: `fnc_getExamKeyVal(sKey, "CS")`) 확인 필요
- [ ] **searchExamDtList 부가 산출 미수신**: Factor가 `ds_recptDt` Dataset과 `sRecptStartDt` 변수를 추가로 반환하나 본 화면은 `ds_exam_dttm`만 수신 — 나머지는 동일 command를 호출하는 타 화면(WILPLNQIS104_02M 등) 공용으로 추정
- [ ] **SQL 바인드 방식 불일치**: `searchExamDtList` 내 SQL#2(kh_impl_schd MIN start_dt)는 문자열 결합 방식(`'"+vImplPlanId+"'`), SQL#1/#3은 바인드 파라미터 — SQL Injection 관점 일관성 확인 필요
- [ ] **ds_sworkgb 용도 불명**: `searchSWorkGb` 결과를 수신하지만 화면 내 바인딩 컴포넌트가 없음 — 숨은 용도(타 화면 전달 등) 확인 필요
- [ ] **ds_brch Dataset 선언만 존재**: 컬럼만 선언되고 스크립트에서 직접 참조 없음 — `fnc_setBrchLst` 내부 사용 추정
- [ ] **하드코딩 상수**: `emschd_pub_gb_ccd='1'`(선공개), `qualgb_cd='T'`(기술자격), `schd_item_ccd='10'`, `com_cd='10'`, `grup_cd='EXAM_DTL_TYP_CCD'`, `grup_cd='EMSCHD_PUB_GB_CCD'` — 업무 규칙 근거 확인 필요
- [ ] **주석처리된 조인**: `searchBrchImplJmList` SQL에서 `kh_jm_sel_fld(kjsf)` 관련 조인 3건과 `kjsf.selfld_use_stat_ccd='1'` 조건이 주석 처리됨 — 사용 여부 확인 필요
- [ ] **brch_plan_yn_ccd 중복 조건**: `searchBrchImplJmList` SQL에 `kiedp.brch_plan_yn_ccd = 'Y'`(54행)과 `NVL(kiedp.brch_plan_yn_ccd, 'Y') = 'Y'`(61행)이 동시 존재 — 54행으로 NULL이 이미 제외되므로 NVL 조건은 중복. 의도 확인 필요
- [ ] **fnc_SetButtonList "TFFFFTFT"**: 위치별 버튼 의미는 공통함수(pub_function.js) 정의 필요 — 구현된 fn_search/fn_excel/fn_end와 빈 함수(fn_save/fn_delete/fn_cancel/fn_print) 조합으로 추정만 가능
- [ ] **Handler 미사용 command**: PLN104Handler에는 본 화면이 호출하지 않는 command 15개 존재 (searchExamImplSeq, searchExamArea, searchExamRecptTypCcdList, searchExamImplPlceList, insertExamImplPlceSuno, searchImplWorkGb, searchExamImplPlceSectList, searchBrchImplExamImplPlceList, searchBrchImplExamImplSunoList, insertExamImplPlceExam1, searchExamAreaSectPlanGrupSeqlist, searchExamAreaSectlist, searchSeqImplplanOmisJmlist, searchExamAreaCbtYn, searchExamTypSunoSectList, deleteAllExamImplPlceExam, InsertAllExamImplPlceExam, searchExamImplPlcePlanHist) — 타 화면(02M/03M/04M/05M/02_03P/SrchAlwaysExamArea)용
- [ ] **스크립트 헤더 주석 잔재**: 파일 헤더 주석이 타 화면 템플릿 내용(FORMID: mmdoc010vw, 상품판매 서류화면 설명, 작성자 김지훈) — 본 화면과 무관한 잔재
- [ ] **그리드 공개여부 표시식**: `emschd_pub_gb_nm` 컬럼이 DB 값 대신 `decode(EMSCHD_PUB_GB_CCD,'1','선공개','2','후공개')` 표현식으로 표시 — 코드값 1/2 외 값 표시 공백
- [ ] **시험일자 콤보 변경 시 무조건 재조회**: `cob_Silpilans_OnChanged`는 목록 클리어 후 `fn_search`를 호출 — 시험명 검증을 다시 통과해야 하며, 시험명이 비어 있으면 메시지 후 중단

---

## 부록: AS-IS 인벤토리 (자동 추출)


> 생성 근거: STEP 7-1 `screen-scope-WILPLNQIS104_01M.json`, STEP 7-2 `outputs-WILPLNQIS104_01M/{inventory.json, sql_manifest.json, source_inventory.md}`
> 스크립트 `generate_appendix.py`가 스킬에 미제공되어 인벤토리 산출물 기반으로 수동 생성함 (제한사항은 `completeness-WILPLNQIS104_01M.md` B-0 참조)

### B-1. Command → 메서드 매핑

**본 화면 범위 (screen-scope: command 3개 → Factor 메서드 3개, unresolved/variable/manual 0건)**

| Command | Handler | COM | Factor | 메서드 | Factor 라인 |
|---------|---------|-----|--------|--------|------------|
| searchExamDtList | PLN104Handler | PLN104COM | PLN104R01Factor | searchExamDtList | 104 |
| searchSWorkGb | PLN104Handler | PLN104COM | PLN104R01Factor | searchSWorkGb | 212 |
| searchBrchImplJmList | PLN104Handler | PLN104COM | PLN104R01Factor | searchBrchImplJmList | 473 |

**모듈 전체 Factor 메서드 인벤토리 (inventory.json — 22개 전체)**

| Factor | 메서드 | 반환 | 라인 | 설명(소스 주석) | 본 화면 사용 |
|--------|--------|------|------|----------------|-------------|
| PLN104R01Factor | searchExamImplSeq | DatasetListEx | 41 | super | - |
| PLN104R01Factor | searchExamDtList | DatasetListEx | 104 | 해당 시험일자를 조회한다. | ✅ |
| PLN104R01Factor | searchSWorkGb | DatasetListEx | 212 | 전문 작업구분 선택 | ✅ |
| PLN104R01Factor | searchExamArea | DatasetListEx | 262 | 상시사용여부 시험장소 조회한다. | - |
| PLN104R01Factor | searchExamRecptTypCcdList | DatasetListEx | 401 | 응시유형을 조회한다. | - |
| PLN104R01Factor | searchBrchImplJmList | DatasetListEx | 473 | 지사별 시행종목 조회 | ✅ |
| PLN104R01Factor | searchExamImplPlceSectList | DatasetListEx | 593 | 해당시험일자와 차수별 부를 조회한다. | - |
| PLN104R01Factor | searchImplWorkGb | DatasetListEx | 700 | 전문 시험일자에 시행하는작업구분 조회 | - |
| PLN104R01Factor | searchExamImplPlceList | DatasetListEx | 791 | 시험장별 수험번호 구간을 조회한다. | - |
| PLN104R01Factor | searchBrchImplExamImplPlceList | DatasetListEx | 987 | 지사 시행종목 등록 List를 조회한다 | - |
| PLN104R01Factor | searchBrchImplExamImplSunoList | DatasetListEx | 1193 | 시험장별 시행 종목을 조회한다. | - |
| PLN104R01Factor | searchExamAreaSectPlanGrupSeqlist | DatasetListEx | 1319 | 시험장소별 부정보별 계획그룹일련번호를 조회한다. | - |
| PLN104R01Factor | searchExamAreaSectlist | DatasetListEx | 1402 | 시험장소별 부정보를 조회한다. | - |
| PLN104R01Factor | searchSeqImplplanOmisJmlist | DatasetListEx | 1472 | 회별 시행계획 누락종목 현황을 조회한다. | - |
| PLN104R01Factor | searchExamAreaCbtYn | DatasetListEx | 1652 | 해당시험장 CBT 여부 조회 | - |
| PLN104R01Factor | searchExamTypSunoSectList | DatasetListEx | 1719 | 응시유형별 수험번호 구간 조회 | - |
| PLN104R01Factor | searchExamImplPlcePlanHist | DatasetListEx | 1810 | 수험번호구간등록 이력조회 | - |
| PLN104R01Factor | searchInsertAreaDupLst | DatasetListEx | 2023 | 추가된 시험장 중복리스트 (경고용팝업용) _정찬용_민광_2024.12.12 | - |
| PLN104T01Factor | insertExamImplPlceSuno | DatasetListEx | 44 | 검정구분코드 수정 | - |
| PLN104T01Factor | insertExamImplPlceExam1 | DatasetListEx | 1331 | 시험장별 시행종목 내용 수정, 신규, 삭제 | - |
| PLN104T01Factor | deleteAllExamImplPlceExam | DatasetListEx | 1665 | 기존 지사 시험장에 등록되어 있단 모든 종목 DELETE | - |
| PLN104T01Factor | InsertAllExamImplPlceExam | DatasetListEx | 1725 | / | - |

### B-2. SQL 목록

**본 화면 범위 SQL (5개)** — 원문: `outputs-WILPLNQIS104_01M/sqls/`

| SQL ID | 유형 | 라인 | 동적 | 테이블 | 본문 근거 |
|--------|------|------|------|--------|----------|
| PLN104R01Factor.searchExamDtList.sql__phase01 | SELECT | 109 | N | kh_exam_tm_plan, kh_hday_mng | 8.1 |
| PLN104R01Factor.searchExamDtList.sql__phase02 | SELECT | 146 | N | kh_impl_schd | 8.1 (문자열 결합 — 10. 특이사항) |
| PLN104R01Factor.searchExamDtList.sql__phase03 | SELECT | 160 | N | kh_impl_schd, kh_copy_t | 8.1 |
| PLN104R01Factor.searchSWorkGb | SELECT | 214 | N | kh_com_cd | 8.1 |
| PLN104R01Factor.searchBrchImplJmList | SELECT | 479 | N | kh_brch_impl_exam, kh_impl_exam_dt_plan, kh_com_cd(서브쿼리 2회), kh_selfld_cd, kh_brch_cd, kh_jm_cd, kh_jm_exam_dtl_typ | 8.1 |

**모듈 전체 SQL 인벤토리 (sql_manifest.json — 46개 전체)**

| SQL ID | 유형 | 라인 | 동적 | 주요 테이블 | 본 화면 사용 |
|--------|------|------|------|------------|-------------|
| PLN104R01Factor.searchExamImplSeq | SELECT | 46 | N | kh_impl_plan | - |
| PLN104R01Factor.searchExamDtList.sql__phase01 | SELECT | 109 | N | kh_exam_tm_plan, kh_hday_mng | ✅ |
| PLN104R01Factor.searchExamDtList.sql__phase02 | SELECT | 146 | N | kh_impl_schd | ✅ |
| PLN104R01Factor.searchExamDtList.sql__phase03 | SELECT | 160 | N | kh_impl_schd, kh_copy_t | ✅ |
| PLN104R01Factor.searchSWorkGb | SELECT | 214 | N | kh_com_cd | ✅ |
| PLN104R01Factor.searchExamArea.brchSql1 | SELECT | 273 | N | kh_exam_impl_plce | - |
| PLN104R01Factor.searchExamArea.brchSql2 | SELECT | 300 | N | kh_exam_area | - |
| PLN104R01Factor.searchExamRecptTypCcdList | SELECT | 407 | N | kh_com_cd | - |
| PLN104R01Factor.searchBrchImplJmList | SELECT | 479 | N | kh_brch_impl_exam, kh_impl_exam_dt_plan, kh_com_cd, kh_selfld_cd, kh_brch_cd, kh_jm_cd, kh_jm_exam_dtl_typ | ✅ |
| PLN104R01Factor.searchExamImplPlceSectList | SELECT | 600 | N | kh_impl_exam_dt_plan | - |
| PLN104R01Factor.searchImplWorkGb | SELECT | 706 | N | kh_exam_tm_plan, kh_com_cd | - |
| PLN104R01Factor.searchExamImplPlceList.sql | SELECT | 804 | Y | kh_exam_impl_plce_exam, kh_exam_impl_plce, kh_exam_impl_plce_plan_hist | - |
| PLN104R01Factor.searchExamImplPlceList.sqlMaxBrchEndSuno | SELECT | 896 | N | kh_exam_impl_plce_plan | - |
| PLN104R01Factor.searchBrchImplExamImplPlceList | SELECT | 998 | N | kh_brch_impl_exam, kh_jm_sel_fld, kh_exam_impl_plce_exam | - |
| PLN104R01Factor.searchBrchImplExamImplSunoList | SELECT | 1204 | N | kh_exam_impl_plce_exam, kh_jm_sel_fld | - |
| PLN104R01Factor.searchExamAreaSectPlanGrupSeqlist | SELECT | 1329 | N | kh_exam_impl_plce_plan, kh_com_cd | - |
| PLN104R01Factor.searchExamAreaSectlist | SELECT | 1409 | N | kh_exam_impl_plce_plan | - |
| PLN104R01Factor.searchSeqImplplanOmisJmlist | SELECT | 1481 | N | kh_brch_impl_exam, kh_exam_impl_plce_exam | - |
| PLN104R01Factor.searchExamAreaCbtYn | SELECT | 1656 | N | kh_exam_area, kh_com_cd | - |
| PLN104R01Factor.searchExamTypSunoSectList | SELECT | 1726 | N | kh_com_grup_cd, kh_com_cd | - |
| PLN104R01Factor.searchExamImplPlcePlanHist | SELECT | 1820 | N | kh_exam_impl_plce_plan, kh_exam_impl_plce_plan_hist | - |
| PLN104R01Factor.searchInsertAreaDupLst | SELECT | 2034 | Y | kh_impl_plan, dual | - |
| PLN104T01Factor.insertExamImplPlceSuno.sqlSunoDup | SELECT | 46 | N | kh_exam_area, kh_exam_impl_plce_plan | - |
| PLN104T01Factor.insertExamImplPlceSuno.sqlexamimplplceUpdate__phase01 | PLSQL | 82 | N | kh_exam_impl_plce | - |
| PLN104T01Factor.insertExamImplPlceSuno.sqlexamimplplceUpdate__phase02 | UPDATE | 885 | N | kh_exam_impl_plce | - |
| PLN104T01Factor.insertExamImplPlceSuno.sqlexamimplsectUpdate | PLSQL | 137 | N | kh_exam_impl_sect | - |
| PLN104T01Factor.insertExamImplPlceSuno.sqlexamimplplceplanUpdate | PLSQL | 193 | N | kh_exam_impl_plce_plan | - |
| PLN104T01Factor.insertExamImplPlceSuno.SqlExamImplPlcePlan | CALL | 347 | N | (프로시저 호출) | - |
| PLN104T01Factor.insertExamImplPlceSuno.sqlPlSuhmAccntSelect | SELECT | 359 | N | kh_suhm_accnt | - |
| PLN104T01Factor.insertExamImplPlceSuno.sqlKhExamImplPlcePlanDelete | DELETE | 379 | N | kh_exam_impl_plce_plan | - |
| PLN104T01Factor.insertExamImplPlceSuno.sqlKhExamImplSectDelete | DELETE | 473 | N | kh_exam_impl_sect | - |
| PLN104T01Factor.insertExamImplPlceSuno.sqlKhExamImplSectSearch | SELECT | 485 | N | kh_exam_impl_plce_plan | - |
| PLN104T01Factor.insertExamImplPlceSuno.sqlKhExamImplPlceDelete | DELETE | 549 | N | kh_exam_impl_plce | - |
| PLN104T01Factor.insertExamImplPlceSuno.sqlKhExamImplPlceSearch | SELECT | 561 | N | kh_exam_impl_sect | - |
| PLN104T01Factor.insertExamImplPlceSuno.sqlKhExamImplPlceDeleteSearch | SELECT | 611 | N | kh_exam_impl_sect | - |
| PLN104T01Factor.insertExamImplPlceSuno.sqlKhBrchImplAreaHomeSearch__phase01 | SELECT | 632 | N | kh_brch_exam_area | - |
| PLN104T01Factor.insertExamImplPlceSuno.sqlKhExamImplPlceDeleteSearch1 | SELECT | 667 | N | kh_exam_impl_sect | - |
| PLN104T01Factor.insertExamImplPlceSuno.sqlKhBrchImplAreaHomeSearch1__phase01 | SELECT | 690 | N | kh_brch_exam_area | - |
| PLN104T01Factor.insertExamImplPlceSuno.sqlLastPubExamPlanGrupSeqSearch | SELECT | 975 | N | kh_exam_impl_plce_plan | - |
| PLN104T01Factor.insertExamImplPlceSuno.chkRecpt1R | SELECT | 1010 | Y | kh_suhm_accnt | - |
| PLN104T01Factor.insertExamImplPlceExam1.sqlexamimplplceexamInsert | PLSQL | 1333 | N | kh_exam_impl_plce_exam | - |
| PLN104T01Factor.insertExamImplPlceExam1.sqlexamimplplceexamDelete | DELETE | 1399 | N | kh_exam_impl_plce_exam | - |
| PLN104T01Factor.insertExamImplPlceExam1.sqlExamDtlCdPlanGrupSeqSearch | SELECT | 1439 | N | kh_exam_impl_plce_plan | - |
| PLN104T01Factor.insertExamImplPlceExam1.sqlExamDtlCdPlanGrupSeqSearch1 | SELECT | 1543 | N | kh_exam_impl_plce_plan | - |
| PLN104T01Factor.deleteAllExamImplPlceExam | DELETE | 1679 | N | kh_exam_impl_plce_exam | - |
| PLN104T01Factor.InsertAllExamImplPlceExam | INSERT | 1739 | N | kh_exam_impl_plce_exam, kh_brch_impl_exam | - |

> "주요 테이블"은 sql_manifest.json의 SQL 원문에서 FROM/JOIN/INSERT INTO/UPDATE/DELETE FROM 패턴으로 기계 추출한 값 (별칭 노이즈 t/u 제거). SQL 원문 전체는 `outputs-WILPLNQIS104_01M/sqls/{SQL ID}.sql` 참조.

### B-3. COM 체인 (Composite)

**본 화면 범위 COM 체인 (3개 — 모두 단일 Factor 호출)**

| COM 메서드 | 호출 체인 |
|-----------|----------|
| PLN104COM.searchExamDtList | 1. PLN104R01Factor.doIt("searchExamDtList") |
| PLN104COM.searchSWorkGb | 1. PLN104R01Factor.doIt("searchSWorkGb") |
| PLN104COM.searchBrchImplJmList | 1. PLN104R01Factor.doIt("searchBrchImplJmList") |

**모듈 전체 COM 체인 (source_inventory.md — Handler command 21개 / COM 메서드 20개 / composite 2개)**

| COM 메서드 | 호출 체인 | Composite |
|-----------|----------|-----------|
| PLN104COM.searchExamImplSeq | 1. PLN104R01Factor.doIt("searchExamImplSeq") | - |
| PLN104COM.searchExamDtList | 1. PLN104R01Factor.doIt("searchExamDtList") | - |
| PLN104COM.searchSWorkGb | 1. PLN104R01Factor.doIt("searchSWorkGb") | - |
| PLN104COM.searchExamArea | 1. PLN104R01Factor.doIt("searchExamArea") | - |
| PLN104COM.searchExamRecptTypCcdList | 1. PLN104R01Factor.doIt("searchExamRecptTypCcdList") | - |
| PLN104COM.searchBrchImplJmList | 1. PLN104R01Factor.doIt("searchBrchImplJmList") | - |
| PLN104COM.searchExamImplPlceList | 1. PLN104R01Factor.doIt("searchExamImplPlceList") | - |
| PLN104COM.insertExamImplPlceSuno | 1. PLN104R01Factor.doIt("searchInsertAreaDupLst")<br/>2. PLN104T01Factor.doIt("insertExamImplPlceSuno") | ✅ |
| PLN104COM.searchExamImplPlceSectList | 1. PLN104R01Factor.doIt("searchExamImplPlceSectList") | - |
| PLN104COM.searchImplWorkGb | 1. PLN104R01Factor.doIt("searchImplWorkGb") | - |
| PLN104COM.searchBrchImplExamImplPlceList | 1. PLN104R01Factor.doIt("searchBrchImplExamImplPlceList")<br/>2. PLN104R01Factor.doIt("searchBrchImplExamImplSunoList") | ✅ |
| PLN104COM.insertExamImplPlceExam1 | 1. PLN104T01Factor.doIt("insertExamImplPlceExam1") | - |
| PLN104COM.searchExamAreaSectPlanGrupSeqlist | 1. PLN104R01Factor.doIt("searchExamAreaSectPlanGrupSeqlist") | - |
| PLN104COM.searchExamAreaSectlist | 1. PLN104R01Factor.doIt("searchExamAreaSectlist") | - |
| PLN104COM.searchSeqImplplanOmisJmlist | 1. PLN104R01Factor.doIt("searchSeqImplplanOmisJmlist") | - |
| PLN104COM.searchExamAreaCbtYn | 1. PLN104R01Factor.doIt("searchExamAreaCbtYn") | - |
| PLN104COM.searchExamTypSunoSectList | 1. PLN104R01Factor.doIt("searchExamTypSunoSectList") | - |
| PLN104COM.deleteAllExamImplPlceExam | 1. PLN104T01Factor.doIt("deleteAllExamImplPlceExam") | - |
| PLN104COM.InsertAllExamImplPlceExam | 1. PLN104T01Factor.doIt("InsertAllExamImplPlceExam") | - |
| PLN104COM.searchExamImplPlcePlanHist | 1. PLN104R01Factor.doIt("searchExamImplPlcePlanHist") | - |

> 특기 사항: Handler command `searchBrchImplExamImplSunoList`는 `PLN100COM`/`PLN100R01Factor`를 사용 (PLN104 모듈 외부 의존 — source_inventory.md Handler Commands 표 23행).

### B-4. 완전성 검증

**검증 방법**: screen-scope(`screen-scope-WILPLNQIS104_01M.json`)의 메서드 3개 + SQL 5개가 spec 본문(섹션 1~10)에 언급되어 있는지 grep으로 기계 확인.

**메서드 언급 확인 (grep 매칭 수)**

| 대상 메서드 | 본문 언급 수 | 판정 |
|------------|-------------|------|
| searchExamDtList | 16회 | ✅ PASS |
| searchSWorkGb | 11회 | ✅ PASS |
| searchBrchImplJmList | 13회 | ✅ PASS |

**SQL 언급 확인 (8.1 데이터 처리 로직 표, 395~401행)**

| 대상 SQL | 본문 근거 | 판정 |
|----------|----------|------|
| searchExamDtList.sql__phase01 | 8.1 397행 — 시험일자 목록 조회 (kh_exam_tm_plan, kh_hday_mng) | ✅ PASS |
| searchExamDtList.sql__phase02 | 8.1 398행 — 접수시작일자 조회 (kh_impl_schd, `schd_item_ccd='10'`) | ✅ PASS |
| searchExamDtList.sql__phase03 | 8.1 399행 — 접수일자 목록 전개 (kh_impl_schd, kh_copy_t) | ✅ PASS |
| searchSWorkGb | 8.1 400행 — 공통코드 조회 (kh_com_cd, `grup_cd='EXAM_DTL_TYP_CCD' AND com_cd='10'`) | ✅ PASS |
| searchBrchImplJmList | 8.1 401행 — 지사별 시행종목 조회 (7개 테이블, ROWNUM→row_num) | ✅ PASS |

**테이블 언급 확인**: `kh_exam_tm_plan|kh_hday_mng|kh_impl_schd|kh_copy_t` grep 31회 매칭 (erDiagram 203~228행, 컬럼 매핑표 274~282행, 시퀀스 302~306행, 8.1 397~399행, 8.2 412행).

**미언급 항목: 0건 → B-4 PASS**

> 참고: SQL 리터럴 ID(`phase01` 등)는 본문에 없으며, 본문은 8.1 표에서 SQL을 처리 내용+테이블로 기술함. 본 검증은 8.1 행 단위 매핑으로 커버 여부를 판정함.

### B-5. 팝업 인벤토리

| 검증 항목 | 결과 | 근거 |
|-----------|------|------|
| screen-scope `references.dialogs` | `[]` (빈 배열) | screen-scope-WILPLNQIS104_01M.json |
| XML `Dialog()` 호출 | 0건 | WILPLNQIS104_01M.xml 전체 grep |
| `fnc_selectExam` (시험선택 팝업) | 워크스페이스 외부 공통함수(pub_function.js)가 호출하는 공통 팝업 — 팝업 XML 파일 부재 | 10. 특이사항에 기록됨 |
| 팝업 spec 생성 대상 | 없음 | — |

**판정: ✅ PASS — 팝업 없음 (해당 없음). BLOCKING 사항 아님.**

> 본 화면은 메인 화면만 존재하며 자체 팝업 XML이 없음. 시험 선택은 공통 팝업(fnc_selectExam)을 통해 수행되며, 해당 팝업은 본 화면 범위 외 공통 프레임워크 자산임.

