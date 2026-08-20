# [실행 명세] Tool01 Demo

## 목표

Windows 로컬 환경에서 `XLSX/CSV 데이터 + PPTX 템플릿`을 입력받아 각 데이터 행별로 개인화된 PDF를 생성하는 **Tool01 Validation Demo**를 구현한다.

이번 작업의 목적은 상용판 전체를 만드는 것이 아니라, B3 Validation Package의 핵심 가치인 아래 흐름을 실제로 증명하는 것이다.

`명단 선택 → 템플릿 선택 → 자동매핑 → Preview → 개인별 PDF 일괄생성`

---

## Baseline 환경

- OS: Windows
- 사용자 환경: Microsoft Excel / Microsoft PowerPoint를 사용하는 일반 사무환경
- 실행 형태: Windows 로컬 GUI 프로그램
- 서버: 사용하지 않음
- 인터넷 연결: 필수 아님
- 계정/Login: 없음

구체적인 언어, GUI Framework, 모듈 구조, Office 자동화 구현방법은 Claude가 기술적으로 결정할 수 있다.

단, 최종 사용자가 코드/스크립트를 입력하거나 수정해야 하는 방식은 금지한다.

### PPTX → PDF Renderer (확정, GPT DECISION 2026-08-20)

이번 Tool01 Demo/MVP Baseline은 **PowerPoint COM 자동화 방식**으로 확정한다.

이유:

- PPTX 원본과 PDF 간 시각적 충실도가 Tool01 핵심 품질요건이다.
- Microsoft PowerPoint의 실제 렌더러를 사용하는 것이 템플릿 재현 안정성이 가장 높다.
- Validation 단계에서 복수 Renderer 구현은 과잉구현이다.

시스템 요구사항:

- Windows
- Microsoft PowerPoint Desktop 설치 (필수)

LibreOffice Renderer 또는 PowerPoint 미설치 환경 대응은 이번 MVP 제외범위다.

COM 내부 구현방식, 프로세스 관리(예: PowerPoint 인스턴스 재사용/종료), 예외처리 방식 등 세부 기술사항은 Claude가 결정한다.

---

## 입력

### 1. 데이터 파일

지원 형식:

- `.xlsx`
- `.csv`

Demo 표준 샘플 파일:

`교육생명단.xlsx`

필수 샘플 컬럼:

| 컬럼 | 예시 |
|---|---|
| 수료번호 | CERT-2026-001 |
| 이름 | 홍길동 |
| 과정명 | AI 업무자동화 실무과정 |
| 수료일 | 2026-08-20 |
| 기관명 | ABC 교육원 |

샘플 데이터는 총 100행을 생성한다.

### 2. PowerPoint Template

지원 형식:

- `.pptx`

Demo 표준 샘플 파일:

`수료증_Template.pptx`

필수 Placeholder:

- `{{수료번호}}`
- `{{이름}}`
- `{{과정명}}`
- `{{수료일}}`
- `{{기관명}}`

Demo에서는 일반 Text Box 안의 텍스트 Placeholder를 기준으로 구현한다.

### 3. 출력 폴더

사용자가 GUI에서 지정한다.

원본 XLSX/CSV/PPTX가 있는 위치와 같더라도 원본 파일을 변경하거나 삭제해서는 안 된다.

---

## 출력

각 데이터 행마다 1개의 PDF를 생성한다.

Demo 기본 파일명 규칙:

`{수료번호}_{이름}_수료증.pdf`

예:

`CERT-2026-001_홍길동_수료증.pdf`

배치 완료 후 UI에 최소한 다음을 표시한다.

- 전체 대상 건수
- 성공 건수
- 실패 건수
- 완료 상태
- 결과 폴더 열기 동작

---

## 필수 요구사항

### 1. 단일 화면 GUI

한 화면에서 최소 다음 요소를 제공한다.

- 데이터 파일 경로
- 데이터 파일 선택 버튼
- PPTX Template 경로
- Template 선택 버튼
- 출력 폴더 경로
- 출력 폴더 선택 버튼
- 데이터 건수 표시
- 인식 필드 표시
- Mapping/Validation 상태
- `Preview` 버튼
- `PDF 일괄생성` 버튼
- 진행률
- 성공/실패 결과
- 결과 폴더 열기

UI는 기능 검증이 목적이므로 과도한 디자인 작업을 하지 않는다.

### 2. 데이터 로딩

- XLSX/CSV를 정상적으로 읽는다.
- Header Row를 컬럼명으로 사용한다.
- 완전히 빈 행은 처리 대상에서 제외할 수 있다.
- 읽기 실패 시 사용자에게 이해 가능한 오류를 표시한다.
- 데이터 원본은 수정하지 않는다.

### 3. Placeholder 인식

PPTX Template에서 `{{필드명}}` 형식의 Placeholder를 찾는다.

예:

`{{이름}}` → `이름` 컬럼

Placeholder의 필드명이 데이터 파일 Header와 정확히 동일하면 자동매핑한다.

대소문자 개념이 없는 한글 Demo 필드를 기준으로 하며, 공백을 임의로 보정해 다른 필드로 추정하지 않는다.

### 4. Preflight Validation

PDF 생성 전에 최소 다음을 검사한다.

- 데이터 파일 선택 여부
- PPTX 파일 선택 여부
- 출력 폴더 선택 여부
- 파일 존재 여부
- 지원 확장자 여부
- 데이터 Header 존재 여부
- Template Placeholder 존재 여부
- Placeholder에 대응하는 데이터 컬럼 존재 여부
- 처리 가능한 데이터 행 존재 여부

Template에 `{{과정명}}`이 있는데 데이터에 `과정명` 컬럼이 없다면 Batch 생성을 시작하지 않고 누락 필드 이름을 표시한다.

### 5. 자동매핑 결과 표시

사용자가 최소한 다음 사실을 확인할 수 있어야 한다.

- 인식된 Placeholder 목록
- 대응되는 데이터 컬럼
- 누락 필드 여부

Demo에서는 사용자가 Mapping을 수동 편집하는 기능은 만들지 않는다.

### 6. Preview

`Preview`는 첫 번째 유효 데이터 행을 Template에 적용한 실제 결과를 생성한다.

Preview 결과에서 최소 다음을 확인할 수 있어야 한다.

- 이름
- 수료번호
- 과정명
- 수료일
- 기관명
- Template의 기존 디자인

내장 PDF Viewer는 필수사항이 아니다. 구현 복잡도를 줄이기 위해 임시 Preview PDF를 생성하고 Windows 기본 Viewer로 여는 방식도 허용한다.

Preview용 임시파일 때문에 Batch 결과 파일을 덮어쓰거나 오염시키지 않는다.

### 7. PPTX 내용 치환

각 행마다 원본 Template을 직접 수정하지 않고 작업용 사본/메모리 기반 처리 등 안전한 방법을 사용한다.

- Placeholder 부분만 해당 데이터로 치환한다.
- Placeholder가 아닌 문구는 변경하지 않는다.
- Template의 기본 레이아웃/디자인을 불필요하게 변경하지 않는다.
- 한글 문자열이 깨지지 않아야 한다.

### 8. PDF 일괄생성

각 데이터 행을 순차 또는 안전한 방식으로 처리해 개별 PDF를 만든다.

100행이면 정상 입력 기준 100개의 PDF가 생성되어야 한다.

한 건에서 오류가 발생했을 때 가능한 경우 전체 작업을 즉시 중단하지 말고 해당 건을 실패 처리한 후 나머지 건을 계속 처리한다.

단, Template 자체가 잘못되었거나 필수 Mapping이 누락된 시스템성 오류는 Batch 시작 전에 차단한다.

### 9. 파일명 안전처리

Windows 파일명 금지문자를 안전하게 처리한다.

대표 금지문자:

`\\ / : * ? " < > |`

파일명 값의 앞뒤 불필요한 공백도 안전하게 처리한다.

동일한 결과 파일명이 이미 존재할 경우 기존 파일을 절대 덮어쓰지 않는다.

Demo의 기본 정책은 뒤에 순번을 붙여 보존한다.

예:

- `CERT-001_홍길동_수료증.pdf`
- `CERT-001_홍길동_수료증_2.pdf`

### 10. 진행상태

Batch 처리 중 최소 다음을 보여준다.

- 현재 진행 건수 / 전체 건수
- Progress Bar 또는 동등한 진행 표시

프로그램이 장시간 완전히 멈춘 것처럼 보이지 않도록 GUI 응답성을 고려한다.

### 11. 결과 요약

완료 후 최소 다음을 표시한다.

- 총 대상
- 성공
- 실패

실패가 있다면 개발자가 원인을 확인할 수 있도록 최소한의 오류정보를 남긴다.

고객용 UI에 긴 Stack Trace를 그대로 노출하지 않는다.

### 12. 원본 보호

다음 원본은 절대 수정/삭제하지 않는다.

- 데이터 XLSX
- 데이터 CSV
- PPTX Template

작업 중 생성한 임시 파일은 결과물과 구분하고 정상 종료 시 가능한 범위에서 정리한다.

---

## Demo Sample Asset 요구사항

Claude는 구현과 함께 Demo 검증용 샘플을 만든다.

### `교육생명단.xlsx`

- 100행
- 컬럼: 수료번호 / 이름 / 과정명 / 수료일 / 기관명
- 한글 이름 포함
- 중복 없는 수료번호

### `수료증_Template.pptx`

- 1개 Slide의 수료증 형태
- Placeholder 5종 포함
- Demo 기능 검증이 목적이므로 지나친 디자인 작업은 필요하지 않음

### 기대 결과

100개의 PDF

파일명 예:

- `CERT-2026-001_홍길동_수료증.pdf`
- `CERT-2026-002_김민지_수료증.pdf`

---

## 제외 범위

이번 버전에서 다음을 구현하지 않는다.

- 이메일 자동발송
- 문자/SMS/카카오톡 발송
- QR Code 생성
- Web App
- 서버
- Cloud 업로드
- 계정/Login
- DB
- 외부 API
- ERP/LMS 연결
- 결제
- 라이선스 인증
- 자동 업데이트
- 고객별 Template Editor
- Drag & Drop 디자인 편집
- Placeholder 수동 Mapping Editor
- 다중 PPTX Template 동시 Batch
- 여러 종류 문서를 한 번에 혼합 생성
- 다중 Slide 문서용 고급 편집기
- SmartArt/Chart 등 복잡한 개체 내부 Placeholder 대응
- 최종 설치파일/Installer 제작
- 상용 보안/난독화
- 제품 상세페이지 또는 판매페이지 제작
- LibreOffice 등 대체 Renderer 지원
- PowerPoint 미설치 환경 대응

필요성이 보여도 Claude가 임의로 추가하지 않는다.

---

## 오류/예외 처리 기준

최소 다음 케이스를 처리한다.

1. 데이터 파일 미선택
2. PPTX Template 미선택
3. 출력 폴더 미선택
4. 존재하지 않는 파일
5. XLSX/CSV가 아닌 파일
6. PPTX가 아닌 Template
7. 데이터가 0행
8. Header가 없음
9. Placeholder가 없음
10. Placeholder에 대응되는 컬럼 누락
11. 특정 행의 값이 비어 있음
12. 파일명 금지문자 포함
13. 결과 파일명 중복
14. 출력 폴더 쓰기 권한 없음
15. PDF 생성 중 특정 행 처리 실패
16. Excel/PowerPoint/Office 자동화 환경 문제

빈 셀은 해당 Placeholder를 빈 문자열로 처리할 수 있으나, 수료번호/이름 등 파일명 구성에 필요한 값이 비어 결과 파일명을 안전하게 만들 수 없는 경우 해당 행은 실패 처리하고 이유를 남긴다.

---

## 테스트 요구사항

### TEST 01 — 표준 100건 생성

입력:

- 정상 `교육생명단.xlsx` 100행
- 정상 `수료증_Template.pptx`

기대:

- PDF 100개 생성
- 실패 0
- 파일명 오류 0

### TEST 02 — CSV 입력

동일 데이터를 CSV로 입력한다.

기대:

- XLSX와 동일한 Mapping 동작
- PDF 정상 생성

### TEST 03 — 필드 누락

Template에는 `{{기관명}}`이 있으나 데이터에서 `기관명` 컬럼 제거.

기대:

- Batch 시작 전 차단
- `기관명` 누락을 사용자에게 표시

### TEST 04 — 잘못된 파일 형식

데이터 또는 Template에 지원하지 않는 확장자를 선택한다.

기대:

- Batch 시작 안 함
- 이해 가능한 오류 표시

### TEST 05 — 파일명 금지문자

이름/수료번호 등에 Windows 금지문자가 포함된 데이터를 사용한다.

기대:

- 안전한 파일명 생성
- 프로그램 Crash 없음

### TEST 06 — 동일 파일명

동일 파일명이 발생하도록 데이터 구성.

기대:

- 기존 PDF 덮어쓰기 없음
- 순번 파일명으로 모두 보존

### TEST 07 — 빈 데이터

Header만 있고 행이 없는 파일.

기대:

- Batch 시작 안 함
- 데이터 없음 표시

### TEST 08 — 일부 빈 셀

일부 데이터 필드가 비어 있는 행 포함.

기대:

- 안전하게 처리
- 파일명 필수값 누락 시 해당 행 실패 기록

### TEST 09 — 원본 보호

Batch 전후 원본 파일 비교.

기대:

- XLSX/CSV/PPTX 원본 변경 없음

### TEST 10 — 한글

한글 이름/과정명/기관명 사용.

기대:

- PDF 내용 및 파일명 한글 깨짐 없음

### TEST 11 — Preview

첫 번째 행 Preview 실행.

기대:

- 첫 행 데이터가 적용된 실제 결과 확인 가능
- Batch 결과에 부작용 없음

### TEST 12 — 부분 실패 격리

가능한 테스트 환경에서 특정 행만 실패하도록 입력 구성.

기대:

- 해당 행 실패 기록
- 가능한 경우 나머지 행 계속 생성

### TEST 13 — 출력 폴더 쓰기 권한 없음

입력:

- 쓰기 권한이 없는 출력 경로 사용

기대:

- 오류를 정상 감지할 것
- 프로그램이 강제 종료되지 않을 것
- 사용자가 이해할 수 있는 오류 메시지를 표시할 것
- 입력 원본 XLSX/CSV/PPTX를 변경하지 않을 것
- 부분 생성물이 발생한 경우 결과에 명확히 기록할 것

직접 테스트할 수 없는 Windows/Office 의존 항목은 반드시 다음과 같이 보고한다.

`미검증: 실제 Windows 환경에서 확인 필요`

테스트하지 않은 항목을 PASS라고 보고하지 않는다.

---

## 성능/사용성 목표

Validation Demo 목표:

- 100건 PDF 생성: 대표 Windows 사무환경 기준 2분 이내 목표
- 핵심 사용자 조작: 최대 6단계 수준
- 사용자 Code/Script 편집: 0회

이는 Validation 목표다. 실제 환경에서 측정하지 못했으면 성능을 달성했다고 추정하여 보고하지 않는다.

---

## 산출물

최소 다음을 생성한다.

```text
products/tool01/
├─ README.md
├─ src/
│  └─ 실제 Demo 프로그램 소스
├─ tests/
│  └─ 자동화 가능 테스트 및/또는 테스트 코드
└─ docs/
   ├─ demo_run_guide.md
   └─ test_report.md
```

추가로 Demo용 Sample Asset을 `products/tool01/` 하위의 합리적인 위치에 저장한다.

- `교육생명단.xlsx`
- `수료증_Template.pptx`
- 생성 Sample PDF

구체적인 내부 폴더 구성은 Claude가 결정할 수 있으나 `src/`, `tests/`, `docs/`의 의미를 훼손하지 않는다.

---

# [완료 조건 / Definition of Done]

다음 조건을 모두 충족해야 Claude가 `IMPLEMENTATION COMPLETE`로 보고할 수 있다.

- [ ] Windows에서 실제 실행 가능한 Tool01 Demo 프로그램이 구현되어 있다. (실행조건: Windows + Microsoft PowerPoint Desktop 설치)
- [ ] XLSX 입력을 지원한다.
- [ ] CSV 입력을 지원한다.
- [ ] PPTX Template을 선택할 수 있다.
- [ ] `{{필드명}}` Placeholder를 인식한다.
- [ ] 동일 컬럼명과 자동매핑한다.
- [ ] 누락 필드를 Batch 전에 검증한다.
- [ ] 첫 번째 유효 데이터 행으로 Preview할 수 있다.
- [ ] 데이터 행별 개별 PDF를 생성한다.
- [ ] 기본 파일명 규칙 `{수료번호}_{이름}_수료증.pdf`를 적용한다.
- [ ] Windows 금지문자를 안전하게 처리한다.
- [ ] 기존 결과 PDF를 덮어쓰지 않는다.
- [ ] 진행상태를 표시한다.
- [ ] 성공/실패 건수를 표시한다.
- [ ] 결과 폴더를 열 수 있다.
- [ ] 원본 XLSX/CSV/PPTX를 수정하지 않는다.
- [ ] 샘플 데이터 100행과 샘플 PPTX를 제공한다.
- [ ] 가능한 범위의 지정 테스트를 수행하고 결과를 문서화한다.
- [ ] 미검증 항목을 명시한다.
- [ ] Scope 밖 기능을 임의로 추가하지 않는다.
- [ ] `docs/results/`에 `[CLAUDE RESULT]` 형식으로 결과보고를 저장한다.
- [ ] `docs/state/PROJECT_STATE.md`를 구현 결과 기준으로 갱신한다.

GPT 검수 전에는 `PASS`, `출시 가능`, `최종 완료`라고 판단하지 않는다.

---

# [Claude 결과보고 형식]

작업 완료 후 `docs/protocol/result-report-format.md`의 `[CLAUDE RESULT]` 형식을 그대로 사용한다.

특히 다음을 빠뜨리지 않는다.

- 구현 완료 내용
- 실제 수행한 테스트
- 테스트하지 못한 항목
- 발견된 문제
- 미해결 사항
- 변경 제안
- GPT 판단 필요사항
- 생성/수정 파일 목록
- 구현 상태 (`IMPLEMENTATION COMPLETE / BLOCKED / PARTIAL`)
