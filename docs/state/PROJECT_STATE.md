# PROJECT STATE

> 이 파일은 현재 활성 프로젝트의 Baseline만 관리한다. 과거 프로젝트 상세와 이전 결과보고는 `archive/`, `docs/results/`에 보관한다.

## 프로젝트

- 프로젝트: Make Money — Office Automation Tool Business
- 현재 제품: Tool01 — 수료증·상장·확인서·증명서 대량생성
- 사업 판정: GO
- 구현 상태: `PARTIAL — Windows Acceptance Test Pending`
- 현재 단계: Validation Demo — Windows Acceptance Test 진입 직전
- 날짜: 2026-08-20

## 사업 Baseline

- 사업 방향: 직장인·소규모 사업자의 반복업무를 줄여주는 Office Automation Tool 판매 + 기존 Tool 기반 맞춤 자동화
- 운영 제약: 하루 약 1시간
- 초기 자본: 100만원 이하
- 제외 분야: 반도체 장비 영업 관련 수익화 아이디어
- 원칙: 저단가 맞춤노동, 반복 수작업, 과도한 고객응대가 필요한 모델은 낮게 평가한다.

## Tool01 Primary ICP

- 소규모 민간 교육기관
- 교육대행사
- 직무교육업체
- 조직 규모: 약 1~20명
- 사용빈도: 월 1회 이상
- 1회 문서 발급량: 약 30~500건

## 고객 문제

Excel/CSV 명단을 보며 이름, 수료번호, 과정명, 날짜, 기관명 등을 템플릿에 반복 입력하고 개인별 PDF로 저장해야 한다.

주요 Pain:

- 반복작업 시간
- 오입력/누락
- 파일명 오류
- 중복 저장/덮어쓰기 위험
- 작업 후 검수 부담

## 핵심 가치 제안

`XLSX/CSV 명단 + PPTX 템플릿`을 선택하면 `{{필드명}}` Placeholder를 자동매핑하고 개인별 PDF를 일괄 생성한다.

사용자는 VBA, 코드, Apps Script, Mail Merge 설정을 직접 다루지 않는다.

## 가격 Baseline

- Validation 단품 판매가격: 29,000원
- Custom Template Setup: +79,000원
- Custom Template 포함 가설 총액: 108,000원
- Validation 통과 후 목표 단품가격: 39,000원

가격 변경은 사용자/GPT 승인사항이다.

## 승인된 Baseline 문서

- Brief: `docs/briefs/2026-08-20_tool01_demo_brief.md`
- Spec: `docs/specs/2026-08-20_tool01_demo_spec.md`
- 구현 대상: `products/tool01/`
- Legacy VBA Tool01: `archive/legacy_vba_tools/tool01_file_merge/` — 현재 제품과 별개

## 현재 구현 상태

구현된 핵심 흐름:

`XLSX/CSV 선택 → PPTX 선택 → 출력폴더 선택 → 자동매핑/Preflight → Preview → PDF 일괄생성 → 결과확인`

현재 안전성/정합성 기준:

1. PowerPoint COM은 Worker Thread 안에서 `CoInitialize()`/`CoUninitialize()` 수행
2. Tool01은 `PowerPoint.Application.Quit()`을 호출하지 않음
3. Tool01이 직접 연 Temporary Presentation만 `Close()`
4. Preview/Batch Worker 오류 UI는 Main Tk Thread로 전달
5. Preview 시작 전 이전 `_preview_*` 잔여물을 best-effort 정리
6. Preview 변환용 임시 PPTX는 성공/실패와 관계없이 즉시 삭제
7. Preview/Batch는 동시에 실행할 수 없도록 액션 버튼 상태 관리
8. Worker는 클릭 시점의 검증된 입력/행/매핑 snapshot을 사용
9. 자동화 작업 중 프로그램 종료를 차단하고 정상 종료 시 Preview 임시파일을 best-effort 정리
10. Repository Sample Asset은 ASCII 파일명 사용 (`sample_roster.xlsx`, `certificate_template.pptx`)

## 자동 테스트 상태

최종 Pre-Acceptance Regression:

- Headless 환경: **36 passed / 4 skipped**
- Xvfb 환경: **39 passed / 1 skipped**

GUI 테스트는 `DISPLAY` 문자열 존재 여부가 아니라 실제 Tk 연결 가능 여부를 확인해 실행/skip한다.

자동 테스트 통과는 Windows + PowerPoint 실제 PDF 생성 검증을 의미하지 않는다.

## 재확인 이력 (2026-08-20, v4 세션)

Windows Acceptance Test 착수 목적의 별도 세션에서 Regression을 재실행해 Baseline(headless 36/4, Xvfb 39/1)과 완전 일치함을 재확인했다(Regression 없음). 단, 해당 세션은 Claude Code 클라우드 원격 실행 환경(Linux 컨테이너)으로 Windows OS/Microsoft PowerPoint Desktop/pywin32가 없어 W01~W09를 실행할 수 없음을 직접 확인했으며, 이 계정에 연결된 다른 Claude Code Remote 환경에도 Windows 환경은 없다. W01~W09는 사용자의 실제 Windows PC에서 수행해야 진행 가능하다. 상세: `docs/results/tool01_demo_v4_result.md`.

## 현재 미검증 / 미해결

다음은 실제 Windows + Microsoft PowerPoint Desktop 환경에서 확인해야 한다.

- W01 프로그램 정상 실행
- W02 Preview 실제 PDF 생성/열기 및 Preview 임시파일 정리
- W03 XLSX 100행 → PDF 100개 / 실패 0
- W04 CSV → 실제 PDF Batch
- W05 한글 내용 및 한글 파일명
- W06 특정 행 실패 시 나머지 행 계속 처리
- W07 쓰기 권한 없는 출력폴더 오류처리
- W08 기존 PowerPoint 문서 보존 + Automation 중복 실행 차단
- W09 100건 처리시간 측정 (목표 2분 이내)
- PowerPoint COM 실제 생성 Sample PDF 1개 확보

체크리스트: `products/tool01/docs/windows_acceptance_test.md`

## 다음 작업

**신규 기능개발을 시작하지 않는다.**

Claude Code의 다음 작업은 아래 순서다.

1. Brief / Spec / PROJECT_STATE 일치 여부 확인
2. Git 상태 확인 및 기존 변경 보호
3. 전체 Regression Test 재실행
4. Windows + PowerPoint Desktop 환경에서 W01~W09 수행
5. 발견된 Blocking Bug만 현재 Brief/Spec 범위 안에서 수정
6. 수정 후 관련 Regression + 해당 Acceptance Test 재실행
7. 실제 PowerPoint COM 생성 Sample PDF 1개 저장
8. `windows_acceptance_test.md`, `products/tool01/README.md`, 본 PROJECT_STATE 갱신
9. `docs/results/`에 새 `[CLAUDE RESULT]` 저장

사람의 육안 확인이 필요한 항목은 추측으로 PASS 처리하지 않고 `USER CHECK REQUIRED`로 보고한다.

## 제외 범위

- 이메일/문자 자동발송
- QR
- Login/회원
- DB
- Web/Server/Cloud
- 외부 API
- ERP/LMS 연동
- 결제
- Template Editor
- 최종 Installer/상용 패키징

## Definition of Done 요약

상세 기준은 Spec을 따른다. 현재 단계에서 최소한 다음이 모두 충족되어야 `IMPLEMENTATION COMPLETE` 후보가 된다.

- Windows 로컬에서 실제 실행
- XLSX/CSV 입력
- PPTX Template 입력
- `{{필드명}}` 자동매핑/누락 Preflight
- 첫 행 Preview 실제 PDF
- 개별 PDF Batch 생성
- 진행률/성공/실패 표시
- 파일명 안전처리/덮어쓰기 방지
- 원본 보호
- Windows Acceptance Test 완료
- 실제 COM 생성 Sample PDF 확보
- `[CLAUDE RESULT]` 작성

GPT 검수 전에는 최종 PASS/출시 가능으로 간주하지 않는다.

## 사업 Validation 다음 Gate

Demo를 타겟 잠재고객 10곳에 제시한다.

다음 중 하나를 달성하면 Full MVP 진행을 `GO` 판단 대상으로 올린다.

- 29,000원 유료 Pilot 2건 이상
- Custom Template Setup 유료 요청 1건 이상

이 Gate는 Claude 구현 완료조건이 아니라 GPT/사용자의 사업 판단 기준이다.
