# Tool01 — 수료증·상장·확인서·증명서 대량생성

현재 Make Money 프로젝트의 활성 제품.

## 목적

Excel/CSV 명단과 PowerPoint Template을 이용해 이름, 수료번호, 과정명, 날짜, 기관명 등이 개인화된 PDF를 대량 생성한다.

사용자는 코드/VBA/Apps Script/Mail Merge를 수정하지 않는다.

## 현재 단계

**Validation Demo — PARTIAL, Windows Acceptance Test Pending**

구현 기준은 아래 문서를 따른다.

- `../../docs/briefs/2026-08-20_tool01_demo_brief.md`
- `../../docs/specs/2026-08-20_tool01_demo_spec.md`
- `../../docs/state/PROJECT_STATE.md`

코드 구현·자동 테스트는 완료했으나, Spec Definition of Done의 "Windows에서 실제 실행 가능한 Demo 프로그램" 조건은 PowerPoint COM 실기 검증(`docs/windows_acceptance_test.md` W01~W09) 전까지 충족되지 않은 것으로 간주한다.

Pre-Acceptance 안전성 수정 반영 완료:
1. PowerPoint Application.Quit() 완전 제거 (기존 사용자 세션 종료 위험 원천 차단)
2. Preview/Batch Worker Thread 예외 콜백의 late-binding(NameError 가능성) 제거
3. Repository 샘플 자산 파일명 ASCII화 (`sample_roster.xlsx`, `certificate_template.pptx`)
4. Preview 임시 PPTX 즉시 삭제 + 이전 Preview 잔여파일 best-effort 정리
5. Preview/Batch 동시 실행 방지 및 클릭 시점 입력 snapshot 적용
6. Tkinter GUI 테스트가 DISPLAY 문자열이 아니라 실제 연결 가능 여부를 확인하도록 보완

## 실행 방법

`docs/demo_run_guide.md` 참고. 요약: Windows + Microsoft PowerPoint Desktop 필요, `pip install -r requirements.txt` 후 `python src/main.py`. 샘플 자산은 `assets/sample_roster.xlsx`, `assets/certificate_template.pptx`.

## 테스트

`docs/test_report.md` 참고. 현재 회귀 테스트는 일반 headless 환경에서 **36 passed, 4 skipped**, Xvfb(가상 디스플레이) 환경에서 **39 passed, 1 skipped**다. PowerPoint COM이 필요한 부분(실제 PDF 생성, 부분실패격리, 기존 세션 보호, 100건 성능)은 `docs/windows_acceptance_test.md`의 실기 테스트로 확인해야 한다.

## Demo 핵심 흐름

`XLSX/CSV → PPTX Template → 자동매핑 → Preview → 개인별 PDF Batch`

## 표준 Demo

- 데이터: 100행
- 컬럼: 수료번호 / 이름 / 과정명 / 수료일 / 기관명
- Placeholder: `{{수료번호}}`, `{{이름}}`, `{{과정명}}`, `{{수료일}}`, `{{기관명}}`
- 파일명: `{수료번호}_{이름}_수료증.pdf`

## 폴더

- `src/` — Demo 소스
- `tests/` — 테스트 코드/테스트 자산
- `docs/` — 실행 가이드/테스트 보고서

Claude가 구현을 시작할 때 `.gitkeep`은 실제 파일로 대체해도 된다.

## Scope 주의

현재 작업은 Validation Demo다. Web/Cloud/API/Login/DB/발송/QR/결제/Template Editor/Installer 등 상용 확장 기능을 임의로 추가하지 않는다.

## Legacy 주의

`../../archive/legacy_vba_tools/tool01_file_merge/`는 과거 Excel Merge 프로젝트이며 현재 Tool01과 별개다.
