# Tool01 Demo 테스트 리포트

실행 환경: Linux 샌드박스, Python 3.12, pytest, Xvfb(가상 디스플레이)
실행 명령: `python -m pytest tests/ -q` (products/tool01/ 안에서)

**현재 회귀 결과: headless — 36 passed, 4 skipped / Xvfb — 39 passed, 1 skipped**

> Pre-Acceptance 안전성 보완 반영 (2026-08-20)
> - Preview/Batch Worker Thread 예외 콜백 late-binding 문제 제거 및 GUI 콜백 테스트 추가.
> - Repository 샘플 자산 파일명을 ASCII(`sample_roster.xlsx`, `certificate_template.pptx`)로 유지.
> - Preview 변환용 임시 PPTX 즉시 삭제, 이전 Preview PDF/PPTX 잔여물 정리 테스트 추가.
> - Preview/Batch 동시 실행 방지 상태 테스트 추가.
> - `DISPLAY` 환경변수 존재만으로 GUI 가능하다고 판단하지 않고 실제 Tk 연결 가능 여부를 검사하도록 테스트 스킵 조건 보완.

## 실행 명세 TEST01~13 대응 현황

| 테스트 | 실행 명세 항목 | 상태 | 근거 |
|---|---|---|---|
| TEST01 | 표준 100건 생성 | **부분검증** | 데이터 로딩(100행)·Placeholder 매핑은 자동 테스트로 확인. **실제 PDF 100개 생성은 미검증: 실제 Windows + PowerPoint Desktop 환경에서 확인 필요 (Windows Acceptance Test W03)** |
| TEST02 | CSV 입력 | **부분검증** | CSV→XLSX와 동일한 컬럼/매핑 동작은 확인(`test_load_csv_korean_utf8_sig` 등). **PowerPoint COM 기반 실제 PDF 생성은 미검증 (W04)** |
| TEST03 | 필드 누락 | 검증 | `test_preflight_missing_mapped_column` + GUI 시뮬레이션 — Batch 시작 전 차단은 Preflight 단계에서만 일어나므로 PowerPoint COM 없이도 완전히 검증 가능 |
| TEST04 | 잘못된 파일 형식 | 검증 | `test_load_data_unsupported_extension`, `test_extract_placeholders_wrong_extension`, `test_preflight_wrong_data_extension` — 역시 Batch 시작 전 단계라 COM 불필요 |
| TEST05 | 파일명 금지문자 | **부분검증** | "안전한 파일명 생성"은 `test_build_filename_forbidden_chars_removed` 등으로 확인. "프로그램 Crash 없음"은 실제 Batch 실행을 전제로 하므로 **미검증 (W05)** |
| TEST06 | 동일 파일명 | **부분검증** | 중복 파일명 감지·순번 부여 로직은 `test_unique_path_avoids_overwrite`로 확인. 실제 PowerPoint COM으로 생성된 PDF 다건에 대한 최종 동작은 **미검증 (W03/W04)** |
| TEST07 | 빈 데이터 | 검증 | `test_load_csv_header_only_raises`, `test_preflight_empty_data` — Batch 시작 전 차단이라 COM 불필요 |
| TEST08 | 일부 빈 셀 | **부분검증** | 필수 필드 누락 시 실패 처리 로직은 `test_build_filename_missing_required_field_raises`로 확인. 실제 Batch 실행 중 "해당 행 실패 기록"이 최종적으로 남는지는 **미검증 (W03/W06)** |
| TEST09 | 원본 보호 | 검증 | `test_render_pptx_does_not_modify_original`, `test_load_xlsx_does_not_modify_original`, `test_load_csv_does_not_modify_original`. PowerPoint COM은 항상 임시 사본만 열도록 구조적으로 보장되어 있어(원본 경로를 COM에 전달하지 않음) COM 실행 여부와 무관하게 성립 |
| TEST10 | 한글 | **부분검증** | PPTX 치환 결과의 한글 반영은 자동 테스트+LibreOffice 렌더링 육안 확인 완료. **PowerPoint COM 최종 PDF 내용 및 PDF 파일명의 한글 표시는 미검증 (W05)** |
| TEST11 | Preview | **부분검증** | `generate_preview` 임시경로 분리, 이전 Preview 정리, 변환용 임시 PPTX 삭제를 자동 테스트로 확인. **PowerPoint COM 실제 PDF Preview 생성은 미검증 (W02)** |
| TEST12 | 부분 실패 격리 | **미검증** | `run_batch`의 try/except-per-row 구조는 코드 리뷰로 확인했으나 실제 실행 흐름은 PowerPoint COM 없이는 끝까지 검증 불가. **미검증: 실제 Windows 환경에서 확인 필요 (W06)** |
| TEST13 | 출력 폴더 쓰기 권한 없음 | **부분검증** | 실기 ACL 테스트(`test_preflight_output_dir_not_writable`)는 root 샌드박스라 자동 스킵. [CLAUDE REVISION TASK 필수 수정 4]로 Mock 기반 자동 테스트 2건(`test_check_output_dir_writable_permission_error_mocked`, `test_preflight_output_dir_not_writable_mocked`) 추가 — PermissionError 발생 시 Crash 없이 `ok=False`, 이해 가능한 오류 메시지, 원본 무변경까지 확인. 실제 Windows 폴더 권한 환경 동작은 **미검증 (W07)** |

## COM Thread / 기존 세션 보호 관련 (REVISION TASK 필수 수정 1, 2)

- `PowerPointRenderer`가 Worker Thread 안에서 `CoInitialize()`/`CoUninitialize()`를 예외 발생 시에도 보장하도록 구현하고, COM 객체를 Thread 간에 공유하지 않는 구조(각 Thread가 자신만의 `with PowerPointRenderer()` 블록을 사용)로 만들었다 — **코드 구조는 완성했으나 실제 Windows에서 Thread 안전성이 보장되는지는 미검증 (W01, W08)**
- Tool01은 `PowerPoint.Application.Quit()`을 호출하지 않는다. Tool01이 직접 연 Temporary Presentation만 `Close()`하고 Application 자체는 종료하지 않는 안전 우선 정책으로 고정했다 — **실제로 사용자가 열어둔 PowerPoint 문서가 보존되는지는 미검증 (W08)**

## 추가로 실행한 검증

- **PPTX 템플릿 시각 검증**: `assets/certificate_template.pptx`를 LibreOffice로 렌더링해 육안 확인 — 레이아웃/한글 정상 출력.
- **Placeholder 치환 시각 검증**: 샘플 값으로 치환한 결과를 다시 LibreOffice로 렌더링해 육안 확인 — 치환값 정상 반영, Placeholder가 아닌 문구 변경 없음 확인.
- **GUI 실행 검증(Xvfb)**: `Tool01App`을 실제 인스턴스화해 파일선택→자동매핑→버튼 상태와 Worker 오류 콜백을 확인. Preview/Batch 작업 중 액션 버튼이 비활성화되어 중복 자동화가 차단되는 것도 확인했다 (실제 PowerPoint COM 호출은 이 환경에서 실행 불가).
- **PPTX 파일 무결성**: `scripts/office/validate.py`로 샘플 템플릿 스키마/관계/콘텐츠 타입 검증 — All validations PASSED.

## 미검증 항목 총정리 — Windows Acceptance Test로 확인 (`windows_acceptance_test.md` W01~W09)

Windows 실기 테스트가 끝나기 전에는 아래 항목을 PASS로 처리하지 않는다.

1. 프로그램 실제 실행 (W01)
2. Preview 실제 PDF 생성 (W02)
3. XLSX 100건 Batch 실제 생성/실패0 (W03)
4. CSV Batch 실제 생성 (W04)
5. 한글 내용/파일명 실제 정상 여부 (W05)
6. 부분 실패 격리 실제 동작 — TEST12 (W06)
7. 쓰기 권한 없는 폴더 실기 오류처리 — TEST13 (W07)
8. 기존 PowerPoint 세션 보존 여부 (W08)
9. 100건 처리시간 목표(2분 이내) 충족 여부 (W09)

## Regression

Pre-Acceptance 수정 후 전체 테스트를 다시 실행했다.

- headless: **36 passed, 4 skipped**
- Xvfb: **39 passed, 1 skipped**

PowerPoint COM 실기 항목은 Windows Acceptance Test 전까지 미검증 상태를 유지한다.

---

## 재확인 (2026-08-20, v4 세션)

Windows Acceptance Test(W01~W09) 착수 목적의 별도 세션에서 Regression을 재실행해 재확인했다.

- headless: **36 passed, 4 skipped** — Baseline과 완전 일치, Regression 없음.
- Xvfb: **39 passed, 1 skipped** — Baseline과 완전 일치, Regression 없음.

또한 이 재확인 세션은 Claude Code 클라우드 원격 실행 환경(Linux 컨테이너)이며 Windows OS/Microsoft PowerPoint Desktop/pywin32가 전혀 없어 W01~W09를 실행할 수 없음을 직접 확인했다(`platform.system()` → `Linux`, `win32com` import 불가, `ctypes.windll` 없음). 이 계정에 연결된 다른 Claude Code Remote 환경에도 Windows 환경은 없다. W01~W09는 사용자의 실제 Windows PC에서 수행해야 하며, 상세는 `docs/results/tool01_demo_v4_result.md` 참고.
