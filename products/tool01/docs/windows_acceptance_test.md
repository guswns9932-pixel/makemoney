# Windows Acceptance Test 체크리스트 (W01~W09)

이 문서는 Linux 샌드박스에서 실행/검증할 수 없는 PowerPoint COM 관련 항목을
실제 Windows + Microsoft PowerPoint Desktop 환경에서 확인하기 위한 체크리스트다.

**아래 항목이 모두 완료되기 전까지 해당 항목을 PASS로 처리하지 않는다.**
(`[CLAUDE REVISION TASK]` 2026-08-20 필수 수정 6)

## 사전 준비

- Windows PC + Microsoft PowerPoint Desktop 설치
- `pip install -r requirements.txt`
- `products/tool01/assets/sample_roster.xlsx`, `certificate_template.pptx` 사용 (또는 동등 샘플). 이 Repository 내부 자산은 ZIP 배포 안정성을 위해 ASCII 파일명을 쓰지만, 한글 파일명 지원 자체(W05)는 별도로 검증한다 — 원한다면 이 두 파일을 한글 이름으로 복사해 W05 테스트에 사용해도 된다.

## 체크리스트

| 항목 | 내용 | 결과(PASS/FAIL) | 비고 |
|---|---|---|---|
| W01 | 프로그램 정상 실행 (`python src/main.py`) | | |
| W02 | Preview 첫 행 실제 PDF 생성 및 열기 + 변환 후 `_preview_*.pptx` 잔여 없음 + Preview 반복 실행 시 임시파일 누적 없음 | | |
| W03 | XLSX 100행 → PDF 100개 생성 / 실패 0 | | |
| W04 | CSV 입력 → 실제 PDF Batch 생성 | | |
| W05 | 한글 내용 및 한글 파일명 정상 (PDF 내용 + 실제 파일명) | | |
| W06 | 특정 행 실패 시 나머지 행 계속 생성 (부분 실패 격리) | | |
| W07 | 쓰기 권한 없는 출력폴더 오류처리 (Crash 없음, 이해 가능한 메시지) | | |
| W08 | Tool01 실행 전 PowerPoint 문서를 열어둔 상태에서 실행 → 기존 문서가 그대로 열려 있고 변경/종료되지 않음. Preview/Batch 작업 중 액션 버튼이 비활성화되어 중복 실행되지 않는지도 확인 | | |
| W09 | 100건 처리시간 측정 (목표 2분 이내) | | 측정값: ___분 ___초 |

## 산출물

- W03 실행 결과로 생성된 PDF 100개 중 1개를 `products/tool01/assets/sample_output/`에 저장한다 (Spec의 "생성 Sample PDF" 요구사항 충족용, PowerPoint COM 실제 생성 결과여야 함 — Claude가 임의로 만든 PDF로 대체하지 않는다).
- W09 측정값을 이 표에 기록한다.

## 완료 후

이 체크리스트를 채운 뒤 `docs/results/`에 새 `[CLAUDE RESULT]`로 보고하고,
`docs/state/PROJECT_STATE.md`와 `products/tool01/README.md`의 상태를 갱신한다.
