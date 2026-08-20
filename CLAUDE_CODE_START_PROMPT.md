# Claude Code 시작 프롬프트 — Tool01 Windows Acceptance Test

아래 내용을 Claude Code 새 세션의 첫 메시지로 그대로 입력한다.

---

이 Repository의 `CLAUDE.md`를 최우선 지침으로 따르고 작업을 시작해.

현재 목표는 **신규 기능 개발이 아니라 Tool01 Validation Demo의 Windows Acceptance Test 완료**다.
현재 상태는 `PARTIAL — Windows Acceptance Test Pending`이며, GPT 검수 전에는 최종 완료나 출시 가능으로 간주하지 않는다.

## 1. 작업 시작 전 필수 확인

먼저 다음을 읽어 서로 일치하는지 확인해.

1. `CLAUDE.md`
2. `docs/state/PROJECT_STATE.md`
3. `docs/briefs/2026-08-20_tool01_demo_brief.md`
4. `docs/specs/2026-08-20_tool01_demo_spec.md`
5. `products/tool01/docs/windows_acceptance_test.md`
6. `products/tool01/docs/test_report.md`

그리고 `git status`를 확인해 기존 사용자 변경사항을 보호해.

문서 간 프로젝트 목적, Scope, 가격, 현재 단계, Definition of Done에 충돌이 없으면 재확인 질문 없이 진행해.
충돌이 있으면 구현하지 말고 `BLOCKED`와 `[GPT 판단 필요사항]`으로 보고해.

## 2. 현재 승인된 기술 Baseline

다음은 임의 변경하지 마.

- 제품: 수료증·상장·확인서·증명서 대량생성 Tool01
- 환경: Windows + Microsoft PowerPoint Desktop
- 입력: XLSX/CSV + PPTX Template
- 출력: 개인별 PDF
- Renderer: PowerPoint COM
- Tool01은 `PowerPoint.Application.Quit()`을 호출하지 않는다.
- Tool01이 직접 연 Temporary Presentation만 Close한다.
- Preview/Batch는 동시에 실행하지 않는다.
- Web/Cloud/API/Login/DB/메일발송/QR/결제/Template Editor/Installer는 이번 범위가 아니다.

## 3. Regression Test

`products/tool01/`에서 먼저 전체 자동 테스트를 실행해.

권장:

`python -m pytest tests/ -q`

현재 참고 Baseline:

- Headless: 36 passed / 4 skipped
- Xvfb: 39 passed / 1 skipped

Windows에서는 환경 차이로 skip 수가 달라질 수 있으므로 숫자만 맞추려 하지 말고 실패 원인을 분석해.
기존에 통과하던 핵심 로직이 실패하면 Acceptance Test 전에 원인을 수정해.

## 4. Windows Acceptance Test W01~W09

`products/tool01/docs/windows_acceptance_test.md`를 기준으로 W01~W09를 순서대로 수행해.

특히 다음 원칙을 지켜.

- W02: 실제 PowerPoint COM으로 Preview PDF를 만들고, Preview 변환 후 `_preview_*.pptx`가 남지 않는지 확인한다. Preview를 반복 실행해 임시파일이 계속 누적되지 않는지도 확인한다.
- W03: 샘플 100행 XLSX로 실제 PDF 100개 생성 / 실패 0을 확인한다.
- W04: 가능하면 Python이 만든 CSV가 아니라 **Excel에서 CSV로 저장한 실제 사용자형 CSV**로 확인한다.
- W05: 한글 데이터와 한글 입력/출력 파일명을 실제로 사용해 깨짐 여부를 확인한다.
- W06: 일부 행을 의도적으로 실패시키되 나머지 행이 계속 생성되는지 확인한다.
- W07: 임의의 사용자 폴더가 아니라 **전용 임시 테스트 폴더**에서만 쓰기 권한 오류를 재현하고, 테스트 후 권한을 원상복구한다.
- W08: 사용자의 실제 작업문서를 위험에 노출하지 말고 **별도의 테스트용 PowerPoint 문서**를 먼저 열어둔 상태에서 Tool01을 실행한다. 기존 테스트 문서가 변경/종료되지 않는지 확인하고, Preview/Batch 작업 중 액션 버튼이 비활성화되어 중복 실행되지 않는지도 확인한다.
- W09: 100건 처리시간을 실제 측정하고 목표 2분 이내 여부를 기록한다.

## 5. 사람 확인이 필요한 항목

GUI 표시, PDF 시각 품질 등 Claude Code가 객관적으로 확인할 수 없는 항목을 추측으로 PASS 처리하지 마.

그 경우 반드시:

`USER CHECK REQUIRED`

로 표시하고, 내가 확인해야 할 내용을 1~3단계로 아주 구체적으로 알려줘.

확인 전에는 해당 Acceptance 항목을 PASS 처리하지 마.

## 6. Bug 수정 규칙

Acceptance Test 중 Blocking Bug가 발견되면 현재 Brief/Spec 범위 안에서만 수정해.

Claude가 자율적으로 수정 가능한 것:

- 예외처리
- Thread/COM 안정성
- 파일/경로 처리
- 테스트 코드
- 내부 함수/모듈 구조
- 명세를 충족시키기 위한 기술적 버그 수정

임의 변경 금지:

- 제품 목적
- 타겟 고객
- 가격
- 핵심 기능
- MVP 범위
- 사업모델
- 주요 UX Flow
- 제외 기능 추가

사업/제품 범위 변경이 필요하면 수정하지 말고 `[변경 제안]` 또는 `[GPT 판단 필요사항]`으로 보고해.

Bug를 수정하면 관련 Regression Test와 해당 W Test를 다시 실행해.

## 7. Acceptance 완료 시 산출물

W01~W09가 완료되면 다음을 수행해.

1. `products/tool01/docs/windows_acceptance_test.md` 결과 기록
2. PowerPoint COM으로 실제 생성된 Sample PDF 1개를 `products/tool01/assets/sample_output/`에 저장
3. `products/tool01/docs/test_report.md` 최신화
4. `products/tool01/README.md` 상태 최신화
5. `docs/state/PROJECT_STATE.md` 최신화
6. `docs/results/`에 새로운 `[CLAUDE RESULT]` 파일 저장

`[CLAUDE RESULT]`에는 반드시 다음을 포함해.

- 프로젝트
- 버전/작업단계
- 구현/수정 완료 내용
- 자동 테스트 결과
- W01~W09 각각의 PASS / FAIL / USER CHECK REQUIRED
- W09 실제 처리시간
- 변경사항
- 발견된 문제
- 미해결 사항
- 변경 제안
- GPT 판단 필요사항
- 산출물
- 현재 구현 상태

모든 Definition of Done을 실제로 충족했을 때만 `IMPLEMENTATION COMPLETE`라고 보고해.
하나라도 미검증이면 `PARTIAL` 또는 적절한 상태를 유지해.

## 8. Git 안전규칙

Repository의 `docs/protocol/git-workflow.md`를 따른다.

특히:

- 기존 사용자 변경 삭제 금지
- `git reset --hard` 금지
- force push 금지
- 비밀정보 commit 금지
- 현재 Scope 밖 파일 임의 수정 금지
- **내가 별도로 요청하기 전에는 commit/push하지 말 것**

지금부터 위 절차대로 진행해.
