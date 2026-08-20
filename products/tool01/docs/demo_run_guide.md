# Tool01 Demo 실행 가이드

## 실행 환경 (필수)

- Windows
- Microsoft PowerPoint Desktop 설치 (COM 자동화로 PDF를 생성하므로 필수)
- Python 3.10 이상

## 설치

```powershell
cd products\tool01
pip install -r requirements.txt
```

## 실행

```powershell
python src\main.py
```

## Demo 조작 순서

1. **데이터 파일 선택** — `assets\sample_roster.xlsx` (또는 직접 준비한 xlsx/csv)
2. **PPTX 템플릿 선택** — `assets\certificate_template.pptx` (또는 직접 준비한 pptx, `{{필드명}}` 형식의 Placeholder 포함)
3. **출력 폴더 선택** — PDF가 저장될 빈 폴더
4. **"파일 확인 및 자동매핑" 클릭** — 데이터 컬럼/Placeholder/자동매핑 결과와 문제 여부가 표시된다. 문제가 있으면 `Preview`/`PDF 일괄생성` 버튼은 비활성 상태로 유지된다.
5. **"Preview (첫 행)" 클릭** — 첫 번째 데이터 행을 템플릿에 적용한 실제 PDF가 생성되어 기본 PDF 뷰어로 열린다. Batch 결과에는 영향을 주지 않는다.
6. **"PDF 일괄생성" 클릭** — 전체 데이터 행에 대해 개인별 PDF를 생성한다. 진행률과 성공/실패 건수가 표시된다.
7. **"결과 폴더 열기" 클릭** — 생성된 PDF들을 탐색기에서 바로 확인한다.

## 샘플 데이터로 재현하는 표준 Demo

- `assets\sample_roster.xlsx`: 100행 (수료번호/이름/과정명/수료일/기관명)
- `assets\certificate_template.pptx`: Placeholder 5종 포함 1-Slide 템플릿
- 기대 결과: PDF 100개, 기본 파일명 `{수료번호}_{이름}_수료증.pdf`

## 자체 템플릿을 만들 때 주의사항

- Repository에 포함된 샘플 자산(`assets/sample_roster.xlsx`, `assets/certificate_template.pptx`)은 ZIP 배포 시 파일명 인코딩 문제를 피하기 위해 ASCII 파일명을 쓴다. **실제 제품이 한글 XLSX/CSV/PPTX/PDF 파일명을 지원하는 요구사항 자체는 그대로 유지된다** (`docs/specs/2026-08-20_tool01_demo_spec.md`의 브리프 표준 예시 `교육생명단.xlsx`, `수료증_Template.pptx`는 실제 사용 시나리오를 보여주는 예시 이름이며, 한글 지원 여부는 TEST10 / Windows Acceptance Test W05로 계속 검증한다).
- Placeholder는 `{{필드명}}` 형식이며, **하나의 텍스트 상자 안 하나의 서식(Run)** 으로 입력해야 정확히 인식된다. PowerPoint에서 `{{이름}}`을 입력할 때 중간에 다른 서식(굵게 등)을 섞으면 내부적으로 여러 Run으로 쪼개져 인식되지 않을 수 있다 — 이번 Demo 범위의 알려진 제한사항이다.
- `{{필드명}}`의 필드명은 데이터 파일의 컬럼명과 **정확히 동일**해야 자동매핑된다 (대소문자·공백 보정 없음).

## 알려진 제한사항 (Demo 범위)

- PowerPoint COM 자동화 방식이므로 Windows + PowerPoint Desktop이 없으면 동작하지 않는다 (LibreOffice 등 대체 Renderer 미지원, MVP 제외범위 확정).
- 여러 Run에 걸쳐 쪼개진 Placeholder, 표/SmartArt 내부 Placeholder는 인식하지 못한다.

## Windows Acceptance Test

이 Demo는 Linux 샌드박스에서 개발되어 PowerPoint COM 관련 동작(실제 PDF 생성, Batch, 기존 PowerPoint 세션 보호 등)이 아직 미검증 상태다. Windows + PowerPoint Desktop 환경에서 `docs/windows_acceptance_test.md`의 W01~W09 체크리스트를 실행하고 결과를 기록해야 `IMPLEMENTATION COMPLETE`(최종 PASS 후보)로 전환할 수 있다.
