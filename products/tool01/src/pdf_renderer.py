"""
PowerPoint COM 자동화를 이용한 PPTX -> PDF 변환.

GPT DECISION (2026-08-20): 이번 Tool01 Demo/MVP Baseline은
PowerPoint COM 자동화 방식으로 확정. Windows + Microsoft PowerPoint
Desktop 설치 환경에서만 동작한다. LibreOffice 등 대체 Renderer는
이번 MVP 제외범위.

[CLAUDE REVISION TASK 반영 이력]

2026-08-20 (1차): COM Thread Initialization — 이 렌더러를 사용하는 Thread마다
CoInitialize/CoUninitialize를 보장한다(예외 발생 시에도). COM 객체(Application
핸들)는 인스턴스 내부에만 보관하고 Thread 간에 전달/공유하지 않는다 — 매 작업
Thread가 자신만의 PowerPointRenderer를 `with` 블록으로 새로 생성해서 쓰는 것을
전제로 한다.

2026-08-20 (Final Pre-Acceptance Fix, 필수 수정 1): 기존에는 GetActiveObject
성공 여부로 "기존 세션인지 Tool01이 새로 시작했는지"를 판별해 후자만 Quit()하는
방식이었다. 그러나 PowerPoint가 아직 ROT(Running Object Table)에 등록되지 않은
시점에는 GetActiveObject가 실패할 수 있어, 사용자가 이미 실행 중인 PowerPoint를
"Tool01이 새로 시작한 것"으로 오판해 Quit()해버릴 위험이 있었다. Validation Demo
Baseline에서는 안전성을 최우선해 **Tool01은 어떤 경우에도
PowerPoint.Application.Quit()을 호출하지 않는다.** Tool01이 직접 Open()한
Temporary Presentation만 convert() 안에서 개별적으로 Close()하며, 그 외
Application 자체나 사용자가 이미 열어둔 다른 Presentation은 절대 건드리지 않는다.
Application 종료 최적화(예: Tool01이 새로 띄운 프로세스를 정리하는 것)는
Validation 이후 별도 판단 대상으로 미룬다.

이 모듈은 Windows가 아닌 환경(예: 이 코드를 작성한 Linux 샌드박스)에서는
import 시점이 아니라 실제 사용 시점에 명확한 오류를 낸다 — 그래야
데이터 로딩/치환/파일명 로직 등 나머지 모듈은 플랫폼과 무관하게
독립적으로 테스트할 수 있다.

미검증: 실제 Windows + PowerPoint Desktop 환경에서 확인 필요.
이 파일의 COM 호출부는 Linux 샌드박스에서 실행/테스트가 불가능하다.
"""

from __future__ import annotations

import platform
from pathlib import Path

# python-pptx가 저장에 사용하는 PDF 포맷 코드 (PowerPoint SaveAs FileFormat)
PP_SAVE_AS_PDF = 32


class RendererError(RuntimeError):
    """PowerPoint COM 렌더링 중 발생한 오류."""


class RendererUnavailableError(RendererError):
    """Windows + PowerPoint Desktop 환경이 아니어서 렌더러를 사용할 수 없을 때."""


def _require_windows_com():
    if platform.system() != "Windows":
        raise RendererUnavailableError(
            "PowerPoint COM 자동화는 Windows + Microsoft PowerPoint Desktop 환경에서만 "
            "동작합니다. 현재 환경에서는 실행할 수 없습니다 (실행 명세 확정사항)."
        )
    try:
        import win32com.client  # noqa: F401
        import pythoncom  # noqa: F401
    except ImportError as e:
        raise RendererUnavailableError(
            "pywin32(win32com/pythoncom)가 설치되어 있지 않습니다. "
            "Windows 환경에서 `pip install pywin32`가 필요합니다."
        ) from e


class PowerPointRenderer:
    """
    PowerPoint 애플리케이션 인스턴스를 재사용해서 여러 파일을
    연속으로 PDF 변환하는 컨텍스트 매니저.

    100건 배치 처리 시 매 건마다 PowerPoint를 새로 여는 것을 피해
    성능(목표: 2분 이내)을 확보하기 위함.

    안전 정책 (Final Pre-Acceptance Fix, 필수 수정 1):
    - Tool01은 PowerPoint.Application.Quit()을 **절대 호출하지 않는다.**
      기존 사용자 세션인지 Tool01이 띄운 것인지를 신뢰성 있게 구분할 방법이
      없다고 보고(GetActiveObject 실패가 곧 "새 세션"을 의미하지 않음),
      Application 종료 자체를 하지 않는 쪽을 Validation 단계의 Baseline으로 한다.
    - Tool01이 직접 Open()한 Temporary Presentation만 convert() 안에서 Close()한다.
    - 사용자가 이미 열어둔 다른 Presentation은 저장/변경/Close/Quit하지 않는다.

    Thread 안전성: 이 클래스는 Thread 간 공유를 전제로 하지 않는다.
    COM을 사용하는 각 Worker Thread는 자신만의 PowerPointRenderer 인스턴스를
    그 Thread 안에서 `with`로 새로 생성해서 사용해야 한다.

    사용 예 (Worker Thread 내부):
        with PowerPointRenderer() as renderer:
            for row in rows:
                renderer.convert(pptx_path, pdf_path)
    """

    def __init__(self):
        self._app = None
        self._com_initialized = False

    def __enter__(self) -> "PowerPointRenderer":
        _require_windows_com()
        import pythoncom
        import win32com.client

        # COM Thread Initialization: 이 Thread에서 COM 초기화
        # (예외 발생 시에도 CoUninitialize 보장 — 아래 except/­_cleanup_com 참고)
        pythoncom.CoInitialize()
        self._com_initialized = True

        try:
            self._app = self._acquire_application(win32com.client)
        except Exception:
            self._cleanup_com()
            raise
        return self

    @staticmethod
    def _acquire_application(win32com_client):
        """
        기존에 실행 중인 PowerPoint가 있으면 재사용하고, 없으면 새로 시작한다.
        어느 쪽이든 이 Application을 Tool01이 Quit()하는 일은 없다 (필수 수정 1).
        """
        try:
            return win32com_client.GetActiveObject("PowerPoint.Application")
        except Exception:
            pass  # 실행 중인 인스턴스가 없거나 아직 ROT에 등록되지 않음 -> 새로 시작

        try:
            return win32com_client.Dispatch("PowerPoint.Application")
        except Exception as e:  # noqa: BLE001
            raise RendererError(f"PowerPoint 애플리케이션을 시작할 수 없습니다: {e}") from e

    def __exit__(self, exc_type, exc_val, exc_tb) -> None:
        # Application.Quit()은 호출하지 않는다 (필수 수정 1).
        # Tool01이 연 Temporary Presentation은 convert()에서 이미 개별적으로
        # Close()되었으므로, 여기서는 이 Thread의 COM 참조/상태만 정리한다.
        self._app = None
        self._cleanup_com()

    def _cleanup_com(self) -> None:
        # 예외 경로를 포함해 항상 CoUninitialize를 보장
        if self._com_initialized:
            import pythoncom

            try:
                pythoncom.CoUninitialize()
            finally:
                self._com_initialized = False

    def convert(self, pptx_path: str | Path, pdf_path: str | Path) -> Path:
        """
        단일 pptx_path(치환 완료된 임시 사본)를 pdf_path로 저장한다.
        Tool01이 직접 Open()한 이 Presentation 객체만 Close()하며, 사용자가
        기존에 열어둔 다른 문서나 Application 자체에는 영향을 주지 않는다.
        """
        if self._app is None:
            raise RendererError("PowerPointRenderer가 초기화되지 않았습니다 (with 블록 안에서 사용).")

        pptx_path = Path(pptx_path).resolve()
        pdf_path = Path(pdf_path).resolve()
        pdf_path.parent.mkdir(parents=True, exist_ok=True)

        presentation = None
        try:
            presentation = self._app.Presentations.Open(
                str(pptx_path), WithWindow=False
            )
            presentation.SaveAs(str(pdf_path), PP_SAVE_AS_PDF)
        except Exception as e:  # noqa: BLE001
            raise RendererError(f"PDF 변환 중 오류가 발생했습니다 ({pptx_path.name}): {e}") from e
        finally:
            if presentation is not None:
                try:
                    presentation.Close()
                except Exception:  # noqa: BLE001
                    pass

        return pdf_path


def convert_single(pptx_path: str | Path, pdf_path: str | Path) -> Path:
    """단발성 변환(예: Preview)용 헬퍼. 호출한 Thread 안에서 COM 초기화/해제까지 책임진다."""
    with PowerPointRenderer() as renderer:
        return renderer.convert(pptx_path, pdf_path)
