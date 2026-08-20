import platform

import pytest

from src import pdf_renderer as pr


@pytest.mark.skipif(
    platform.system() == "Windows",
    reason="이 테스트는 '비Windows 환경에서 명확한 오류를 내는지'를 검증하는 것이 목적이므로 Windows에서는 의미가 없음",
)
def test_renderer_unavailable_on_non_windows():
    with pytest.raises(pr.RendererUnavailableError):
        with pr.PowerPointRenderer():
            pass  # __enter__에서 예외가 발생해야 함


@pytest.mark.skipif(
    platform.system() == "Windows",
    reason="Windows가 아닌 환경에서만 의미 있는 가드 테스트",
)
def test_convert_single_unavailable_on_non_windows(tmp_path):
    with pytest.raises(pr.RendererUnavailableError):
        pr.convert_single(tmp_path / "in.pptx", tmp_path / "out.pdf")


# Windows + PowerPoint Desktop 환경에서의 실제 변환 동작(정상/오류)은
# 이 샌드박스에서 실행할 수 없다.
# 미검증: 실제 Windows + PowerPoint Desktop 환경에서 확인 필요
