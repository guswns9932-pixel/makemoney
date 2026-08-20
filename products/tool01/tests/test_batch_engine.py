from pathlib import Path
import platform

import pytest

from src import batch_engine as be
from src import pdf_renderer as pr
from src import validator as v


@pytest.mark.skipif(
    platform.system() == "Windows",
    reason="Windows가 아닌 환경에서 run_batch가 렌더러 부재를 올바르게 감지하는지 확인하는 가드 테스트",
)
def test_run_batch_raises_renderer_unavailable_on_non_windows(sample_pptx, sample_xlsx, tmp_output_dir):
    preflight = v.run_preflight(sample_xlsx, sample_pptx, tmp_output_dir)
    assert preflight.ok

    with pytest.raises(pr.RendererUnavailableError):
        be.run_batch(
            sample_pptx,
            preflight.rows[:3],
            preflight.mapping,
            tmp_output_dir,
        )


def test_default_filename_pattern_matches_spec():
    # 실행 명세 §출력 - 기본 파일명 규칙: {수료번호}_{이름}_수료증.pdf
    assert be.DEFAULT_FILENAME_PATTERN == "{수료번호}_{이름}_수료증.pdf"


# Batch 전체 흐름(파일별 오류 격리, 진행률 콜백, 실제 PDF 생성 성공/실패 집계)은
# PowerPoint COM 렌더러 없이는 끝까지 실행할 수 없다.
# 미검증: 실제 Windows + PowerPoint Desktop 환경에서 100건 Batch 실행 확인 필요


class _PreviewRendererStub:
    def convert(self, pptx_path, pdf_path):
        # Preview 임시 PPTX가 실제로 존재하는 시점에 renderer가 호출되는지 확인하고
        # 최소 PDF-like 파일을 생성한다. PowerPoint COM 자체를 검증하는 테스트는 아니다.
        assert Path(pptx_path).exists()
        Path(pdf_path).write_bytes(b"%PDF-1.4\n% tool01 preview test\n")


def test_preview_cleans_intermediate_pptx_and_previous_preview(
    sample_pptx, sample_xlsx, tmp_output_dir
):
    from pathlib import Path

    preflight = v.run_preflight(sample_xlsx, sample_pptx, tmp_output_dir)
    assert preflight.ok

    work_dir = Path(tmp_output_dir) / "_tool01_preview_tmp"
    renderer = _PreviewRendererStub()

    first = be.generate_preview(
        sample_pptx, preflight.rows[0], preflight.mapping, work_dir, renderer=renderer
    )
    assert first.exists()
    assert list(work_dir.glob("_preview_*.pptx")) == []
    assert list(work_dir.glob("_preview_*.pdf")) == [first]

    second = be.generate_preview(
        sample_pptx, preflight.rows[0], preflight.mapping, work_dir, renderer=renderer
    )
    assert second.exists()
    assert second != first
    assert not first.exists(), "새 Preview 시작 시 이전 Preview PDF가 정리되어야 한다"
    assert list(work_dir.glob("_preview_*.pptx")) == []
    assert list(work_dir.glob("_preview_*.pdf")) == [second]

    be.cleanup_preview_files(work_dir, remove_dir=True)
    assert not work_dir.exists()
