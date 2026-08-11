# -*- coding: utf-8 -*-
"""v4.3 NIKKE-grade 컴포넌트 테스트 — 레퍼런스 문법 이식 검증."""
import sys
from pathlib import Path

import pytest
from pptx.dml.color import RGBColor

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import src.generators.slide_kit as sk  # noqa: E402


@pytest.fixture(autouse=True)
def _reset_state():
    sk.set_slide_size(13.333, 7.5, margin_in=0.45)
    sk.reset_theme()
    sk.use_font_preset("pretendard")
    yield
    sk.reset_theme()
    sk.use_font_preset("pretendard")
    sk.set_slide_size(13.333, 7.5, margin_in=0.8)


def _slide():
    prs = sk.new_presentation()
    return prs, sk.new_slide(prs)


def test_font_preset_paperlogy():
    sk.use_font_preset("paperlogy")
    assert sk.FONT == "페이퍼로지 4 Regular"
    assert sk.FONT_W["bold"] == "페이퍼로지 7 Bold"


def test_page_header_neon_returns_bottom_y():
    prs, s = _slide()
    y = sk.PAGE_HEADER_NEON(s, section="SPECIAL PROGRAM",
                            sub="소제목", headline="대제목")
    assert 1.5 < y < 2.5   # 헤더 3요소 스택 하단


def test_info_panel_height_matches_sections():
    prs, s = _slide()
    h = sk.INFO_PANEL(s, 7.69, 3.45, 4.72, [
        ("Program", ["줄1", "줄2", "줄3"]),
        ("Benefits", ["줄1", "줄2", "줄3"]),
    ])
    # 실측 레퍼런스 패널 높이 ~2.7" 근방이어야 함
    assert 2.2 < h < 3.4


def test_point_strip_returns_bar_top():
    prs, s = _slide()
    top = sk.POINT_STRIP(s, ["포인트 하나", "포인트 둘"])
    assert top < sk.SH_IN - 0.4   # 하단 마진 위에 위치


def test_slash_emphasis_height():
    prs, s = _slide()
    h = sk.SLASH_EMPHASIS(s, 7.8, 2.5, 4.35, ["한 줄", "두 줄"])
    assert h == pytest.approx(0.30 * 2 + 0.10, abs=0.01)


def test_callout_and_stamp_and_teaser_build():
    prs, s = _slide()
    sk.CALLOUT_TAG(s, 1.0, 4.0, "그래픽 패브릭", tip_dx=0.6, tip_dy=-0.4)
    sk.STAMP_BADGE(s, "SPOT")
    y = sk.TEASER_BUILDUP(s, pre="전제문", parts=[
        [("키워드", RGBColor(255, 46, 158)), (" 일반", None)]])
    assert y > 0


def test_img_dark_placeholder():
    prs, s = _slide()
    sh = sk.IMG(s, 0, 0, 13.333, 7.5, desc="[IMG] 풀블리드", dark=True)
    assert sh.fill.fore_color.rgb == RGBColor(20, 24, 31)


def test_v43_demo_deck_validates(tmp_path):
    """데모 덱 전체가 품질 게이트를 통과하는지 (경계/겹침/대비/폰트)."""
    import importlib.util
    spec = importlib.util.spec_from_file_location(
        "v43demo", ROOT / "output" / "_v43_demo" / "generate_v43_demo.py")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    path = mod.build()
    assert Path(path).exists()
