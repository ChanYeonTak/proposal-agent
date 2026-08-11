# -*- coding: utf-8 -*-
"""FULLBLEED 풀블리드 이미지 플레이스홀더 테스트.

배경: IMG()를 (0, 0, SW, SH)로 깔면 라벨이 도형 중앙에 렌더되어
커버/컨셉 슬라이드의 중앙 헤드라인과 충돌한다. FULLBLEED는
커버 도형 자체 text_frame에 좌하단 9pt 미니 라벨을 넣어 이를 방지한다.
"""
import importlib.util
from pathlib import Path

import pytest
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN

_KIT_PATH = Path(__file__).resolve().parents[1] / "src" / "generators" / "slide_kit.py"
_spec = importlib.util.spec_from_file_location("slide_kit_under_test", str(_KIT_PATH))
sk = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(sk)

EMU_PER_IN = 914400


@pytest.fixture(autouse=True)
def reset_canvas():
    """set_slide_size가 모듈 전역을 바꾸므로 테스트마다 16:9 기본으로 복원."""
    yield
    sk.set_slide_size(13.333, 7.5, margin_in=0.8)


def _new_slide():
    prs = sk.new_presentation()
    s = sk.new_slide(prs)
    return prs, s


def test_fullbleed_covers_entire_canvas():
    prs, s = _new_slide()
    sh = sk.FULLBLEED(s, "메인 키비주얼")
    assert sh.left == 0 and sh.top == 0
    assert abs(sh.width - prs.slide_width) <= 1    # 1 EMU 반올림 허용
    assert abs(sh.height - prs.slide_height) <= 1


def test_fullbleed_tracks_dynamic_canvas():
    """set_slide_size(10, 5.625) 후에도 하드코딩 없이 새 캔버스를 덮는다."""
    sk.set_slide_size(10.0, 5.625, margin_in=0.4)
    prs, s = _new_slide()
    sh = sk.FULLBLEED(s, "다이내믹 캔버스")
    assert abs(sh.width - prs.slide_width) <= 1
    assert abs(sh.height - prs.slide_height) <= 1
    assert abs(sh.height / EMU_PER_IN - 5.625) < 0.01


def test_fullbleed_label_bottom_left_9pt():
    """라벨은 중앙이 아닌 좌하단 앵커 + 9pt — 중앙 헤드라인과 충돌 방지."""
    _, s = _new_slide()
    sh = sk.FULLBLEED(s, "커버 배경")
    tf = sh.text_frame
    assert tf.vertical_anchor == MSO_ANCHOR.BOTTOM
    p = tf.paragraphs[0]
    assert p.alignment == PP_ALIGN.LEFT
    run = p.runs[0]
    assert run.font.size.pt == 9
    assert "커버 배경" in tf.text


def test_fullbleed_on_dark_and_light_fills():
    _, s = _new_slide()
    dark = sk.FULLBLEED(s, "다크")
    assert dark.fill.fore_color.rgb == sk.C["dark"]
    light = sk.FULLBLEED(s, "라이트", on_dark=False)
    assert light.fill.fore_color.rgb == sk.C["light"]
    custom = sk.FULLBLEED(s, "커스텀", fill=sk.C["primary"])
    assert custom.fill.fore_color.rgb == sk.C["primary"]


def test_fullbleed_passes_validate_deck_with_center_headline():
    """풀블리드 + 중앙 헤드라인 조합이 검증 이슈를 만들지 않는다."""
    prs, s = _new_slide()
    sk.FULLBLEED(s, "컨셉 리빌 배경")
    sk.T(s, sk.Inches(1.0), sk.Inches(3.0), sk.Inches(11.3), sk.Inches(1.2),
         "BIG CONCEPT HEADLINE", sz=60, c=sk.C["white"], al=PP_ALIGN.CENTER)
    issues = sk.validate_deck(prs, verbose=False)
    assert issues == []


def test_fullbleed_matches_image_inserter_contract():
    """ImageInserter는 shape.text_frame.text에 desc 포함 여부로 매칭한다."""
    _, s = _new_slide()
    desc = "NIKKE 3.5주년 키아트"
    sh = sk.FULLBLEED(s, desc)
    assert sh.has_text_frame
    assert desc in sh.text_frame.text.strip()
