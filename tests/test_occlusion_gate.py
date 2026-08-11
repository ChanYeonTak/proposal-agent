# -*- coding: utf-8 -*-
"""validate_deck z-순서 가림 검사 — "글자가 화면에서 사라지는" 결함 차단.

배경 (2026-08-11 J2B AGF 2026 p17/p26/p49에서 실제 발생):
    FLOW()는 desc가 있으면 실제 높이가 h + 0.9"인데 스크립트가 h만 예약하고
    다음 요소를 `y + 1.72`로 하드코딩했다. 그 결과 뒤에 그린 카드 패널과 표가
    FLOW의 설명문을 통째로 덮어 화면에서 글자가 사라졌다.

    기존 겹침 검사는 **텍스트박스끼리만** 비교하므로 이 유형을 전혀 못 잡았고,
    validate_deck은 "이슈 없음"을 반환했다. PNG 눈 검증에서만 발견됐다.

    표(GraphicFrame)는 fill이 프레임이 아니라 셀에 있어 _shape_fill_rgb가
    None을 반환한다 → 표를 가림 후보에서 빼면 p26/p49를 놓친다.
"""
import sys
from pathlib import Path

import pytest
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from src.generators.slide_kit import (  # noqa: E402
    C, R, T, new_presentation, new_slide, set_slide_size, validate_deck,
)


@pytest.fixture(autouse=True)
def _canvas():
    set_slide_size(13.333, 7.5, margin_in=0.5)


def _deck():
    prs = new_presentation()
    return prs, new_slide(prs)


def _types(prs):
    return {i["type"] for i in validate_deck(prs, verbose=False)}


def test_opaque_shape_over_earlier_text_is_flagged():
    prs, s = _deck()
    T(s, 1.0, 2.0, 4.0, 0.5, "가려질 설명문", sz=12, c=C["white"])
    R(s, 1.0, 2.0, 4.0, 0.5, C["primary"])          # 나중에 그림 → 덮음
    assert "occluded_text" in _types(prs)


def test_table_over_earlier_text_is_flagged():
    """표는 solid fill이 없어 특별 처리 필요 (p26/p49 회귀)."""
    prs, s = _deck()
    T(s, 1.0, 2.0, 4.0, 0.5, "표가 덮을 설명문", sz=12, c=C["white"])
    s.shapes.add_table(2, 2, Inches(1.0), Inches(2.0), Inches(4.0), Inches(0.8))
    assert "occluded_text" in _types(prs)


def test_text_drawn_after_shape_is_not_flagged():
    """정상 패턴 — 패널 먼저, 텍스트 나중."""
    prs, s = _deck()
    R(s, 1.0, 2.0, 4.0, 0.5, C["primary"])
    T(s, 1.1, 2.05, 3.8, 0.4, "패널 위 정상 텍스트", sz=12, c=C["white"])
    assert "occluded_text" not in _types(prs)


def test_non_overlapping_shape_is_not_flagged():
    prs, s = _deck()
    T(s, 1.0, 2.0, 4.0, 0.5, "안 가려지는 텍스트", sz=12, c=C["white"])
    R(s, 1.0, 3.0, 4.0, 0.5, C["primary"])
    assert "occluded_text" not in _types(prs)


def test_fullbleed_background_is_not_treated_as_occluder():
    """풀블리드 배경은 캔버스 전체라 가림 후보에서 제외되어야 한다."""
    prs, s = _deck()
    T(s, 1.0, 2.0, 4.0, 0.5, "먼저 그린 텍스트", sz=12, c=C["white"])
    R(s, 0, 0, 13.333, 7.5, C["dark"])   # 전면 배경
    assert "occluded_text" not in _types(prs)


def test_check_occlusion_can_be_disabled():
    prs, s = _deck()
    T(s, 1.0, 2.0, 4.0, 0.5, "가려질 텍스트", sz=12, c=C["white"])
    R(s, 1.0, 2.0, 4.0, 0.5, C["primary"])
    types = {i["type"] for i in validate_deck(prs, verbose=False,
                                              check_occlusion=False)}
    assert "occluded_text" not in types
