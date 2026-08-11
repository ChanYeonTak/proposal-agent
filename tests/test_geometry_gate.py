# -*- coding: utf-8 -*-
"""validate_deck 지오메트리 게이트 — PowerPoint 파일 손상 차단.

배경 (2026-08-11 J2B AGF 2026 작업에서 실제 발생):
    커스텀 카드 헬퍼가 본문 높이를 `h - (ty - cy) - head_h - 0.24` 로 산출했는데
    작은 카드(h=0.76")에서 값이 음수가 되어 <a:ext cy="-18288"/>이 기록됐다.
    python-pptx는 그대로 저장하고 validate_deck도 통과시켰지만,
    PowerPoint는 "파일을 열 수 없음"으로 거부 → PNG 눈 검증 단계에서야 발각.

    → 음수/0 크기는 저장 전에 반드시 잡아야 한다.
"""
import sys
from pathlib import Path

import pytest
from pptx.util import Inches

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from src.generators.slide_kit import (  # noqa: E402
    new_presentation, new_slide, set_slide_size, validate_deck,
)


@pytest.fixture(autouse=True)
def _canvas():
    set_slide_size(13.333, 7.5, margin_in=0.5)


def _deck():
    prs = new_presentation()
    return prs, new_slide(prs)


def test_negative_height_is_flagged():
    prs, s = _deck()
    s.shapes.add_textbox(Inches(1), Inches(1), Inches(2), Inches(-0.3))
    types = {i["type"] for i in validate_deck(prs, verbose=False)}
    assert "invalid_height" in types


def test_negative_width_is_flagged():
    prs, s = _deck()
    s.shapes.add_textbox(Inches(1), Inches(1), Inches(-1.5), Inches(0.4))
    types = {i["type"] for i in validate_deck(prs, verbose=False)}
    assert "invalid_width" in types


def test_zero_size_is_flagged():
    prs, s = _deck()
    s.shapes.add_textbox(Inches(1), Inches(1), Inches(0), Inches(0))
    types = {i["type"] for i in validate_deck(prs, verbose=False)}
    assert {"invalid_width", "invalid_height"} <= types


def test_valid_shape_is_not_flagged():
    prs, s = _deck()
    s.shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(0.5))
    types = {i["type"] for i in validate_deck(prs, verbose=False)}
    assert "invalid_width" not in types and "invalid_height" not in types
