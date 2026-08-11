# -*- coding: utf-8 -*-
"""품질 게이트 v2 테스트 — 저대비/최소폰트 검사 (v4.2)."""
import sys
from pathlib import Path

import pytest
from pptx.util import Inches

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import src.generators.slide_kit as sk  # noqa: E402
from pptx.dml.color import RGBColor  # noqa: E402


@pytest.fixture(autouse=True)
def _reset_state():
    sk.set_slide_size(10.0, 5.625, margin_in=0.4)
    sk.reset_theme()
    yield
    sk.reset_theme()
    sk.set_slide_size(13.333, 7.5, margin_in=0.8)


def _deck():
    prs = sk.new_presentation()
    s = sk.new_slide(prs)
    return prs, s


def test_low_contrast_dark_text_on_dark_bg():
    prs, s = _deck()
    sk.bg(s, sk.C["dark"])
    sk.T(s, 0.5, 1.0, 4.0, 0.5, "다크 배경 위 회색", c=RGBColor(60, 60, 60))
    issues = sk.validate_deck(prs, verbose=False, check_overlaps=False)
    assert any(i["type"] == "low_contrast" for i in issues)


def test_high_contrast_passes():
    prs, s = _deck()
    sk.bg(s, sk.C["dark"])
    sk.T(s, 0.5, 1.0, 4.0, 0.5, "다크 배경 위 흰색", c=sk.C["white"])
    issues = sk.validate_deck(prs, verbose=False, check_overlaps=False)
    assert not any(i["type"] == "low_contrast" for i in issues)


def test_panel_overlay_no_false_positive():
    """흰 슬라이드 + 다크 패널 + 흰 텍스트 → 오탐하면 안 됨."""
    prs, s = _deck()
    sk.bg(s, sk.C["white"])
    sk.R(s, 1.0, 1.0, 4.0, 2.0, f=sk.C["dark"])          # 다크 패널
    sk.T(s, 1.2, 1.5, 3.0, 0.5, "패널 위 흰 텍스트", c=sk.C["white"])
    issues = sk.validate_deck(prs, verbose=False, check_overlaps=False)
    assert not any(i["type"] == "low_contrast" for i in issues)


def test_tiny_font_flagged():
    prs, s = _deck()
    sk.bg(s, sk.C["white"])
    sk.T(s, 0.5, 1.0, 4.0, 0.3, "너무 작은 글씨", sz=6, raw_sz=True)
    issues = sk.validate_deck(prs, verbose=False, check_overlaps=False)
    assert any(i["type"] == "tiny_font" for i in issues)


def test_source_8pt_not_flagged():
    prs, s = _deck()
    sk.bg(s, sk.C["white"])
    sk.SRC(s, "실제 출처 표기")   # 8pt
    issues = sk.validate_deck(prs, verbose=False, check_overlaps=False)
    assert not any(i["type"] == "tiny_font" for i in issues)


def test_checks_can_be_disabled():
    prs, s = _deck()
    sk.bg(s, sk.C["dark"])
    sk.T(s, 0.5, 1.0, 4.0, 0.5, "회색", c=RGBColor(60, 60, 60), sz=6, raw_sz=True)
    issues = sk.validate_deck(prs, verbose=False, check_overlaps=False,
                              check_contrast=False, min_font_pt=0)
    assert not any(i["type"] in ("low_contrast", "tiny_font") for i in issues)
