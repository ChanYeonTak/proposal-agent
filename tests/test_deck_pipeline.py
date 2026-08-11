# -*- coding: utf-8 -*-
"""start_deck / finish_deck / NOTE — v4.2 파이프라인 원스텝 테스트."""
import sys
from pathlib import Path

import pytest
from pptx.util import Inches

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import src.generators.slide_kit as sk  # noqa: E402


@pytest.fixture(autouse=True)
def _reset_state():
    sk.set_slide_size(13.333, 7.5, margin_in=0.8)
    sk.reset_theme()
    yield
    sk.reset_theme()
    sk.set_slide_size(13.333, 7.5, margin_in=0.8)


def test_start_deck_defaults():
    prs = sk.start_deck()
    assert prs.slide_width == Inches(10.0)
    assert prs.slide_height == Inches(5.625)
    assert sk.SW_IN == pytest.approx(10.0)
    assert sk.SH_IN == pytest.approx(5.625)


def test_start_deck_with_palette():
    prs = sk.start_deck(palette="kakao_dev")
    assert prs is not None


def test_start_deck_with_palette_query():
    prs = sk.start_deck(palette_query={
        "project_type": "event", "industry": "game",
        "keywords": ["다크"], "mood": "bold"})
    assert prs is not None


def test_start_deck_with_custom_colors():
    prs = sk.start_deck(theme_name="_t", custom_colors={
        "primary": (16, 22, 32),
        "secondary": (0, 42, 128),
        "accent": (98, 150, 255)})
    assert sk.C["primary"] == sk.RGBColor(16, 22, 32) if hasattr(sk, "RGBColor") \
        else sk.C["primary"] is not None
    assert prs is not None


def test_finish_deck_roundtrip(tmp_path):
    prs = sk.start_deck()
    s = sk.new_slide(prs)
    sk.bg(s, sk.C["white"])
    sk.TB(s, "테스트 제목", pg=1)
    sk.NOTE(s, "각주 텍스트")
    out = tmp_path / "d.pptx"
    path, issues = sk.finish_deck(prs, str(out), verbose=False)
    assert Path(path).exists()
    assert isinstance(issues, list)


def test_note_position_canvas_relative():
    prs = sk.start_deck()   # 5.625 캔버스
    s = sk.new_slide(prs)
    tb = sk.NOTE(s, "노트")
    top_in = tb.top / 914400
    assert top_in == pytest.approx(5.625 - 0.62, abs=0.02)
