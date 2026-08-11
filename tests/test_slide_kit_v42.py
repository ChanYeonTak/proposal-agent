# -*- coding: utf-8 -*-
"""v4.2 구조 경화 신규 동작 테스트 — 단위 통일 + 캔버스 독립성."""
import sys
from pathlib import Path

import pytest
from pptx.util import Inches, Pt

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


# ── to_emu 단위 통일 ─────────────────────────────────────────

def test_to_emu_float_inches():
    assert sk.to_emu(0.5) == Inches(0.5)

def test_to_emu_small_plain_int_is_inches():
    assert sk.to_emu(2) == Inches(2)

def test_to_emu_zero():
    assert sk.to_emu(0) == 0

def test_to_emu_length_passthrough():
    assert sk.to_emu(Inches(1.5)) == Inches(1.5)
    assert sk.to_emu(Pt(4)) == Pt(4)   # Pt는 Length → 그대로

def test_to_emu_emu_scale_float():
    assert sk.to_emu(914400.0 * 3) == 914400 * 3

def test_to_emu_emu_scale_int():
    assert sk.to_emu(914400 * 3) == 914400 * 3


# ── 프리미티브가 raw float 인치를 수용 ────────────────────────

def test_T_accepts_raw_float_inches():
    prs = sk.new_presentation()
    s = sk.new_slide(prs)
    tb = sk.T(s, 0.5, 1.2, 4.0, 0.5, "raw float 좌표")
    assert tb.left == Inches(0.5)
    assert tb.top == Inches(1.2)
    assert tb.width == Inches(4.0)

def test_R_accepts_raw_float_inches():
    prs = sk.new_presentation()
    s = sk.new_slide(prs)
    sh = sk.R(s, 1.0, 2.0, 3.0, 0.5, f=sk.C["primary"])
    assert sh.left == Inches(1.0)
    assert sh.height == Inches(0.5)

def test_RBOX_accepts_raw_float_inches():
    prs = sk.new_presentation()
    s = sk.new_slide(prs)
    sh = sk.RBOX(s, 1.0, 1.0, 2.0, 1.0, sk.C["primary"], "텍스트")
    assert sh.left == Inches(1.0)

def test_T_still_accepts_inches_objects():
    prs = sk.new_presentation()
    s = sk.new_slide(prs)
    tb = sk.T(s, Inches(0.5), Inches(1.2), Inches(4.0), Inches(0.5), "기존 방식")
    assert tb.left == Inches(0.5)


# ── 컴포넌트 높이 반환 ────────────────────────────────────────

def test_COLS_returns_height():
    prs = sk.new_presentation()
    s = sk.new_slide(prs)
    h = sk.COLS(s, [{"title": "A", "body": ["x"]}, {"title": "B", "body": ["y"]}],
                y=1.2, h=Inches(2.0))
    assert h == pytest.approx(2.0, abs=0.01)

def test_KPIS_returns_height():
    prs = sk.new_presentation()
    s = sk.new_slide(prs)
    h = sk.KPIS(s, [{"value": "1", "label": "L"}], y=1.2, h=Inches(1.5))
    assert h == pytest.approx(1.5, abs=0.01)

def test_GRID_returns_total_height():
    prs = sk.new_presentation()
    s = sk.new_slide(prs)
    h = sk.GRID(s, [{"title": str(i), "body": "b"} for i in range(4)],
                cols=2, y=1.2, h=Inches(1.5))
    # 2행 → 1.5*2 + gap*1
    assert h == pytest.approx(3.0 + sk.CGAP, abs=0.01)

def test_STAT_ROW_returns_height():
    prs = sk.new_presentation()
    s = sk.new_slide(prs)
    h = sk.STAT_ROW(s, [{"value": "9", "label": "L"}], y=1.2, h=Inches(1.1))
    assert h == pytest.approx(1.1, abs=0.01)


# ── 캔버스 독립성 ─────────────────────────────────────────────

def test_cols_clamp_uses_canvas_height():
    """10×5.625 캔버스에서 과대 h가 하단 0.5" 마진으로 클램프."""
    sk.set_slide_size(10.0, 5.625, margin_in=0.4)
    prs = sk.new_presentation()
    s = sk.new_slide(prs)
    returned_h = sk.COLS(s, [{"title": "A", "body": ["x"]}],
                         y=1.5, h=Inches(9.0))  # 과대 높이
    assert returned_h <= 5.625 - 0.5 - 1.5 + 0.01

def test_vstack_gap_follows_canvas():
    sk.set_slide_size(10.0, 5.625, margin_in=0.4)
    v = sk.VStack()
    assert v.gap == sk.GAP
    assert v.wb_safe_y == pytest.approx(5.625 - 1.0)

def test_validate_slide_shapes_canvas_relative():
    sk.set_slide_size(10.0, 5.625, margin_in=0.4)
    prs = sk.new_presentation()
    s = sk.new_slide(prs)
    # 5.625" 캔버스에서 하단을 확실히 넘는 도형 (bottom=7.5 > 5.125+0.5)
    sk.R(s, 1.0, 5.0, 2.0, 2.5, f=sk.C["primary"])
    issues = sk.validate_slide_shapes(prs, verbose=False)
    assert any("bottom overflow" in i["msg"] for i in issues)


def test_version_marker():
    assert sk.__version__ == "4.3"
