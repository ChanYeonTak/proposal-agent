# -*- coding: utf-8 -*-
"""slide_kit 베이스라인 특성화(characterization) 테스트.

리팩토링 전/후 동작 동일성을 보장하는 안전망.
실제 output/ 스크립트들이 쓰는 두 가지 임포트 패턴 모두 검증한다.
"""
import importlib.util
import sys
from pathlib import Path

import pytest
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import src.generators.slide_kit as sk  # noqa: E402


@pytest.fixture(autouse=True)
def _reset_state():
    """전역 상태(테마/캔버스)를 테스트마다 초기화."""
    sk.set_slide_size(13.333, 7.5, margin_in=0.8)
    sk.reset_theme()
    yield
    sk.reset_theme()
    sk.set_slide_size(13.333, 7.5, margin_in=0.8)


# ── 임포트 패턴 ───────────────────────────────────────────────

def test_importlib_file_pattern_works():
    """NIKKE 스크립트 방식: spec_from_file_location으로 단일 파일 로드."""
    spec = importlib.util.spec_from_file_location(
        "sk_file", ROOT / "src" / "generators" / "slide_kit.py")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    assert callable(mod.new_presentation)
    assert callable(mod.T)


# ── 캔버스 / Zone ─────────────────────────────────────────────

def test_set_slide_size_standard_canvas():
    sk.set_slide_size(10.0, 5.625, margin_in=0.4)
    assert sk.SW == Inches(10.0)
    assert sk.SH == Inches(5.625)
    assert sk.ML == Inches(0.4)
    assert abs(sk.CW_IN - 9.2) < 0.01
    for key in ("tb_y", "tb_h", "ct_y", "ct_h", "ct_b", "ft_y", "ft_h"):
        assert key in sk.Z


# ── 단위 처리 ─────────────────────────────────────────────────

def test_ensure_emu_float_inches():
    assert sk._ensure_emu(0.5) == Inches(0.5)

def test_ensure_emu_large_float_is_emu():
    assert sk._ensure_emu(914400.0 * 2) == 914400 * 2

def test_ensure_emu_passthrough():
    assert sk._ensure_emu(Inches(1)) == Inches(1)
    assert sk._ensure_emu(None) is None


# ── 테마 시스템 ───────────────────────────────────────────────

def test_apply_theme_and_reset():
    original_primary = sk.C["primary"]
    sk.register_theme("_test_theme", {
        "primary": (10, 20, 30),
        "secondary": (40, 50, 60),
        "accent": (70, 80, 90),
    })
    sk.apply_theme("_test_theme")
    assert sk.C["primary"] != original_primary
    sk.reset_theme()
    assert sk.C["primary"] == original_primary

def test_apply_from_library():
    sk.apply_from_library("kakao_dev")
    assert "primary" in sk.C

def test_recommend_palettes():
    recs = sk.recommend_palettes(project_type="event", industry="game",
                                 keywords=["다크"], mood="bold")
    assert isinstance(recs, list)
    if recs:
        assert "key" in recs[0]


# ── 폰트 스냅 ─────────────────────────────────────────────────

def test_snap_to_scale():
    assert sk.snap_to_scale(59) == 54
    assert sk.snap_to_scale(59, direction="nearest") == 60
    assert sk.snap_to_scale(23) == 22

def test_snap_pt_in_scale_passthrough():
    assert sk._snap_pt(14) == 14


# ── 덱 빌드 스모크 (주요 컴포넌트) ────────────────────────────

def _build_smoke_deck(tmp_path):
    sk.set_slide_size(10.0, 5.625, margin_in=0.4)
    sk.apply_from_library("kakao_dev")
    prs = sk.new_presentation()
    sk.setup_editorial_deck(prs)

    s = sk.new_slide(prs)
    sk.bg(s, sk.C["white"])
    sk.TB(s, "스모크 테스트 — Action Title", pg=1)
    sk.T(s, sk.ML, Inches(1.2), sk.CW, Inches(0.4), "본문 텍스트", sz=14)
    sk.MT(s, sk.ML, Inches(1.7), sk.CW, Inches(1.1),
          ["항목 하나", "항목 둘", "항목 셋"], bul=True)

    s2 = sk.new_slide(prs)
    sk.bg(s2, sk.C["white"])
    v = sk.VStack(y_start=1.1)
    h = sk.HIGHLIGHT(s2, "핵심 메시지", sub="서브 텍스트", y=v.next_raw(1.2))
    assert h is None or isinstance(h, (int, float))
    sk.COLS(s2, [
        {"title": "컬럼 A", "body": ["내용 1", "내용 2"]},
        {"title": "컬럼 B", "body": ["내용 3"]},
        {"title": "컬럼 C", "body": ["내용 4"]},
    ], y=v.next_raw(2.4), h=Inches(2.2))

    s3 = sk.new_slide(prs)
    sk.bg(s3, sk.C["white"])
    sk.FLOW(s3, [("1단계", "설명"), ("2단계", "설명"), ("3단계", "설명")],
            y=1.2, h=1.0)
    sk.KPIS(s3, [{"value": "150%", "label": "목표", "basis": "자체 추정"}],
            y=3.0)

    s4 = sk.new_slide(prs)
    sk.bg(s4, sk.C["white"])
    sk.TABLE(s4, ["구분", "내용"], [["A", "a"], ["B", "b"]], y=1.2)

    out = tmp_path / "smoke.pptx"
    sk.save_pptx(prs, str(out))
    return prs, out


def test_smoke_deck_builds_and_saves(tmp_path):
    prs, out = _build_smoke_deck(tmp_path)
    assert out.exists() and out.stat().st_size > 10000
    assert len(prs.slides.__iter__.__self__._sldIdLst) >= 4 or len(list(prs.slides)) >= 4


def test_validate_deck_returns_list(tmp_path):
    prs, _ = _build_smoke_deck(tmp_path)
    issues = sk.validate_deck(prs, verbose=False)
    assert isinstance(issues, list)


def test_auto_fix_overflow_runs(tmp_path):
    prs, _ = _build_smoke_deck(tmp_path)
    fixed, remaining = sk.auto_fix_overflow(prs)
    assert isinstance(fixed, int)
    assert isinstance(remaining, list)


# ── v4.1 컴포넌트 스모크 ──────────────────────────────────────

def test_v41_components_exist():
    for name in ("HEADLINE_STACK", "PHOTO_CARD_TRIO", "STAT_ROW_HERO",
                 "DATA_TABLE_DARK", "slide_divider_hero"):
        assert callable(getattr(sk, name, None)), f"{name} missing"


def test_slide_templates(tmp_path):
    sk.set_slide_size(10.0, 5.625, margin_in=0.4)
    prs = sk.new_presentation()
    sk.slide_cover(prs, "프로젝트명", "발주처명")
    WIN = {"data": "데이터 기반"}
    sk.slide_section_divider(prs, "01", "사업이해", "부제", "스토리", "data", WIN)
    out = tmp_path / "templates.pptx"
    sk.save_pptx(prs, str(out))
    assert out.exists()
