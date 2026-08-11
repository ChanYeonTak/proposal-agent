# -*- coding: utf-8 -*-
"""
[프로젝트명] 제안서 생성 스크립트 — slide_kit v4.2 표준 템플릿

사용법:
    1. 이 파일을 output/<프로젝트>/generate_<프로젝트>.py 로 복사
    2. [대괄호] 항목을 RFP 분석 결과로 채움
    3. python output/<프로젝트>/generate_<프로젝트>.py 실행

v4.2 규칙 요약:
    - 모든 좌표/크기는 raw float 인치로 직접 전달 가능 (Inches() 래핑 불필요)
    - 컴포넌트(COLS/FLOW/KPIS/GRID 등)는 실제 높이를 반환 → VStack과 연동
    - start_deck() / finish_deck() 으로 셋업·검증 보일러플레이트 제거
    - KPI 수치는 실제 출처 검색 후 인용, 미확인 수치는 [데이터 확인 필요]
"""
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]   # proposal-agent 루트
sys.path.insert(0, str(ROOT))

from pptx.util import Inches, Pt                     # noqa: E402
from pptx.enum.text import PP_ALIGN                  # noqa: E402
from src.generators.slide_kit import *               # noqa: E402,F403
import src.generators.slide_kit as sk                # noqa: E402

# ── 프로젝트 상수 ─────────────────────────────────────────────
PROJECT = "[프로젝트명]"
CLIENT = "[발주처명]"
OUT = str(Path(__file__).parent / f"{Path(__file__).parent.name}.pptx")

# Win Theme 3개 (섹션 디바이더에서 win_theme_key로 참조)
WIN = {
    "theme1": "[Win Theme 1 — 핵심 수주 전략 메시지]",
    "theme2": "[Win Theme 2]",
    "theme3": "[Win Theme 3]",
}


def build():
    # 1) 셋업 원스텝: 캔버스 + 팔레트 + 마스터 배경
    prs = start_deck(
        canvas=(10.0, 5.625), margin_in=0.4,
        # 팔레트 선택 — 셋 중 하나:
        # palette="kakao_dev",                                   # 직접 지정
        palette_query={"project_type": "[event]",               # 자동 추천
                       "industry": "[game]",
                       "keywords": ["[키워드1]", "[키워드2]"]},
        # custom_colors={"primary": (16,22,32), ...},            # 브리프 오버라이드
    )

    # 2) 표지 + 목차
    slide_cover(prs, PROJECT, CLIENT)
    slide_toc(prs, "목차", [
        ("01", "[섹션명]", "[설명]"),
        ("02", "[섹션명]", "[설명]"),
    ], pg=2)

    # 3) 섹션 디바이더 (Win Theme 뱃지는 여기에만)
    slide_section_divider(prs, "01", "[섹션 대제목]", "[부제]",
                          "[스토리 한 줄]", "theme1", WIN)

    # 4) 콘텐츠 슬라이드 — VStack + 컴포넌트 반환 높이 연동 패턴
    s = new_slide(prs)
    bg(s, C["white"])
    TB(s, "[Action Title — 인사이트 기반 문장형 제목]", pg=4,
       src="[출처 표기]")
    v = VStack(y_start=Z["ct_y"])
    h = HIGHLIGHT(s, "[핵심 메시지]", sub="[서브 텍스트]", y=v.peek_raw())
    v.skip(h + v.gap)
    h = COLS(s, [
        {"title": "[컬럼 A]", "body": ["[내용]", "[내용]"]},
        {"title": "[컬럼 B]", "body": ["[내용]"]},
        {"title": "[컬럼 C]", "body": ["[내용]"]},
    ], y=v.peek_raw(), h=Inches(min(2.4, v.remaining - 0.2)))
    v.skip(h + v.gap)

    # 5) KPI 슬라이드 예시 — 산출근거 필수
    s = new_slide(prs)
    bg(s, C["white"])
    TB(s, "[KPI Action Title]", pg=5)
    KPIS(s, [
        {"value": "[N%]", "label": "[지표명]", "basis": "[산출근거/출처]"},
        {"value": "[N배]", "label": "[지표명]", "basis": "[데이터 확인 필요]"},
    ], y=1.3)

    # 6) 클로징
    slide_closing(prs, "[클로징 메시지]", CLIENT)

    # 7) 저장 + 검증 + 자동수정 원스텝
    path, issues = finish_deck(prs, OUT)
    if issues:
        print(f"잔여 이슈 {len(issues)}건 — 수동 확인 필요")
    return path


if __name__ == "__main__":
    build()
