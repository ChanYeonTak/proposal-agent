# -*- coding: utf-8 -*-
"""[프로젝트명] 제안서 — slide_kit v4.3 네온 표준 템플릿 (다크 IP·게임·이벤트 기본값)

★ AGF·게임 IP·서브컬처 계열 제안서는 예외 없이 이 템플릿으로 시작한다.
  라이트 에디토리얼(커머스·공공·컨설팅)만 generate_template.py 사용.

사용법:
    1. output/<프로젝트>/generate_<프로젝트>.py 로 복사
    2. 착수 전 SKILL.md "착수 전 필수 3단계" 수행
       — worktree 스트랜드 확인 / 덱 유형 확정 / 레퍼런스 PNG 열람
    3. [대괄호] 항목을 RFP 분석 결과로 채움

★ 절대 하지 말 것 (구버전 디자인 재발 원인)
    - 스크립트 안에서 헤더/패널/카드를 자체 정의하지 말 것 → 아래 얇은 래퍼만 허용
    - 계산식 높이는 반드시 max()로 클램프 — 음수면 PowerPoint가 파일을 못 연다
    - finish_deck 통과 = 손상 없음일 뿐, "구버전 룩"은 PNG 눈 검증으로만 잡힌다

레퍼런스 실물: output/miraesi_agf_2026/png/ , 데모: output/_v43_demo/
"""
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))

from pptx.dml.color import RGBColor                   # noqa: E402
from pptx.enum.text import PP_ALIGN                   # noqa: E402
from src.generators.slide_kit import *                # noqa: E402,F403

# ── 캔버스 (AGF 계열 표준) ───────────────────────────────────
SWL, SHL = 13.333, 7.5
MLL = 0.5
CWL = SWL - MLL * 2
CT_BOT = 6.55            # 콘텐츠 하단 정렬 기준선 (하단 여백 방지)

# ── 컬러 (다크 + 네온 단일 악센트) ────────────────────────────
BGD = RGBColor(0x0A, 0x0D, 0x14)
PNL = RGBColor(0x26, 0x26, 0x26)      # 레퍼런스 실측 패널색
CYAN = RGBColor(0x00, 0xF0, 0xFF)     # 키 네온
MAGENTA = RGBColor(0xFF, 0x2E, 0x9E)  # 서브 악센트
TXT = RGBColor(0xE8, 0xEC, 0xF2)
DIM = RGBColor(0x98, 0xA2, 0xB3)

PROJECT = "[프로젝트명]"
CLIENT = "[발주처명]"
OUT = str(Path(__file__).parent / f"{Path(__file__).parent.name}.pptx")

WIN = {"theme1": "[Win Theme 1]", "theme2": "[Win Theme 2]", "theme3": "[Win Theme 3]"}


# ── 허용되는 얇은 래퍼 (표준 컴포넌트 호출만) ──────────────────
def dk(prs):
    s = new_slide(prs)
    bg(s, BGD)
    return s


def hdr(s, section, sub="", headline="", color=CYAN):
    """v4.3 표준 헤더 — 자체 구현 금지, PAGE_HEADER_NEON 위임."""
    return PAGE_HEADER_NEON(s, section=section, sub=sub, headline=headline,
                            color=color, x_in=MLL, y_in=0.5,
                            w_in=CWL, text_color=TXT) + 0.28


def build():
    prs = start_deck(canvas=(SWL, SHL), margin_in=MLL, editorial=False)
    use_font_preset("paperlogy")          # ★ v4.3 레퍼런스 폰트 — 생략 시 구버전 룩

    # 1) 표지 — 풀블리드는 반드시 FULLBLEED() (IMG 중앙 라벨이 헤드라인 관통함)
    s = dk(prs)
    FULLBLEED(s, "[키비주얼 설명]", on_dark=True, fill=BGD)
    T(s, MLL, 2.55, CWL, 1.05, PROJECT, sz=48, c=TXT, b=True,
      al=PP_ALIGN.CENTER, fn=FONT_W["black"])
    T(s, MLL, 3.80, CWL, 0.44, "[서브 타이틀]", sz=22, c=CYAN, b=True,
      al=PP_ALIGN.CENTER)

    # 2) 콘텐츠 — 표준 컴포넌트만 사용
    s = dk(prs)
    y = hdr(s, "01 SECTION", "[소제목]", "[Action Title — 인사이트 기반 문장형]")
    SLASH_EMPHASIS(s, MLL, y, CWL, ["[리드 강조문]"])
    INFO_PANEL(s, MLL, y + 0.70, CWL * 0.46, [
        ("Program", ["[줄1]", "[줄2]"]),
        ("Benefits", ["[줄1]", "[줄2]"]),
    ], color=CYAN)
    POINT_STRIP(s, ["[핵심 메시지 한 줄]"], color=CYAN)

    # 3) 표 — DATA_TABLE_DARK (10×5.625 캔버스는 헤더 포함 10행이 상한)
    s = dk(prs)
    y = hdr(s, "02 DATA", "[소제목]", "[Action Title]")
    DATA_TABLE_DARK(s, ["구분", "내용", "비고"],
                    [["[항목]", "[내용]", "[비고]"]],
                    x_in=MLL, y_in=y, w_in=CWL, row_h_in=0.42)

    # 4) 저장 + 검증 (지오메트리·겹침·대비·폰트)
    path, issues = finish_deck(prs, OUT)
    if issues:
        print(f"잔여 이슈 {len(issues)}건 — 수동 확인 필요")
    # ★ 이후 PNG 눈 검증 필수 (SKILL.md 체크리스트 7번)
    return path


if __name__ == "__main__":
    build()
