---
name: slide-kit-design-standard
description: |
  slide_kit v4.1+ 제안서 생성 시 적용하는 **공식 디자인 표준**. 폰트 크기 체계,
  정렬 규칙, 색상 팔레트, 컴포넌트 기본값, 검증 파이프라인을 정의한다.
  모든 신규 제안서는 이 표준을 준수한다. 예외는 사용자 명시 요청 시에만.
---

# slide_kit 디자인 표준 (2026-04-17 확정)

**이 문서가 최종 표준**이다. 신규 제안서는 반드시 이 규칙으로 작성.
코드는 `src/generators/slide_kit.py`에 구현되어 있고 자동 강제됨.

## 🚨 착수 전 필수 3단계 (2026-08-11 추가 — 구버전 디자인 재발 방지)

과거 세션에서 **v4.2 레거시 문법으로 덱을 만들어 "구버전 디자인"이 반복 발생**했다.
원인은 (1) 덱 유형별 기본 문법이 명문화되지 않았고, (2) 표준 컴포넌트 대신
스크립트 안에서 헤더·패널을 자체 정의했으며, (3) 이전 세션의 수정분이
**미병합 worktree에 고립**되어 다음 세션이 구버전 코드를 봤기 때문이다.

**착수 시 반드시 이 순서로 확인한다.**

### 1️⃣ 스트랜드 작업 확인 (최우선)
```bash
git worktree list && git status --porcelain
for w in .claude/worktrees/*/; do echo "== $w"; git -C "$w" status --porcelain; done
```
- worktree에 `M src/generators/slide_kit.py`가 있으면 **먼저 메인으로 병합**한 뒤 시작.
- 메모리에 "구현 완료"로 적힌 헬퍼는 **반드시 `grep`으로 메인 코드에 실존하는지 확인**한다.
  (실제 사고: `FULLBLEED`가 메모리엔 "정식 헬퍼"였으나 메인엔 없고 worktree에만 있었음)

### 2️⃣ 덱 유형 → 기본 문법 선택 (임의 선택 금지)

| 덱 유형 | 기본 문법 | 헤더 | 카드/패널 | 폰트 |
|---------|----------|------|----------|------|
| **다크 IP·게임·이벤트 제안서** (기본값) | **v4.3 네온** | `PAGE_HEADER_NEON` | `INFO_PANEL` (코너컷 네온) | `use_font_preset("paperlogy")` |
| 라이트 에디토리얼 (커머스·공공·컨설팅) | v4.1 에디토리얼 | `PAGE_HEADER_LIGHT` | `PHOTO_CARD_TRIO` | Pretendard |
| 표/데이터 중심 리포트 | 위 둘 중 덱 톤에 맞춰 선택 | 동일 | `DATA_TABLE_DARK` | 동일 |

> AGF·게임 IP·서브컬처 계열은 **예외 없이 v4.3 네온**이다.
> 레퍼런스 실물: `output/miraesi_agf_2026/png/`, 데모: `output/_v43_demo/`.
> **작성 전 레퍼런스 PNG를 최소 2장 열어 보고 시작한다.**

### 3️⃣ 자체 헬퍼 재정의 금지
스크립트 안에서 `def hdr()` / `def panel()` / `def card()` 로 헤더·패널·카드를
**새로 정의하지 않는다.** 표준 컴포넌트를 호출하거나, 얇은 래퍼만 둔다.
자체 정의가 곧 구버전 디자인의 직접 원인이며, 동시에 아래 손상 버그도 유발한다.

```python
# ❌ 금지 — 구버전 룩 + 음수 높이 사고 유발
def hdr(s, section, sub, headline): T(...); R(...)   # 헤어라인 직접 그림

# ✅ 표준 — 얇은 래퍼만 허용
def hdr(s, section, sub="", headline=""):
    return PAGE_HEADER_NEON(s, section=section, sub=sub,
                            headline=headline, x_in=MLL, y_in=0.5) + 0.28
```

### ⚠️ 컴포넌트 반환 높이를 반드시 쓸 것 (실제 사고)
`FLOW()`는 desc가 있으면 실제 높이가 **h + 0.9"**다. `h`만 예약하고 다음 요소를
`y + 1.72` 처럼 하드코딩하면 뒤에 그린 카드·표가 설명문을 덮어 **글자가 사라진다**
(p17/p26/p49에서 실제 발생). 컴포넌트는 실제 높이를 반환하므로 그 값을 쓴다.

```python
# ❌ 금지
FLOW(s, items, y=Inches(y), h=Inches(1.35));  yy = y + 1.72
# ✅ 표준
fh = FLOW(s, items, y=Inches(y), h=Inches(1.35));  yy = y + fh + 0.22
```
COLS / GRID / STAT_ROW / KPIS / cards 계열도 동일하다.

### ⚠️ 차트 텍스트는 대비 검사 사각지대
축·범례·차트 제목은 도형 text_frame이 아니라 **차트 XML 안**에 있어
`validate_deck`의 저대비 검사가 절대 못 잡는다. 다크 덱에서 기본 검정 축 라벨은
화면에서 통째로 사라진다 → `BAR_CHART/LINE_CHART/PIE_CHART(dark=True)`를 반드시 지정.
척도가 100배 이상 차이나는 계열을 한 축에 얹지 말 것 (작은 계열이 0선에 붙어 안 보인다).

### ⚠️ 음수 크기 = PPTX 손상 (실제 사고)
계산식으로 높이를 산출하는 헬퍼는 작은 카드에서 값이 음수가 되고,
python-pptx는 `<a:ext cy="-18288"/>`를 그대로 저장한다.
**PowerPoint는 이 파일을 열지 못한다.** v4.2까지 validate_deck이 못 잡던 구멍이며,
2026-08-11자로 `invalid_width` / `invalid_height` 검사가 추가되어 이제 게이트에서 차단된다.
계산식 높이는 항상 `max(최소값, 계산값)`으로 클램프할 것.

## 🔤 폰트 크기 체계

### 허용 스케일 (FONT_SCALE) — 14종 고정
```
10 / 12 / 14 / 16 / 18 / 22 / 28 / 32 / 40 / 48 / 54 / 60 / 72 / 96
```

**자동 스냅**: `T()` / `Pt()` / `.font.size` 어디든 비표준 값 입력 시 가장 가까운 허용값으로 자동 변환. 개발 중 `sz=27` 작성해도 런타임에 28로 스냅됨.

### 시맨틱 키 → 크기 매핑

#### 헤더 3요소 (PAGE_HEADER_LIGHT 기본값)
| 역할 | SZ 키 | pt | 정렬 |
|------|------|----|------|
| 좌상단 페이지 제목 | `page_label` | **16** | Left, Bold |
| 중앙 상부 소제목 | `pre_title` | **14** | Center, Regular |
| 중앙 상부 대제목 | `main_title` | **22** | Center, Bold |

#### 본문 3요소 (콘텐츠 텍스트)
| 역할 | SZ 키 | pt |
|------|------|----|
| 한 줄 강조 본문 | `body_emphasis` | **14** |
| 중요 텍스트 | `body_bold` | **12** (Bold) |
| 일반 본문 | `body` | **10** |

#### 카드/섹션 레벨
| 역할 | SZ 키 | pt |
|------|------|----|
| 카드 내 타이틀 | `sub_headline` | 22 |
| 섹션 마커 (대문자) | `eyebrow` | 12 Bold |
| 섹션 디바이더 영문 | `section_hero` | **60** (이전 96 → 축소) |
| E.O.D 최종 | `eod` | **72** (이전 96 → 축소) |

#### 거대 수치
| 역할 | SZ 키 | pt |
|------|------|----|
| 3-열 stat row | `stat_big` | 72 |
| 단일 거대 수치 | `stat_hero_v41` | 96 |

#### Legacy 별칭 (자동 매핑)
```
body_sm = body_reading = caption = caption_sm = micro → 해당 tier로 자동
label = body_bold, fine = body_emphasis
pre_headline = pre_title, headline = main_title
```

## 🎨 정렬 규칙

### 3단 포토 카드 (`PHOTO_CARD_TRIO`)
- **모든 텍스트 중앙 정렬** (라벨/타이틀/본문)
- 하단 텍스트 블록은 각 이미지 컬럼의 center axis를 기준

### 표 (`DATA_TABLE_DARK`)
- **모든 셀 상하좌우 중앙 정렬**
- `vertical_anchor = MSO_ANCHOR.MIDDLE` 강제
- 마진: L/R 0.1", T/B 0.04" (타이트)

### 컬러 배경 위 텍스트 (`BADGE`)
- 도형 자체의 text_frame 사용
- `vertical_anchor = MIDDLE` + `alignment = CENTER`
- R() + T() 조합 금지 (중앙정렬 어긋남)

### PAGE_HEADER 계열
- page_title: **좌상단 좌정렬**
- pre + headline: **중앙 정렬**

## 🌈 팔레트 체계

### 5요소 시맨틱
모든 팔레트는 5개 슬롯으로 구성:
```python
{
    "bg":   "#XXX",   # 배경
    "text": "#XXX",   # 글자
    "key":  "#XXX",   # 키컬러 (악센트, 뱃지)
    "sub1": "#XXX",   # 서브1 (라벨 두번째)
    "sub2": "#XXX",   # 서브2 (eyebrow/태그)
}
```

### 라이브러리 (21종)
- **Dark**: `editorial_dark`, `cyberpunk_neon`, `midnight_forest`, `deep_luxury`, `finance_navy`, `fantasy_mystic`
- **Light**: `minimal_light`, `paper_warm`, `nordic_cool`, `healthcare_mint`, `corporate_blue`, `vaetki_pastel` (수주작)
- **Vibrant**: `tech_gradient`, `sunset_coral`, `youth_pop`, `food_warm`
- **전문**: `heritage_gold`, `industrial_steel`, `mono_elegant`, `fintech_purple`, `event_gala`, `eco_fresh`

### 프로젝트 → 팔레트 추천
```python
recs = recommend_palettes(
    project_type="event" | "marketing_pr" | "it_system" | "public" | "consulting",
    industry="...",
    keywords=[...],
    mood="...",
)
apply_from_library(recs[0]["key"])
```

## 📐 캔버스 표준

**기본 캔버스**: 10" × 5.625" (25.4cm × 14.288cm, Google Slides 기본)
```python
set_slide_size(10.0, 5.625, margin_in=0.4)
# scale_fonts=False (기본) — pt는 캔버스 무관 일관성 유지
```

- 좌우 마진: 0.4" (ML_IN = 0.4, CW_IN = 9.2)
- 세이프 존 상하단 0.25" 여유

## 🏗️ 마스터 배경 & 레이아웃

```python
prs = new_presentation()
setup_editorial_deck(prs, bg_color=tok("surface/darker"), prune=True)
# → 마스터 배경 설정 + Blank 외 레이아웃 모두 삭제
```
- 모든 슬라이드 `new_slide(prs)` 호출 시 마스터 배경 자동 상속
- 개별 슬라이드는 `bg()` / `bg_pastel_gradient()`로 덮어쓰기 가능

## 🧩 핵심 컴포넌트 요약

| 컴포넌트 | 용도 |
|---------|------|
| `PAGE_HEADER_LIGHT(s, page_title=, pre=, headline=, gradient_headline_text=)` | 표준 헤더 (좌상단 제목 + 중앙 소제목/대제목) |
| `PHOTO_CARD_TRIO(s, y_in, h_in, items)` | 3단 이미지+텍스트 카드 (메인 워크호스) |
| `STAT_ROW_HERO(s, y_in, h_in, items)` | 3-4열 거대 수치 (160명/48H 등) |
| `DATA_TABLE_DARK(s, headers, rows)` | 다크 배경 표 (모든 셀 상하좌우 중앙) |
| `BADGE(s, l, t, w, h, text)` | 컬러 배경 텍스트 뱃지 (중앙정렬 보장) |
| `gradient_headline(s, ..., c1, c2)` | 브랜드 그라디언트 텍스트 |
| `bg_pastel_gradient(s, c1, c2, c3)` | 3-stop 파스텔 배경 (VAETKI 스타일) |
| `PARALLELOGRAM_ZONE(s, ..., text)` | 기울어진 공간 구분 라벨 |
| `CIRCULAR_PHOTO_FLOW(s, items)` | 원형 사진 타임라인 |
| `CREDENTIAL_STAGE(s, items)` | STAGE 뱃지 + 실적 카드 |
| `slide_divider_hero(prs, eng_title=, ...)` | 섹션 디바이더 (여백 80%+60pt 영문) |
| `slide_divider_light(prs, eng_title=)` | 라이트 섹션 디바이더 |
| `slide_hook_question(prs, question, stats=)` | HOOK 슬라이드 |
| `slide_cover_editorial(prs, title=, subtitle=)` | 표지 |

## 🔍 자동 검증 파이프라인 (v4.2 — finish_deck 원스텝)

모든 제안서 생성 스크립트 마지막에 필수 포함:
```python
path, issues = finish_deck(prs, out)   # 저장→검증→자동수정→재저장 원스텝
if issues:
    print(f"잔여 이슈 {len(issues)}건 — 수동 확인")
```
(구버전 패턴 `save_pptx → validate_deck → auto_fix_overflow`도 계속 동작)

검증 항목 (v4.2 확장 + v4.4 지오메트리/가림):
- **★ 지오메트리 유효성 (`invalid_width` / `invalid_height`)** — 음수·0 크기 도형.
  PowerPoint가 파일 자체를 열지 못하는 손상 원인이라 최우선 차단 (2026-08-11 추가)
- **★ z-순서 가림 (`occluded_text`)** — 먼저 그린 텍스트를 나중 그린 불투명 도형/표가
  덮어 화면에서 글자가 사라지는 결함. 기존 겹침 검사는 텍스트박스끼리만 비교해서
  못 잡던 유형 (2026-08-11 추가)
- 슬라이드 경계 초과 (우/하/좌/상) — 캔버스 크기 기준 (7.5" 고정 가정 제거)
- 텍스트 박스 겹침 (90% 포함 관계 오탐 제외)
- **저대비 텍스트** (텍스트-배경 휘도차 ΔL<60 — 다크 배경 위 회색 텍스트 자동 탐지,
  z-순서 하부 패널 추적, IMG 플레이스홀더 라벨은 제외)
- **최소 폰트 미달** (8pt 미만)
- 자동 수정: 폰트 축소 시도 (15% 비례)

## 📋 제안서 생성 템플릿 체크리스트

신규 RFP 대응 시 (`templates/generate_template.py` 복사로 시작 권장):
1. ☐ 셋업: `start_deck(canvas=(10.0, 5.625), margin_in=0.4, palette_query={...})`
   — set_slide_size + 팔레트 + new_presentation + setup_editorial_deck 원스텝
2. ☐ 구조: Impact-8 8-Phase (Hook/Summary/Insight/Concept/Action/Management/Why Us/Investment)
3. ☐ 헤더: PAGE_HEADER_LIGHT로 16/14/22 자동 적용
4. ☐ 콘텐츠: PHOTO_CARD_TRIO / STAT_ROW_HERO / DATA_TABLE_DARK 위주
5. ☐ 섹션: slide_divider_hero 60pt 영문
6. ☐ 마무리: `finish_deck(prs, out)` — 저장+검증+자동수정 원스텝
7. ☐ **PNG 눈 검증 (생략 금지)** — PowerPoint COM으로 대표 슬라이드 추출 후 직접 확인.
   `finish_deck`는 겹침·대비·지오메트리만 보므로 **"구버전 룩"은 눈으로만 잡힌다.**
   ```powershell
   $ppt = New-Object -ComObject PowerPoint.Application
   $pres = $ppt.Presentations.Open($pptx, $true, $false, $false)
   $pres.Slides.Item(2).Export("$dir\s02.png","PNG",1600,900)
   $pres.Close(); $ppt.Quit()
   ```
   파일이 열리지 않으면 = 음수 크기 도형 잔존 (위 지오메트리 게이트 확인).
8. ☐ 업로드 필요 시: `pptx-google-slides-upload` 스킬 사용

## 📐 좌표/크기 단위 (v4.2 통일)

- 모든 프리미티브(T/MT/R/BOX/RBOX/CARD/IMG 등)와 컴포넌트가
  **raw float 인치를 직접 수용** — `Inches()` 래핑 불필요.
  `T(s, 0.4, 1.2, 9.2, 0.5, "텍스트")` OK.
- 기존 `Inches()` / `Pt()` / EMU 값도 그대로 호환 (자동 판별: `to_emu()`).
- COLS / GRID / STAT_ROW / KPIS가 실제 높이(인치 float)를 반환
  → `v.skip(h + v.gap)` 패턴으로 VStack 예약 정확도 확보.
- 스크립트 편의 상수: `SW_IN` / `SH_IN` / `CW_IN` / `ML_IN`
  (set_slide_size가 자동 갱신 — `SH/914400` 재계산 금지)

## 🚫 금지 사항

- ❌ 임의 폰트 크기 (자동 스냅되지만 가능하면 시맨틱 키 사용)
- ❌ 좌상단 페이지 제목을 중앙정렬하거나 22pt 이상으로
- ❌ 카드 내 텍스트 좌정렬 (3단 카드는 중앙만)
- ❌ 표 셀 좌정렬 (상하좌우 중앙만)
- ❌ 섹션 디바이더 96pt (60pt로 고정)
- ❌ 수치 데이터 임의 생성 (WebSearch로 검증, 없으면 [데이터 확인 필요])

## 📚 레퍼런스 (think_tank DB)

- ID 1: **VAETKI Commerce 쇼케이스** (수주작) — 파스텔 에디토리얼 라이트 계열
- ID 2: **메이플스토리 월드 메커톤** (수주작) — 다크 에디토리얼 계열

새 프로젝트에서 `ThinkTankRetrieval.search_similar()` 또는 `recommend_palettes()` 경유로 유사 레퍼런스 자동 연결.

## 🔖 이 표준의 버전

**v4.1 (2026-04-17)** — 사용자 피드백 반영 확정
**v4.2 (2026-07-06)** — 엔진 구조 경화: 단위 통일(to_emu), start_deck/finish_deck
원스텝, 품질 게이트 확장(저대비·최소폰트), 캔버스 독립 검증/클램핑,
cp949 콘솔 출력 안전화. 디자인 규칙(폰트/정렬/색상)은 v4.1과 동일.
**v4.3 (2026-07-06)** — NIKKE-grade 네온 컴포넌트: (라온)NIKKE_in_AGF_2026
제출본의 레이아웃 문법을 실측 이식. 데모: `output/_v43_demo/`

## 🌟 v4.3 NIKKE-grade 컴포넌트 (다크 네온 IP 제안서용)

| 컴포넌트 | 용도 (레퍼런스 실측 기본값) |
|---------|--------------------------|
| `PAGE_HEADER_NEON(s, section=, sub=, headline=)` | 좌상단 헤더 스택: »»»»» 쉐브론 + 네온 영문 20pt → 소제목 12pt → 대제목 24pt Bold(타이트 자간). 하단 y 반환 |
| `INFO_PANEL(s, x, y, w, sections=[("Program",[줄들]),...])` | 코너컷(대각 2귀퉁이) 네온 테두리 + 반투명 다크 패널 + 네온 헤딩/중앙 본문 12pt 스택. 높이 반환 |
| `SLASH_EMPHASIS(s, x, y, w, lines)` | // 사선 장식 중앙 강조문 (패널 리드문) |
| `POINT_STRIP(s, lines)` | 하단 Point 뱃지(바 상단 겹침) + 반투명 불릿 바 14pt |
| `CALLOUT_TAG(s, x, y, text, tip_dx=, tip_dy=)` | 렌더 위 리더라인 라벨 ("그래픽 패브릭" 스타일) |
| `STAMP_BADGE(s, "SPOT")` | 우상단 알약형 아웃라인 스탬프 |
| `TEASER_BUILDUP(s, pre=, parts=[[(텍스트, 컬러/None),...]])` | 전제문 → 키워드 하이라이트 강조문 중앙 스택 |
| `use_font_preset("paperlogy")` | 페이퍼로지 4/7/9 웨이트 체계 (레퍼런스 폰트) |
| `IMG(..., dark=True)` | 다크 덱 풀블리드 이미지 플레이스홀더 (텍스트 가시성 유지) |
- 커밋 체인: `74272bf` (폰트 스냅) → `d052851` (본문 3tier) → `c9deaad` (정렬 중앙) → `fa511b0` (섹션 60pt)

이 표준을 변경하고 싶으면 **사용자 명시 요청 후** 이 문서를 업데이트한 다음 관련 코드/컴포넌트 수정.
