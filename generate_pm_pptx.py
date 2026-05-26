from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

# ── Color Palette ──────────────────────────────────────────
C_BG        = RGBColor(0x0D, 0x1B, 0x2A)
C_BG_MID    = RGBColor(0x16, 0x24, 0x3B)
C_CARD      = RGBColor(0x1E, 0x2E, 0x46)
C_CARD2     = RGBColor(0x22, 0x34, 0x4F)
C_CODE_BG   = RGBColor(0x11, 0x1D, 0x2E)
C_ACCENT    = RGBColor(0x00, 0xB4, 0xD8)   # 시안 블루
C_ACCENT2   = RGBColor(0x5C, 0xE6, 0xB5)   # 민트 그린
C_ACCENT3   = RGBColor(0xFF, 0xD1, 0x66)   # 골드
C_RED       = RGBColor(0xFF, 0x6B, 0x6B)
C_GREEN     = RGBColor(0x4C, 0xC9, 0x80)
C_BLUE_L    = RGBColor(0x74, 0xB9, 0xFF)
C_WHITE     = RGBColor(0xFF, 0xFF, 0xFF)
C_LIGHT     = RGBColor(0xC8, 0xD6, 0xF0)
C_GRAY      = RGBColor(0x7A, 0x8E, 0xB8)
C_PURPLE    = RGBColor(0xC7, 0x7D, 0xFF)

prs = Presentation()
prs.slide_width  = Inches(13.33)
prs.slide_height = Inches(7.5)
W = prs.slide_width
H = prs.slide_height

# ── Helpers ─────────────────────────────────────────────────

def blank(prs):
    return prs.slides.add_slide(prs.slide_layouts[6])

def bg(slide, color=C_BG):
    f = slide.background.fill
    f.solid()
    f.fore_color.rgb = color

def rect(slide, x, y, w, h, color, border=None, border_w=1.5):
    s = slide.shapes.add_shape(1, x, y, w, h)
    s.fill.solid()
    s.fill.fore_color.rgb = color
    if border:
        s.line.color.rgb = border
        s.line.width = Pt(border_w)
    else:
        s.line.fill.background()
    return s

def oval(slide, x, y, w, h, color, border=None):
    s = slide.shapes.add_shape(9, x, y, w, h)
    s.fill.solid()
    s.fill.fore_color.rgb = color
    if border:
        s.line.color.rgb = border
        s.line.width = Pt(1.5)
    else:
        s.line.fill.background()
    return s

def txt(slide, text, x, y, w, h, size=14, bold=False, color=C_WHITE,
        align=PP_ALIGN.LEFT, italic=False, wrap=True):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tb.word_wrap = wrap
    tf = tb.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = text
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.italic = italic
    r.font.color.rgb = color
    return tb

def multiline(slide, lines, x, y, w, h, default_size=13,
              default_bold=False, default_color=C_LIGHT,
              default_align=PP_ALIGN.LEFT, spacing=0):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tb.word_wrap = True
    tf = tb.text_frame
    tf.word_wrap = True
    for i, item in enumerate(lines):
        if isinstance(item, str):
            t, b, c, a = item, default_bold, default_color, default_align
            sz = default_size
        elif len(item) == 2:
            t, sz = item; b, c, a = default_bold, default_color, default_align
        elif len(item) == 3:
            t, b, c = item; sz, a = default_size, default_align
        else:
            t, sz, b, c = item[:4]; a = default_align
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = a
        if spacing and i > 0:
            p.space_before = Pt(spacing)
        r = p.add_run()
        r.text = t
        r.font.size = Pt(sz)
        r.font.bold = b
        r.font.color.rgb = c

def header(slide, title, slide_num, accent=C_ACCENT):
    rect(slide, 0, 0, W, Inches(1.05), C_BG_MID)
    rect(slide, 0, 0, Inches(0.07), H, accent)
    rect(slide, 0, Inches(1.05), W, Inches(0.04), accent)
    txt(slide, title, Inches(0.3), Inches(0.15),
        Inches(10), Inches(0.78), size=28, bold=True, color=C_WHITE)
    # slide number badge
    r = slide.shapes.add_shape(9,
        W - Inches(1.15), Inches(0.2), Inches(0.7), Inches(0.65))
    r.fill.solid(); r.fill.fore_color.rgb = accent
    r.line.fill.background()
    txt(slide, slide_num, W - Inches(1.15), Inches(0.2),
        Inches(0.7), Inches(0.65), size=20, bold=True,
        color=C_WHITE, align=PP_ALIGN.CENTER)

def footer(slide):
    rect(slide, 0, H - Inches(0.38), W, Inches(0.38), C_BG_MID)
    txt(slide, "PM Schedule Dash  ·  개발팀 내부 공유  ·  2026",
        Inches(0.3), H - Inches(0.35), Inches(8), Inches(0.32),
        size=10, color=C_GRAY)

def pill(slide, text, x, y, w, h, bg_c, tc=C_WHITE, size=11):
    r = rect(slide, x, y, w, h, bg_c)
    r.line.fill.background()
    txt(slide, text, x, y, w, h, size=size, bold=True,
        color=tc, align=PP_ALIGN.CENTER)

def card(slide, x, y, w, h, accent=None):
    r = rect(slide, x, y, w, h, C_CARD, border=None)
    if accent:
        rect(slide, x, y, w, Inches(0.055), accent)
    return r

# ══════════════════════════════════════════════════════════════
#  SLIDE 1 ─ Title
# ══════════════════════════════════════════════════════════════
sl = blank(prs); bg(sl)

# Decorative circles
oval(sl, Inches(9.2),  Inches(-1.5), Inches(6),   Inches(6),   RGBColor(0x12,0x28,0x48))
oval(sl, Inches(10.5), Inches(3.8),  Inches(4.2), Inches(4.2), RGBColor(0x0E,0x1E,0x38))
oval(sl, Inches(-1.5), Inches(4.5),  Inches(3.5), Inches(3.5), RGBColor(0x0E,0x1E,0x38))

rect(sl, 0, 0, Inches(0.07), H, C_ACCENT)

# Top tag
pill(sl, "  PM 대시보드 소개  ", Inches(0.4), Inches(0.9),
     Inches(2.3), Inches(0.38), C_ACCENT, size=11)

# Title
txt(sl, "PM Schedule", Inches(0.4), Inches(1.45), Inches(9), Inches(1.3),
    size=60, bold=True, color=C_WHITE)
txt(sl, "Dash", Inches(0.4), Inches(2.65), Inches(5), Inches(1.1),
    size=60, bold=True, color=C_ACCENT)

txt(sl, "대시보드",
    Inches(0.4), Inches(3.7), Inches(5), Inches(0.7),
    size=32, bold=True, color=C_ACCENT2)

rect(sl, Inches(0.4), Inches(4.5), Inches(5.5), Inches(0.04), C_ACCENT)

txt(sl,
    "PM(Preventive Maintenance) 일정 관리를 위한\n"
    "실시간 웹 기반 대시보드 솔루션",
    Inches(0.4), Inches(4.65), Inches(7), Inches(0.8),
    size=15, color=C_LIGHT)

# Right info box
card(sl, Inches(9.6), Inches(2.2), Inches(3.4), Inches(3.4), accent=C_ACCENT)
txt(sl, "주요 지표", Inches(9.75), Inches(2.35), Inches(3.0), Inches(0.4),
    size=13, bold=True, color=C_ACCENT)
for i, (label, val, vc) in enumerate([
    ("대상 그룹", "SI + HK", C_WHITE),
    ("PM 상태", "APPR / WAPPR / COMP", C_ACCENT2),
    ("데이터 캐시", "10분 TTL", C_ACCENT3),
    ("출력 포맷", "CSV / Excel", C_GREEN),
]):
    iy = Inches(2.85 + i * 0.68)
    rect(sl, Inches(9.75), iy, Inches(3.05), Inches(0.55), C_CODE_BG)
    txt(sl, label, Inches(9.88), iy + Inches(0.05), Inches(1.2), Inches(0.45),
        size=10, color=C_GRAY)
    txt(sl, val,   Inches(11.1), iy + Inches(0.05), Inches(1.7), Inches(0.45),
        size=10, bold=True, color=vc, align=PP_ALIGN.RIGHT)

footer(sl)

# ══════════════════════════════════════════════════════════════
#  SLIDE 2 ─ 개요
# ══════════════════════════════════════════════════════════════
sl = blank(prs); bg(sl)
header(sl, "개요", "01", C_ACCENT)
footer(sl)

# Quote block
rect(sl, Inches(0.4), Inches(1.2), Inches(12.5), Inches(1.5), C_CARD)
rect(sl, Inches(0.4), Inches(1.2), Inches(0.07), Inches(1.5), C_ACCENT)
txt(sl,
    "PM Schedule Dash 대시보드는 PM(Preventive Maintenance) 일정 관리를 위한\n"
    "웹 기반 대시보드입니다. Dash 프레임워크를 사용하여 개발되었으며,\n실시간 데이터 시각화와 분석 기능을 제공합니다.",
    Inches(0.6), Inches(1.28), Inches(12.1), Inches(1.35),
    size=16, color=C_LIGHT, italic=True)

# Three key pillars
pillars = [
    ("🖥️", "웹 기반 대시보드",
     "별도 설치 없이\n브라우저에서 바로 접속\nLocal / Network URL 지원",
     C_ACCENT),
    ("📊", "실시간 시각화",
     "Plotly 대화형 그래프\nPRC_GROUP별 막대 그래프\nUCL / LCL 라인 표시",
     C_ACCENT2),
    ("⚙️", "PM 일정 관리",
     "SI / HK 그룹 분리 관리\n설비 상태 자동 색상 강조\n다운로드 기능 내장",
     C_ACCENT3),
]
for i, (icon, title, body, ac) in enumerate(pillars):
    cx = Inches(0.4 + i * 4.32)
    cy = Inches(2.95)
    card(sl, cx, cy, Inches(4.1), Inches(3.7), accent=ac)
    txt(sl, icon,  cx + Inches(0.2), cy + Inches(0.18),
        Inches(0.7), Inches(0.65), size=30)
    txt(sl, title, cx + Inches(1.0), cy + Inches(0.18),
        Inches(2.9), Inches(0.55), size=17, bold=True, color=ac)
    txt(sl, body,  cx + Inches(0.2), cy + Inches(0.9),
        Inches(3.7), Inches(2.6), size=13, color=C_LIGHT)

# ══════════════════════════════════════════════════════════════
#  SLIDE 3 ─ 주요 기능
# ══════════════════════════════════════════════════════════════
sl = blank(prs); bg(sl)
header(sl, "주요 기능", "02", C_ACCENT2)
footer(sl)

features = [
    ("01", "SI 그룹 PM Schedule", C_ACCENT, [
        "SI 그룹별 PM Schedule 시각화",
        "LCL 이상 설비 현황 모니터링",
        "RF TIME 및 사용율 분석",
        "그룹별 그래프 (3열 배치)",
    ]),
    ("02", "HK 그룹 PM Schedule", C_ACCENT2, [
        "HK 그룹별 PM Schedule 시각화",
        "LCL 이상 설비 현황 모니터링",
        "RF TIME 및 사용율 분석",
        "그룹별 그래프 (3열 배치)",
    ]),
    ("03", "PM 상태 관리", C_ACCENT3, [
        "APPR, WAPPR, COMP 상태 표시",
        "APPR 상태 설비 초록색 강조",
        "상태별 필터링 기능",
        "",
    ]),
    ("04", "데이터 조회 & 다운로드", C_PURPLE, [
        "전체 데이터 조회",
        "PRC_GROUP별 필터링",
        "STATUS별 필터링",
        "CSV / Excel 다운로드",
    ]),
]

for i, (num, title, ac, items) in enumerate(features):
    col, row = i % 2, i // 2
    cx = Inches(0.35 + col * 6.55)
    cy = Inches(1.18 + row * 3.05)
    bw, bh = Inches(6.3), Inches(2.88)
    card(sl, cx, cy, bw, bh, accent=ac)

    # Number badge
    pill(sl, num, cx + Inches(0.18), cy + Inches(0.18),
         Inches(0.55), Inches(0.38), ac, size=12)
    txt(sl, title, cx + Inches(0.85), cy + Inches(0.18),
        bw - Inches(1.0), Inches(0.4), size=15, bold=True, color=C_WHITE)

    for j, item in enumerate(items):
        if not item:
            continue
        iy = cy + Inches(0.72 + j * 0.52)
        rect(sl, cx + Inches(0.22), iy + Inches(0.1),
             Inches(0.08), Inches(0.28), ac)
        txt(sl, item, cx + Inches(0.42), iy,
            bw - Inches(0.55), Inches(0.46), size=12, color=C_LIGHT)

# ══════════════════════════════════════════════════════════════
#  SLIDE 4 ─ 화면 구성
# ══════════════════════════════════════════════════════════════
sl = blank(prs); bg(sl)
header(sl, "화면 구성", "03", C_ACCENT3)
footer(sl)

# Main screen mockup area (left)
card(sl, Inches(0.35), Inches(1.18), Inches(5.8), Inches(5.9))
txt(sl, "🖥  화면 구성도", Inches(0.5), Inches(1.28),
    Inches(5.5), Inches(0.4), size=13, bold=True, color=C_ACCENT3)

# Mock browser bar
rect(sl, Inches(0.5), Inches(1.78), Inches(5.5), Inches(0.35), C_CODE_BG)
txt(sl, "  http://localhost:5000",
    Inches(0.5), Inches(1.78), Inches(5.5), Inches(0.35),
    size=9, color=C_GRAY)

# Tab bar
rect(sl, Inches(0.5), Inches(2.18), Inches(5.5), Inches(0.4), C_BG_MID)
pill(sl, " SI 그룹 ", Inches(0.55), Inches(2.22),
     Inches(1.2), Inches(0.32), C_ACCENT, size=10)
txt(sl, " HK 그룹", Inches(1.8), Inches(2.22),
    Inches(1.1), Inches(0.32), size=10, color=C_GRAY)

# Content rows
sections = [
    ("LCL 이상 설비 현황 테이블", C_RED,   "PRC_GROUP | EQP ID | LCL | RF TIME | STATUS"),
    ("PRC_GROUP별 막대 그래프",   C_GREEN,  "APPR: 초록  /  기타: 하늘  /  UCL·LCL 라인"),
    ("전체 데이터 조회 & 다운로드", C_ACCENT3, "필터링  +  CSV / Excel 다운로드"),
]
for i, (name, ac, sub) in enumerate(sections):
    sy = Inches(2.7 + i * 1.1)
    rect(sl, Inches(0.5), sy, Inches(5.5), Inches(0.98), C_CODE_BG)
    rect(sl, Inches(0.5), sy, Inches(0.055), Inches(0.98), ac)
    txt(sl, name, Inches(0.65), sy + Inches(0.06),
        Inches(5.2), Inches(0.38), size=12, bold=True, color=C_WHITE)
    txt(sl, sub,  Inches(0.65), sy + Inches(0.48),
        Inches(5.2), Inches(0.42), size=10, color=C_GRAY)

# Right: detail cards
detail_panels = [
    ("📋  메인 화면", C_ACCENT, [
        "제목: PM Schedule Dashboard",
        "페이지 선택 탭 (SI / HK)",
        "데이터 요약 정보",
    ]),
    ("🔴  색상 강조 기준", C_RED, [
        "90% 이상 → 빨간색",
        "90% 미만 → 파란색",
        "APPR 상태 → 초록색",
    ]),
    ("⬇️  다운로드", C_ACCENT3, [
        "PRC_GROUP 필터",
        "STATUS 필터",
        "CSV / Excel 내보내기",
    ]),
]
for i, (title, ac, items) in enumerate(detail_panels):
    dy = Inches(1.18 + i * 1.98)
    card(sl, Inches(6.35), dy, Inches(6.6), Inches(1.84), accent=ac)
    txt(sl, title, Inches(6.5), dy + Inches(0.1),
        Inches(6.2), Inches(0.38), size=13, bold=True, color=ac)
    for j, item in enumerate(items):
        rect(sl, Inches(6.55), dy + Inches(0.58 + j * 0.42),
             Inches(0.07), Inches(0.3), ac)
        txt(sl, item, Inches(6.72), dy + Inches(0.55 + j * 0.42),
            Inches(6.0), Inches(0.36), size=11, color=C_LIGHT)

# ══════════════════════════════════════════════════════════════
#  SLIDE 5 ─ 기술 스택
# ══════════════════════════════════════════════════════════════
sl = blank(prs); bg(sl)
header(sl, "기술 스택", "04", C_ACCENT)
footer(sl)

stacks = [
    ("🧱  프레임워크", C_ACCENT, [
        ("Dash",                    "웹 애플리케이션 프레임워크"),
        ("Dash Bootstrap Components","UI 컴포넌트"),
        ("Plotly",                  "대화형 그래프"),
    ]),
    ("🔢  데이터 처리", C_ACCENT2, [
        ("Pandas",       "데이터 처리 및 분석"),
        ("NumPy",        "수치 계산"),
        ("BigDataQuery", "데이터베이스 쿼리"),
    ]),
    ("📊  시각화", C_ACCENT3, [
        ("Plotly Graph Objects", "그래프 생성"),
        ("Matplotlib",           "폰트 설정"),
        ("",                     ""),
    ]),
]

for i, (cat, ac, libs) in enumerate(stacks):
    cx = Inches(0.35 + i * 4.33)
    cy = Inches(1.2)
    bw = Inches(4.1)
    card(sl, cx, cy, bw, Inches(5.85), accent=ac)
    txt(sl, cat, cx + Inches(0.2), cy + Inches(0.15),
        bw - Inches(0.3), Inches(0.45), size=15, bold=True, color=ac)

    for j, (lib, desc) in enumerate(libs):
        if not lib:
            continue
        ly = cy + Inches(0.75 + j * 1.65)
        rect(sl, cx + Inches(0.15), ly, bw - Inches(0.3), Inches(1.5), C_CODE_BG)
        # lib name badge
        pill(sl, lib, cx + Inches(0.22), ly + Inches(0.12),
             bw - Inches(0.44), Inches(0.35), C_BG_MID, tc=ac, size=12)
        txt(sl, desc, cx + Inches(0.22), ly + Inches(0.58),
            bw - Inches(0.44), Inches(0.8), size=11, color=C_LIGHT)

# ══════════════════════════════════════════════════════════════
#  SLIDE 6 ─ 데이터 소스
# ══════════════════════════════════════════════════════════════
sl = blank(prs); bg(sl)
header(sl, "데이터 소스", "05", C_ACCENT2)
footer(sl)

sources = [
    ("DB 01", "ems_ds.ems_mat_cbm_pm_code", C_ACCENT, [
        "CBM PM 코드 데이터",
        "asset, cbm_item_id별 최신 데이터",
        "LCL, UCL, accum_value 정보",
    ], "CBM 기준값"),
    ("DB 02", "fab.m_tpss_station_master", C_ACCENT2, [
        "스테이션 마스터 데이터",
        "station별 고유 데이터",
        "PRC_GROUP 정보",
    ], "설비 그룹"),
    ("DB 03", "mos_kh_smi.onefab_pm_current_status", C_ACCENT3, [
        "PM 상태 데이터",
        "eqp_id별 최신 상태",
        "APPR, WAPPR, COMP 상태",
    ], "PM 현황"),
]

# Flow arrow background
for i in range(2):
    ax = Inches(4.55 + i * 4.33)
    txt(sl, "→", ax, Inches(3.3), Inches(0.6), Inches(0.6),
        size=28, bold=True, color=C_GRAY, align=PP_ALIGN.CENTER)

for i, (badge, table, ac, items, tag) in enumerate(sources):
    cx = Inches(0.35 + i * 4.33)
    cy = Inches(1.2)
    bw = Inches(4.1)
    bh = Inches(5.85)
    card(sl, cx, cy, bw, bh, accent=ac)

    # badge
    pill(sl, badge, cx + Inches(0.18), cy + Inches(0.15),
         Inches(0.9), Inches(0.35), ac, size=11)
    # tag
    pill(sl, tag, cx + bw - Inches(1.3), cy + Inches(0.15),
         Inches(1.1), Inches(0.32), C_BG, tc=ac, size=10)

    # table name (monospace style)
    rect(sl, cx + Inches(0.15), cy + Inches(0.62),
         bw - Inches(0.3), Inches(0.58), C_CODE_BG)
    txt(sl, table, cx + Inches(0.22), cy + Inches(0.66),
        bw - Inches(0.44), Inches(0.48),
        size=9.5, bold=True, color=ac)

    for j, item in enumerate(items):
        iy = cy + Inches(1.35 + j * 1.48)
        rect(sl, cx + Inches(0.15), iy, bw - Inches(0.3), Inches(1.3), C_BG_MID)
        oval(sl, cx + Inches(0.25), iy + Inches(0.46),
             Inches(0.2), Inches(0.2), ac)
        txt(sl, item, cx + Inches(0.55), iy + Inches(0.38),
            bw - Inches(0.75), Inches(0.5), size=11, color=C_LIGHT)

# ══════════════════════════════════════════════════════════════
#  SLIDE 7 ─ 주요 기능 상세
# ══════════════════════════════════════════════════════════════
sl = blank(prs); bg(sl)
header(sl, "주요 기능 상세", "06", C_ACCENT3)
footer(sl)

# Left column - LCL + 필터링
col_w = Inches(6.1)

# LCL card
card(sl, Inches(0.35), Inches(1.18), col_w, Inches(2.8), accent=C_RED)
txt(sl, "🔴  LCL 이상 설비 현황", Inches(0.5), Inches(1.3),
    col_w - Inches(0.2), Inches(0.4), size=14, bold=True, color=C_RED)
lcl_items = [
    ("LCL 이상인 설비 자동 식별", C_LIGHT),
    ("총 사용율% 자동 계산",       C_LIGHT),
    ("색상 강조로 중요 설비 식별", C_LIGHT),
    ("필터링 및 정렬 기능",        C_LIGHT),
]
for j, (item, ic) in enumerate(lcl_items):
    iy = Inches(1.8 + j * 0.5)
    rect(sl, Inches(0.55), iy + Inches(0.1),
         Inches(0.07), Inches(0.28), C_RED)
    txt(sl, item, Inches(0.75), iy,
        col_w - Inches(0.55), Inches(0.44), size=12, color=ic)

# Filtering card
card(sl, Inches(0.35), Inches(4.15), col_w, Inches(2.8), accent=C_ACCENT)
txt(sl, "🔍  데이터 필터링", Inches(0.5), Inches(4.27),
    col_w - Inches(0.2), Inches(0.4), size=14, bold=True, color=C_ACCENT)
filter_items = [
    "PRC_GROUP별 필터링",
    "STATUS별 필터링 (전체, APPR, WAPPR, COMP)",
    "테이블 내 필터링 및 정렬",
]
for j, item in enumerate(filter_items):
    iy = Inches(4.78 + j * 0.52)
    rect(sl, Inches(0.55), iy + Inches(0.1),
         Inches(0.07), Inches(0.28), C_ACCENT)
    txt(sl, item, Inches(0.75), iy,
        col_w - Inches(0.55), Inches(0.44), size=12, color=C_LIGHT)

# Right column - Graph visualization
card(sl, Inches(6.6), Inches(1.18), col_w, Inches(5.77), accent=C_GREEN)
txt(sl, "📊  그래프 시각화", Inches(6.75), Inches(1.3),
    col_w - Inches(0.2), Inches(0.4), size=14, bold=True, color=C_GREEN)

graph_features = [
    ("PRC_GROUP별 막대 그래프", "각 그룹별 RF TIME 사용율을 막대 형태로 시각화"),
    ("APPR 상태 초록색 강조",  "승인(APPR) 상태 설비는 초록색으로 자동 구분"),
    ("UCL / LCL 라인 표시",   "관리 상한·하한 기준선을 그래프에 오버레이"),
    ("대화형 그래프 (Plotly)", "줌, 팬, 호버 툴팁 등 인터랙티브 조작 지원"),
]
for j, (feat, desc) in enumerate(graph_features):
    fy = Inches(1.82 + j * 1.25)
    rect(sl, Inches(6.75), fy, col_w - Inches(0.3), Inches(1.12), C_CODE_BG)
    rect(sl, Inches(6.75), fy, Inches(0.06), Inches(1.12), C_GREEN)
    txt(sl, feat, Inches(6.92), fy + Inches(0.08),
        col_w - Inches(0.5), Inches(0.38), size=12, bold=True, color=C_GREEN)
    txt(sl, desc, Inches(6.92), fy + Inches(0.5),
        col_w - Inches(0.5), Inches(0.55), size=11, color=C_LIGHT)

# ══════════════════════════════════════════════════════════════
#  SLIDE 8 ─ 성능 최적화 & 설치/배포
# ══════════════════════════════════════════════════════════════
sl = blank(prs); bg(sl)
header(sl, "성능 최적화  &  설치 / 배포", "07", C_ACCENT)
footer(sl)

# ── Left: 성능 최적화
col_w = Inches(6.1)
card(sl, Inches(0.35), Inches(1.18), col_w, Inches(5.77), accent=C_ACCENT)
txt(sl, "⚡  성능 최적화", Inches(0.5), Inches(1.3),
    col_w - Inches(0.2), Inches(0.4), size=15, bold=True, color=C_ACCENT)

opt_sections = [
    ("캐싱 전략", C_ACCENT, [
        "10분 캐시 TTL 적용",
        "데이터베이스 쿼리 최소화",
        "빠른 페이지 전환 보장",
    ]),
    ("SQL 최적화", C_ACCENT2, [
        "eqp_id별 최신 데이터만 조회",
        "update_time 기준 정렬",
        "필요한 컬럼만 선택적 필터링",
    ]),
]
for i, (sec_title, ac, items) in enumerate(opt_sections):
    sy = Inches(1.82 + i * 2.48)
    rect(sl, Inches(0.5), sy, col_w - Inches(0.3), Inches(2.3), C_BG_MID)
    txt(sl, sec_title, Inches(0.65), sy + Inches(0.1),
        col_w - Inches(0.5), Inches(0.38), size=13, bold=True, color=ac)
    for j, item in enumerate(items):
        oval(sl, Inches(0.65), sy + Inches(0.62 + j * 0.55),
             Inches(0.18), Inches(0.18), ac)
        txt(sl, item, Inches(0.95), sy + Inches(0.55 + j * 0.55),
            col_w - Inches(0.7), Inches(0.44), size=11, color=C_LIGHT)

# ── Right: 설치 & 배포
card(sl, Inches(6.6), Inches(1.18), col_w, Inches(5.77), accent=C_ACCENT2)
txt(sl, "🚀  설치 & 배포", Inches(6.75), Inches(1.3),
    col_w - Inches(0.2), Inches(0.4), size=15, bold=True, color=C_ACCENT2)

# Install code block
txt(sl, "설치", Inches(6.75), Inches(1.82),
    col_w - Inches(0.3), Inches(0.3), size=11, bold=True, color=C_ACCENT2)
rect(sl, Inches(6.75), Inches(2.17), col_w - Inches(0.3), Inches(0.5), C_CODE_BG)
txt(sl, "$ pip install -r requirements.txt",
    Inches(6.9), Inches(2.19), col_w - Inches(0.5), Inches(0.46),
    size=11, color=C_ACCENT2, bold=True)

# Run code block
txt(sl, "실행", Inches(6.75), Inches(2.78),
    col_w - Inches(0.3), Inches(0.3), size=11, bold=True, color=C_ACCENT2)
rect(sl, Inches(6.75), Inches(3.13), col_w - Inches(0.3), Inches(0.5), C_CODE_BG)
txt(sl, "$ python pm_schedule_dash.py",
    Inches(6.9), Inches(3.15), col_w - Inches(0.5), Inches(0.46),
    size=11, color=C_ACCENT2, bold=True)

# URL
txt(sl, "접속 주소", Inches(6.75), Inches(3.75),
    col_w - Inches(0.3), Inches(0.3), size=11, bold=True, color=C_ACCENT2)
for k, url in enumerate(["Local:    http://localhost:5000",
                          "Network:  http://[현재 IP]:5000"]):
    rect(sl, Inches(6.75), Inches(4.1 + k * 0.48),
         col_w - Inches(0.3), Inches(0.42), C_CODE_BG)
    txt(sl, url, Inches(6.9), Inches(4.12 + k * 0.48),
        col_w - Inches(0.5), Inches(0.38), size=10, color=C_BLUE_L)

# Cloud deploy
txt(sl, "☁️  클라우드 배포 옵션", Inches(6.75), Inches(5.2),
    col_w - Inches(0.3), Inches(0.35), size=11, bold=True, color=C_ACCENT2)
cloud = ["Streamlit Cloud", "AWS EC2", "Google Cloud Run", "Azure App Service"]
for k, c in enumerate(cloud):
    pill(sl, c,
         Inches(6.75 + (k % 2) * 2.95), Inches(5.65 + (k // 2) * 0.5),
         Inches(2.75), Inches(0.38), C_BG_MID, tc=C_LIGHT, size=10)

# ══════════════════════════════════════════════════════════════
#  SLIDE 9 ─ 파일 구조 & 의존성
# ══════════════════════════════════════════════════════════════
sl = blank(prs); bg(sl)
header(sl, "파일 구조  &  의존성", "08", C_ACCENT3)
footer(sl)

# File tree (left)
col_w = Inches(6.1)
card(sl, Inches(0.35), Inches(1.18), col_w, Inches(5.77), accent=C_ACCENT3)
txt(sl, "📁  파일 구조", Inches(0.5), Inches(1.3),
    col_w - Inches(0.2), Inches(0.4), size=15, bold=True, color=C_ACCENT3)

tree_lines = [
    ("pm_schedule/",                True,  C_ACCENT3),
    ("├── pm_schedule_dash.py",     False, C_ACCENT2),
    ("│      메인 대시보드 파일",   False, C_GRAY),
    ("├── requirements.txt",        False, C_ACCENT2),
    ("│      의존성 패키지 목록",   False, C_GRAY),
    ("├── README.md",               False, C_ACCENT2),
    ("│      프로젝트 설명",        False, C_GRAY),
    ("├── .streamlit/",             False, C_ACCENT3),
    ("│   └── config.toml",        False, C_ACCENT2),
    ("│         Streamlit 설정",    False, C_GRAY),
    ("└── check_status.py",         False, C_ACCENT2),
    ("       상태 확인 유틸리티",   False, C_GRAY),
]
rect(sl, Inches(0.5), Inches(1.82), col_w - Inches(0.3), Inches(5.0), C_CODE_BG)
multiline(sl, tree_lines, Inches(0.65), Inches(1.88),
          col_w - Inches(0.55), Inches(4.85),
          default_size=11, default_color=C_LIGHT)

# Dependencies (right)
card(sl, Inches(6.6), Inches(1.18), col_w, Inches(5.77), accent=C_ACCENT)
txt(sl, "📦  의존성 패키지", Inches(6.75), Inches(1.3),
    col_w - Inches(0.2), Inches(0.4), size=15, bold=True, color=C_ACCENT)

deps = [
    ("dash",                    "웹 애플리케이션 프레임워크",  C_ACCENT),
    ("dash-bootstrap-components","UI 컴포넌트 라이브러리",     C_ACCENT),
    ("plotly",                  "대화형 그래프 엔진",          C_ACCENT2),
    ("pandas",                  "데이터 처리 및 분석",         C_ACCENT2),
    ("bigdataquery",            "데이터베이스 쿼리 인터페이스", C_ACCENT3),
    ("numpy",                   "수치 계산 라이브러리",         C_ACCENT3),
    ("openpyxl",                "Excel 파일 생성",              C_PURPLE),
]
for j, (pkg, desc, ac) in enumerate(deps):
    dy = Inches(1.82 + j * 0.75)
    rect(sl, Inches(6.75), dy, col_w - Inches(0.3), Inches(0.68), C_CODE_BG)
    pill(sl, pkg, Inches(6.82), dy + Inches(0.1),
         Inches(2.5), Inches(0.38), C_BG, tc=ac, size=11)
    txt(sl, desc, Inches(9.45), dy + Inches(0.15),
        Inches(3.1), Inches(0.38), size=10, color=C_GRAY, align=PP_ALIGN.RIGHT)

# ══════════════════════════════════════════════════════════════
#  SLIDE 10 ─ 마무리
# ══════════════════════════════════════════════════════════════
sl = blank(prs); bg(sl)

oval(sl, Inches(8.5),  Inches(-1.5), Inches(6.5), Inches(6.5), RGBColor(0x12,0x28,0x48))
oval(sl, Inches(10.0), Inches(4.0),  Inches(4.5), Inches(4.5), RGBColor(0x0E,0x1E,0x38))
oval(sl, Inches(-1.5), Inches(3.5),  Inches(4.0), Inches(4.0), RGBColor(0x0E,0x1E,0x38))

rect(sl, 0, 0, Inches(0.07), H, C_ACCENT)

# Gradient bar
rect(sl, Inches(3.0), Inches(1.3), Inches(3.7), Inches(0.07), C_ACCENT)
rect(sl, Inches(6.7), Inches(1.3), Inches(3.6), Inches(0.07), C_ACCENT2)

txt(sl, "PM Schedule Dash", Inches(0.5), Inches(1.5),
    Inches(12.33), Inches(1.2), size=50, bold=True,
    color=C_WHITE, align=PP_ALIGN.CENTER)
txt(sl, "실시간 PM 관리의 새로운 기준",
    Inches(0.5), Inches(2.75), Inches(12.33), Inches(0.65),
    size=22, color=C_ACCENT, align=PP_ALIGN.CENTER, bold=True)
txt(sl,
    "Dash + Plotly + Pandas로 구현한 웹 기반 예방 정비 대시보드.\n"
    "SI / HK 그룹별 실시간 시각화, 자동 상태 분류, 원클릭 데이터 다운로드.",
    Inches(1.5), Inches(3.55), Inches(10.33), Inches(0.9),
    size=15, color=C_LIGHT, align=PP_ALIGN.CENTER)

# Summary badges
summaries = [
    ("2개 그룹", "SI + HK 대응",    C_ACCENT),
    ("3가지 상태", "APPR/WAPPR/COMP", C_ACCENT2),
    ("10분 캐시", "성능 최적화",     C_ACCENT3),
    ("다중 출력", "CSV + Excel",      C_PURPLE),
]
for i, (kpi, label, ac) in enumerate(summaries):
    bx = Inches(0.8 + i * 3.0)
    by = Inches(4.65)
    card(sl, bx, by, Inches(2.6), Inches(1.65), accent=ac)
    txt(sl, kpi,   bx + Inches(0.15), by + Inches(0.15),
        Inches(2.3), Inches(0.5), size=20, bold=True, color=ac, align=PP_ALIGN.CENTER)
    txt(sl, label, bx + Inches(0.15), by + Inches(0.75),
        Inches(2.3), Inches(0.6), size=12, color=C_LIGHT, align=PP_ALIGN.CENTER)

rect(sl, 0, H - Inches(0.38), W, Inches(0.38), C_BG_MID)
txt(sl, "문의사항은 개발팀에 문의해 주세요  |  Copyright © 2026",
    Inches(0.3), H - Inches(0.35), Inches(10), Inches(0.32),
    size=10, color=C_GRAY)

# ── Save ────────────────────────────────────────────────────
out = "/home/user/PM-Schedule-dash_-md/PM_Schedule_Dash_소개.pptx"
prs.save(out)
print(f"Saved → {out}")
