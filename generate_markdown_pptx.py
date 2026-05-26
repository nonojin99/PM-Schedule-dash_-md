from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
import copy

# ── Color Palette ──────────────────────────────────────────────
C_BG_DARK   = RGBColor(0x0D, 0x1B, 0x2A)   # 짙은 네이비
C_BG_MID    = RGBColor(0x1B, 0x26, 0x3B)   # 미드 네이비
C_ACCENT    = RGBColor(0x41, 0x9D, 0xFF)   # 브라이트 블루
C_ACCENT2   = RGBColor(0x5C, 0xE6, 0xB5)   # 민트 그린
C_ACCENT3   = RGBColor(0xFF, 0xD1, 0x66)   # 노란
C_WHITE     = RGBColor(0xFF, 0xFF, 0xFF)
C_LIGHT     = RGBColor(0xCC, 0xD6, 0xF1)
C_GRAY      = RGBColor(0x8B, 0x9D, 0xC3)
C_CODE_BG   = RGBColor(0x16, 0x21, 0x35)
C_CARD      = RGBColor(0x22, 0x30, 0x47)

prs = Presentation()
prs.slide_width  = Inches(13.33)
prs.slide_height = Inches(7.5)

W = prs.slide_width
H = prs.slide_height

# ── Helpers ────────────────────────────────────────────────────

def blank_slide(prs):
    blank_layout = prs.slide_layouts[6]
    return prs.slides.add_slide(blank_layout)

def fill_bg(slide, color):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color

def add_rect(slide, x, y, w, h, color, alpha=None):
    shape = slide.shapes.add_shape(1, x, y, w, h)
    shape.line.fill.background()
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    return shape

def add_text(slide, text, x, y, w, h,
             size=18, bold=False, color=C_WHITE,
             align=PP_ALIGN.LEFT, wrap=True, italic=False):
    txb = slide.shapes.add_textbox(x, y, w, h)
    txb.word_wrap = wrap
    tf = txb.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return txb

def add_multiline(slide, lines, x, y, w, h, size=16,
                  bold=False, color=C_WHITE, align=PP_ALIGN.LEFT,
                  line_color=None):
    """lines: list of (text, bold_override, color_override)"""
    txb = slide.shapes.add_textbox(x, y, w, h)
    txb.word_wrap = True
    tf = txb.text_frame
    tf.word_wrap = True
    for i, item in enumerate(lines):
        if isinstance(item, str):
            txt, b, c = item, bold, color
        else:
            txt, b, c = item
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        run = p.add_run()
        run.text = txt
        run.font.size = Pt(size)
        run.font.bold = b
        run.font.color.rgb = c
    return txb

def add_pill(slide, text, x, y, w, h, bg_color, text_color=C_WHITE, size=13):
    r = add_rect(slide, x, y, w, h, bg_color)
    r.line.fill.background()
    add_text(slide, text, x, y, w, h, size=size,
             bold=True, color=text_color, align=PP_ALIGN.CENTER)

def gradient_bar(slide, x, y, w, h):
    """Accent horizontal bar (two stacked rects simulate gradient)."""
    add_rect(slide, x, y, w // 2, h, C_ACCENT)
    add_rect(slide, x + w // 2, y, w // 2, h, C_ACCENT2)

# ══════════════════════════════════════════════════════════════
#  SLIDE 1 – Title
# ══════════════════════════════════════════════════════════════
sl = blank_slide(prs)
fill_bg(sl, C_BG_DARK)

# Left accent bar
add_rect(sl, 0, 0, Inches(0.08), H, C_ACCENT)

# Big glow circle (decorative)
circ = sl.shapes.add_shape(9,   # oval
    Inches(9.5), Inches(-1.2), Inches(5.5), Inches(5.5))
circ.line.fill.background()
circ.fill.solid()
circ.fill.fore_color.rgb = RGBColor(0x1A, 0x3A, 0x6A)

circ2 = sl.shapes.add_shape(9,
    Inches(10.5), Inches(3.5), Inches(4), Inches(4))
circ2.line.fill.background()
circ2.fill.solid()
circ2.fill.fore_color.rgb = RGBColor(0x0E, 0x2A, 0x50)

# Tag pill
add_pill(sl, "  팀 기술 공유  ", Inches(0.5), Inches(1.1),
         Inches(1.9), Inches(0.38), C_ACCENT, size=12)

# Title
add_text(sl, "Markdown", Inches(0.5), Inches(1.7),
         Inches(8), Inches(1.5), size=72, bold=True, color=C_WHITE)

# Subtitle accent word
add_text(sl, "완벽 가이드", Inches(0.5), Inches(3.1),
         Inches(6), Inches(0.9), size=48, bold=True, color=C_ACCENT)

# Description
add_text(sl,
    "더 빠르고, 더 깔끔하게 문서를 작성하는 방법",
    Inches(0.5), Inches(4.05), Inches(7), Inches(0.5),
    size=18, color=C_LIGHT)

# Divider line
add_rect(sl, Inches(0.5), Inches(4.7), Inches(4), Inches(0.04), C_ACCENT)

# Meta info
add_text(sl, "사용법  ·  핵심 문법  ·  실무 이점",
         Inches(0.5), Inches(4.85), Inches(6), Inches(0.4),
         size=14, color=C_GRAY)

# Right side – MD symbol box
box = add_rect(sl, Inches(9.8), Inches(2.3), Inches(2.5), Inches(2.5), C_CARD)
box.line.color.rgb = C_ACCENT
box.line.width = Pt(1.5)
add_text(sl, "# MD", Inches(9.8), Inches(2.5), Inches(2.5), Inches(2),
         size=52, bold=True, color=C_ACCENT, align=PP_ALIGN.CENTER)

# Bottom bar
add_rect(sl, 0, H - Inches(0.45), W, Inches(0.45), C_BG_MID)
add_text(sl, "2026  ·  개발팀 내부 공유",
         Inches(0.5), H - Inches(0.42), Inches(6), Inches(0.38),
         size=11, color=C_GRAY)

# ══════════════════════════════════════════════════════════════
#  SLIDE 2 – What is Markdown?
# ══════════════════════════════════════════════════════════════
sl = blank_slide(prs)
fill_bg(sl, C_BG_DARK)
add_rect(sl, 0, 0, Inches(0.08), H, C_ACCENT2)
add_rect(sl, 0, 0, W, Inches(1.1), C_BG_MID)

add_text(sl, "Markdown 이란?", Inches(0.35), Inches(0.18),
         Inches(10), Inches(0.75), size=30, bold=True, color=C_WHITE)

# Slide number pill
add_pill(sl, "01", W - Inches(1.1), Inches(0.18),
         Inches(0.7), Inches(0.35), C_ACCENT, size=13)

# Large quote block
add_rect(sl, Inches(0.4), Inches(1.3), Inches(12.5), Inches(1.45), C_CARD)
add_rect(sl, Inches(0.4), Inches(1.3), Inches(0.07), Inches(1.45), C_ACCENT2)
add_text(sl,
    "\"일반 텍스트를 HTML 등의 마크업 언어로 쉽게 변환할 수 있도록\n"
    " 고안된 경량 마크업 언어 — John Gruber (2004)\"",
    Inches(0.6), Inches(1.42), Inches(12), Inches(1.2),
    size=17, italic=True, color=C_LIGHT)

# Three cards
card_data = [
    ("📄", "텍스트 기반", "특별한 에디터 없이\n메모장으로도 작성 가능"),
    ("⚡", "빠른 변환", "HTML, PDF, Word 등\n다양한 포맷으로 자동 변환"),
    ("🌐", "어디서나 사용", "GitHub, Notion, Confluence,\nSlack 등 대부분의 플랫폼 지원"),
]
for i, (icon, title, body) in enumerate(card_data):
    cx = Inches(0.4 + i * 4.3)
    add_rect(sl, cx, Inches(2.95), Inches(4.0), Inches(2.8), C_CARD)
    add_rect(sl, cx, Inches(2.95), Inches(4.0), Inches(0.055), C_ACCENT)
    add_text(sl, icon,  cx + Inches(0.2), Inches(3.05), Inches(0.6), Inches(0.6), size=26)
    add_text(sl, title, cx + Inches(0.25), Inches(3.6),  Inches(3.5), Inches(0.4),
             size=16, bold=True, color=C_ACCENT)
    add_text(sl, body,  cx + Inches(0.25), Inches(4.05), Inches(3.5), Inches(1.2),
             size=13, color=C_LIGHT)

add_rect(sl, 0, H - Inches(0.45), W, Inches(0.45), C_BG_MID)

# ══════════════════════════════════════════════════════════════
#  SLIDE 3 – 핵심 문법 (Cheat Sheet 스타일)
# ══════════════════════════════════════════════════════════════
sl = blank_slide(prs)
fill_bg(sl, C_BG_DARK)
add_rect(sl, 0, 0, Inches(0.08), H, C_ACCENT3)
add_rect(sl, 0, 0, W, Inches(1.1), C_BG_MID)
add_text(sl, "핵심 문법", Inches(0.35), Inches(0.18),
         Inches(10), Inches(0.75), size=30, bold=True, color=C_WHITE)
add_pill(sl, "02", W - Inches(1.1), Inches(0.18),
         Inches(0.7), Inches(0.35), C_ACCENT3, size=13)

syntax_items = [
    # (col, row, label, md_syntax, result)
    (0, 0, "제목 (H1~H6)",    "# 제목1  ## 제목2",          "크기별 제목 생성"),
    (0, 1, "굵게 / 기울임",   "**굵게**  *기울임*",          "강조 텍스트"),
    (0, 2, "취소선 / 코드",   "~~취소~~  `인라인 코드`",      "텍스트 꾸미기"),
    (0, 3, "순서 없는 목록",  "- 항목  * 항목  + 항목",      "불릿 리스트"),
    (1, 0, "순서 있는 목록",  "1. 첫째  2. 둘째  3. 셋째",   "번호 리스트"),
    (1, 1, "링크 / 이미지",   "[텍스트](URL)  ![alt](URL)",  "하이퍼링크"),
    (1, 2, "인용문",          "> 인용 내용",                  "블록 인용"),
    (1, 3, "코드 블록",       "```python\ncode\n```",         "구문 강조 코드"),
    (2, 0, "수평선",          "---  ***  ___",                "구분선"),
    (2, 1, "표 (Table)",      "| 헤더 | 헤더 |\n|---|---|\n| 셀 | 셀 |", "데이터 표"),
    (2, 2, "체크박스",        "- [x] 완료\n- [ ] 미완료",    "할 일 목록"),
    (2, 3, "이스케이프",      "\\* \\# \\`",                 "특수문자 출력"),
]

col_w  = Inches(4.2)
row_h  = Inches(1.38)
orig_x = Inches(0.3)
orig_y = Inches(1.2)

for col, row, label, syntax, result in syntax_items:
    cx = orig_x + col * col_w
    cy = orig_y + row * row_h
    add_rect(sl, cx, cy, col_w - Inches(0.1), row_h - Inches(0.08), C_CARD)
    add_rect(sl, cx, cy, col_w - Inches(0.1), Inches(0.05),
             [C_ACCENT, C_ACCENT3, C_ACCENT2][col])
    add_text(sl, label, cx + Inches(0.12), cy + Inches(0.1),
             col_w - Inches(0.25), Inches(0.3), size=11, bold=True,
             color=[C_ACCENT, C_ACCENT3, C_ACCENT2][col])
    # code bg
    add_rect(sl, cx + Inches(0.1), cy + Inches(0.42),
             col_w - Inches(0.28), Inches(0.52), C_CODE_BG)
    add_text(sl, syntax, cx + Inches(0.15), cy + Inches(0.44),
             col_w - Inches(0.32), Inches(0.48),
             size=9.5, color=C_ACCENT2, bold=True)
    add_text(sl, "→ " + result, cx + Inches(0.12), cy + Inches(0.99),
             col_w - Inches(0.25), Inches(0.3),
             size=10, color=C_GRAY)

add_rect(sl, 0, H - Inches(0.45), W, Inches(0.45), C_BG_MID)

# ══════════════════════════════════════════════════════════════
#  SLIDE 4 – 사용 방법 (Step-by-Step)
# ══════════════════════════════════════════════════════════════
sl = blank_slide(prs)
fill_bg(sl, C_BG_DARK)
add_rect(sl, 0, 0, Inches(0.08), H, C_ACCENT)
add_rect(sl, 0, 0, W, Inches(1.1), C_BG_MID)
add_text(sl, "사용 방법", Inches(0.35), Inches(0.18),
         Inches(10), Inches(0.75), size=30, bold=True, color=C_WHITE)
add_pill(sl, "03", W - Inches(1.1), Inches(0.18),
         Inches(0.7), Inches(0.35), C_ACCENT, size=13)

steps = [
    ("STEP 1", "에디터 선택",
     "VS Code · Typora · Notion · Obsidian\n"
     "어떤 텍스트 에디터든 OK — 확장자 .md 저장",
     "🛠️"),
    ("STEP 2", "기본 문법 익히기",
     "제목(#) · 굵게(**) · 목록(-)\n"
     "3가지만 알아도 80% 문서 작성 가능",
     "📝"),
    ("STEP 3", "미리보기 확인",
     "VS Code: Ctrl+Shift+V\n"
     "Typora: 실시간 렌더링 지원",
     "👀"),
    ("STEP 4", "변환 & 공유",
     "Pandoc · GitHub Pages · MkDocs\n"
     "원클릭으로 HTML/PDF/Word 변환",
     "🚀"),
]

for i, (step, title, body, icon) in enumerate(steps):
    cy = Inches(1.25 + i * 1.5)
    # connector line
    if i < 3:
        add_rect(sl, Inches(1.37), cy + Inches(1.22),
                 Inches(0.06), Inches(0.28), C_ACCENT)

    # circle
    circ = sl.shapes.add_shape(9, Inches(0.95), cy + Inches(0.05),
                                Inches(0.85), Inches(0.85))
    circ.line.color.rgb = C_ACCENT
    circ.line.width = Pt(2)
    circ.fill.solid()
    circ.fill.fore_color.rgb = C_CARD

    add_text(sl, icon, Inches(0.95), cy + Inches(0.05),
             Inches(0.85), Inches(0.85), size=22, align=PP_ALIGN.CENTER)

    add_rect(sl, Inches(2.05), cy, Inches(10.8), Inches(1.2), C_CARD)
    add_rect(sl, Inches(2.05), cy, Inches(0.06), Inches(1.2), C_ACCENT)

    add_text(sl, step, Inches(2.2), cy + Inches(0.06),
             Inches(1.4), Inches(0.3), size=10, bold=True, color=C_ACCENT)
    add_text(sl, title, Inches(3.55), cy + Inches(0.06),
             Inches(9), Inches(0.35), size=16, bold=True, color=C_WHITE)
    add_text(sl, body, Inches(2.2), cy + Inches(0.46),
             Inches(10.5), Inches(0.65), size=12, color=C_LIGHT)

add_rect(sl, 0, H - Inches(0.45), W, Inches(0.45), C_BG_MID)

# ══════════════════════════════════════════════════════════════
#  SLIDE 5 – 실전 예제 (Before / After)
# ══════════════════════════════════════════════════════════════
sl = blank_slide(prs)
fill_bg(sl, C_BG_DARK)
add_rect(sl, 0, 0, Inches(0.08), H, C_ACCENT2)
add_rect(sl, 0, 0, W, Inches(1.1), C_BG_MID)
add_text(sl, "실전 예제", Inches(0.35), Inches(0.18),
         Inches(10), Inches(0.75), size=30, bold=True, color=C_WHITE)
add_pill(sl, "04", W - Inches(1.1), Inches(0.18),
         Inches(0.7), Inches(0.35), C_ACCENT2, size=13)

# BEFORE label
add_rect(sl, Inches(0.4), Inches(1.2), Inches(6.0), Inches(0.42), C_BG_MID)
add_text(sl, "😓  BEFORE — 일반 텍스트",
         Inches(0.4), Inches(1.22), Inches(6.0), Inches(0.38),
         size=13, bold=True, color=RGBColor(0xFF, 0x7F, 0x7F))

before_code = (
    "프로젝트 소개\n"
    "\n"
    "이 프로젝트는 PM 대시보드입니다.\n"
    "\n"
    "주요 기능\n"
    "1. 실시간 모니터링\n"
    "2. 데이터 시각화\n"
    "3. 알림 발송\n"
    "\n"
    "설치 방법\n"
    "pip install -r requirements.txt\n"
    "python app.py"
)
add_rect(sl, Inches(0.4), Inches(1.65), Inches(6.0), Inches(5.3), C_CODE_BG)
add_text(sl, before_code, Inches(0.55), Inches(1.75),
         Inches(5.7), Inches(5.0), size=11, color=C_GRAY)

# ARROW
add_text(sl, "→", Inches(6.55), Inches(3.8), Inches(0.6), Inches(0.6),
         size=28, bold=True, color=C_ACCENT, align=PP_ALIGN.CENTER)

# AFTER label
add_rect(sl, Inches(7.2), Inches(1.2), Inches(5.7), Inches(0.42), C_BG_MID)
add_text(sl, "✨  AFTER — Markdown",
         Inches(7.2), Inches(1.22), Inches(5.7), Inches(0.38),
         size=13, bold=True, color=C_ACCENT2)

after_lines = [
    ("# 프로젝트 소개", True,  C_ACCENT3),
    ("",                False, C_WHITE),
    ("이 프로젝트는 **PM 대시보드**입니다.", False, C_LIGHT),
    ("",                False, C_WHITE),
    ("## 주요 기능",    True,  C_ACCENT),
    ("1. 실시간 모니터링", False, C_LIGHT),
    ("2. 데이터 시각화",  False, C_LIGHT),
    ("3. 알림 발송",      False, C_LIGHT),
    ("",                False, C_WHITE),
    ("## 설치 방법",    True,  C_ACCENT),
    ("```bash",         False, C_ACCENT2),
    ("pip install -r requirements.txt", False, C_ACCENT2),
    ("python app.py",   False, C_ACCENT2),
    ("```",             False, C_ACCENT2),
]
add_rect(sl, Inches(7.2), Inches(1.65), Inches(5.7), Inches(5.3), C_CODE_BG)
add_multiline(sl, after_lines, Inches(7.35), Inches(1.75),
              Inches(5.4), Inches(5.0), size=11)

add_rect(sl, 0, H - Inches(0.45), W, Inches(0.45), C_BG_MID)

# ══════════════════════════════════════════════════════════════
#  SLIDE 6 – 도구 에코시스템
# ══════════════════════════════════════════════════════════════
sl = blank_slide(prs)
fill_bg(sl, C_BG_DARK)
add_rect(sl, 0, 0, Inches(0.08), H, C_ACCENT3)
add_rect(sl, 0, 0, W, Inches(1.1), C_BG_MID)
add_text(sl, "도구 에코시스템", Inches(0.35), Inches(0.18),
         Inches(10), Inches(0.75), size=30, bold=True, color=C_WHITE)
add_pill(sl, "05", W - Inches(1.1), Inches(0.18),
         Inches(0.7), Inches(0.35), C_ACCENT3, size=13)

categories = [
    ("✏️ 에디터", C_ACCENT, [
        "VS Code (+ Markdown Preview)",
        "Typora (WYSIWYG)",
        "Obsidian (지식 그래프)",
        "Zed / Neovim",
    ]),
    ("🔄 변환 도구", C_ACCENT2, [
        "Pandoc (만능 변환기)",
        "MkDocs (문서 사이트)",
        "GitBook (팀 위키)",
        "Sphinx (API 문서)",
    ]),
    ("🌐 협업 플랫폼", C_ACCENT3, [
        "GitHub / GitLab README",
        "Notion (블록 에디터)",
        "Confluence (팀 위키)",
        "Slack / Discord",
    ]),
    ("🤖 AI 연동", RGBColor(0xC7, 0x7D, 0xFF), [
        "Claude · ChatGPT 응답",
        "Cursor / Copilot 주석",
        "Jupyter Notebook 셀",
        "AI 문서 자동 생성",
    ]),
]

for i, (cat_title, accent, items) in enumerate(categories):
    cx = Inches(0.35 + i * 3.27)
    cy = Inches(1.2)
    bw = Inches(3.1)
    add_rect(sl, cx, cy, bw, Inches(5.75), C_CARD)
    add_rect(sl, cx, cy, bw, Inches(0.06), accent)
    add_text(sl, cat_title, cx + Inches(0.15), cy + Inches(0.12),
             bw - Inches(0.2), Inches(0.4), size=14, bold=True, color=accent)
    for j, item in enumerate(items):
        iy = cy + Inches(0.65 + j * 1.15)
        add_rect(sl, cx + Inches(0.12), iy, bw - Inches(0.24), Inches(0.95), C_BG_MID)
        add_text(sl, item, cx + Inches(0.22), iy + Inches(0.12),
                 bw - Inches(0.35), Inches(0.7), size=12, color=C_LIGHT)

add_rect(sl, 0, H - Inches(0.45), W, Inches(0.45), C_BG_MID)

# ══════════════════════════════════════════════════════════════
#  SLIDE 7 – 이점 (Benefits) Infographic
# ══════════════════════════════════════════════════════════════
sl = blank_slide(prs)
fill_bg(sl, C_BG_DARK)
add_rect(sl, 0, 0, Inches(0.08), H, C_ACCENT)
add_rect(sl, 0, 0, W, Inches(1.1), C_BG_MID)
add_text(sl, "Markdown 도입 이점", Inches(0.35), Inches(0.18),
         Inches(10), Inches(0.75), size=30, bold=True, color=C_WHITE)
add_pill(sl, "06", W - Inches(1.1), Inches(0.18),
         Inches(0.7), Inches(0.35), C_ACCENT, size=13)

benefits = [
    ("⚡", "작성 속도 3×",
     "키보드만으로 서식 완성.\n마우스·메뉴 조작 불필요",
     C_ACCENT, "50~70% 시간 단축"),
    ("🔄", "포맷 호환성",
     "HTML·PDF·Word·PPT\n단 한 번 작성 → 다중 출력",
     C_ACCENT2, "N개 포맷 동시 지원"),
    ("👥", "협업 효율",
     "Git diff로 변경 이력 추적.\nPR 리뷰에서 문서도 관리",
     C_ACCENT3, "충돌·버전 혼선 제거"),
    ("💾", "경량 & 이식성",
     "파일 크기 수 KB 수준.\n인터넷 없이도 완전 작동",
     RGBColor(0xC7, 0x7D, 0xFF), "어디서든 열람 가능"),
    ("📚", "학습 곡선 낮음",
     "10분 학습 → 실무 적용.\n비개발자도 즉시 사용 가능",
     RGBColor(0xFF, 0x8C, 0x69), "진입 장벽 최소화"),
    ("🤖", "AI·자동화 친화",
     "LLM 응답 기본 포맷.\nCI/CD 문서 자동 생성 가능",
     RGBColor(0x40, 0xE0, 0xD0), "미래 기술 호환"),
]

positions = [
    (0, 0), (1, 0), (2, 0),
    (0, 1), (1, 1), (2, 1),
]
bw = Inches(4.1)
bh = Inches(2.6)
ox = Inches(0.35)
oy = Inches(1.2)
gx = Inches(0.15)
gy = Inches(0.12)

for (col, row), (icon, title, body, color, kpi) in zip(positions, benefits):
    cx = ox + col * (bw + gx)
    cy = oy + row * (bh + gy)
    add_rect(sl, cx, cy, bw, bh, C_CARD)
    add_rect(sl, cx, cy, bw, Inches(0.055), color)

    # KPI badge
    kpi_w = Inches(2.3)
    add_rect(sl, cx + bw - kpi_w - Inches(0.1), cy + Inches(0.12),
             kpi_w, Inches(0.28), C_BG_DARK)
    add_text(sl, kpi,
             cx + bw - kpi_w - Inches(0.08), cy + Inches(0.12),
             kpi_w, Inches(0.28), size=9, bold=True, color=color,
             align=PP_ALIGN.RIGHT)

    add_text(sl, icon, cx + Inches(0.2), cy + Inches(0.18),
             Inches(0.55), Inches(0.55), size=26)
    add_text(sl, title, cx + Inches(0.78), cy + Inches(0.18),
             bw - Inches(0.9), Inches(0.4), size=15, bold=True, color=C_WHITE)
    add_text(sl, body, cx + Inches(0.2), cy + Inches(0.75),
             bw - Inches(0.3), Inches(1.6), size=12, color=C_LIGHT)

add_rect(sl, 0, H - Inches(0.45), W, Inches(0.45), C_BG_MID)

# ══════════════════════════════════════════════════════════════
#  SLIDE 8 – 팀 적용 시나리오
# ══════════════════════════════════════════════════════════════
sl = blank_slide(prs)
fill_bg(sl, C_BG_DARK)
add_rect(sl, 0, 0, Inches(0.08), H, C_ACCENT2)
add_rect(sl, 0, 0, W, Inches(1.1), C_BG_MID)
add_text(sl, "팀 적용 시나리오", Inches(0.35), Inches(0.18),
         Inches(10), Inches(0.75), size=30, bold=True, color=C_WHITE)
add_pill(sl, "07", W - Inches(1.1), Inches(0.18),
         Inches(0.7), Inches(0.35), C_ACCENT2, size=13)

scenarios = [
    ("📋", "회의록 작성",
     "## 2026-05-26 주간 회의\n"
     "- **참석자**: 김철수, 이영희, 박민준\n"
     "- **결정사항**: API 스펙 v2 확정\n"
     "- **Action Item**: [ ] PR #42 리뷰",
     "→ 공유 즉시 서식 유지, GitHub Issues 연동"),
    ("📊", "기술 문서",
     "## API 명세\n"
     "| 엔드포인트 | 메소드 | 설명 |\n"
     "|---|---|---|\n"
     "| /api/pm | GET | PM 조회 |\n"
     "```json\n{\"status\": \"APPR\"}\n```",
     "→ Swagger 자동 생성, README 통합 관리"),
    ("✅", "스프린트 관리",
     "## Sprint 12\n"
     "- [x] 대시보드 UI 완성\n"
     "- [x] DB 쿼리 최적화\n"
     "- [ ] 배포 파이프라인 구성\n"
     "- [ ] QA 테스트",
     "→ GitHub Projects 체크리스트 자동 연동"),
]

for i, (icon, title, code, benefit) in enumerate(scenarios):
    cy = Inches(1.2 + i * 2.05)
    # Left icon circle
    c = sl.shapes.add_shape(9, Inches(0.35), cy + Inches(0.25),
                             Inches(0.8), Inches(0.8))
    c.line.color.rgb = C_ACCENT2
    c.line.width = Pt(2)
    c.fill.solid()
    c.fill.fore_color.rgb = C_CARD
    add_text(sl, icon, Inches(0.35), cy + Inches(0.27),
             Inches(0.8), Inches(0.75), size=22, align=PP_ALIGN.CENTER)

    # Title
    add_text(sl, title, Inches(1.3), cy + Inches(0.1),
             Inches(4), Inches(0.4), size=16, bold=True, color=C_WHITE)

    # Code block
    add_rect(sl, Inches(1.3), cy + Inches(0.55), Inches(5.7), Inches(1.35), C_CODE_BG)
    add_text(sl, code, Inches(1.45), cy + Inches(0.6),
             Inches(5.4), Inches(1.25), size=9.5, color=C_ACCENT2)

    # Benefit pill
    add_rect(sl, Inches(7.2), cy + Inches(0.7), Inches(5.8), Inches(0.6), C_CARD)
    add_rect(sl, Inches(7.2), cy + Inches(0.7), Inches(0.06), Inches(0.6), C_ACCENT2)
    add_text(sl, benefit, Inches(7.35), cy + Inches(0.72),
             Inches(5.5), Inches(0.55), size=12, color=C_LIGHT, italic=True)

add_rect(sl, 0, H - Inches(0.45), W, Inches(0.45), C_BG_MID)

# ══════════════════════════════════════════════════════════════
#  SLIDE 9 – 마무리 / CTA
# ══════════════════════════════════════════════════════════════
sl = blank_slide(prs)
fill_bg(sl, C_BG_DARK)

# decorative circles
for x, y, r, c in [
    (Inches(-1), Inches(-1), Inches(5), RGBColor(0x12, 0x28, 0x48)),
    (Inches(10), Inches(4.5), Inches(4), RGBColor(0x0E, 0x1E, 0x38)),
    (Inches(11.5), Inches(0.5), Inches(3), RGBColor(0x16, 0x24, 0x42)),
]:
    circ = sl.shapes.add_shape(9, x, y, r, r)
    circ.line.fill.background()
    circ.fill.solid()
    circ.fill.fore_color.rgb = c

add_rect(sl, 0, 0, Inches(0.08), H, C_ACCENT)

# Center content
gradient_bar(sl, Inches(3.5), Inches(1.1), Inches(6.33), Inches(0.07))

add_text(sl, "지금 바로 시작하세요", Inches(1.5), Inches(1.3),
         Inches(10.33), Inches(1.2), size=48, bold=True,
         color=C_WHITE, align=PP_ALIGN.CENTER)

add_text(sl,
    "Markdown 하나로 더 빠르고, 더 깔끔하고, 더 협력하는 문서 문화를 만들어 갑시다.",
    Inches(1.5), Inches(2.65), Inches(10.33), Inches(0.7),
    size=17, color=C_LIGHT, align=PP_ALIGN.CENTER)

# Three action boxes
actions = [
    ("📥", "오늘 설치", "VS Code + Markdown All\nin One 익스텐션"),
    ("📝", "첫 문서 작성", "회의록 하나를\n.md로 작성해보기"),
    ("🤝", "팀 공유", "GitHub Wiki 또는\nNotion 페이지에 업로드"),
]
for i, (icon, title, body) in enumerate(actions):
    cx = Inches(1.1 + i * 3.8)
    cy = Inches(3.6)
    bw = Inches(3.4)
    add_rect(sl, cx, cy, bw, Inches(2.3), C_CARD)
    add_rect(sl, cx, cy, bw, Inches(0.06), C_ACCENT)
    add_text(sl, icon,  cx + Inches(0.15), cy + Inches(0.12),
             Inches(0.5), Inches(0.5), size=24)
    add_text(sl, title, cx + Inches(0.7), cy + Inches(0.12),
             bw - Inches(0.8), Inches(0.45), size=16, bold=True, color=C_ACCENT)
    add_text(sl, body,  cx + Inches(0.15), cy + Inches(0.7),
             bw - Inches(0.25), Inches(1.4), size=12, color=C_LIGHT)

# Bottom divider
add_rect(sl, 0, H - Inches(0.45), W, Inches(0.45), C_BG_MID)
add_text(sl, "Q & A  |  비고: 본 자료는 Markdown으로 작성되었습니다 ✓",
         Inches(0.5), H - Inches(0.42), Inches(10), Inches(0.38),
         size=11, color=C_GRAY)

# ── Save ───────────────────────────────────────────────────────
out = "/home/user/PM-Schedule-dash_-md/Markdown_완벽가이드.pptx"
prs.save(out)
print(f"Saved → {out}")
