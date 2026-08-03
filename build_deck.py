# P.O.A 8월 공모전 임원 보고용 PPT를 생성하는 스크립트
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn

NAVY = RGBColor(0x1F, 0x3A, 0x5F)
NAVY_LIGHT = RGBColor(0xEA, 0xF0, 0xF7)
GRAY_DARK = RGBColor(0x33, 0x33, 0x33)
GRAY_ROW = RGBColor(0xF2, 0xF4, 0xF7)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
FONT = "맑은 고딕"

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)
MARGIN_X = Inches(0.9)
TITLE_TOP = Inches(0.5)

prs = Presentation()
prs.slide_width = SLIDE_W
prs.slide_height = SLIDE_H
BLANK = prs.slide_layouts[6]


def add_slide():
    return prs.slides.add_slide(BLANK)


def set_font(run, size=14, bold=False, color=GRAY_DARK, name=FONT):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = name
    rPr = run._r.get_or_add_rPr()
    ea = rPr.makeelement(qn("a:ea"), {"typeface": name})
    rPr.append(ea)


def add_title(slide, text, kicker=None):
    if kicker:
        box = slide.shapes.add_textbox(MARGIN_X, Inches(0.25), Inches(8), Inches(0.35))
        p = box.text_frame.paragraphs[0]
        r = p.add_run()
        r.text = kicker
        set_font(r, size=12, bold=True, color=NAVY)
    box = slide.shapes.add_textbox(MARGIN_X, TITLE_TOP, Inches(11.5), Inches(0.7))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = text
    set_font(r, size=28, bold=True, color=NAVY)
    # 언더라인 바
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, MARGIN_X, Inches(1.15), Inches(1.1), Pt(3))
    bar.fill.solid()
    bar.fill.fore_color.rgb = NAVY
    bar.line.fill.background()
    return Inches(1.4)  # 본문 시작 y


def add_bullets(slide, items, x, y, w, h, size=15, gap_after=6):
    box = slide.shapes.add_textbox(x, y, w, h)
    tf = box.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(gap_after)
        if isinstance(item, tuple):
            head, body = item
            r1 = p.add_run()
            r1.text = f"{head}  "
            set_font(r1, size=size, bold=True, color=NAVY)
            r2 = p.add_run()
            r2.text = body
            set_font(r2, size=size, bold=False, color=GRAY_DARK)
        else:
            r = p.add_run()
            r.text = f"•  {item}"
            set_font(r, size=size, bold=False, color=GRAY_DARK)
    return box


def add_box(slide, text, x, y, w, h, fill=NAVY_LIGHT, text_color=NAVY, size=14, bold=True, align=PP_ALIGN.LEFT):
    shp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h)
    shp.fill.solid()
    shp.fill.fore_color.rgb = fill
    shp.line.fill.background()
    shp.adjustments[0] = 0.06
    tf = shp.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.2)
    tf.margin_right = Inches(0.2)
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = text
    set_font(r, size=size, bold=bold, color=text_color)
    return shp


def add_table(slide, headers, rows, x, y, w, h, col_widths=None):
    n_rows, n_cols = len(rows) + 1, len(headers)
    gtable = slide.shapes.add_table(n_rows, n_cols, x, y, w, h).table
    if col_widths:
        for i, cw in enumerate(col_widths):
            gtable.columns[i].width = cw
    for j, htext in enumerate(headers):
        cell = gtable.cell(0, j)
        cell.text = ""
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = htext
        set_font(r, size=13, bold=True, color=WHITE)
        cell.fill.solid()
        cell.fill.fore_color.rgb = NAVY
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    for i, row in enumerate(rows, start=1):
        for j, val in enumerate(row):
            cell = gtable.cell(i, j)
            cell.text = ""
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if j == 0 else PP_ALIGN.LEFT
            r = p.add_run()
            r.text = val
            set_font(r, size=12.5, bold=(j == 0), color=NAVY if j == 0 else GRAY_DARK)
            cell.fill.solid()
            cell.fill.fore_color.rgb = GRAY_ROW if i % 2 == 0 else WHITE
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.12)
            cell.margin_right = Inches(0.12)
    return gtable


def footer(slide, text):
    box = slide.shapes.add_textbox(MARGIN_X, Inches(7.05), Inches(11.5), Inches(0.3))
    p = box.text_frame.paragraphs[0]
    r = p.add_run()
    r.text = text
    set_font(r, size=10, bold=False, color=RGBColor(0x99, 0x99, 0x99))


# ── 1. 표지 ──────────────────────────────────────────────
s = add_slide()
bg = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_W, SLIDE_H)
bg.fill.solid()
bg.fill.fore_color.rgb = WHITE
bg.line.fill.background()
bg.shadow.inherit = False

bar = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(0.25), SLIDE_H)
bar.fill.solid()
bar.fill.fore_color.rgb = NAVY
bar.line.fill.background()

box = s.shapes.add_textbox(Inches(1.1), Inches(2.0), Inches(11), Inches(0.5))
p = box.text_frame.paragraphs[0]
r = p.add_run()
r.text = "P.O.A · Person Of AX"
set_font(r, size=16, bold=True, color=NAVY)

box = s.shapes.add_textbox(Inches(1.1), Inches(2.5), Inches(11), Inches(1.3))
tf = box.text_frame
tf.word_wrap = True
p = tf.paragraphs[0]
r = p.add_run()
r.text = "8월 공모전 — 나만의 Skill"
set_font(r, size=40, bold=True, color=NAVY)

box = s.shapes.add_textbox(Inches(1.1), Inches(4.0), Inches(11), Inches(0.6))
p = box.text_frame.paragraphs[0]
r = p.add_run()
r.text = "Of the One, By the Skill, For the All"
set_font(r, size=20, bold=True, color=GRAY_DARK)

box = s.shapes.add_textbox(Inches(1.1), Inches(4.55), Inches(11), Inches(0.5))
p = box.text_frame.paragraphs[0]
r = p.add_run()
r.text = "한 사람의 스킬, 모두의 자산으로"
set_font(r, size=15, bold=False, color=RGBColor(0x66, 0x66, 0x66))

box = s.shapes.add_textbox(Inches(1.1), Inches(6.6), Inches(11), Inches(0.4))
p = box.text_frame.paragraphs[0]
r = p.add_run()
r.text = "2026. 08  ·  임원 보고"
set_font(r, size=12, bold=False, color=RGBColor(0x99, 0x99, 0x99))

# ── 2. 주제 및 목적 ──────────────────────────────────────
s = add_slide()
y0 = add_title(s, "8월 POA 주제 및 목적", kicker="01")

add_box(s, "주제 :  나만의 Skill 만들기 — 재사용 가능한 AI 업무 도구 제작·공유",
        MARGIN_X, y0, Inches(11.5), Inches(0.6), size=15)

add_bullets(s, [
    ("목적 ①", "업무 효율화·자동화 사례를 조직 전반으로 확산"),
    ("목적 ②", "개인의 AI 활용 노하우를 재사용 가능한 조직 자산으로 전환"),
    ("목적 ③", "실제로 반복 사용되는 검증된 Skill 발굴"),
], MARGIN_X, Inches(2.25), Inches(11.5), Inches(1.9), size=16, gap_after=10)

add_box(s, "핵심 원칙 :  재현 가능성 — 남이 제출물만 받아 그대로 따라 해서 같은 결과를 낼 수 있어야 Skill로 인정",
        MARGIN_X, Inches(4.35), Inches(11.5), Inches(0.7), size=14.5)

box = s.shapes.add_textbox(MARGIN_X, Inches(5.35), Inches(11.5), Inches(0.9))
tf = box.text_frame
tf.word_wrap = True
p = tf.paragraphs[0]
r = p.add_run()
r.text = "출품 범위는 업무 관련 A~G 7개 카테고리로 제한 (데이터 분석·시각화 / 문서 작성 / 자동화 워크플로우 / 정보 검색 / 회의·커뮤니케이션 / 개발 보조 / 기타)"
set_font(r, size=13, bold=False, color=GRAY_DARK)
p2 = tf.add_paragraph()
p2.space_before = Pt(6)
r2 = p2.add_run()
r2.text = "2달차 주제 — 1달차 자유주제로 AI 활용에 익숙해진 이후 심화 단계로 진행"
set_font(r2, size=13, bold=False, color=RGBColor(0x66, 0x66, 0x66))

footer(s, "P.O.A 8월 공모전")

# ── 3. 슬로건 최종 후보 ──────────────────────────────────
s = add_slide()
y0 = add_title(s, "8월 POA 슬로건 최종 후보", kicker="02")

add_box(s, "권장안 ⭐   Of the One, By the Skill, For the All",
        MARGIN_X, y0, Inches(11.5), Inches(0.7), fill=NAVY, text_color=WHITE, size=18)
box = s.shapes.add_textbox(MARGIN_X + Inches(0.2), y0 + Inches(0.78), Inches(11), Inches(0.4))
p = box.text_frame.paragraphs[0]
r = p.add_run()
r.text = "한 사람의 스킬, 모두의 자산으로   —   링컨의 게티즈버그 연설 구조를 차용, 재사용·확산 취지를 재치 있게 전달"
set_font(r, size=13, bold=False, color=GRAY_DARK)

others = [
    "Make Once, Use Everyone",
    "From One, For All",
    "From Me to We",
    "Made by One, Used by All",
]
box = s.shapes.add_textbox(MARGIN_X, Inches(3.6), Inches(11.5), Inches(0.35))
p = box.text_frame.paragraphs[0]
r = p.add_run()
r.text = "그 외 후보"
set_font(r, size=13, bold=True, color=NAVY)

col_w = Inches(2.72)
gap = Inches(0.13)
x = MARGIN_X
for text in others:
    add_box(s, text, x, Inches(4.05), col_w, Inches(1.1), fill=NAVY_LIGHT, text_color=NAVY, size=13.5, bold=True, align=PP_ALIGN.CENTER)
    x = x + col_w + gap

footer(s, "P.O.A 8월 공모전")

# ── 4. 제출물 및 지원 형식 ──────────────────────────────
s = add_slide()
y0 = add_title(s, "제출물 및 지원 형식", kicker="03")

headers = ["구분", "파일", "지원 형식", "내용"]
rows = [
    ["A", "Skill 원본", ".md / .txt / GitHub Link", "시스템 프롬프트·프롬프트팩·코드 전문"],
    ["B", "평가 프롬포트.md", ".md", "참여자가 평가 프롬포트를 직접 실행한 결과물"],
    ["C", "사용 가이드", ".pptx / .pdf / .docx / .txt", "3장(3섹션): 개요 → 사용법 → 성과(필수)"],
    ["D", "대표 이미지", ".png / .jpeg", "전시·투표용 표지 (자유 생성, AI 활용 가능)"],
]
add_table(s, headers, rows, MARGIN_X, y0, Inches(11.5), Inches(3.0),
          col_widths=[Inches(0.9), Inches(2.4), Inches(3.3), Inches(4.9)])

box = s.shapes.add_textbox(MARGIN_X, Inches(5.35), Inches(11.5), Inches(0.9))
tf = box.text_frame
tf.word_wrap = True
p = tf.paragraphs[0]
r = p.add_run()
r.text = "핵심 : Skill 원본(A)은 텍스트 이식 필수 — 링크만 단독 제출 불가. 사용 가이드(C)는 성과 섹션 누락 시 반려."
set_font(r, size=13.5, bold=False, color=GRAY_DARK)

footer(s, "P.O.A 8월 공모전")

# ── 5. 심사 프로세스 ─────────────────────────────────────
s = add_slide()
y0 = add_title(s, "심사 프로세스", kicker="04")

steps = ["참여자 셀프 평가\n(평가 프롬포트 실행)", "4파일 제출\n(A·B·C·D)", "AI 3사 채점\n(Claude·GPT·Gemini)", "점수 평균 →\n최종 순위"]
col_w = Inches(2.6)
gap = Inches(0.28)
x = MARGIN_X
for i, step in enumerate(steps):
    shp = add_box(s, step, x, y0, col_w, Inches(1.0), fill=NAVY_LIGHT, text_color=NAVY, size=13.5, bold=True, align=PP_ALIGN.CENTER)
    x2 = x + col_w
    if i < len(steps) - 1:
        arrow = s.shapes.add_textbox(x2, y0 + Inches(0.28), gap, Inches(0.45))
        p = arrow.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = "→"
        set_font(r, size=20, bold=True, color=NAVY)
    x = x2 + gap

box = s.shapes.add_textbox(MARGIN_X, Inches(3.0), Inches(11.5), Inches(0.35))
p = box.text_frame.paragraphs[0]
r = p.add_run()
r.text = "공정성 확보 장치"
set_font(r, size=15, bold=True, color=NAVY)

add_bullets(s, [
    "심사 AI가 Skill을 직접 실행해 재현 여부를 실측 — 자기 신고 서술이 아닌 실행 결과로 채점",
    "모든 채점 항목은 제출 자료(또는 실행 결과)의 근거를 인용한 뒤 점수 부여 — 근거 없는 채점 무효",
    "제출물에 정보가 없으면(미기재) 해당 세부항목 0점 처리 — 추측 채점 금지",
    "Claude·GPT·Gemini 3사 총점 차이가 15점을 넘으면 자동 평균 대신 사람이 재검토",
], MARGIN_X, Inches(3.4), Inches(11.5), Inches(2.6), size=14, gap_after=8)

footer(s, "P.O.A 8월 공모전")

# ── 6. 채점 기준 ─────────────────────────────────────────
s = add_slide()
y0 = add_title(s, "채점 기준 (100점)", kicker="05")

headers = ["항목", "배점", "핵심 질문"]
rows = [
    ["재사용성", "25", "심사 AI가 직접 실행했을 때 같은 결과가 재현되나"],
    ["임팩트", "25", "시간 절감·품질 개선이 정량으로 증명됐나"],
    ["범용성", "15", "그룹원 다수가 공통으로 쓸 수 있나"],
    ["완성도", "20", "사용 가이드대로 실제로 재현되나"],
    ["창의성", "15", "문제 발굴과 해법이 참신한가"],
]
add_table(s, headers, rows, MARGIN_X, y0, Inches(11.5), Inches(2.9),
          col_widths=[Inches(2.5), Inches(1.5), Inches(7.5)])

add_box(s, "배점 합계  100점   —   재사용성·임팩트에 가장 높은 가중치(각 25점) 부여",
        MARGIN_X, Inches(4.8), Inches(11.5), Inches(0.6), size=14.5)

footer(s, "P.O.A 8월 공모전")

# ── 7. 기대효과 (클로징) ─────────────────────────────────
s = add_slide()
y0 = add_title(s, "기대 효과", kicker="06")

add_bullets(s, [
    ("확산", "우수 Skill을 사내 배포 채널에 공개, 조직 전체가 즉시 재사용"),
    ("전환", "개인의 AI 활용 역량이 조직의 표준 업무 도구로 승격"),
    ("문화", "AX(AI Transformation) 활용 문화의 자발적 확산 계기 마련"),
], MARGIN_X, y0, Inches(11.5), Inches(2.2), size=17, gap_after=14)

bg2 = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, Inches(5.6), SLIDE_W, Inches(1.9))
bg2.fill.solid()
bg2.fill.fore_color.rgb = NAVY
bg2.line.fill.background()
box = s.shapes.add_textbox(Inches(0), Inches(6.0), SLIDE_W, Inches(0.6))
tf = box.text_frame
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "Of the One, By the Skill, For the All"
set_font(r, size=22, bold=True, color=WHITE)
box2 = s.shapes.add_textbox(Inches(0), Inches(6.6), SLIDE_W, Inches(0.5))
tf2 = box2.text_frame
p2 = tf2.paragraphs[0]
p2.alignment = PP_ALIGN.CENTER
r2 = p2.add_run()
r2.text = "한 사람의 스킬, 모두의 자산으로"
set_font(r2, size=14, bold=False, color=RGBColor(0xCC, 0xD6, 0xE2))

prs.save("D:/AX/POA/POA_8월_공모전_임원보고.pptx")
print("생성 완료: D:/AX/POA/POA_8월_공모전_임원보고.pptx")

# ── self-check ───────────────────────────────────────────
check = Presentation("D:/AX/POA/POA_8월_공모전_임원보고.pptx")
slide_count = len(check.slides._sldIdLst)
assert slide_count == 7, f"슬라이드 수 불일치: {slide_count}"
print(f"검증 통과: 슬라이드 {slide_count}장")
