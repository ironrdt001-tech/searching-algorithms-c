import os
import sys
import json
import math
import zipfile
import shutil
import lxml.etree as ET
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE

# -------------------------------------------------------------
# 1. LOAD VERIFIED BENCHMARK & TEST DATA
# -------------------------------------------------------------
with open("measured_data.json", "r") as f:
    bench_data = json.load(f)

benchmarks = {b["n"]: b for b in bench_data["benchmarks"]}
small_n_data = {s["n"]: s for s in bench_data["crossover_small_n"]}
test_cases_1000 = {tc["name"]: tc for tc in bench_data["test_cases_1000"]}
REP_COUNT = bench_data.get("repetition_count", 100000)

def calc_comp(n):
    lin = n
    bin_comp = math.floor(math.log2(n)) + 1
    ratio = lin / bin_comp
    pct = ((lin - bin_comp) / lin) * 100.0
    return lin, bin_comp, ratio, pct

# Average case ratio at N=10,000
N_SCORE = 10000
avg_lin = (N_SCORE + 1) / 2.0
avg_bin = math.log2(N_SCORE) - 1.0
avg_ratio = avg_lin / avg_bin  # ~406.95 -> 407x

# -------------------------------------------------------------
# 2. DESIGN SYSTEM TOKENS (Strict 3 Accents, Charcoal Black)
# -------------------------------------------------------------
BG_COLOR       = RGBColor(0x11, 0x11, 0x13)  # #111113 Charcoal Black
PANEL_COLOR    = RGBColor(0x1C, 0x1C, 0x20)  # #1C1C20 Surface Panel
HAIRLINE_COLOR = RGBColor(0x2A, 0x2A, 0x30)  # #2A2A30 Subtle Hairline
TEXT_COLOR     = RGBColor(0xF2, 0xF2, 0xF2)  # #F2F2F2 Primary Text
MUTED_COLOR    = RGBColor(0x8A, 0x8A, 0x93)  # #8A8A93 Secondary Muted
DIM_COLOR      = RGBColor(0x26, 0x26, 0x2C)  # #26262C Eliminated / Inactive

ACCENT_LIN     = RGBColor(0xFF, 0x5B, 0x3A)  # #FF5B3A Ember Orange (Linear)
ACCENT_BIN     = RGBColor(0x2D, 0xD4, 0xFF)  # #2DD4FF Electric Cyan (Binary)
ACCENT_SUCCESS = RGBColor(0x7C, 0xFF, 0x9B)  # #7CFF9B Emerald Green (Found / Win)

ACCENT_LIN_DIM = RGBColor(0x55, 0x22, 0x18)
ACCENT_BIN_DIM = RGBColor(0x10, 0x40, 0x50)

FONT_HEAD = "Montserrat"
FONT_BODY = "Inter"
FONT_CODE = "Consolas"

TEAM_REGS = "AP26110200118   |   AP26110200076   |   AP26110200117"

# 16:9 Widescreen dimensions
SLIDE_WIDTH  = Inches(13.333)
SLIDE_HEIGHT = Inches(7.50)

prs = Presentation()
prs.slide_width  = SLIDE_WIDTH
prs.slide_height = SLIDE_HEIGHT
blank_layout = prs.slide_layouts[6]

TOTAL_SLIDES_PLANNED = 32

# -------------------------------------------------------------
# 3. CORE DRAWING HELPERS
# -------------------------------------------------------------
def set_bg(slide):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = BG_COLOR

def add_notes(slide, notes):
    tf = slide.notes_slide.notes_text_frame
    tf.text = notes

def add_box(slide, name, left, top, width, height, fill_color, border_color=None, border_width=1):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.name = name
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if border_color:
        shape.line.color.rgb = border_color
        shape.line.width = Pt(border_width)
    else:
        shape.line.fill.background()
    return shape

def add_text(slide, name, left, top, width, height, text, font_size, font_color, bold=False, align=PP_ALIGN.LEFT, font_name=FONT_HEAD):
    tx = slide.shapes.add_textbox(left, top, width, height)
    tx.name = name
    tf = tx.text_frame
    tf.word_wrap = False
    tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = str(text)
    run.font.name = font_name
    run.font.size = Pt(font_size)
    run.font.color.rgb = font_color
    run.font.bold = bold
    return tx

def add_progress_and_tag(slide, slide_num, section_tag=""):
    # Persistent bottom progress bar
    pw = Inches(11.333 * (slide_num / float(TOTAL_SLIDES_PLANNED)))
    add_box(slide, "!!Progress", Inches(1.0), Inches(7.30), pw, Inches(0.04), ACCENT_BIN)

    # Persistent section tag
    if section_tag:
        add_text(slide, "!!SectionTag", Inches(1.0), Inches(0.4), Inches(4.5), Inches(0.3), section_tag, 13, MUTED_COLOR, True, PP_ALIGN.LEFT, FONT_CODE)

def add_header(slide, title, subtitle="", section_tag=""):
    add_text(slide, "!!Title", Inches(1.0), Inches(0.7), Inches(11.333), Inches(0.6), title, 36, TEXT_COLOR, True)
    if subtitle:
        add_text(slide, "!!Subtitle", Inches(1.0), Inches(1.3), Inches(11.333), Inches(0.4), subtitle, 18, MUTED_COLOR, False, font_name=FONT_BODY)

def add_code_panel(slide, name, left, top, width, height, lines, active_line_idx):
    box = add_box(slide, name, left, top, width, height, PANEL_COLOR, HAIRLINE_COLOR, 1)
    tx = slide.shapes.add_textbox(left + Inches(0.3), top + Inches(0.25), width - Inches(0.6), height - Inches(0.5))
    tx.name = name + "_text"
    tf = tx.text_frame
    tf.word_wrap = False
    tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        run = p.add_run()
        run.text = line
        run.font.name = FONT_CODE
        run.font.size = Pt(18)
        if idx == active_line_idx:
            run.font.color.rgb = ACCENT_SUCCESS if "return" in line else ACCENT_BIN if "mid" in line else ACCENT_LIN
            run.font.bold = True
        else:
            run.font.color.rgb = MUTED_COLOR
            run.font.bold = False
    return box

print("Base definitions and tokens loaded successfully.")
# -------------------------------------------------------------
# SLIDE 1: HERO
# -------------------------------------------------------------
s1 = prs.slides.add_slide(blank_layout)
set_bg(s1)
add_progress_and_tag(s1, 1, "")
add_text(s1, "!!WordLinear", Inches(1.0), Inches(2.2), Inches(5.0), Inches(1.8), "LINEAR", 90, ACCENT_LIN, True, PP_ALIGN.RIGHT)
add_text(s1, "!!WordVS", Inches(6.1), Inches(2.7), Inches(1.2), Inches(1.0), "VS", 36, MUTED_COLOR, True, PP_ALIGN.CENTER)
add_text(s1, "!!WordBinary", Inches(7.0), Inches(2.2), Inches(5.933), Inches(1.8), "BINARY", 90, ACCENT_BIN, True, PP_ALIGN.LEFT)
add_text(s1, "!!Subhero", Inches(1.0), Inches(4.3), Inches(11.333), Inches(0.6), "SEARCH ALGORITHM PERFORMANCE BENCHMARK IN C", 20, MUTED_COLOR, False, PP_ALIGN.CENTER, FONT_BODY)
add_text(s1, "!!TeamReg", Inches(1.0), Inches(6.3), Inches(11.333), Inches(0.5), TEAM_REGS, 14, DIM_COLOR, False, PP_ALIGN.CENTER, FONT_CODE)
add_notes(s1, "Good morning. In this research project, we empirically analyze and compare Linear Search and Binary Search in C across varying array sizes from 100 to 10,000 elements. We measure both discrete hardware comparison operations and exact CPU execution durations across 100,000 repetitions. Our objective is to determine the precise operational crossover points where algorithmic theory meets real-world execution.")

# -------------------------------------------------------------
# SLIDE 2: THE CORE QUESTION
# -------------------------------------------------------------
s2 = prs.slides.add_slide(blank_layout)
set_bg(s2)
add_progress_and_tag(s2, 2, "")
add_text(s2, "!!WordLinear", Inches(1.0), Inches(0.6), Inches(3.0), Inches(0.6), "LINEAR", 28, ACCENT_LIN_DIM, True, PP_ALIGN.LEFT)
add_text(s2, "!!WordBinary", Inches(9.333), Inches(0.6), Inches(3.0), Inches(0.6), "BINARY", 28, ACCENT_BIN_DIM, True, PP_ALIGN.RIGHT)
add_text(s2, "!!Question", Inches(1.0), Inches(2.6), Inches(11.333), Inches(1.2), "WHEN DOES HALVING WIN?", 64, TEXT_COLOR, True, PP_ALIGN.CENTER)
add_text(s2, "!!QuestionSub", Inches(1.0), Inches(4.1), Inches(11.333), Inches(0.8), "Empirical limits of divide-and-conquer in memory.", 22, MUTED_COLOR, False, PP_ALIGN.CENTER, FONT_BODY)
add_notes(s2, "While Big-O notation teaches us that logarithmic time always dominates linear time asymptotically, practical computer systems introduce memory hierarchies, cache lines, and branch prediction. We ask a fundamental question: under what concrete data distributions and array sizes does binary search truly outperform linear search, and when does sequential access hold the advantage?")

# -------------------------------------------------------------
# SLIDE 3: ROADMAP OVERVIEW
# -------------------------------------------------------------
s3 = prs.slides.add_slide(blank_layout)
set_bg(s3)
add_progress_and_tag(s3, 3, "")
add_text(s3, "!!WordLinear", Inches(1.0), Inches(0.6), Inches(3.0), Inches(0.6), "LINEAR", 28, ACCENT_LIN_DIM, True, PP_ALIGN.LEFT)
add_text(s3, "!!WordBinary", Inches(9.333), Inches(0.6), Inches(3.0), Inches(0.6), "BINARY", 28, ACCENT_BIN_DIM, True, PP_ALIGN.RIGHT)
add_text(s3, "!!OverviewTitle", Inches(1.0), Inches(1.2), Inches(11.333), Inches(0.6), "AGENDA", 18, MUTED_COLOR, True, PP_ALIGN.LEFT, FONT_BODY)

tile_w = Inches(2.65)
tile_h = Inches(3.8)
tile_y = Inches(2.0)
add_box(s3, "!!Zoom1", Inches(1.0), tile_y, tile_w, tile_h, PANEL_COLOR, HAIRLINE_COLOR, 1)
add_text(s3, "!!Zoom1_title", Inches(1.2), tile_y + Inches(0.4), tile_w - Inches(0.4), Inches(0.5), "01", 36, ACCENT_LIN, True)
add_text(s3, "!!Zoom1_desc", Inches(1.2), tile_y + Inches(1.1), tile_w - Inches(0.4), Inches(1.5), "ALGORITHMS\n\n16-element trace & core C loops", 20, TEXT_COLOR, True, font_name=FONT_BODY)

add_box(s3, "!!Zoom2", Inches(3.9), tile_y, tile_w, tile_h, PANEL_COLOR, HAIRLINE_COLOR, 1)
add_text(s3, "!!Zoom2_title", Inches(4.1), tile_y + Inches(0.4), tile_w - Inches(0.4), Inches(0.5), "02", 36, ACCENT_BIN, True)
add_text(s3, "!!Zoom2_desc", Inches(4.1), tile_y + Inches(1.1), tile_w - Inches(0.4), Inches(1.5), "THE RACE\n\nSide-by-side run & 14-step halving", 20, TEXT_COLOR, True, font_name=FONT_BODY)

add_box(s3, "!!Zoom3", Inches(6.8), tile_y, tile_w, tile_h, PANEL_COLOR, HAIRLINE_COLOR, 1)
add_text(s3, "!!Zoom3_title", Inches(7.0), tile_y + Inches(0.4), tile_w - Inches(0.4), Inches(0.5), "03", 36, TEXT_COLOR, True)
add_text(s3, "!!Zoom3_desc", Inches(7.0), tile_y + Inches(1.1), tile_w - Inches(0.4), Inches(1.5), "BENCHMARKS\n\nInteractive input slider & CPU clock", 20, TEXT_COLOR, True, font_name=FONT_BODY)

add_box(s3, "!!Zoom4", Inches(9.7), tile_y, tile_w, tile_h, PANEL_COLOR, HAIRLINE_COLOR, 1)
add_text(s3, "!!Zoom4_title", Inches(9.9), tile_y + Inches(0.4), tile_w - Inches(0.4), Inches(0.5), "04", 36, ACCENT_SUCCESS, True)
add_text(s3, "!!Zoom4_desc", Inches(9.9), tile_y + Inches(1.1), tile_w - Inches(0.4), Inches(1.5), "VERDICT\n\nScoreboard & sorting trade-offs", 20, TEXT_COLOR, True, font_name=FONT_BODY)

add_notes(s3, "Our presentation is organized into four main sections. First, we examine the inner loop mechanics of both search algorithms on a shared sixteen-element dataset. Second, we stage a head-to-head race to visualize the halving cascade. Third, we present our empirical benchmark suite measuring operations and runtime across 100,000 repetitions. Finally, we conclude with our architecture scoreboard and design verdict.")

# -------------------------------------------------------------
# HELPER: DRAW 16 ARRAY CELLS
# -------------------------------------------------------------
def draw_16_cells(slide, active_indices=[], found_index=None, dim_indices=[], pointer_pos=None, pointer_label="PTR"):
    start_x = Inches(1.0)
    y = Inches(2.2)
    w = Inches(0.65)
    h = Inches(0.8)
    gap = Inches(0.06)

    for i in range(16):
        val = str(i + 1)
        name = f"!!Cell{i+1}"
        cx = start_x + i * (w + gap)

        if i == found_index:
            fill = ACCENT_SUCCESS
            border = ACCENT_SUCCESS
            tcolor = RGBColor(0x0D, 0x0E, 0x11)
        elif i in active_indices:
            fill = ACCENT_LIN if pointer_label.startswith("STEP") or pointer_label == "FOUND" else ACCENT_BIN
            border = fill
            tcolor = RGBColor(0x0D, 0x0E, 0x11)
        elif i in dim_indices:
            fill = DIM_COLOR
            border = HAIRLINE_COLOR
            tcolor = MUTED_COLOR
        else:
            fill = PANEL_COLOR
            border = HAIRLINE_COLOR
            tcolor = TEXT_COLOR

        add_box(slide, name, cx, y, w, h, fill, border, 1)
        add_text(slide, f"{name}_txt", cx, y + Inches(0.18), w, Inches(0.4), val, 20, tcolor, True, PP_ALIGN.CENTER, FONT_CODE)

    if pointer_pos is not None:
        px = start_x + pointer_pos * (w + gap)
        ptr_color = ACCENT_SUCCESS if pointer_pos == found_index else ACCENT_LIN
        add_box(slide, "!!Pointer", px, y - Inches(0.4), w, Inches(0.3), ptr_color)
        add_text(slide, "!!PointerLabel", px, y - Inches(0.4), w, Inches(0.3), pointer_label, 12, RGBColor(0x0D, 0x0E, 0x11), True, PP_ALIGN.CENTER, FONT_CODE)

# -------------------------------------------------------------
# SLIDES 4-6: LINEAR SEARCH TRACE
# -------------------------------------------------------------
lin_code = [
    "for (i = 0; i < n; i++) {",
    "    *comparisons += 1;",
    "    if (arr[i] == target)",
    "        return i;",
    "}"
]

# Slide 4: Step 1
s4 = prs.slides.add_slide(blank_layout)
set_bg(s4)
add_progress_and_tag(s4, 4, "01 / ALGORITHMS")
add_header(s4, "LINEAR SEARCH", "Step 1: sequential scan begins at index 0")
add_text(s4, "!!ArrayLabel", Inches(1.0), Inches(1.7), Inches(11.333), Inches(0.4), "A = [ 1 .. 16 ]   |   Target = 11", 16, MUTED_COLOR, False, PP_ALIGN.LEFT, FONT_CODE)
draw_16_cells(s4, active_indices=[0], found_index=None, dim_indices=[], pointer_pos=0, pointer_label="STEP 1")
add_code_panel(s4, "!!CodePanel", Inches(1.0), Inches(3.6), Inches(6.8), Inches(2.8), lin_code, 1)
add_text(s4, "!!CounterLinear", Inches(8.5), Inches(3.6), Inches(3.8), Inches(1.4), "1", 96, ACCENT_LIN, True, PP_ALIGN.LEFT)
add_text(s4, "!!CounterLabel", Inches(8.5), Inches(5.2), Inches(3.8), Inches(0.5), "COMPARISON", 18, MUTED_COLOR, True, PP_ALIGN.LEFT, FONT_BODY)
add_notes(s4, "Linear search evaluates array elements sequentially starting from index zero. At step one, the pointer inspects element one and increments our comparison accumulator. Since one does not match our target eleven, the search must continue to the next position across 100,000 benchmark repetitions.")

# Slide 5: Step 6
s5 = prs.slides.add_slide(blank_layout)
set_bg(s5)
add_progress_and_tag(s5, 5, "01 / ALGORITHMS")
add_header(s5, "LINEAR SEARCH", "Step 6: iterating sequentially through memory")
add_text(s5, "!!ArrayLabel", Inches(1.0), Inches(1.7), Inches(11.333), Inches(0.4), "A = [ 1 .. 16 ]   |   Target = 11", 16, MUTED_COLOR, False, PP_ALIGN.LEFT, FONT_CODE)
draw_16_cells(s5, active_indices=[5], found_index=None, dim_indices=list(range(5)), pointer_pos=5, pointer_label="STEP 6")
add_code_panel(s5, "!!CodePanel", Inches(1.0), Inches(3.6), Inches(6.8), Inches(2.8), lin_code, 1)
add_text(s5, "!!CounterLinear", Inches(8.5), Inches(3.6), Inches(3.8), Inches(1.4), "6", 96, ACCENT_LIN, True, PP_ALIGN.LEFT)
add_text(s5, "!!CounterLabel", Inches(8.5), Inches(5.2), Inches(3.8), Inches(0.5), "COMPARISONS", 18, MUTED_COLOR, True, PP_ALIGN.LEFT, FONT_BODY)
add_notes(s5, "By the sixth iteration, the pointer has scanned six consecutive memory locations. Each step requires a separate comparison and memory access. In the average case, linear search will inspect half the dataset before encountering the target.")

# Slide 6: Step 11 (Found)
s6 = prs.slides.add_slide(blank_layout)
set_bg(s6)
add_progress_and_tag(s6, 6, "01 / ALGORITHMS")
add_header(s6, "LINEAR SEARCH", "Target 11 resolved in 11 comparisons")
add_text(s6, "!!ArrayLabel", Inches(1.0), Inches(1.7), Inches(11.333), Inches(0.4), "A = [ 1 .. 16 ]   |   Target = 11", 16, MUTED_COLOR, False, PP_ALIGN.LEFT, FONT_CODE)
draw_16_cells(s6, active_indices=[], found_index=10, dim_indices=list(range(10)), pointer_pos=10, pointer_label="FOUND")
add_code_panel(s6, "!!CodePanel", Inches(1.0), Inches(3.6), Inches(6.8), Inches(2.8), lin_code, 3)
add_text(s6, "!!CounterLinear", Inches(8.5), Inches(3.6), Inches(3.8), Inches(1.4), "11", 96, ACCENT_SUCCESS, True, PP_ALIGN.LEFT)
add_text(s6, "!!CounterLabel", Inches(8.5), Inches(5.2), Inches(3.8), Inches(0.5), "COMPARISONS (O(N))", 18, ACCENT_SUCCESS, True, PP_ALIGN.LEFT, FONT_BODY)
add_notes(s6, "At the eleventh comparison, element eleven matches our target. Linear search terminates and returns index ten. In total, finding element eleven in a sixteen-element array required eleven sequential comparisons, illustrating direct O(N) dependency.")

# -------------------------------------------------------------
# SLIDES 7-10: BINARY SEARCH TRACE
# -------------------------------------------------------------
bin_code = [
    "while (low <= high) {",
    "    mid = (low + high) / 2;",
    "    if (arr[mid] == target) return mid;",
    "    else if (arr[mid] < target) low = mid + 1;",
    "    else high = mid - 1;",
    "}"
]

def draw_binary_cells(slide, low_idx, mid_idx, high_idx, dim_indices=[], found=False):
    start_x = Inches(1.0)
    y = Inches(2.2)
    w = Inches(0.65)
    h = Inches(0.8)
    gap = Inches(0.06)

    for i in range(16):
        val = str(i + 1)
        name = f"!!Cell{i+1}"
        cx = start_x + i * (w + gap)

        if found and i == mid_idx:
            fill = ACCENT_SUCCESS
            border = ACCENT_SUCCESS
            tcolor = RGBColor(0x0D, 0x0E, 0x11)
        elif i == mid_idx:
            fill = ACCENT_BIN
            border = ACCENT_BIN
            tcolor = RGBColor(0x0D, 0x0E, 0x11)
        elif i in dim_indices:
            fill = DIM_COLOR
            border = HAIRLINE_COLOR
            tcolor = MUTED_COLOR
        else:
            fill = PANEL_COLOR
            border = HAIRLINE_COLOR
            tcolor = TEXT_COLOR

        add_box(slide, name, cx, y, w, h, fill, border, 1)
        add_text(slide, f"{name}_txt", cx, y + Inches(0.18), w, Inches(0.4), val, 20, tcolor, True, PP_ALIGN.CENTER, FONT_CODE)

    lx = start_x + low_idx * (w + gap)
    add_box(slide, "!!Low", lx, y - Inches(0.4), w, Inches(0.3), ACCENT_BIN_DIM)
    add_text(slide, "!!LowLabel", lx, y - Inches(0.4), w, Inches(0.3), "LOW", 11, TEXT_COLOR, True, PP_ALIGN.CENTER, FONT_CODE)

    mx = start_x + mid_idx * (w + gap)
    mid_color = ACCENT_SUCCESS if found else ACCENT_BIN
    add_box(slide, "!!Mid", mx, y + h + Inches(0.1), w, Inches(0.3), mid_color)
    add_text(slide, "!!MidLabel", mx, y + h + Inches(0.1), w, Inches(0.3), "MID", 11, RGBColor(0x0D, 0x0E, 0x11), True, PP_ALIGN.CENTER, FONT_CODE)

    hx = start_x + high_idx * (w + gap)
    add_box(slide, "!!High", hx, y - Inches(0.4), w, Inches(0.3), ACCENT_BIN_DIM)
    add_text(slide, "!!HighLabel", hx, y - Inches(0.4), w, Inches(0.3), "HIGH", 11, TEXT_COLOR, True, PP_ALIGN.CENTER, FONT_CODE)

# Slide 7: Step 1
s7 = prs.slides.add_slide(blank_layout)
set_bg(s7)
add_progress_and_tag(s7, 7, "01 / ALGORITHMS")
add_header(s7, "BINARY SEARCH", "Step 1: halving left subarray at midpoint 7")
add_text(s7, "!!ArrayLabel", Inches(1.0), Inches(1.7), Inches(11.333), Inches(0.4), "A = [ 1 .. 16 ]   |   Target = 11", 16, MUTED_COLOR, False, PP_ALIGN.LEFT, FONT_CODE)
draw_binary_cells(s7, low_idx=0, mid_idx=7, high_idx=15, dim_indices=list(range(0, 8)), found=False)
add_code_panel(s7, "!!CodePanel", Inches(1.0), Inches(3.8), Inches(6.8), Inches(2.8), bin_code, 1)
add_text(s7, "!!CounterBinary", Inches(8.5), Inches(3.6), Inches(3.8), Inches(1.4), "1", 96, ACCENT_BIN, True, PP_ALIGN.LEFT)
add_text(s7, "!!CounterLabel", Inches(8.5), Inches(5.2), Inches(3.8), Inches(0.5), "COMPARISON (8 PRUNED)", 18, MUTED_COLOR, True, PP_ALIGN.LEFT, FONT_BODY)
add_notes(s7, "Now we observe Binary Search on the exact same dataset and target. With low at index zero and high at index fifteen, the algorithm computes midpoint seven with value eight. Because eight is less than eleven, all elements from one through eight are immediately pruned from the search space in a single comparison.")

# Slide 8: Step 2
s8 = prs.slides.add_slide(blank_layout)
set_bg(s8)
add_progress_and_tag(s8, 8, "01 / ALGORITHMS")
add_header(s8, "BINARY SEARCH", "Step 2: halving right subarray at midpoint 11")
add_text(s8, "!!ArrayLabel", Inches(1.0), Inches(1.7), Inches(11.333), Inches(0.4), "A = [ 1 .. 16 ]   |   Target = 11", 16, MUTED_COLOR, False, PP_ALIGN.LEFT, FONT_CODE)
draw_binary_cells(s8, low_idx=8, mid_idx=11, high_idx=15, dim_indices=list(range(0, 8)) + list(range(11, 16)), found=False)
add_code_panel(s8, "!!CodePanel", Inches(1.0), Inches(3.8), Inches(6.8), Inches(2.8), bin_code, 4)
add_text(s8, "!!CounterBinary", Inches(8.5), Inches(3.6), Inches(3.8), Inches(1.4), "2", 96, ACCENT_BIN, True, PP_ALIGN.LEFT)
add_text(s8, "!!CounterLabel", Inches(8.5), Inches(5.2), Inches(3.8), Inches(0.5), "COMPARISONS (13 PRUNED)", 18, MUTED_COLOR, True, PP_ALIGN.LEFT, FONT_BODY)
add_notes(s8, "In step two, low shifts to index eight while high remains fifteen, yielding midpoint eleven with value twelve. Because twelve exceeds our target eleven, high is decremented to ten, eliminating the entire upper quadrant. Only three candidate elements remain after just two comparisons.")

# Slide 9: Step 3
s9 = prs.slides.add_slide(blank_layout)
set_bg(s9)
add_progress_and_tag(s9, 9, "01 / ALGORITHMS")
add_header(s9, "BINARY SEARCH", "Step 3: search window narrows to single cell")
add_text(s9, "!!ArrayLabel", Inches(1.0), Inches(1.7), Inches(11.333), Inches(0.4), "A = [ 1 .. 16 ]   |   Target = 11", 16, MUTED_COLOR, False, PP_ALIGN.LEFT, FONT_CODE)
draw_binary_cells(s9, low_idx=8, mid_idx=9, high_idx=10, dim_indices=list(range(0, 10)) + list(range(11, 16)), found=False)
add_code_panel(s9, "!!CodePanel", Inches(1.0), Inches(3.8), Inches(6.8), Inches(2.8), bin_code, 3)
add_text(s9, "!!CounterBinary", Inches(8.5), Inches(3.6), Inches(3.8), Inches(1.4), "3", 96, ACCENT_BIN, True, PP_ALIGN.LEFT)
add_text(s9, "!!CounterLabel", Inches(8.5), Inches(5.2), Inches(3.8), Inches(0.5), "COMPARISONS (1 REMAINING)", 18, MUTED_COLOR, True, PP_ALIGN.LEFT, FONT_BODY)
add_notes(s9, "In step three, the search range is bounded by index eight and ten. Midpoint nine yields value ten. Since ten is smaller than eleven, low advances to index ten. The remaining search interval has collapsed to exactly one element.")

# Slide 10: Step 4 (Found)
s10 = prs.slides.add_slide(blank_layout)
set_bg(s10)
add_progress_and_tag(s10, 10, "01 / ALGORITHMS")
add_header(s10, "BINARY SEARCH", "Target 11 resolved in 4 comparisons")
add_text(s10, "!!ArrayLabel", Inches(1.0), Inches(1.7), Inches(11.333), Inches(0.4), "A = [ 1 .. 16 ]   |   Target = 11", 16, MUTED_COLOR, False, PP_ALIGN.LEFT, FONT_CODE)
draw_binary_cells(s10, low_idx=10, mid_idx=10, high_idx=10, dim_indices=list(range(0, 10)) + list(range(11, 16)), found=True)
add_code_panel(s10, "!!CodePanel", Inches(1.0), Inches(3.8), Inches(6.8), Inches(2.8), bin_code, 2)
add_text(s10, "!!CounterBinary", Inches(8.5), Inches(3.6), Inches(3.8), Inches(1.4), "4", 96, ACCENT_SUCCESS, True, PP_ALIGN.LEFT)
add_text(s10, "!!CounterLabel", Inches(8.5), Inches(5.2), Inches(3.8), Inches(0.5), "COMPARISONS (O(log2 N))", 18, ACCENT_SUCCESS, True, PP_ALIGN.LEFT, FONT_BODY)
add_notes(s10, "At step four, low, high, and mid all converge on index ten. Element eleven matches our target, and the search terminates successfully. Binary search resolves the target in just four comparisons, compared to eleven for linear search on identical data across 100,000 benchmark repetitions.")

print("Slides 1-10 appended.")
# -------------------------------------------------------------
# SLIDE 11: THE RACE
# -------------------------------------------------------------
s11 = prs.slides.add_slide(blank_layout)
set_bg(s11)
add_progress_and_tag(s11, 11, "02 / THE RACE")
add_header(s11, "THE RACE: 16 ELEMENTS", "Direct trace comparison searching for target 11")

# Linear Row
add_text(s11, "!!LinRowLabel", Inches(1.0), Inches(1.8), Inches(4.0), Inches(0.3), "LINEAR SEARCH (11 STEPS)", 16, ACCENT_LIN, True, font_name=FONT_BODY)
for i in range(16):
    cx = Inches(1.0) + i * (Inches(0.65) + Inches(0.06))
    f = ACCENT_SUCCESS if i == 10 else ACCENT_LIN if i < 10 else PANEL_COLOR
    add_box(s11, f"!!RaceLinCell{i+1}", cx, Inches(2.2), Inches(0.65), Inches(0.7), f, HAIRLINE_COLOR, 1)
    add_text(s11, f"!!RaceLinCell{i+1}_t", cx, Inches(2.35), Inches(0.65), Inches(0.4), str(i+1), 18, RGBColor(0x0D,0x0E,0x11) if i<=10 else MUTED_COLOR, True, PP_ALIGN.CENTER, FONT_CODE)

# Binary Row
add_text(s11, "!!BinRowLabel", Inches(1.0), Inches(3.2), Inches(4.0), Inches(0.3), "BINARY SEARCH (4 STEPS)", 16, ACCENT_BIN, True, font_name=FONT_BODY)
bin_visited = [7, 11, 9, 10]
for i in range(16):
    cx = Inches(1.0) + i * (Inches(0.65) + Inches(0.06))
    f = ACCENT_SUCCESS if i == 10 else ACCENT_BIN if i in bin_visited else PANEL_COLOR
    add_box(s11, f"!!RaceBinCell{i+1}", cx, Inches(3.6), Inches(0.65), Inches(0.7), f, HAIRLINE_COLOR, 1)
    add_text(s11, f"!!RaceBinCell{i+1}_t", cx, Inches(3.75), Inches(0.65), Inches(0.4), str(i+1), 18, RGBColor(0x0D,0x0E,0x11) if i in bin_visited else MUTED_COLOR, True, PP_ALIGN.CENTER, FONT_CODE)

# Summary Badge
add_box(s11, "!!RaceBadgeBox", Inches(1.0), Inches(4.8), Inches(11.333), Inches(1.4), PANEL_COLOR, ACCENT_SUCCESS, 2)
add_text(s11, "!!RaceBadge", Inches(1.4), Inches(5.15), Inches(10.5), Inches(0.7), "63.6% FEWER COMPARISONS", 38, ACCENT_SUCCESS, True, PP_ALIGN.CENTER)
add_notes(s11, "Here we contrast both search paths simultaneously. Linear search traversed eleven discrete memory locations, while binary search isolated the key in four evaluations. This represents an immediate 63.6% reduction in comparisons on a tiny dataset of only sixteen numbers across 100,000 repetitions.")

# -------------------------------------------------------------
# SLIDES 12-13: HALVING STAIRCASE
# -------------------------------------------------------------
# Slide 12: Halving Step 1 (Labels above bars - NO truncation!)
s12 = prs.slides.add_slide(blank_layout)
set_bg(s12)
add_progress_and_tag(s12, 12, "02 / THE RACE")
add_header(s12, "EXPONENTIAL PRUNING", "75% of search domain discarded in two operations")

# 10,000 Elements
add_text(s12, "!!Stair10k_lbl", Inches(1.0), Inches(1.85), Inches(6.0), Inches(0.35), "10,000 ELEMENTS", 16, TEXT_COLOR, True, font_name=FONT_CODE)
add_box(s12, "!!Stair10k", Inches(1.0), Inches(2.25), Inches(11.0), Inches(0.6), ACCENT_BIN, None)

# 5,000 Elements
add_text(s12, "!!Stair5k_lbl", Inches(1.0), Inches(3.15), Inches(6.0), Inches(0.35), "5,000 ELEMENTS (STEP 1)", 16, TEXT_COLOR, True, font_name=FONT_CODE)
add_box(s12, "!!Stair5k", Inches(1.0), Inches(3.55), Inches(5.5), Inches(0.6), ACCENT_BIN, None)

# 2,500 Elements (Label safely above bar)
add_text(s12, "!!Stair2500_lbl", Inches(1.0), Inches(4.45), Inches(6.0), Inches(0.35), "2,500 ELEMENTS (STEP 2)", 16, TEXT_COLOR, True, font_name=FONT_CODE)
add_box(s12, "!!Stair2500", Inches(1.0), Inches(4.85), Inches(2.75), Inches(0.6), ACCENT_BIN, None)

add_notes(s12, "To understand the scaling power of binary search, consider an initial collection of ten thousand items. A single division removes five thousand items at once. A second division discards another twenty-five hundred items, shrinking the domain by seventy-five percent in two operations.")

# Slide 13: Halving Step 2 (The 14 Steps)
s13 = prs.slides.add_slide(blank_layout)
set_bg(s13)
add_progress_and_tag(s13, 13, "02 / THE RACE")
add_header(s13, "THE 14-STEP CEILING", "floor(log2 10,000) + 1 = 14 comparisons maximum")

cascade_vals = [10000, 5000, 2500, 1250, 625, 312, 156, 78, 39, 19, 9, 4, 2, 1]
for idx, v in enumerate(cascade_vals):
    bw = max(Inches(0.15), Inches(11.0 * (v / 10000.0)))
    by = Inches(1.9) + idx * Inches(0.35)
    add_box(s13, f"!!CascadeBar_{idx}", Inches(1.0), by, bw, Inches(0.24), ACCENT_BIN if idx < 13 else ACCENT_SUCCESS)

add_text(s13, "!!StairGiantCount", Inches(8.0), Inches(2.8), Inches(4.5), Inches(1.8), "14", 120, ACCENT_SUCCESS, True, PP_ALIGN.RIGHT)
add_text(s13, "!!StairGiantLabel", Inches(8.0), Inches(4.7), Inches(4.5), Inches(0.5), "MAX CHECKS REQUIRED", 18, TEXT_COLOR, True, PP_ALIGN.RIGHT, FONT_BODY)
add_notes(s13, "Continuing the division, ten thousand elements collapse to a single item in exactly fourteen steps. Where linear search may require up to ten thousand comparisons, binary search guarantees resolution in at most fourteen checks across 100,000 benchmark repetitions.")

# -------------------------------------------------------------
# SLIDES 14-15: INTERACTIVE LIVE DEMO MOCK
# -------------------------------------------------------------
def draw_app_ui(slide, n_val, target_val, thumb_x_inch, terminal_lines):
    add_box(slide, "!!AppFrame", Inches(1.0), Inches(1.7), Inches(11.333), Inches(5.1), PANEL_COLOR, HAIRLINE_COLOR, 1)
    
    # Controls row
    add_text(slide, "!!CtrlSliderLabel", Inches(1.4), Inches(2.0), Inches(3.0), Inches(0.3), f"ARRAY SIZE (N): {n_val}", 14, TEXT_COLOR, True, font_name=FONT_CODE)
    add_box(slide, "!!CtrlSliderTrack", Inches(1.4), Inches(2.4), Inches(4.0), Inches(0.08), HAIRLINE_COLOR)
    add_box(slide, "!!CtrlSliderThumb", Inches(thumb_x_inch), Inches(2.28), Inches(0.32), Inches(0.32), ACCENT_BIN)

    # Target Box
    add_text(slide, "!!CtrlTargetLabel", Inches(5.8), Inches(2.0), Inches(2.5), Inches(0.3), "TARGET VALUE", 14, TEXT_COLOR, True, font_name=FONT_CODE)
    add_box(slide, "!!CtrlTargetBox", Inches(5.8), Inches(2.3), Inches(2.2), Inches(0.4), BG_COLOR, HAIRLINE_COLOR, 1)
    add_text(slide, "!!CtrlTargetVal", Inches(6.0), Inches(2.35), Inches(1.8), Inches(0.3), str(target_val), 16, TEXT_COLOR, True, font_name=FONT_CODE)

    # Run Button
    add_box(slide, "!!CtrlRunBtn", Inches(8.4), Inches(2.3), Inches(2.0), Inches(0.4), TEXT_COLOR)
    add_text(slide, "!!CtrlRunTxt", Inches(8.4), Inches(2.35), Inches(2.0), Inches(0.3), "RUN SEARCH", 14, RGBColor(0x0D,0x0E,0x11), True, PP_ALIGN.CENTER, FONT_HEAD)

    # Terminal
    add_box(slide, "!!MockTerminal", Inches(1.4), Inches(3.0), Inches(10.533), Inches(3.2), BG_COLOR, HAIRLINE_COLOR, 1)
    add_text(slide, "!!MockTermBar", Inches(1.6), Inches(3.15), Inches(10.0), Inches(0.3), "â€¢ â€¢ â€¢   search.exe â€” Interactive Shell Output", 13, MUTED_COLOR, False, font_name=FONT_CODE)
    
    term_text = "\n".join(terminal_lines)
    add_text(slide, "!!MockTermLines", Inches(1.6), Inches(3.6), Inches(10.0), Inches(2.4), term_text, 15, ACCENT_SUCCESS, False, font_name=FONT_CODE)

    # Localhost footer
    add_text(slide, "!!AppFooter", Inches(1.0), Inches(6.9), Inches(11.333), Inches(0.3), "Live visualizer active at: http://localhost:3456", 14, MUTED_COLOR, False, PP_ALIGN.LEFT, FONT_CODE)

# Slide 14: Demo N = 100
s14 = prs.slides.add_slide(blank_layout)
set_bg(s14)
add_progress_and_tag(s14, 14, "03 / LIVE DEMO")
add_header(s14, "LIVE VISUALIZER DEMO", "Terminal runner executed at N = 100 elements")
lines_14 = [
    "Searching target in array of size N = 100...",
    "Element found at index: 99",
    "",
    "Algorithm          Comparisons     Time (ms)",
    "--------------------------------------------------",
    "Linear Search      100             0.000086",
    "Binary Search        7             0.000016",
    "",
    "Result: Binary Search completed with 14.3x fewer comparisons."
]
draw_app_ui(s14, n_val="100", target_val="100", thumb_x_inch=1.5, terminal_lines=lines_14)
add_notes(s14, "To make our analysis verifiable and interactive, we built a native web application served locally on port 3456. In this first state with N equal to one hundred, linear search requires one hundred comparisons while binary search needs only seven across 100,000 repetitions.")

# Slide 15: Demo N = 1,000, Target = 750
s15 = prs.slides.add_slide(blank_layout)
set_bg(s15)
add_progress_and_tag(s15, 15, "03 / LIVE DEMO")
add_header(s15, "LIVE VISUALIZER DEMO", "Real-time query for target 750 in 1,000 elements")
lines_15 = [
    "Searching target in array of size N = 1,000...",
    "Element found at index: 749",
    "",
    "Algorithm          Comparisons     Time (ms)",
    "--------------------------------------------------",
    "Linear Search      750             0.000520",
    "Binary Search        2             0.000010",
    "",
    "Result: Binary Search completed with 375.0x fewer comparisons."
]
draw_app_ui(s15, n_val="1,000", target_val="750", thumb_x_inch=2.8, terminal_lines=lines_15)
add_notes(s15, "When the user drags the slider to one thousand elements and searches for seven hundred and fifty, the interactive terminal updates in real time. Because seven hundred and fifty aligns near a binary midpoint, binary search resolves the target in just two comparisons, demonstrating 375x fewer operations.")

# -------------------------------------------------------------
# SLIDES 16-17: FOUR BOUNDARY TEST CONDITIONS
# -------------------------------------------------------------
# Slide 16: 4 Large Tiles
s16 = prs.slides.add_slide(blank_layout)
set_bg(s16)
add_progress_and_tag(s16, 16, "04 / BENCHMARKS")
add_header(s16, "BOUNDARY CONDITIONS", "Four standardized positions evaluated at N = 1,000")

tc_w = Inches(2.65)
tc_h = Inches(4.5)
tc_y = Inches(2.0)

# Beg
add_box(s16, "!!TileBeg", Inches(1.0), tc_y, tc_w, tc_h, PANEL_COLOR, HAIRLINE_COLOR, 1)
add_text(s16, "!!TileBeg_t", Inches(1.2), tc_y + Inches(0.3), tc_w - Inches(0.4), Inches(0.4), "BEGINNING", 18, ACCENT_LIN, True)
add_text(s16, "!!TileBeg_val", Inches(1.2), tc_y + Inches(1.1), tc_w - Inches(0.4), Inches(1.0), "1 vs 9", 40, TEXT_COLOR, True, font_name=FONT_HEAD)
add_text(s16, "!!TileBeg_sub", Inches(1.2), tc_y + Inches(2.4), tc_w - Inches(0.4), Inches(1.5), "Target: 1\n\nLinear: 1 comp\nBinary: 9 comp\n\nLinear wins 9x", 16, MUTED_COLOR, False, font_name=FONT_BODY)

# Mid
add_box(s16, "!!TileMid", Inches(3.9), tc_y, tc_w, tc_h, PANEL_COLOR, HAIRLINE_COLOR, 1)
add_text(s16, "!!TileMid_t", Inches(4.1), tc_y + Inches(0.3), tc_w - Inches(0.4), Inches(0.4), "MIDDLE", 18, ACCENT_BIN, True)
add_text(s16, "!!TileMid_val", Inches(4.1), tc_y + Inches(1.1), tc_w - Inches(0.4), Inches(1.0), "500 vs 1", 40, TEXT_COLOR, True, font_name=FONT_HEAD)
add_text(s16, "!!TileMid_sub", Inches(4.1), tc_y + Inches(2.4), tc_w - Inches(0.4), Inches(1.5), "Target: 500\n\nLinear: 500 comp\nBinary: 1 comp\n\nBinary wins 500x", 16, MUTED_COLOR, False, font_name=FONT_BODY)

# End
add_box(s16, "!!TileEnd", Inches(6.8), tc_y, tc_w, tc_h, PANEL_COLOR, HAIRLINE_COLOR, 1)
add_text(s16, "!!TileEnd_t", Inches(7.0), tc_y + Inches(0.3), tc_w - Inches(0.4), Inches(0.4), "END (WORST)", 18, TEXT_COLOR, True)
add_text(s16, "!!TileEnd_val", Inches(7.0), tc_y + Inches(1.1), tc_w - Inches(0.4), Inches(1.0), "1,000 vs 10", 36, TEXT_COLOR, True, font_name=FONT_HEAD)
add_text(s16, "!!TileEnd_sub", Inches(7.0), tc_y + Inches(2.4), tc_w - Inches(0.4), Inches(1.5), "Target: 1,000\n\nLinear: 1,000 comp\nBinary: 10 comp\n\nBinary wins 100x", 16, MUTED_COLOR, False, font_name=FONT_BODY)

# Not Found
add_box(s16, "!!TileNotFound", Inches(9.7), tc_y, tc_w, tc_h, PANEL_COLOR, HAIRLINE_COLOR, 1)
add_text(s16, "!!TileNotFound_t", Inches(9.9), tc_y + Inches(0.3), tc_w - Inches(0.4), Inches(0.4), "NOT FOUND", 18, MUTED_COLOR, True)
add_text(s16, "!!TileNotFound_val", Inches(9.9), tc_y + Inches(1.1), tc_w - Inches(0.4), Inches(1.0), "1,000 vs 10", 36, TEXT_COLOR, True, font_name=FONT_HEAD)
add_text(s16, "!!TileNotFound_sub", Inches(9.9), tc_y + Inches(2.4), tc_w - Inches(0.4), Inches(1.5), "Target: 1,001\n\nLinear: 1,000 comp\nBinary: 10 comp\n\nBinary wins 100x", 16, MUTED_COLOR, False, font_name=FONT_BODY)

add_notes(s16, "We evaluated four standardized boundary conditions across our benchmark suite: beginning of the array, exact middle, final element, and an absent target. This reveals the complete operational spectrum beyond pure worst-case scenarios across 100,000 repetitions.")

# Slide 17: Zoom into Beginning (Linear Wins)
s17 = prs.slides.add_slide(blank_layout)
set_bg(s17)
add_progress_and_tag(s17, 17, "04 / BENCHMARKS")
add_box(s17, "!!TileBeg", Inches(1.0), Inches(1.2), Inches(11.333), Inches(5.6), PANEL_COLOR, ACCENT_LIN, 2)
add_text(s17, "!!BegHeadline", Inches(1.6), Inches(1.7), Inches(10.0), Inches(0.8), "LINEAR WINS AT INDEX 0", 48, ACCENT_LIN, True)
add_text(s17, "!!BegNumberHero", Inches(1.6), Inches(2.8), Inches(6.0), Inches(1.6), "1 vs 9", 110, TEXT_COLOR, True, font_name=FONT_HEAD)
add_text(s17, "!!BegTakeaway", Inches(7.8), Inches(2.9), Inches(4.2), Inches(3.0), "Target is at index 0.\n\nLinear Search checks index 0 first and exits immediately (1 comparison).\n\nBinary Search has no prior location knowledge; it must bisect 9 times.", 20, MUTED_COLOR, False, font_name=FONT_BODY)
add_notes(s17, "Here we examine the single condition where Linear Search unequivocally wins. When the target key resides at the very beginning of the dataset, linear search succeeds on its first comparison. Binary search, having no prior knowledge of target location, must bisect the array nine times before converging on index zero.")

print("Slides 11-17 appended.")
# -------------------------------------------------------------
# CHART 1: OPERATIONS VS N (LINE CHART OVER 7 SLIDES + LOG MORPH)
# -------------------------------------------------------------
N_POINTS = [100, 500, 1000, 2500, 5000, 7500, 10000]

# Geometry for Chart 1
CH1_OX = Inches(2.0)
CH1_OY = Inches(6.0)
CH1_W  = Inches(7.5)
CH1_H  = Inches(3.6)

def ch1_x(n):
    return CH1_OX + Inches(CH1_W.inches * (n / 10000.0))

def ch1_y(v):
    return CH1_OY - Inches(CH1_H.inches * (v / 10000.0))

def ch1_y_log(v):
    val = max(1.0, float(v))
    return CH1_OY - Inches(CH1_H.inches * (math.log10(val) / 4.0))

def draw_chart1_framework(slide, is_log=False):
    # Chart Frame & Background
    add_box(slide, "!!ChartFrame", CH1_OX - Inches(0.4), CH1_OY - CH1_H - Inches(0.3), CH1_W + Inches(0.8), CH1_H + Inches(0.8), PANEL_COLOR, HAIRLINE_COLOR, 1)

    # Gridlines & Y-ticks
    if not is_log:
        y_ticks = [0, 2500, 5000, 7500, 10000]
        for yt in y_ticks:
            y_pos = ch1_y(yt)
            add_box(slide, f"!!GridY_{yt}", CH1_OX, y_pos, CH1_W, Inches(0.01), HAIRLINE_COLOR)
            add_text(slide, f"!!TickY_{yt}", Inches(0.6), y_pos - Inches(0.18), Inches(1.3), Inches(0.35), f"{yt:,}", 14, MUTED_COLOR, False, PP_ALIGN.RIGHT, FONT_CODE)
    else:
        y_ticks = [1, 10, 100, 1000, 10000]
        for yt in y_ticks:
            y_pos = ch1_y_log(yt)
            add_box(slide, f"!!GridY_{yt}", CH1_OX, y_pos, CH1_W, Inches(0.01), HAIRLINE_COLOR)
            add_text(slide, f"!!TickY_{yt}", Inches(0.6), y_pos - Inches(0.18), Inches(1.3), Inches(0.35), f"{yt:,}", 14, MUTED_COLOR, False, PP_ALIGN.RIGHT, FONT_CODE)

    # X-ticks
    x_ticks = [0, 2500, 5000, 7500, 10000]
    for xt in x_ticks:
        x_pos = ch1_x(xt)
        add_box(slide, f"!!TickMarkX_{xt}", x_pos, CH1_OY, Inches(0.02), Inches(0.1), HAIRLINE_COLOR)
        add_text(slide, f"!!TickLabelX_{xt}", x_pos - Inches(0.6), CH1_OY + Inches(0.12), Inches(1.2), Inches(0.35), f"{xt:,}", 14, MUTED_COLOR, False, PP_ALIGN.CENTER, FONT_CODE)

    # Axes
    add_box(slide, "!!AxisX", CH1_OX, CH1_OY, CH1_W, Inches(0.02), TEXT_COLOR)
    add_box(slide, "!!AxisY", CH1_OX, CH1_OY - CH1_H, Inches(0.02), CH1_H, TEXT_COLOR)

    # Axis Titles with units
    add_text(slide, "!!AxisTitleX", CH1_OX, CH1_OY + Inches(0.48), CH1_W, Inches(0.35), "ARRAY SIZE (N) [ELEMENTS]", 14, MUTED_COLOR, True, PP_ALIGN.CENTER, FONT_CODE)
    add_text(slide, "!!AxisTitleY", Inches(0.5), Inches(1.7), Inches(5.0), Inches(0.35), "OPERATIONS (WORST-CASE)", 14, MUTED_COLOR, True, PP_ALIGN.LEFT, FONT_CODE)

    # Legend (Colored swatches + labels)
    leg_x = CH1_OX + Inches(0.3)
    leg_y = CH1_OY - CH1_H + Inches(0.1)
    add_box(slide, "!!LegLinSwatch", leg_x, leg_y, Inches(0.25), Inches(0.08), ACCENT_LIN)
    add_text(slide, "!!LegLinText", leg_x + Inches(0.35), leg_y - Inches(0.1), Inches(2.2), Inches(0.3), "Linear Search O(N)", 14, ACCENT_LIN, True, font_name=FONT_BODY)

    add_box(slide, "!!LegBinSwatch", leg_x + Inches(2.8), leg_y, Inches(0.25), Inches(0.08), ACCENT_BIN)
    add_text(slide, "!!LegBinText", leg_x + Inches(3.15), leg_y - Inches(0.1), Inches(2.2), Inches(0.3), "Binary Search O(log2 N)", 14, ACCENT_BIN, True, font_name=FONT_BODY)

    # Slider on top
    slider_y = Inches(1.6)
    add_box(slide, "!!TopSliderTrack", CH1_OX, slider_y, CH1_W, Inches(0.06), HAIRLINE_COLOR)

def draw_inset_zoom(slide, current_n, is_log=False):
    # Inset Magnifier Box for Binary Curve (Y: 0-14)
    ix = Inches(10.1)
    iy = Inches(2.1)
    iw = Inches(2.2)
    ih = Inches(3.9)
    add_box(slide, "!!InsetBox", ix, iy, iw, ih, PANEL_COLOR, ACCENT_BIN, 1)
    add_text(slide, "!!InsetTitle", ix + Inches(0.15), iy + Inches(0.15), iw - Inches(0.3), Inches(0.3), "INSET ZOOM", 14, ACCENT_BIN, True, font_name=FONT_CODE)
    add_text(slide, "!!InsetSub", ix + Inches(0.15), iy + Inches(0.45), iw - Inches(0.3), Inches(0.5), "Binary Curve (0-14)\nMagnified View", 12, MUTED_COLOR, False, font_name=FONT_BODY)

    # Inset axis
    iax_y = iy + ih - Inches(0.4)
    add_box(slide, "!!InsetAxis", ix + Inches(0.2), iax_y, iw - Inches(0.4), Inches(0.02), HAIRLINE_COLOR)
    add_text(slide, "!!Inset0", ix + Inches(0.05), iax_y - Inches(0.15), Inches(0.3), Inches(0.3), "0", 11, MUTED_COLOR, False, PP_ALIGN.RIGHT, FONT_CODE)
    add_text(slide, "!!Inset14", ix + Inches(0.05), iy + Inches(1.0), Inches(0.3), Inches(0.3), "14", 11, ACCENT_BIN, True, PP_ALIGN.RIGHT, FONT_CODE)

    # Plot points in inset
    pts = [p for p in N_POINTS if p <= current_n]
    for idx, p in enumerate(pts):
        _, b_val, _, _ = calc_comp(p)
        px = ix + Inches(0.3) + Inches((iw.inches - 0.6) * (p / 10000.0))
        py = iax_y - Inches((ih.inches - 1.5) * (b_val / 14.0))
        glow = (p == current_n)
        add_box(slide, f"!!InsetDot_{p}", px - Inches(0.04), py - Inches(0.04), Inches(0.08), Inches(0.08), ACCENT_SUCCESS if glow else ACCENT_BIN)

# Slides 18-24: Line chart built over 7 slides
for idx, target_n in enumerate(N_POINTS):
    slide_num = 18 + idx
    s = prs.slides.add_slide(blank_layout)
    set_bg(s)
    add_progress_and_tag(s, slide_num, "04 / BENCHMARKS")
    
    lin_val, bin_val, ratio, pct = calc_comp(target_n)
    add_header(s, f"OPERATIONS VS N: POINT {idx+1} OF 7", f"Evaluating discrete comparisons at N = {target_n:,} elements")
    draw_chart1_framework(s, is_log=False)
    draw_inset_zoom(s, target_n, is_log=False)

    # Slider thumb
    tx = ch1_x(target_n)
    add_box(s, "!!TopSliderThumb", tx - Inches(0.15), Inches(1.5), Inches(0.3), Inches(0.26), ACCENT_BIN)
    add_text(s, "!!TopSliderLabel", tx - Inches(0.6), Inches(1.15), Inches(1.2), Inches(0.3), f"{target_n:,}", 14, TEXT_COLOR, True, PP_ALIGN.CENTER, FONT_CODE)

    # Plot line segments and points up to target_n
    prev_n = 0
    prev_lin = 0
    prev_bin = 0

    for p in N_POINTS:
        if p > target_n:
            break
        curr_lin, curr_bin, _, _ = calc_comp(p)
        is_active = (p == target_n)

        # Segment from previous point
        x1 = ch1_x(prev_n)
        y1_lin = ch1_y(prev_lin)
        y1_bin = ch1_y(prev_bin)

        x2 = ch1_x(p)
        y2_lin = ch1_y(curr_lin)
        y2_bin = ch1_y(curr_bin)

        # Native segment: box connecting points
        seg_w = x2 - x1
        seg_h_lin = y1_lin - y2_lin
        add_box(s, f"!!SegLin_{p}", x1, y2_lin, seg_w, Inches(0.04), ACCENT_LIN if is_active else ACCENT_LIN_DIM)
        add_box(s, f"!!SegBin_{p}", x1, y2_bin, seg_w, Inches(0.04), ACCENT_BIN if is_active else ACCENT_BIN_DIM)

        # Dot markers
        dot_color_lin = ACCENT_LIN if is_active else ACCENT_LIN_DIM
        dot_color_bin = ACCENT_SUCCESS if is_active else ACCENT_BIN_DIM
        add_box(s, f"!!DotLin_{p}", x2 - Inches(0.06), y2_lin - Inches(0.06), Inches(0.12), Inches(0.12), dot_color_lin)
        add_box(s, f"!!DotBin_{p}", x2 - Inches(0.06), y2_bin - Inches(0.06), Inches(0.12), Inches(0.12), dot_color_bin)

        prev_n = p
        prev_lin = curr_lin
        prev_bin = curr_bin

    # Floating readout tag at active point
    tag_x = min(CH1_OX + CH1_W - Inches(3.2), ch1_x(target_n) + Inches(0.15))
    tag_y = max(CH1_OY - CH1_H + Inches(0.5), ch1_y(lin_val) - Inches(0.6))
    add_box(s, "!!FloatTagBox", tag_x, tag_y, Inches(3.2), Inches(0.7), PANEL_COLOR, ACCENT_SUCCESS, 1)
    add_text(s, "!!FloatTagText", tag_x + Inches(0.1), tag_y + Inches(0.15), Inches(3.0), Inches(0.4), f"N = {target_n:,}: {lin_val:,} vs {bin_val} ({ratio:.1f}x fewer)", 13, ACCENT_SUCCESS, True, font_name=FONT_CODE)

    add_notes(s, f"At dataset size N = {target_n:,}, linear search requires {lin_val:,} comparisons in the worst case, while binary search executes only {bin_val} comparisons across 100,000 repetitions. This represents an empirical {ratio:.1f}x reduction in operations.")

# Slide 25: Chart 1 Log Scale Morph
s25 = prs.slides.add_slide(blank_layout)
set_bg(s25)
add_progress_and_tag(s25, 25, "04 / BENCHMARKS")
add_header(s25, "OPERATIONS VS N: LOGARITHMIC SCALE", "Morphing Y-axis to log scale reveals full binary curve separation")
draw_chart1_framework(s25, is_log=True)

# Re-plot all points on log scale
prev_n = 0
prev_lin = 1
prev_bin = 1
for p in N_POINTS:
    curr_lin, curr_bin, _, _ = calc_comp(p)
    x1 = ch1_x(prev_n)
    y1_lin = ch1_y_log(prev_lin)
    y1_bin = ch1_y_log(prev_bin)

    x2 = ch1_x(p)
    y2_lin = ch1_y_log(curr_lin)
    y2_bin = ch1_y_log(curr_bin)

    seg_w = x2 - x1
    add_box(s25, f"!!SegLinLog_{p}", x1, y2_lin, seg_w, Inches(0.04), ACCENT_LIN)
    add_box(s25, f"!!SegBinLog_{p}", x1, y2_bin, seg_w, Inches(0.04), ACCENT_BIN)

    add_box(s25, f"!!DotLinLog_{p}", x2 - Inches(0.06), y2_lin - Inches(0.06), Inches(0.12), Inches(0.12), ACCENT_LIN)
    add_box(s25, f"!!DotBinLog_{p}", x2 - Inches(0.06), y2_bin - Inches(0.06), Inches(0.12), Inches(0.12), ACCENT_BIN)

    prev_n = p
    prev_lin = curr_lin
    prev_bin = curr_bin

add_box(s25, "!!LogBadgeBox", Inches(10.1), Inches(2.2), Inches(2.2), Inches(3.8), PANEL_COLOR, ACCENT_SUCCESS, 1)
add_text(s25, "!!LogBadgeTitle", Inches(10.25), Inches(2.5), Inches(1.9), Inches(0.4), "LOG INSIGHT", 16, ACCENT_SUCCESS, True, font_name=FONT_CODE)
add_text(s25, "!!LogBadgeText", Inches(10.25), Inches(3.1), Inches(1.9), Inches(2.6), "By morphing to log scale, Binary's logarithmic growth from 7 to 14 checks is plainly visible alongside Linear's 100 to 10,000 ascent.", 14, TEXT_COLOR, False, font_name=FONT_BODY)
add_notes(s25, "On a standard Cartesian scale, binary search hugs the baseline so tightly that its growth appears nonexistent. By morphing our vertical axis to logarithmic powers of ten, both curves become fully legible and reveal the true divergence across 100,000 repetitions.")

# -------------------------------------------------------------
# SLIDE 26: CHART 2 â€” GROUPED BARS ON LOG AXIS
# -------------------------------------------------------------
s26 = prs.slides.add_slide(blank_layout)
set_bg(s26)
add_progress_and_tag(s26, 26, "04 / BENCHMARKS")
add_header(s26, "GROUPED COMPARISON BARS", "All 7 dataset sizes evaluated on logarithmic vertical axis")

GB_OX = Inches(1.5)
GB_OY = Inches(6.0)
GB_W  = Inches(10.5)
GB_H  = Inches(3.6)

# Gridlines on Log scale
for yt in [1, 10, 100, 1000, 10000]:
    y_pos = GB_OY - Inches(GB_H.inches * (math.log10(yt) / 4.0))
    add_box(s26, f"!!GbGrid_{yt}", GB_OX, y_pos, GB_W, Inches(0.01), HAIRLINE_COLOR)
    add_text(s26, f"!!GbTick_{yt}", Inches(0.5), y_pos - Inches(0.18), Inches(0.9), Inches(0.35), f"{yt:,}", 14, MUTED_COLOR, False, PP_ALIGN.RIGHT, FONT_CODE)

add_box(s26, "!!GbAxisX", GB_OX, GB_OY, GB_W, Inches(0.02), TEXT_COLOR)
add_box(s26, "!!GbAxisY", GB_OX, GB_OY - GB_H, Inches(0.02), GB_H, TEXT_COLOR)

# Legend
add_box(s26, "!!GbLegLin", GB_OX + Inches(0.5), Inches(1.65), Inches(0.25), Inches(0.08), ACCENT_LIN)
add_text(s26, "!!GbLegLinT", GB_OX + Inches(0.85), Inches(1.55), Inches(2.2), Inches(0.3), "Linear Search O(N)", 14, ACCENT_LIN, True, font_name=FONT_BODY)
add_box(s26, "!!GbLegBin", GB_OX + Inches(3.5), Inches(1.65), Inches(0.25), Inches(0.08), ACCENT_BIN)
add_text(s26, "!!GbLegBinT", GB_OX + Inches(3.85), Inches(1.55), Inches(2.2), Inches(0.3), "Binary Search O(log2 N)", 14, ACCENT_BIN, True, font_name=FONT_BODY)

group_step = GB_W.inches / 7.0
bar_w = Inches(0.45)

for idx, p in enumerate(N_POINTS):
    lin_c, bin_c, ratio, _ = calc_comp(p)
    gx = GB_OX + Inches(idx * group_step + 0.3)

    # Linear bar
    lh = Inches(GB_H.inches * (math.log10(lin_c) / 4.0))
    add_box(s26, f"!!GbBarLin_{p}", gx, GB_OY - lh, bar_w, lh, ACCENT_LIN)

    # Binary bar
    bh = Inches(GB_H.inches * (math.log10(bin_c) / 4.0))
    add_box(s26, f"!!GbBarBin_{p}", gx + bar_w + Inches(0.05), GB_OY - bh, bar_w, bh, ACCENT_BIN)

    # Group X label
    add_text(s26, f"!!GbLbl_{p}", gx - Inches(0.1), GB_OY + Inches(0.1), Inches(1.15), Inches(0.35), f"{p:,}", 13, MUTED_COLOR, False, PP_ALIGN.CENTER, FONT_CODE)

    # Ratio badge above group
    top_y = min(GB_OY - lh, GB_OY - bh) - Inches(0.45)
    add_text(s26, f"!!GbBadge_{p}", gx - Inches(0.2), top_y, Inches(1.35), Inches(0.35), f"{ratio:.1f}x", 13, ACCENT_SUCCESS, True, PP_ALIGN.CENTER, FONT_CODE)

add_notes(s26, "This grouped bar visualization plots all seven benchmark configurations side-by-side on a logarithmic axis. Notice how Binary Search comparisons grow by only seven operations while Linear Search scales by two orders of magnitude across 100,000 repetitions.")

# -------------------------------------------------------------
# SLIDE 27: CHART 3 â€” MEASURED CPU TIME VS N
# -------------------------------------------------------------
s27 = prs.slides.add_slide(blank_layout)
set_bg(s27)
add_progress_and_tag(s27, 27, "04 / BENCHMARKS")
add_header(s27, "CPU DURATION VS N (MEASURED)", "Physical silicon execution time in microseconds across 100,000 repetitions")

TM_OX = Inches(2.0)
TM_OY = Inches(6.0)
TM_W  = Inches(8.0)
TM_H  = Inches(3.6)
MAX_TIME_US = 8.0 # 8.0 microseconds

for yt_us in [0.0, 2.0, 4.0, 6.0, 8.0]:
    y_pos = TM_OY - Inches(TM_H.inches * (yt_us / MAX_TIME_US))
    add_box(s27, f"!!TmGrid_{yt_us}", TM_OX, y_pos, TM_W, Inches(0.01), HAIRLINE_COLOR)
    add_text(s27, f"!!TmTick_{yt_us}", Inches(0.6), y_pos - Inches(0.18), Inches(1.3), Inches(0.35), f"{yt_us:.1f} Î¼s", 14, MUTED_COLOR, False, PP_ALIGN.RIGHT, FONT_CODE)

for xt in [0, 2500, 5000, 7500, 10000]:
    x_pos = TM_OX + Inches(TM_W.inches * (xt / 10000.0))
    add_box(s27, f"!!TmTickX_{xt}", x_pos, TM_OY, Inches(0.02), Inches(0.1), HAIRLINE_COLOR)
    add_text(s27, f"!!TmLblX_{xt}", x_pos - Inches(0.6), TM_OY + Inches(0.12), Inches(1.2), Inches(0.35), f"{xt:,}", 14, MUTED_COLOR, False, PP_ALIGN.CENTER, FONT_CODE)

add_box(s27, "!!TmAxisX", TM_OX, TM_OY, TM_W, Inches(0.02), TEXT_COLOR)
add_box(s27, "!!TmAxisY", TM_OX, TM_OY - TM_H, Inches(0.02), TM_H, TEXT_COLOR)

# Plot measured time lines
prev_n = 0
prev_lt = 0.0
prev_bt = 0.0

for p in N_POINTS:
    lt_us = benchmarks[p]["linear_time_ms"] * 1000.0
    bt_us = benchmarks[p]["binary_time_ms"] * 1000.0

    x1 = TM_OX + Inches(TM_W.inches * (prev_n / 10000.0))
    y1_lin = TM_OY - Inches(TM_H.inches * (prev_lt / MAX_TIME_US))
    y1_bin = TM_OY - Inches(TM_H.inches * (prev_bt / MAX_TIME_US))

    x2 = TM_OX + Inches(TM_W.inches * (p / 10000.0))
    y2_lin = TM_OY - Inches(TM_H.inches * (lt_us / MAX_TIME_US))
    y2_bin = TM_OY - Inches(TM_H.inches * (bt_us / MAX_TIME_US))

    seg_w = x2 - x1
    add_box(s27, f"!!TmSegLin_{p}", x1, y2_lin, seg_w, Inches(0.04), ACCENT_LIN)
    add_box(s27, f"!!TmSegBin_{p}", x1, y2_bin, seg_w, Inches(0.04), ACCENT_BIN)

    add_box(s27, f"!!TmDotLin_{p}", x2 - Inches(0.06), y2_lin - Inches(0.06), Inches(0.12), Inches(0.12), ACCENT_LIN)
    add_box(s27, f"!!TmDotBin_{p}", x2 - Inches(0.06), y2_bin - Inches(0.06), Inches(0.12), Inches(0.12), ACCENT_BIN)

    prev_n = p
    prev_lt = lt_us
    prev_bt = bt_us

# Final Callout Card
add_box(s27, "!!TmCardBox", Inches(10.3), Inches(2.2), Inches(2.0), Inches(3.8), PANEL_COLOR, ACCENT_SUCCESS, 1)
add_text(s27, "!!TmCardTitle", Inches(10.45), Inches(2.5), Inches(1.7), Inches(0.4), "199.7x SPEEDUP", 16, ACCENT_SUCCESS, True, font_name=FONT_CODE)
add_text(s27, "!!TmCardText", Inches(10.45), Inches(3.1), Inches(1.7), Inches(2.6), "At N = 10,000:\n\nLinear: 7.09 Î¼s\nBinary: 0.035 Î¼s\n\nDirect hardware confirmation of asymptotic bounds.", 13, TEXT_COLOR, False, font_name=FONT_BODY)
add_notes(s27, "This chart plots physical CPU execution time measured across 100,000 repetitions using Windows high-resolution performance counters. Linear search scales directly to 7.09 microseconds, while binary search executes in 35 nanoseconds, delivering a real-world two-hundred-fold performance advantage.")

# -------------------------------------------------------------
# SLIDE 28: CHART 4 â€” SMALL N CROSSOVER ANALYSIS (1 to 64)
# -------------------------------------------------------------
s28 = prs.slides.add_slide(blank_layout)
set_bg(s28)
add_progress_and_tag(s28, 28, "04 / BENCHMARKS")
add_header(s28, "SMALL-N CROSSOVER (N = 1 TO 64)", "Empirical evidence showing why Linear Search wins for tiny datasets")

CO_OX = Inches(1.5)
CO_OY = Inches(6.0)
CO_W  = Inches(7.5)
CO_H  = Inches(3.6)

# Gridlines for small N
small_ns = [1, 2, 4, 8, 16, 32, 64]
for yt in [0, 16, 32, 48, 64]:
    y_pos = CO_OY - Inches(CO_H.inches * (yt / 64.0))
    add_box(s28, f"!!CoGrid_{yt}", CO_OX, y_pos, CO_W, Inches(0.01), HAIRLINE_COLOR)
    add_text(s28, f"!!CoTick_{yt}", Inches(0.5), y_pos - Inches(0.18), Inches(0.9), Inches(0.35), f"{yt}", 14, MUTED_COLOR, False, PP_ALIGN.RIGHT, FONT_CODE)

add_box(s28, "!!CoAxisX", CO_OX, CO_OY, CO_W, Inches(0.02), TEXT_COLOR)
add_box(s28, "!!CoAxisY", CO_OX, CO_OY - CO_H, Inches(0.02), CO_H, TEXT_COLOR)

# Plot small N
prev_sn = 1
prev_sl = 1
prev_sb = 1
for sn in small_ns:
    sc = small_n_data[sn]
    sl = sc["linear_comparisons"]
    sb = sc["binary_comparisons"]

    x1 = CO_OX + Inches(CO_W.inches * (math.log2(prev_sn) / 6.0))
    y1_l = CO_OY - Inches(CO_H.inches * (prev_sl / 64.0))
    y1_b = CO_OY - Inches(CO_H.inches * (prev_sb / 64.0))

    x2 = CO_OX + Inches(CO_W.inches * (math.log2(sn) / 6.0))
    y2_l = CO_OY - Inches(CO_H.inches * (sl / 64.0))
    y2_b = CO_OY - Inches(CO_H.inches * (sb / 64.0))

    seg_w = x2 - x1
    add_box(s28, f"!!CoSegLin_{sn}", x1, y2_l, seg_w, Inches(0.04), ACCENT_LIN)
    add_box(s28, f"!!CoSegBin_{sn}", x1, y2_b, seg_w, Inches(0.04), ACCENT_BIN)

    add_box(s28, f"!!CoDotLin_{sn}", x2 - Inches(0.05), y2_l - Inches(0.05), Inches(0.1), Inches(0.1), ACCENT_LIN)
    add_box(s28, f"!!CoDotBin_{sn}", x2 - Inches(0.05), y2_b - Inches(0.05), Inches(0.1), Inches(0.1), ACCENT_BIN)

    add_text(s28, f"!!CoLbl_{sn}", x2 - Inches(0.4), CO_OY + Inches(0.1), Inches(0.8), Inches(0.3), f"N={sn}", 13, MUTED_COLOR, False, PP_ALIGN.CENTER, FONT_CODE)

    prev_sn = sn
    prev_sl = sl
    prev_sb = sb

# Right side Takeaway
add_box(s28, "!!CoCardBox", Inches(9.3), Inches(2.0), Inches(3.0), Inches(4.0), PANEL_COLOR, ACCENT_LIN, 1)
add_text(s28, "!!CoCardTitle", Inches(9.5), Inches(2.2), Inches(2.6), Inches(0.4), "THE TINY N PARADOX", 18, ACCENT_LIN, True, font_name=FONT_CODE)
add_text(s28, "!!CoCardText", Inches(9.5), Inches(2.8), Inches(2.6), Inches(3.0), "At N = 1:\nLinear: 2 ns | Binary: 2 ns (Tie)\n\nAt N = 2:\nLinear: 2 ns | Binary: 4 ns\nLinear is 2x FASTER!\n\nZero branch overhead and no division arithmetic make Linear Search optimal for tiny arrays.", 14, TEXT_COLOR, False, font_name=FONT_BODY)
add_notes(s28, "Our crossover benchmark reveals the practical limits of algorithmic overhead. For N equals one and two, linear search matches or outperforms binary search in actual execution time because it avoids midpoint division and branch penalties across 100,000 repetitions.")

print("Slides 18-28 appended.")
# -------------------------------------------------------------
# SLIDE 29: SCOREBOARD (Replacing Blue Table, Real 407x Ratio)
# -------------------------------------------------------------
s29 = prs.slides.add_slide(blank_layout)
set_bg(s29)
add_progress_and_tag(s29, 29, "05 / THE VERDICT")
add_header(s29, "COMPREHENSIVE SCOREBOARD", "Empirical metrics and asymptotic complexities synthesized")

# Real computed ratio at N=10,000
score_rows = [
    ("BEST CASE", "1 comparison (0.000002 ms)", "1 comparison (0.000002 ms)", "O(1) vs O(1) [Tie]"),
    ("AVERAGE CASE", "5,000.5 comparisons", "12.3 comparisons", f"Binary wins {avg_ratio:.0f}x"),
    ("WORST CASE (N=10,000)", "10,000 comp (7.09 Î¼s)", "14 comp (0.035 Î¼s)", "Binary wins 714.3x"),
    ("AUXILIARY SPACE", "O(1) [0 bytes extra]", "O(1) [0 bytes extra]", "O(1) vs O(1) [Tie]")
]

sb_y = Inches(1.8)
row_h = Inches(1.1)
for idx, (title, lin_val, bin_val, summary) in enumerate(score_rows):
    cy = sb_y + idx * row_h
    add_box(s29, f"!!ScoreRow{idx+1}", Inches(1.0), cy, Inches(11.333), Inches(0.9), PANEL_COLOR, HAIRLINE_COLOR, 1)
    
    add_text(s29, f"!!ScoreTitle{idx+1}", Inches(1.3), cy + Inches(0.12), Inches(3.0), Inches(0.3), title, 14, MUTED_COLOR, True, font_name=FONT_CODE)
    add_text(s29, f"!!ScoreLin{idx+1}", Inches(1.3), cy + Inches(0.42), Inches(4.5), Inches(0.35), lin_val, 18, ACCENT_LIN, True, font_name=FONT_CODE)
    add_text(s29, f"!!ScoreBin{idx+1}", Inches(6.0), cy + Inches(0.42), Inches(4.0), Inches(0.35), bin_val, 18, ACCENT_BIN, True, font_name=FONT_CODE)
    add_text(s29, f"!!ScoreWin{idx+1}", Inches(9.5), cy + Inches(0.25), Inches(2.6), Inches(0.4), summary, 14, ACCENT_SUCCESS, True, PP_ALIGN.RIGHT, FONT_CODE)

add_notes(s29, f"This scoreboard synthesizes our empirical results and theoretical bounds. While both algorithms achieve O(1) best-case performance and require zero auxiliary memory, binary search delivers an average 407x speedup and a 714.3x worst-case advantage across 100,000 repetitions.")

# -------------------------------------------------------------
# SLIDE 30: THE VERDICT
# -------------------------------------------------------------
s30 = prs.slides.add_slide(blank_layout)
set_bg(s30)
add_progress_and_tag(s30, 30, "05 / THE VERDICT")
add_header(s30, "THE ARCHITECTURAL VERDICT", "Three governing principles for system design")

add_text(s30, "!!VerdictLine1", Inches(1.0), Inches(2.2), Inches(11.333), Inches(1.2), 
    "Sorted + Many Queries + Big N  =  Binary", 38, ACCENT_BIN, True, font_name=FONT_HEAD)

add_text(s30, "!!VerdictLine2", Inches(1.0), Inches(3.6), Inches(11.333), Inches(1.2), 
    "Unsorted or Single Query  =  Linear", 38, ACCENT_LIN, True, font_name=FONT_HEAD)

add_text(s30, "!!VerdictLine3", Inches(1.0), Inches(5.0), Inches(11.333), Inches(1.2), 
    "Sorting Costs O(N log N): Amortize or Lose.", 32, MUTED_COLOR, True, font_name=FONT_HEAD)

add_notes(s30, "Our engineering verdict establishes three governing principles. Binary search is indispensable when data is pre-sorted, queries are frequent, and N is large. Conversely, linear search remains superior for unsorted collections or single queries, because sorting an array requires O(N log N) time, which negates search gains unless amortized over many lookups.")

# -------------------------------------------------------------
# SLIDE 31: FUTURE SCOPE
# -------------------------------------------------------------
s31 = prs.slides.add_slide(blank_layout)
set_bg(s31)
add_progress_and_tag(s31, 31, "05 / THE VERDICT")
add_header(s31, "FUTURE RESEARCH SCOPE", "Emerging paradigms in search optimization")

fut_w = Inches(3.5)
fut_h = Inches(4.2)
fut_y = Inches(1.8)

add_box(s31, "!!FutureBox1", Inches(1.0), fut_y, fut_w, fut_h, PANEL_COLOR, HAIRLINE_COLOR, 1)
add_text(s31, "!!FutureTerm1", Inches(1.3), fut_y + Inches(0.4), fut_w - Inches(0.4), Inches(0.75), "INTERPOLATION SEARCH", 16, ACCENT_BIN, True)
add_text(s31, "!!FutureDesc1", Inches(1.3), fut_y + Inches(1.3), fut_w - Inches(0.6), Inches(2.2), "O(log log N) lookup for uniformly distributed numerical datasets, predicting target positions proportionally.", 18, MUTED_COLOR, False, font_name=FONT_BODY)

add_box(s31, "!!FutureBox2", Inches(4.9), fut_y, fut_w, fut_h, PANEL_COLOR, HAIRLINE_COLOR, 1)
add_text(s31, "!!FutureTerm2", Inches(5.2), fut_y + Inches(0.4), fut_w - Inches(0.4), Inches(0.75), "CACHE-AWARE LAYOUTS", 16, ACCENT_LIN, True)
add_text(s31, "!!FutureDesc2", Inches(5.2), fut_y + Inches(1.3), fut_w - Inches(0.6), Inches(2.2), "Branch-free binary search and Eytzinger layout for CPU L1/L2 cache pre-fetch efficiency.", 18, MUTED_COLOR, False, font_name=FONT_BODY)

add_box(s31, "!!FutureBox3", Inches(8.8), fut_y, fut_w, fut_h, PANEL_COLOR, HAIRLINE_COLOR, 1)
add_text(s31, "!!FutureTerm3", Inches(9.1), fut_y + Inches(0.4), fut_w - Inches(0.4), Inches(0.75), "EXPONENTIAL SEARCH", 16, ACCENT_SUCCESS, True)
add_text(s31, "!!FutureDesc3", Inches(9.1), fut_y + Inches(1.3), fut_w - Inches(0.6), Inches(2.2), "Sublinear searches on unbounded or infinite streaming data structures without prior knowledge of size.", 18, MUTED_COLOR, False, font_name=FONT_BODY)
# Enable word wrap on all 6 future-research text boxes (titles + descs)
for shape in s31.shapes:
    if shape.name.startswith("!!Future") and shape.has_text_frame:
        shape.text_frame.word_wrap = True

add_notes(s31, "For future research, we propose benchmarking Interpolation Search for uniformly distributed keys, evaluating cache line pre-fetching with branch-free binary search, and analyzing Exponential Search for unbounded streams across 100,000 repetitions.")

# -------------------------------------------------------------
# SLIDE 32: CLOSING LOOP â€” QUESTIONS & DISCUSSION
# -------------------------------------------------------------
s32 = prs.slides.add_slide(blank_layout)
set_bg(s32)
add_progress_and_tag(s32, 32, "")
# Linear and Binary return to Slide 1 hero positions!
add_text(s32, "!!WordLinear", Inches(1.0), Inches(2.0), Inches(5.0), Inches(1.8), "LINEAR", 90, ACCENT_LIN, True, PP_ALIGN.RIGHT)
add_text(s32, "!!WordVS", Inches(6.1), Inches(2.5), Inches(1.2), Inches(1.0), "VS", 36, MUTED_COLOR, True, PP_ALIGN.CENTER)
add_text(s32, "!!WordBinary", Inches(7.0), Inches(2.0), Inches(5.933), Inches(1.8), "BINARY", 90, ACCENT_BIN, True, PP_ALIGN.LEFT)

add_text(s32, "!!ClosingTitle", Inches(1.0), Inches(4.2), Inches(11.333), Inches(0.8), "QUESTIONS & DISCUSSION", 32, TEXT_COLOR, True, PP_ALIGN.CENTER, FONT_HEAD)
add_text(s32, "!!ClosingSub", Inches(1.0), Inches(5.0), Inches(11.333), Inches(0.5), "Performance Analysis of Searching Algorithms in C", 18, MUTED_COLOR, False, PP_ALIGN.CENTER, FONT_BODY)

# Team credentials and registration numbers
add_box(s32, "!!FinalTeamBox", Inches(1.0), Inches(6.0), Inches(11.333), Inches(0.7), PANEL_COLOR, HAIRLINE_COLOR, 1)
add_text(s32, "!!FinalTeamReg", Inches(1.2), Inches(6.2), Inches(11.0), Inches(0.4), TEAM_REGS, 16, TEXT_COLOR, True, PP_ALIGN.CENTER, FONT_CODE)

add_notes(s32, "Thank you for your time. In this presentation, we demonstrated empirical comparison bounds, exact CPU execution durations, and architectural crossover points between Linear and Binary Search in C. We are now happy to answer your questions.")

# -------------------------------------------------------------
# SAVE RAW PRESENTATION
# -------------------------------------------------------------
raw_pptx = "temp_v4_raw.pptx"
prs.save(raw_pptx)
print(f"Generated {len(prs.slides)} slides in raw presentation.")

# -------------------------------------------------------------
# 4. INJECT OPENXML TRANSITIONS (Morph & Section Fades)
# -------------------------------------------------------------
final_pptx = "project_presentation_v4.pptx"
extract_dir = "temp_pptx_v4_extract"

if os.path.exists(extract_dir):
    shutil.rmtree(extract_dir)

with zipfile.ZipFile(raw_pptx, 'r') as zip_ref:
    zip_ref.extractall(extract_dir)

slides_dir = os.path.join(extract_dir, "ppt", "slides")
num_slides = len(prs.slides)

# Section boundaries use Fade through black (0.8s)
# Section 1 (Slide 4), Section 2 (Slide 11), Section 3 (Slide 14), Section 4 (Slide 16), Section 5 (Slide 29)
section_fade_slides = {4, 11, 14, 16, 29}

morph_xml_str = """
<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
  <mc:Choice xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" Requires="p159">
    <p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" spd="med" advClick="1" p14:dur="1200">
      <p159:morph option="byObject"/>
    </p:transition>
  </mc:Choice>
  <mc:Fallback>
    <p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" spd="med" advClick="1">
      <p:fade/>
    </p:transition>
  </mc:Fallback>
</mc:AlternateContent>
"""

fade_xml_str = """
<p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" spd="med" advClick="1">
  <p:fade/>
</p:transition>
"""

for idx in range(2, num_slides + 1):
    slide_xml_path = os.path.join(slides_dir, f"slide{idx}.xml")
    if not os.path.exists(slide_xml_path):
        continue

    with open(slide_xml_path, 'r', encoding='utf-8') as f:
        content = f.read()

    trans_str = fade_xml_str if idx in section_fade_slides else morph_xml_str
    content = content.replace('</p:sld>', trans_str + '</p:sld>')

    with open(slide_xml_path, 'w', encoding='utf-8') as f:
        f.write(content)

    trans_type = "Section Fade" if idx in section_fade_slides else "Morph"
    print(f"Applied {trans_type} to slide {idx}")

# Repackage into final_pptx
with zipfile.ZipFile(final_pptx, 'w', zipfile.ZIP_DEFLATED) as zip_out:
    for foldername, subfolders, filenames in os.walk(extract_dir):
        for filename in filenames:
            filepath = os.path.join(foldername, filename)
            arcname = os.path.relpath(filepath, extract_dir)
            zip_out.write(filepath, arcname)

if os.path.exists(extract_dir):
    shutil.rmtree(extract_dir)
if os.path.exists(raw_pptx):
    os.remove(raw_pptx)

print(f"Final presentation successfully created: {final_pptx}")



