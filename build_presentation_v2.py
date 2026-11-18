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
test_cases_1000 = {tc["name"]: tc for tc in bench_data["test_cases_1000"]}

def calc_comp(n):
    lin = n
    bin_comp = math.floor(math.log2(n)) + 1
    ratio = lin / bin_comp
    pct = ((lin - bin_comp) / lin) * 100.0
    return lin, bin_comp, ratio, pct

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

# Presentation Dimensions: 16:9 widescreen
SLIDE_WIDTH  = Inches(13.333)
SLIDE_HEIGHT = Inches(7.50)

prs = Presentation()
prs.slide_width  = SLIDE_WIDTH
prs.slide_height = SLIDE_HEIGHT
blank_layout = prs.slide_layouts[6]

# -------------------------------------------------------------
# 3. HELPER FUNCTIONS FOR SHAPES, TEXT, & SPEAKER NOTES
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
    tf.word_wrap = True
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

def add_code_panel(slide, name, left, top, width, height, lines, active_line_idx):
    box = add_box(slide, name, left, top, width, height, PANEL_COLOR, HAIRLINE_COLOR, 1)
    tx = slide.shapes.add_textbox(left + Inches(0.2), top + Inches(0.15), width - Inches(0.4), height - Inches(0.3))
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
        run.font.size = Pt(22)
        if idx == active_line_idx:
            run.font.color.rgb = ACCENT_SUCCESS if "return" in line else ACCENT_BIN if "mid" in line else ACCENT_LIN
            run.font.bold = True
        else:
            run.font.color.rgb = MUTED_COLOR
            run.font.bold = False
    return box

print("Helper definitions loaded successfully.")

# -------------------------------------------------------------
# SLIDE 1: HERO
# -------------------------------------------------------------
s1 = prs.slides.add_slide(blank_layout)
set_bg(s1)
add_text(s1, "!!WordLinear", Inches(1.0), Inches(2.2), Inches(5.0), Inches(1.8), "LINEAR", 90, ACCENT_LIN, True, PP_ALIGN.RIGHT)
add_text(s1, "!!WordVS", Inches(6.1), Inches(2.7), Inches(1.2), Inches(1.0), "VS", 36, MUTED_COLOR, True, PP_ALIGN.CENTER)
add_text(s1, "!!WordBinary", Inches(7.4), Inches(2.2), Inches(5.0), Inches(1.8), "BINARY", 90, ACCENT_BIN, True, PP_ALIGN.LEFT)
add_text(s1, "!!Subhero", Inches(1.0), Inches(4.3), Inches(11.333), Inches(0.6), "SEARCH ALGORITHM PERFORMANCE BENCHMARK IN C", 20, MUTED_COLOR, False, PP_ALIGN.CENTER, FONT_BODY)
add_text(s1, "!!TeamReg", Inches(1.0), Inches(6.3), Inches(11.333), Inches(0.5), TEAM_REGS, 14, DIM_COLOR, False, PP_ALIGN.CENTER, FONT_CODE)
add_notes(s1, "Good morning. In this research project, we empirically analyze and compare Linear Search and Binary Search in C across varying array sizes from 100 to 10,000 elements. We measure both discrete hardware comparison operations and exact CPU execution durations. Our objective is to determine the precise operational crossover points where algorithmic theory meets real-world execution.")

# -------------------------------------------------------------
# SLIDE 2: THE CORE QUESTION
# -------------------------------------------------------------
s2 = prs.slides.add_slide(blank_layout)
set_bg(s2)
add_text(s2, "!!WordLinear", Inches(1.0), Inches(0.6), Inches(3.0), Inches(0.6), "LINEAR", 28, ACCENT_LIN_DIM, True, PP_ALIGN.LEFT)
add_text(s2, "!!WordBinary", Inches(9.333), Inches(0.6), Inches(3.0), Inches(0.6), "BINARY", 28, ACCENT_BIN_DIM, True, PP_ALIGN.RIGHT)
add_text(s2, "!!Question", Inches(1.0), Inches(2.6), Inches(11.333), Inches(1.8), "When does halving win?", 76, TEXT_COLOR, True, PP_ALIGN.CENTER)
add_text(s2, "!!QuestionSub", Inches(1.0), Inches(4.4), Inches(11.333), Inches(0.8), "Empirical limits of divide-and-conquer in memory.", 22, MUTED_COLOR, False, PP_ALIGN.CENTER, FONT_BODY)
add_notes(s2, "While Big-O notation teaches us that logarithmic time always dominates linear time asymptotically, practical computer systems introduce memory hierarchies, cache lines, and branch prediction. We ask a fundamental question: under what concrete data distributions and array sizes does binary search truly outperform linear search, and when does sequential access hold the advantage?")

# -------------------------------------------------------------
# SLIDE 3: ROADMAP OVERVIEW
# -------------------------------------------------------------
s3 = prs.slides.add_slide(blank_layout)
set_bg(s3)
add_text(s3, "!!WordLinear", Inches(1.0), Inches(0.6), Inches(3.0), Inches(0.6), "LINEAR", 28, ACCENT_LIN_DIM, True, PP_ALIGN.LEFT)
add_text(s3, "!!WordBinary", Inches(9.333), Inches(0.6), Inches(3.0), Inches(0.6), "BINARY", 28, ACCENT_BIN_DIM, True, PP_ALIGN.RIGHT)
add_text(s3, "!!OverviewTitle", Inches(1.0), Inches(1.2), Inches(11.333), Inches(0.6), "AGENDA", 18, MUTED_COLOR, True, PP_ALIGN.LEFT, FONT_BODY)

# 4 Big Overview Tiles (Named !!Zoom1 to !!Zoom4 for Slide Zoom)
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

add_notes(s3, "Our presentation is organized into four main sections. First, we examine the inner loop mechanics of both search algorithms on a shared sixteen-element dataset. Second, we stage a head-to-head race to visualize the halving cascade. Third, we present our empirical benchmark suite measuring operations and runtime from N=100 to N=10,000. Finally, we conclude with our architecture scoreboard and design verdict.")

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

    # Pointer shape
    if pointer_pos is not None:
        px = start_x + pointer_pos * (w + gap)
        ptr_color = ACCENT_SUCCESS if pointer_pos == found_index else ACCENT_LIN
        add_box(slide, "!!Pointer", px, y - Inches(0.4), w, Inches(0.3), ptr_color)
        add_text(slide, "!!PointerLabel", px, y - Inches(0.4), w, Inches(0.3), pointer_label, 12, RGBColor(0x0D, 0x0E, 0x11), True, PP_ALIGN.CENTER, FONT_CODE)

# -------------------------------------------------------------
# SLIDES 4-6: LINEAR SEARCH TRACE (1 -> 6 -> 11)
# -------------------------------------------------------------
# Core C code lines for Linear Search
lin_code = [
    "for (i = 0; i < n; i++) {",
    "    *comparisons += 1;",
    "    if (arr[i] == target)",
    "        return i;",
    "}"
]

# Slide 4: Linear Step 1 (Index 0, Value 1)
s4 = prs.slides.add_slide(blank_layout)
set_bg(s4)
add_text(s4, "!!TraceHeader", Inches(1.0), Inches(0.8), Inches(7.0), Inches(0.5), "LINEAR SEARCH: SEQUENTIAL SCAN", 28, TEXT_COLOR, True)
add_text(s4, "!!ArrayLabel", Inches(1.0), Inches(1.4), Inches(11.333), Inches(0.4), "A = [ 1 .. 16 ]   |   Target = 11", 16, MUTED_COLOR, False, PP_ALIGN.LEFT, FONT_CODE)
draw_16_cells(s4, active_indices=[0], found_index=None, dim_indices=[], pointer_pos=0, pointer_label="STEP 1")
add_code_panel(s4, "!!CodePanel", Inches(1.0), Inches(3.6), Inches(6.5), Inches(2.6), lin_code, 1)

add_text(s4, "!!CounterLinear", Inches(8.5), Inches(3.6), Inches(3.8), Inches(1.4), "1", 96, ACCENT_LIN, True, PP_ALIGN.LEFT)
add_text(s4, "!!CounterLabel", Inches(8.5), Inches(5.2), Inches(3.8), Inches(0.5), "COMPARISON", 18, MUTED_COLOR, True, PP_ALIGN.LEFT, FONT_BODY)
add_notes(s4, "Linear search evaluates array elements sequentially starting from index zero. At step one, the pointer inspects element one and increments our comparison accumulator. Since one does not match our target eleven, the search must continue to the next position.")

# Slide 5: Linear Step 6 (Index 5, Value 6)
s5 = prs.slides.add_slide(blank_layout)
set_bg(s5)
add_text(s5, "!!TraceHeader", Inches(1.0), Inches(0.8), Inches(7.0), Inches(0.5), "LINEAR SEARCH: SEQUENTIAL SCAN", 28, TEXT_COLOR, True)
add_text(s5, "!!ArrayLabel", Inches(1.0), Inches(1.4), Inches(11.333), Inches(0.4), "A = [ 1 .. 16 ]   |   Target = 11", 16, MUTED_COLOR, False, PP_ALIGN.LEFT, FONT_CODE)
draw_16_cells(s5, active_indices=[5], found_index=None, dim_indices=list(range(5)), pointer_pos=5, pointer_label="STEP 6")
add_code_panel(s5, "!!CodePanel", Inches(1.0), Inches(3.6), Inches(6.5), Inches(2.6), lin_code, 1)

add_text(s5, "!!CounterLinear", Inches(8.5), Inches(3.6), Inches(3.8), Inches(1.4), "6", 96, ACCENT_LIN, True, PP_ALIGN.LEFT)
add_text(s5, "!!CounterLabel", Inches(8.5), Inches(5.2), Inches(3.8), Inches(0.5), "COMPARISONS", 18, MUTED_COLOR, True, PP_ALIGN.LEFT, FONT_BODY)
add_notes(s5, "By the sixth iteration, the pointer has scanned six consecutive memory locations. Each step requires a separate comparison and memory access. In the average case, linear search will inspect half the dataset before encountering the target.")

# Slide 6: Linear Step 11 (Index 10, Value 11 - MATCH!)
s6 = prs.slides.add_slide(blank_layout)
set_bg(s6)
add_text(s6, "!!TraceHeader", Inches(1.0), Inches(0.8), Inches(7.0), Inches(0.5), "LINEAR SEARCH: TARGET RESOLVED", 28, TEXT_COLOR, True)
add_text(s6, "!!ArrayLabel", Inches(1.0), Inches(1.4), Inches(11.333), Inches(0.4), "A = [ 1 .. 16 ]   |   Target = 11", 16, MUTED_COLOR, False, PP_ALIGN.LEFT, FONT_CODE)
draw_16_cells(s6, active_indices=[], found_index=10, dim_indices=list(range(10)), pointer_pos=10, pointer_label="FOUND")
add_code_panel(s6, "!!CodePanel", Inches(1.0), Inches(3.6), Inches(6.5), Inches(2.6), lin_code, 3)

add_text(s6, "!!CounterLinear", Inches(8.5), Inches(3.6), Inches(3.8), Inches(1.4), "11", 96, ACCENT_SUCCESS, True, PP_ALIGN.LEFT)
add_text(s6, "!!CounterLabel", Inches(8.5), Inches(5.2), Inches(3.8), Inches(0.5), "COMPARISONS (O(N))", 18, ACCENT_SUCCESS, True, PP_ALIGN.LEFT, FONT_BODY)
add_notes(s6, "At the eleventh comparison, element eleven matches our target. Linear search terminates and returns index ten. In total, finding element eleven in a sixteen-element array required eleven sequential comparisons, illustrating direct O(N) dependency.")

print("Slides 4-6 created.")
# -------------------------------------------------------------
# SLIDES 7-10: BINARY SEARCH TRACE (Steps 1 -> 2 -> 3 -> 4)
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

    # Low Pointer
    lx = start_x + low_idx * (w + gap)
    add_box(slide, "!!Low", lx, y - Inches(0.4), w, Inches(0.3), ACCENT_BIN_DIM)
    add_text(slide, "!!LowLabel", lx, y - Inches(0.4), w, Inches(0.3), "LOW", 11, TEXT_COLOR, True, PP_ALIGN.CENTER, FONT_CODE)

    # Mid Pointer
    mx = start_x + mid_idx * (w + gap)
    mid_color = ACCENT_SUCCESS if found else ACCENT_BIN
    add_box(slide, "!!Mid", mx, y + h + Inches(0.1), w, Inches(0.3), mid_color)
    add_text(slide, "!!MidLabel", mx, y + h + Inches(0.1), w, Inches(0.3), "MID", 11, RGBColor(0x0D, 0x0E, 0x11), True, PP_ALIGN.CENTER, FONT_CODE)

    # High Pointer
    hx = start_x + high_idx * (w + gap)
    add_box(slide, "!!High", hx, y - Inches(0.4), w, Inches(0.3), ACCENT_BIN_DIM)
    add_text(slide, "!!HighLabel", hx, y - Inches(0.4), w, Inches(0.3), "HIGH", 11, TEXT_COLOR, True, PP_ALIGN.CENTER, FONT_CODE)

# Slide 7: Binary Step 1 (mid = 7, val = 8)
s7 = prs.slides.add_slide(blank_layout)
set_bg(s7)
add_text(s7, "!!TraceHeader", Inches(1.0), Inches(0.8), Inches(7.0), Inches(0.5), "BINARY SEARCH: STEP 1 (HALVING LEFT)", 28, TEXT_COLOR, True)
add_text(s7, "!!ArrayLabel", Inches(1.0), Inches(1.4), Inches(11.333), Inches(0.4), "A = [ 1 .. 16 ]   |   Target = 11", 16, MUTED_COLOR, False, PP_ALIGN.LEFT, FONT_CODE)
draw_binary_cells(s7, low_idx=0, mid_idx=7, high_idx=15, dim_indices=list(range(0, 8)), found=False)
add_code_panel(s7, "!!CodePanel", Inches(1.0), Inches(3.8), Inches(6.5), Inches(2.8), bin_code, 1)

add_text(s7, "!!CounterBinary", Inches(8.5), Inches(3.6), Inches(3.8), Inches(1.4), "1", 96, ACCENT_BIN, True, PP_ALIGN.LEFT)
add_text(s7, "!!CounterLabel", Inches(8.5), Inches(5.2), Inches(3.8), Inches(0.5), "COMPARISON (8 PRUNED)", 18, MUTED_COLOR, True, PP_ALIGN.LEFT, FONT_BODY)
add_notes(s7, "Now we observe Binary Search on the exact same dataset and target. With low at index zero and high at index fifteen, the algorithm computes midpoint seven with value eight. Because eight is less than eleven, all elements from one through eight are immediately pruned from the search space in a single comparison.")

# Slide 8: Binary Step 2 (mid = 11, val = 12)
s8 = prs.slides.add_slide(blank_layout)
set_bg(s8)
add_text(s8, "!!TraceHeader", Inches(1.0), Inches(0.8), Inches(7.0), Inches(0.5), "BINARY SEARCH: STEP 2 (HALVING RIGHT)", 28, TEXT_COLOR, True)
add_text(s8, "!!ArrayLabel", Inches(1.0), Inches(1.4), Inches(11.333), Inches(0.4), "A = [ 1 .. 16 ]   |   Target = 11", 16, MUTED_COLOR, False, PP_ALIGN.LEFT, FONT_CODE)
draw_binary_cells(s8, low_idx=8, mid_idx=11, high_idx=15, dim_indices=list(range(0, 8)) + list(range(11, 16)), found=False)
add_code_panel(s8, "!!CodePanel", Inches(1.0), Inches(3.8), Inches(6.5), Inches(2.8), bin_code, 4)

add_text(s8, "!!CounterBinary", Inches(8.5), Inches(3.6), Inches(3.8), Inches(1.4), "2", 96, ACCENT_BIN, True, PP_ALIGN.LEFT)
add_text(s8, "!!CounterLabel", Inches(8.5), Inches(5.2), Inches(3.8), Inches(0.5), "COMPARISONS (13 PRUNED)", 18, MUTED_COLOR, True, PP_ALIGN.LEFT, FONT_BODY)
add_notes(s8, "In step two, low shifts to index eight while high remains fifteen, yielding midpoint eleven with value twelve. Because twelve exceeds our target eleven, high is decremented to ten, eliminating the entire upper quadrant. Only three candidate elements remain after just two comparisons.")

# Slide 9: Binary Step 3 (mid = 9, val = 10)
s9 = prs.slides.add_slide(blank_layout)
set_bg(s9)
add_text(s9, "!!TraceHeader", Inches(1.0), Inches(0.8), Inches(7.0), Inches(0.5), "BINARY SEARCH: STEP 3 (CONVERGING)", 28, TEXT_COLOR, True)
add_text(s9, "!!ArrayLabel", Inches(1.0), Inches(1.4), Inches(11.333), Inches(0.4), "A = [ 1 .. 16 ]   |   Target = 11", 16, MUTED_COLOR, False, PP_ALIGN.LEFT, FONT_CODE)
draw_binary_cells(s9, low_idx=8, mid_idx=9, high_idx=10, dim_indices=list(range(0, 10)) + list(range(11, 16)), found=False)
add_code_panel(s9, "!!CodePanel", Inches(1.0), Inches(3.8), Inches(6.5), Inches(2.8), bin_code, 3)

add_text(s9, "!!CounterBinary", Inches(8.5), Inches(3.6), Inches(3.8), Inches(1.4), "3", 96, ACCENT_BIN, True, PP_ALIGN.LEFT)
add_text(s9, "!!CounterLabel", Inches(8.5), Inches(5.2), Inches(3.8), Inches(0.5), "COMPARISONS (1 REMAINING)", 18, MUTED_COLOR, True, PP_ALIGN.LEFT, FONT_BODY)
add_notes(s9, "In step three, the search range is bounded by index eight and ten. Midpoint nine yields value ten. Since ten is smaller than eleven, low advances to index ten. The remaining search interval has collapsed to exactly one element.")

# Slide 10: Binary Step 4 (mid = 10, val = 11 - MATCH!)
s10 = prs.slides.add_slide(blank_layout)
set_bg(s10)
add_text(s10, "!!TraceHeader", Inches(1.0), Inches(0.8), Inches(7.0), Inches(0.5), "BINARY SEARCH: TARGET RESOLVED", 28, TEXT_COLOR, True)
add_text(s10, "!!ArrayLabel", Inches(1.0), Inches(1.4), Inches(11.333), Inches(0.4), "A = [ 1 .. 16 ]   |   Target = 11", 16, MUTED_COLOR, False, PP_ALIGN.LEFT, FONT_CODE)
draw_binary_cells(s10, low_idx=10, mid_idx=10, high_idx=10, dim_indices=list(range(0, 10)) + list(range(11, 16)), found=True)
add_code_panel(s10, "!!CodePanel", Inches(1.0), Inches(3.8), Inches(6.5), Inches(2.8), bin_code, 2)

add_text(s10, "!!CounterBinary", Inches(8.5), Inches(3.6), Inches(3.8), Inches(1.4), "4", 96, ACCENT_SUCCESS, True, PP_ALIGN.LEFT)
add_text(s10, "!!CounterLabel", Inches(8.5), Inches(5.2), Inches(3.8), Inches(0.5), "COMPARISONS (O(log2 N))", 18, ACCENT_SUCCESS, True, PP_ALIGN.LEFT, FONT_BODY)
add_notes(s10, "At step four, low, high, and mid all converge on index ten. Element eleven matches our target, and the search terminates successfully. Binary search resolves the target in just four comparisons, compared to eleven for linear search on identical data.")

print("Slides 7-10 created.")
# -------------------------------------------------------------
# SLIDE 11: THE RACE (Side-by-Side Comparison)
# -------------------------------------------------------------
s11 = prs.slides.add_slide(blank_layout)
set_bg(s11)
add_text(s11, "!!RaceTitle", Inches(1.0), Inches(0.8), Inches(11.333), Inches(0.6), "THE RACE: 16 ELEMENTS, TARGET = 11", 28, TEXT_COLOR, True)

# Linear Row
add_text(s11, "!!LinRowLabel", Inches(1.0), Inches(1.6), Inches(4.0), Inches(0.4), "LINEAR SEARCH (11 STEPS)", 16, ACCENT_LIN, True, font_name=FONT_BODY)
for i in range(16):
    cx = Inches(1.0) + i * (Inches(0.65) + Inches(0.06))
    f = ACCENT_SUCCESS if i == 10 else ACCENT_LIN if i < 10 else PANEL_COLOR
    add_box(s11, f"!!RaceLinCell{i+1}", cx, Inches(2.1), Inches(0.65), Inches(0.7), f, HAIRLINE_COLOR, 1)
    add_text(s11, f"!!RaceLinCell{i+1}_t", cx, Inches(2.25), Inches(0.65), Inches(0.4), str(i+1), 18, RGBColor(0x0D,0x0E,0x11) if i<=10 else MUTED_COLOR, True, PP_ALIGN.CENTER, FONT_CODE)

# Binary Row
add_text(s11, "!!BinRowLabel", Inches(1.0), Inches(3.2), Inches(4.0), Inches(0.4), "BINARY SEARCH (4 STEPS)", 16, ACCENT_BIN, True, font_name=FONT_BODY)
bin_visited = [7, 11, 9, 10] # Mids evaluated: 7(8), 11(12), 9(10), 10(11)
for i in range(16):
    cx = Inches(1.0) + i * (Inches(0.65) + Inches(0.06))
    f = ACCENT_SUCCESS if i == 10 else ACCENT_BIN if i in bin_visited else PANEL_COLOR
    add_box(s11, f"!!RaceBinCell{i+1}", cx, Inches(3.7), Inches(0.65), Inches(0.7), f, HAIRLINE_COLOR, 1)
    add_text(s11, f"!!RaceBinCell{i+1}_t", cx, Inches(3.85), Inches(0.65), Inches(0.4), str(i+1), 18, RGBColor(0x0D,0x0E,0x11) if i in bin_visited else MUTED_COLOR, True, PP_ALIGN.CENTER, FONT_CODE)

# Summary Badge
add_box(s11, "!!RaceBadgeBox", Inches(1.0), Inches(5.0), Inches(11.333), Inches(1.4), PANEL_COLOR, ACCENT_SUCCESS, 2)
add_text(s11, "!!RaceBadge", Inches(1.4), Inches(5.35), Inches(10.5), Inches(0.7), "63.6% FEWER COMPARISONS", 38, ACCENT_SUCCESS, True, PP_ALIGN.CENTER)
add_notes(s11, "Here we contrast both search paths simultaneously. Linear search traversed eleven discrete memory locations, while binary search isolated the key in four evaluations. This represents an immediate 63.6% reduction in comparisons on a tiny dataset of only sixteen numbers.")

# -------------------------------------------------------------
# SLIDES 12-13: HALVING STAIRCASE
# -------------------------------------------------------------
# Slide 12: Halving Step 1 (10,000 -> 5,000 -> 2,500)
s12 = prs.slides.add_slide(blank_layout)
set_bg(s12)
add_text(s12, "!!StairTitle", Inches(1.0), Inches(0.8), Inches(11.333), Inches(0.6), "EXPONENTIAL PRUNING", 28, TEXT_COLOR, True)
add_text(s12, "!!StairSub", Inches(1.0), Inches(1.4), Inches(11.333), Inches(0.5), "75% of search space eliminated in two checks.", 20, MUTED_COLOR, False, font_name=FONT_BODY)

add_box(s12, "!!Stair10k", Inches(1.0), Inches(2.4), Inches(11.0), Inches(0.9), ACCENT_BIN, None)
add_text(s12, "!!Stair10k_t", Inches(1.3), Inches(2.65), Inches(4.0), Inches(0.5), "10,000 ELEMENTS", 20, RGBColor(0x0D,0x0E,0x11), True, font_name=FONT_HEAD)

add_box(s12, "!!Stair5k", Inches(1.0), Inches(3.6), Inches(5.5), Inches(0.9), ACCENT_BIN, None)
add_text(s12, "!!Stair5k_t", Inches(1.3), Inches(3.85), Inches(4.0), Inches(0.5), "5,000 ELEMENTS (STEP 1)", 20, RGBColor(0x0D,0x0E,0x11), True, font_name=FONT_HEAD)

add_box(s12, "!!Stair2500", Inches(1.0), Inches(4.8), Inches(2.75), Inches(0.9), ACCENT_BIN, None)
add_text(s12, "!!Stair2500_t", Inches(1.3), Inches(5.05), Inches(4.0), Inches(0.5), "2,500 ELEMENTS (STEP 2)", 18, RGBColor(0x0D,0x0E,0x11), True, font_name=FONT_HEAD)
add_notes(s12, "To understand the scaling power of binary search, consider an initial collection of ten thousand items. A single division removes five thousand items at once. A second division discards another twenty-five hundred items, shrinking the domain by seventy-five percent in two operations.")

# Slide 13: Halving Step 2 (Cascade to 1: 14 Steps)
s13 = prs.slides.add_slide(blank_layout)
set_bg(s13)
add_text(s13, "!!StairTitle", Inches(1.0), Inches(0.8), Inches(11.333), Inches(0.6), "BINARY BOUND: 14 STEPS", 28, TEXT_COLOR, True)
add_text(s13, "!!StairSub", Inches(1.0), Inches(1.4), Inches(11.333), Inches(0.5), "floor(log2 10,000) + 1 = 14 comparisons ceiling.", 20, MUTED_COLOR, False, font_name=FONT_BODY)

# Cascade bars
cascade_vals = [10000, 5000, 2500, 1250, 625, 312, 156, 78, 39, 19, 9, 4, 2, 1]
for idx, v in enumerate(cascade_vals):
    bw = max(Inches(0.15), Inches(11.0 * (v / 10000.0)))
    by = Inches(2.2) + idx * Inches(0.32)
    add_box(s13, f"!!CascadeBar_{idx}", Inches(1.0), by, bw, Inches(0.24), ACCENT_BIN if idx < 13 else ACCENT_SUCCESS)

add_text(s13, "!!StairGiantCount", Inches(8.0), Inches(2.8), Inches(4.5), Inches(1.8), "14", 120, ACCENT_SUCCESS, True, PP_ALIGN.RIGHT)
add_text(s13, "!!StairGiantLabel", Inches(8.0), Inches(4.7), Inches(4.5), Inches(0.5), "MAX CHECKS REQUIRED", 18, TEXT_COLOR, True, PP_ALIGN.RIGHT, FONT_BODY)
add_notes(s13, "Continuing the division, ten thousand elements collapse to a single item in exactly fourteen steps. Where linear search may require up to ten thousand comparisons, binary search guarantees resolution in at most fourteen checks.")

# -------------------------------------------------------------
# SLIDES 14-15: INTERACTIVE LIVE DEMO MOCK
# -------------------------------------------------------------
def draw_app_ui(slide, n_val, target_val, thumb_x_inch, terminal_lines):
    # App Frame
    add_box(slide, "!!AppFrame", Inches(1.0), Inches(1.0), Inches(11.333), Inches(5.6), PANEL_COLOR, HAIRLINE_COLOR, 1)
    add_text(slide, "!!AppTitle", Inches(1.4), Inches(1.3), Inches(8.0), Inches(0.4), "LIVE INTERACTIVE BENCHMARK RUNNER", 16, MUTED_COLOR, True, font_name=FONT_BODY)

    # Controls row
    # Slider
    add_text(slide, "!!CtrlSliderLabel", Inches(1.4), Inches(1.9), Inches(3.0), Inches(0.3), f"ARRAY SIZE (N): {n_val}", 14, TEXT_COLOR, True, font_name=FONT_CODE)
    add_box(slide, "!!CtrlSliderTrack", Inches(1.4), Inches(2.3), Inches(4.0), Inches(0.08), HAIRLINE_COLOR)
    add_box(slide, "!!CtrlSliderThumb", Inches(thumb_x_inch), Inches(2.18), Inches(0.32), Inches(0.32), ACCENT_BIN)

    # Target Input Box
    add_text(slide, "!!CtrlTargetLabel", Inches(5.8), Inches(1.9), Inches(2.5), Inches(0.3), "TARGET VALUE", 14, TEXT_COLOR, True, font_name=FONT_CODE)
    add_box(slide, "!!CtrlTargetBox", Inches(5.8), Inches(2.2), Inches(2.2), Inches(0.4), BG_COLOR, HAIRLINE_COLOR, 1)
    add_text(slide, "!!CtrlTargetVal", Inches(6.0), Inches(2.25), Inches(1.8), Inches(0.3), str(target_val), 16, TEXT_COLOR, True, font_name=FONT_CODE)

    # Run Button
    add_box(slide, "!!CtrlRunBtn", Inches(8.4), Inches(2.2), Inches(2.0), Inches(0.4), TEXT_COLOR)
    add_text(slide, "!!CtrlRunTxt", Inches(8.4), Inches(2.25), Inches(2.0), Inches(0.3), "RUN SEARCH", 14, RGBColor(0x0D,0x0E,0x11), True, PP_ALIGN.CENTER, FONT_HEAD)

    # Terminal window
    add_box(slide, "!!MockTerminal", Inches(1.4), Inches(2.9), Inches(10.533), Inches(3.2), BG_COLOR, HAIRLINE_COLOR, 1)
    add_text(slide, "!!MockTermBar", Inches(1.6), Inches(3.05), Inches(10.0), Inches(0.3), "• • •   search.exe — Interactive Shell Output", 13, MUTED_COLOR, False, font_name=FONT_CODE)
    
    term_text = "\n".join(terminal_lines)
    add_text(slide, "!!MockTermLines", Inches(1.6), Inches(3.5), Inches(10.0), Inches(2.4), term_text, 15, ACCENT_SUCCESS, False, font_name=FONT_CODE)

    # Localhost footer
    add_text(slide, "!!AppFooter", Inches(1.4), Inches(6.8), Inches(10.5), Inches(0.3), "Live visualizer active at: http://localhost:3456", 14, MUTED_COLOR, False, font_name=FONT_CODE)

# Slide 14: Demo N = 100
s14 = prs.slides.add_slide(blank_layout)
set_bg(s14)
lines_14 = [
    "Searching target in array of size N = 100...",
    "Element found at index: 99",
    "",
    "Algorithm          Comparisons     Time (ms)",
    "--------------------------------------------------",
    "Linear Search      100             0.000086",
    "Binary Search        7             0.000015",
    "",
    "Result: Binary Search completed with 14.3x fewer comparisons."
]
draw_app_ui(s14, n_val="100", target_val="100", thumb_x_inch=1.5, terminal_lines=lines_14)
add_notes(s14, "To make our analysis verifiable and interactive, we built a native web application served locally on port 3456. In this first state with N equal to one hundred, linear search requires one hundred comparisons while binary search needs only seven.")

# Slide 15: Demo N = 1,000, Target = 750
s15 = prs.slides.add_slide(blank_layout)
set_bg(s15)
lines_15 = [
    "Searching target in array of size N = 1,000...",
    "Element found at index: 749",
    "",
    "Algorithm          Comparisons     Time (ms)",
    "--------------------------------------------------",
    "Linear Search      750             0.000540",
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
add_text(s16, "!!CondHeader", Inches(1.0), Inches(0.8), Inches(11.333), Inches(0.6), "N = 1,000: FOUR BOUNDARY CONDITIONS", 28, TEXT_COLOR, True)

tc_w = Inches(2.65)
tc_h = Inches(4.5)
tc_y = Inches(1.8)

# Tile Beg
add_box(s16, "!!TileBeg", Inches(1.0), tc_y, tc_w, tc_h, PANEL_COLOR, HAIRLINE_COLOR, 1)
add_text(s16, "!!TileBeg_t", Inches(1.2), tc_y + Inches(0.3), tc_w - Inches(0.4), Inches(0.4), "BEGINNING", 18, ACCENT_LIN, True)
add_text(s16, "!!TileBeg_val", Inches(1.2), tc_y + Inches(1.1), tc_w - Inches(0.4), Inches(1.0), "1 vs 9", 40, TEXT_COLOR, True, font_name=FONT_HEAD)
add_text(s16, "!!TileBeg_sub", Inches(1.2), tc_y + Inches(2.4), tc_w - Inches(0.4), Inches(1.5), "Target: 1\n\nLinear: 1 comp\nBinary: 9 comp\n\nLinear wins 9x", 16, MUTED_COLOR, False, font_name=FONT_BODY)

# Tile Mid
add_box(s16, "!!TileMid", Inches(3.9), tc_y, tc_w, tc_h, PANEL_COLOR, HAIRLINE_COLOR, 1)
add_text(s16, "!!TileMid_t", Inches(4.1), tc_y + Inches(0.3), tc_w - Inches(0.4), Inches(0.4), "MIDDLE", 18, ACCENT_BIN, True)
add_text(s16, "!!TileMid_val", Inches(4.1), tc_y + Inches(1.1), tc_w - Inches(0.4), Inches(1.0), "500 vs 1", 40, TEXT_COLOR, True, font_name=FONT_HEAD)
add_text(s16, "!!TileMid_sub", Inches(4.1), tc_y + Inches(2.4), tc_w - Inches(0.4), Inches(1.5), "Target: 500\n\nLinear: 500 comp\nBinary: 1 comp\n\nBinary wins 500x", 16, MUTED_COLOR, False, font_name=FONT_BODY)

# Tile End
add_box(s16, "!!TileEnd", Inches(6.8), tc_y, tc_w, tc_h, PANEL_COLOR, HAIRLINE_COLOR, 1)
add_text(s16, "!!TileEnd_t", Inches(7.0), tc_y + Inches(0.3), tc_w - Inches(0.4), Inches(0.4), "END (WORST)", 18, TEXT_COLOR, True)
add_text(s16, "!!TileEnd_val", Inches(7.0), tc_y + Inches(1.1), tc_w - Inches(0.4), Inches(1.0), "1,000 vs 10", 36, TEXT_COLOR, True, font_name=FONT_HEAD)
add_text(s16, "!!TileEnd_sub", Inches(7.0), tc_y + Inches(2.4), tc_w - Inches(0.4), Inches(1.5), "Target: 1,000\n\nLinear: 1,000 comp\nBinary: 10 comp\n\nBinary wins 100x", 16, MUTED_COLOR, False, font_name=FONT_BODY)

# Tile Not Found
add_box(s16, "!!TileNotFound", Inches(9.7), tc_y, tc_w, tc_h, PANEL_COLOR, HAIRLINE_COLOR, 1)
add_text(s16, "!!TileNotFound_t", Inches(9.9), tc_y + Inches(0.3), tc_w - Inches(0.4), Inches(0.4), "NOT FOUND", 18, MUTED_COLOR, True)
add_text(s16, "!!TileNotFound_val", Inches(9.9), tc_y + Inches(1.1), tc_w - Inches(0.4), Inches(1.0), "1,000 vs 10", 36, TEXT_COLOR, True, font_name=FONT_HEAD)
add_text(s16, "!!TileNotFound_sub", Inches(9.9), tc_y + Inches(2.4), tc_w - Inches(0.4), Inches(1.5), "Target: 1,001\n\nLinear: 1,000 comp\nBinary: 10 comp\n\nBinary wins 100x", 16, MUTED_COLOR, False, font_name=FONT_BODY)

add_notes(s16, "We evaluated four standardized boundary conditions across our benchmark suite: beginning of the array, exact middle, final element, and an absent target. This reveals the complete operational spectrum beyond pure worst-case scenarios.")

# Slide 17: Zoom into Beginning (Linear Wins)
s17 = prs.slides.add_slide(blank_layout)
set_bg(s17)
add_box(s17, "!!TileBeg", Inches(1.0), Inches(1.0), Inches(11.333), Inches(5.6), PANEL_COLOR, ACCENT_LIN, 2)
add_text(s17, "!!BegHeadline", Inches(1.6), Inches(1.6), Inches(10.0), Inches(0.8), "LINEAR WINS AT INDEX 0", 48, ACCENT_LIN, True)
add_text(s17, "!!BegNumberHero", Inches(1.6), Inches(2.8), Inches(6.0), Inches(1.6), "1 vs 9", 110, TEXT_COLOR, True, font_name=FONT_HEAD)
add_text(s17, "!!BegTakeaway", Inches(7.8), Inches(2.9), Inches(4.2), Inches(3.0), "Target is at index 0.\n\nLinear Search checks index 0 first and exits immediately (1 comparison).\n\nBinary Search has no prior location knowledge; it must bisect 9 times.", 20, MUTED_COLOR, False, font_name=FONT_BODY)
add_notes(s17, "Here we examine the single condition where Linear Search unequivocally wins. When the target key resides at the very beginning of the dataset, linear search succeeds on its first comparison. Binary search, having no prior knowledge of target location, must bisect the array nine times before converging on index zero.")

print("Slides 11-17 created.")
# -------------------------------------------------------------
# SLIDES 18-23: PERSISTENT "INPUT N" GRAPH SCENE (COMPARISONS)
# -------------------------------------------------------------
def draw_chart_scene(slide, n_val, lin_val, bin_val, ratio_str, thumb_pct, note_text):
    set_bg(slide)
    
    # Top info
    add_text(slide, "!!NLabel", Inches(1.0), Inches(0.6), Inches(4.5), Inches(0.5), f"N = {n_val:,}", 32, TEXT_COLOR, True)
    add_text(slide, "!!XFewerBadge", Inches(6.0), Inches(0.6), Inches(6.333), Inches(0.5), f"{ratio_str} FEWER COMPARISONS", 28, ACCENT_SUCCESS, True, PP_ALIGN.RIGHT)

    # Slider control
    slider_x = Inches(1.0)
    slider_w = Inches(11.333)
    add_box(slide, "!!Slider", slider_x, Inches(1.3), slider_w, Inches(0.08), HAIRLINE_COLOR)
    
    thumb_x = slider_x + Inches(slider_w.inches * thumb_pct) - Inches(0.17)
    add_box(slide, "!!SliderThumb", thumb_x, Inches(1.17), Inches(0.35), Inches(0.35), TEXT_COLOR)

    # Chart Area
    base_y = Inches(6.0)
    chart_h = Inches(3.6)
    add_box(slide, "!!Baseline", Inches(1.0), base_y, slider_w, Inches(0.02), HAIRLINE_COLOR)
    add_text(slide, "!!AxisMax", Inches(0.1), Inches(2.3), Inches(0.8), Inches(0.3), "10,000", 14, MUTED_COLOR, False, PP_ALIGN.RIGHT, FONT_CODE)

    # Linear Bar
    bar_w = Inches(2.4)
    lin_h = max(Pt(6), Inches(chart_h.inches * (lin_val / 10000.0)))
    lin_top = base_y - lin_h
    add_box(slide, "!!BarLinear", Inches(3.2), lin_top, bar_w, lin_h, ACCENT_LIN)
    add_text(slide, "!!ValLinear", Inches(2.2), lin_top - Inches(0.6), Inches(4.4), Inches(0.5), f"{lin_val:,}", 32, ACCENT_LIN, True, PP_ALIGN.CENTER)
    add_text(slide, "!!LabelLinear", Inches(3.2), base_y + Inches(0.15), bar_w, Inches(0.4), "LINEAR SEARCH", 16, MUTED_COLOR, True, PP_ALIGN.CENTER, FONT_BODY)

    # Binary Bar (min height 6px = Pt(6))
    bin_h = max(Pt(6), Inches(chart_h.inches * (bin_val / 10000.0)))
    bin_top = base_y - bin_h
    add_box(slide, "!!BarBinary", Inches(7.6), bin_top, bar_w, bin_h, ACCENT_BIN)
    add_text(slide, "!!ValBinary", Inches(6.6), bin_top - Inches(0.6), Inches(4.4), Inches(0.5), str(bin_val), 32, ACCENT_BIN, True, PP_ALIGN.CENTER)
    add_text(slide, "!!LabelBinary", Inches(7.6), base_y + Inches(0.15), bar_w, Inches(0.4), "BINARY SEARCH", 16, MUTED_COLOR, True, PP_ALIGN.CENTER, FONT_BODY)

    add_notes(slide, note_text)

# Slide 18: N = 100
s18 = prs.slides.add_slide(blank_layout)
l18, b18, r18, _ = calc_comp(100)
draw_chart_scene(s18, 100, l18, b18, f"{r18:.1f}x", 0.05, 
    "Entering our persistent benchmark scene, we evaluate worst-case comparisons with the vertical scale fixed at ten thousand. At N equals one hundred, linear search requires one hundred checks, while binary search requires seven, delivering a 14.3x reduction in operations.")

# Slide 19: N = 1,000
s19 = prs.slides.add_slide(blank_layout)
l19, b19, r19, _ = calc_comp(1000)
draw_chart_scene(s19, 1000, l19, b19, f"{r19:.1f}x", 0.22, 
    "Increasing array size by a factor of ten to one thousand elements, linear search expands proportionally to one thousand operations. Binary search increases by merely three additional comparisons to ten, achieving an exact one-hundred-fold efficiency gain.")

# Slide 20: N = 2,500
s20 = prs.slides.add_slide(blank_layout)
l20, b20, r20, _ = calc_comp(2500)
draw_chart_scene(s20, 2500, l20, b20, f"{r20:.1f}x", 0.45, 
    "At two thousand five hundred elements, linear search executes twenty-five hundred checks. Binary search requires just twelve checks, reducing comparisons by 208.3 times.")

# Slide 21: N = 5,000
s21 = prs.slides.add_slide(blank_layout)
l21, b21, r21, _ = calc_comp(5000)
draw_chart_scene(s21, 5000, l21, b21, f"{r21:.1f}x", 0.70, 
    "At five thousand elements, linear search fills half our chart height with five thousand comparisons. Binary search adds a single comparison, totaling thirteen, which is 384.6 times fewer operations.")

# Slide 22: N = 10,000
s22 = prs.slides.add_slide(blank_layout)
l22, b22, r22, _ = calc_comp(10000)
draw_chart_scene(s22, 10000, l22, b22, f"{r22:.1f}x", 1.0, 
    "At our maximum benchmark scale of ten thousand elements, linear search reaches the ceiling with ten thousand comparisons. Binary search requires only fourteen checks. This represents an astonishing 714.3x reduction in CPU branch evaluations.")

# Slide 23: Jump back to N = 100 (Bars Shrink)
s23 = prs.slides.add_slide(blank_layout)
draw_chart_scene(s23, 100, l18, b18, f"{r18:.1f}x", 0.05, 
    "Morphing back to N equals one hundred verifies reverse dynamic scaling. The linear bar contracts smoothly by ninety-nine percent, while the binary bar remains virtually unchanged, reinforcing the asymptotic contrast.")

# -------------------------------------------------------------
# SLIDE 24: MORPH-ZOOM Y-AXIS (0 to 14)
# -------------------------------------------------------------
s24 = prs.slides.add_slide(blank_layout)
set_bg(s24)
add_text(s24, "!!NLabel", Inches(1.0), Inches(0.6), Inches(6.0), Inches(0.5), "ZOOMING IN: BINARY CURVE", 30, ACCENT_BIN, True)
add_text(s24, "!!XFewerBadge", Inches(6.0), Inches(0.6), Inches(6.333), Inches(0.5), "Y-AXIS RESCALED: 0 TO 14", 24, MUTED_COLOR, True, PP_ALIGN.RIGHT)

base_y = Inches(6.0)
chart_h = Inches(3.6)
add_box(s24, "!!Baseline", Inches(1.0), base_y, Inches(11.333), Inches(0.02), HAIRLINE_COLOR)
add_text(s24, "!!AxisMax", Inches(0.1), Inches(2.3), Inches(0.8), Inches(0.3), "14", 14, ACCENT_BIN, True, PP_ALIGN.RIGHT, FONT_CODE)

# In 0-14 scale:
# N=100 (7 comp) -> 50% height
bar_w = Inches(2.4)
bin_h_100 = Inches(chart_h.inches * (7.0 / 14.0))
add_box(s24, "!!BarLinear", Inches(3.2), base_y - bin_h_100, bar_w, bin_h_100, ACCENT_BIN)
add_text(s24, "!!ValLinear", Inches(2.2), base_y - bin_h_100 - Inches(0.6), Inches(4.4), Inches(0.5), "7", 32, ACCENT_BIN, True, PP_ALIGN.CENTER)
add_text(s24, "!!LabelLinear", Inches(3.2), base_y + Inches(0.15), bar_w, Inches(0.4), "BINARY (N=100)", 16, MUTED_COLOR, True, PP_ALIGN.CENTER, FONT_BODY)

# N=10,000 (14 comp) -> 100% height
bin_h_10k = chart_h
add_box(s24, "!!BarBinary", Inches(7.6), base_y - bin_h_10k, bar_w, bin_h_10k, ACCENT_SUCCESS)
add_text(s24, "!!ValBinary", Inches(6.6), base_y - bin_h_10k - Inches(0.6), Inches(4.4), Inches(0.5), "14", 32, ACCENT_SUCCESS, True, PP_ALIGN.CENTER)
add_text(s24, "!!LabelBinary", Inches(7.6), base_y + Inches(0.15), bar_w, Inches(0.4), "BINARY (N=10,000)", 16, MUTED_COLOR, True, PP_ALIGN.CENTER, FONT_BODY)

add_notes(s24, "By re-scaling our vertical axis from ten thousand down to fourteen, we can finally inspect Binary Search's own growth curve. Across a one-hundred-fold increase in data volume from one hundred to ten thousand, binary search comparisons increase by only seven steps.")

print("Slides 18-24 created.")
# -------------------------------------------------------------
# SLIDES 25-27: MEASURED CPU TIME SCENE
# -------------------------------------------------------------
def draw_time_scene(slide, n_val, lin_time, bin_time, speedup_str, thumb_pct, note_text):
    set_bg(slide)

    add_text(slide, "!!TimeTitle", Inches(1.0), Inches(0.6), Inches(4.5), Inches(0.5), f"N = {n_val:,}", 32, TEXT_COLOR, True)
    add_text(slide, "!!TimeSpeedupBadge", Inches(6.0), Inches(0.6), Inches(6.333), Inches(0.5), f"{speedup_str} SPEEDUP (HARDWARE)", 28, ACCENT_SUCCESS, True, PP_ALIGN.RIGHT)

    # Slider control
    slider_x = Inches(1.0)
    slider_w = Inches(11.333)
    add_box(slide, "!!TimeSlider", slider_x, Inches(1.3), slider_w, Inches(0.08), HAIRLINE_COLOR)
    thumb_x = slider_x + Inches(slider_w.inches * thumb_pct) - Inches(0.17)
    add_box(slide, "!!TimeThumb", thumb_x, Inches(1.17), Inches(0.35), Inches(0.35), TEXT_COLOR)

    # Chart Area (Max time = 0.008 ms)
    base_y = Inches(6.0)
    chart_h = Inches(3.6)
    add_box(slide, "!!TimeBaseline", Inches(1.0), base_y, slider_w, Inches(0.02), HAIRLINE_COLOR)
    add_text(slide, "!!TimeAxisMax", Inches(0.1), Inches(2.3), Inches(0.8), Inches(0.3), "8.0 μs", 14, MUTED_COLOR, False, PP_ALIGN.RIGHT, FONT_CODE)

    # Linear Bar
    bar_w = Inches(2.4)
    lin_h = max(Pt(6), Inches(chart_h.inches * (lin_time / 0.008)))
    lin_top = base_y - lin_h
    add_box(slide, "!!TimeBarLin", Inches(3.2), lin_top, bar_w, lin_h, ACCENT_LIN)
    add_text(slide, "!!TimeValLin", Inches(2.2), lin_top - Inches(0.6), Inches(4.4), Inches(0.5), f"{lin_time*1000.0:.2f} μs", 32, ACCENT_LIN, True, PP_ALIGN.CENTER)
    add_text(slide, "!!TimeLabelLin", Inches(3.2), base_y + Inches(0.15), bar_w, Inches(0.4), "LINEAR SEARCH", 16, MUTED_COLOR, True, PP_ALIGN.CENTER, FONT_BODY)

    # Binary Bar
    bin_h = max(Pt(6), Inches(chart_h.inches * (bin_time / 0.008)))
    bin_top = base_y - bin_h
    add_box(slide, "!!TimeBarBin", Inches(7.6), bin_top, bar_w, bin_h, ACCENT_BIN)
    add_text(slide, "!!TimeValBin", Inches(6.6), bin_top - Inches(0.6), Inches(4.4), Inches(0.5), f"{bin_time*1000.0:.2f} μs", 32, ACCENT_BIN, True, PP_ALIGN.CENTER)
    add_text(slide, "!!TimeLabelBin", Inches(7.6), base_y + Inches(0.15), bar_w, Inches(0.4), "BINARY SEARCH", 16, MUTED_COLOR, True, PP_ALIGN.CENTER, FONT_BODY)

    add_notes(slide, note_text)

# Slide 25: Time N = 100
s25 = prs.slides.add_slide(blank_layout)
t100_lin = benchmarks[100]["linear_time_ms"]
t100_bin = benchmarks[100]["binary_time_ms"]
draw_time_scene(s25, 100, t100_lin, t100_bin, f"{t100_lin/t100_bin:.1f}x", 0.05,
    "Beyond theoretical operations, we measured actual CPU execution duration across one hundred thousand repetitions using high-resolution hardware counters. At N equals one hundred, linear search takes eighty-six nanoseconds compared to fifteen nanoseconds for binary search, a 5.7x speedup.")

# Slide 26: Time N = 1,000
s26 = prs.slides.add_slide(blank_layout)
t1k_lin = benchmarks[1000]["linear_time_ms"]
t1k_bin = benchmarks[1000]["binary_time_ms"]
draw_time_scene(s26, 1000, t1k_lin, t1k_bin, f"{t1k_lin/t1k_bin:.1f}x", 0.22,
    "At one thousand elements, linear search CPU time scales directly with operations to seven hundred and nine nanoseconds. Binary search requires only twenty-five nanoseconds, yielding a 28.4x speedup on actual silicon.")

# Slide 27: Time N = 10,000
s27 = prs.slides.add_slide(blank_layout)
t10k_lin = benchmarks[10000]["linear_time_ms"]
t10k_bin = benchmarks[10000]["binary_time_ms"]
draw_time_scene(s27, 10000, t10k_lin, t10k_bin, f"{t10k_lin/t10k_bin:.1f}x", 1.0,
    "At ten thousand elements, linear search requires over seven microseconds per query, while binary search completes in thirty-six nanoseconds. This delivers a real-world two-hundred-fold performance advantage on modern hardware.")

# -------------------------------------------------------------
# SLIDES 28-29: ASYMPTOTIC CURVES SCENE
# -------------------------------------------------------------
def draw_curve_base(slide):
    set_bg(slide)
    add_text(slide, "!!CurveHeader", Inches(1.0), Inches(0.6), Inches(11.333), Inches(0.5), "CARTESIAN ASYMPTOTIC PROJECTION", 28, TEXT_COLOR, True)

    origin_x = Inches(1.5)
    origin_y = Inches(6.0)
    axis_w = Inches(10.5)
    axis_h = Inches(4.2)

    # Axes
    add_box(slide, "!!CurveAxisX", origin_x, origin_y, axis_w, Inches(0.02), HAIRLINE_COLOR)
    add_box(slide, "!!CurveAxisY", origin_x, origin_y - axis_h, Inches(0.02), axis_h, HAIRLINE_COLOR)

    add_text(slide, "!!CurveLabelX", origin_x + axis_w - Inches(2.0), origin_y + Inches(0.15), Inches(2.0), Inches(0.4), "DATASET SIZE (N)", 14, MUTED_COLOR, False, PP_ALIGN.RIGHT, FONT_CODE)
    add_text(slide, "!!CurveLabelY", Inches(0.2), origin_y - axis_h, Inches(1.2), Inches(0.4), "OPERATIONS", 14, MUTED_COLOR, False, PP_ALIGN.RIGHT, FONT_CODE)

    # O(N) Linear Curve (native line shape simulated with thin rotated rect or series of segments)
    # Using straight diagonal path
    add_box(slide, "!!CurveLineLinear", origin_x, origin_y - axis_h, axis_w, Inches(0.04), ACCENT_LIN)
    add_text(slide, "!!CurveTextLinear", origin_x + axis_w - Inches(2.8), origin_y - axis_h - Inches(0.4), Inches(2.8), Inches(0.4), "O(N) LINEAR", 16, ACCENT_LIN, True, PP_ALIGN.RIGHT, FONT_CODE)

    # O(log2 N) Binary Curve (flat along baseline)
    add_box(slide, "!!CurveLineBinary", origin_x, origin_y - Inches(0.1), axis_w, Inches(0.04), ACCENT_BIN)
    add_text(slide, "!!CurveTextBinary", origin_x + axis_w - Inches(2.8), origin_y - Inches(0.45), Inches(2.8), Inches(0.4), "O(log2 N) BINARY", 16, ACCENT_BIN, True, PP_ALIGN.RIGHT, FONT_CODE)

# Slide 28: Curves with Markers at N = 1,000
s28 = prs.slides.add_slide(blank_layout)
draw_curve_base(s28)
# Guide line at 10% (N=1,000)
pos_x_1k = Inches(1.5) + Inches(10.5 * 0.10)
add_box(s28, "!!MarkerGuide", pos_x_1k, Inches(1.8), Inches(0.02), Inches(4.2), MUTED_COLOR)
add_box(s28, "!!MarkerLinear", pos_x_1k - Inches(0.1), Inches(6.0 - 4.2 * 0.10) - Inches(0.1), Inches(0.2), Inches(0.2), ACCENT_LIN)
add_box(s28, "!!MarkerBinary", pos_x_1k - Inches(0.1), Inches(6.0 - 0.1) - Inches(0.1), Inches(0.2), Inches(0.2), ACCENT_BIN)

add_text(s28, "!!ReadoutLinear", pos_x_1k + Inches(0.2), Inches(6.0 - 4.2 * 0.10) - Inches(0.2), Inches(3.0), Inches(0.4), "N=1,000: 1,000 ops", 16, ACCENT_LIN, True, font_name=FONT_CODE)
add_text(s28, "!!ReadoutBinary", pos_x_1k + Inches(0.2), Inches(6.0 - 0.1) - Inches(0.4), Inches(3.0), Inches(0.4), "N=1,000: 10 ops", 16, ACCENT_BIN, True, font_name=FONT_CODE)
add_notes(s28, "Plotting the mathematical trajectories reveals the fundamental geometric divergence. Linear search forms a steep forty-five-degree diagonal slope of order N, while binary search hugs the horizontal axis as a logarithmic curve.")

# Slide 29: Markers Slide to N = 10,000
s29 = prs.slides.add_slide(blank_layout)
draw_curve_base(s29)
# Guide line at 100% (N=10,000)
pos_x_10k = Inches(1.5) + Inches(10.5 * 1.0)
add_box(s29, "!!MarkerGuide", pos_x_10k, Inches(1.8), Inches(0.02), Inches(4.2), MUTED_COLOR)
add_box(s29, "!!MarkerLinear", pos_x_10k - Inches(0.1), Inches(6.0 - 4.2 * 1.0) - Inches(0.1), Inches(0.2), Inches(0.2), ACCENT_LIN)
add_box(s29, "!!MarkerBinary", pos_x_10k - Inches(0.1), Inches(6.0 - 0.1) - Inches(0.1), Inches(0.2), Inches(0.2), ACCENT_BIN)

add_text(s29, "!!ReadoutLinear", pos_x_10k - Inches(3.2), Inches(1.8), Inches(3.0), Inches(0.4), "10,000 OPERATIONS", 18, ACCENT_LIN, True, PP_ALIGN.RIGHT, FONT_CODE)
add_text(s29, "!!ReadoutBinary", pos_x_10k - Inches(3.2), Inches(5.4), Inches(3.0), Inches(0.4), "14 OPERATIONS", 18, ACCENT_SUCCESS, True, PP_ALIGN.RIGHT, FONT_CODE)
add_notes(s29, "As our tracking markers traverse from one thousand to ten thousand elements, the gap between the two trajectories widens exponentially. The difference between ten thousand operations and fourteen operations is the difference between sluggish throughput and real-time responsiveness.")

# -------------------------------------------------------------
# SLIDE 30: SCOREBOARD (Replacing the Blue Table)
# -------------------------------------------------------------
s30 = prs.slides.add_slide(blank_layout)
set_bg(s30)
add_text(s30, "!!ScoreTitle", Inches(1.0), Inches(0.8), Inches(11.333), Inches(0.5), "COMPREHENSIVE SCOREBOARD", 28, TEXT_COLOR, True)

rows_data = [
    ("BEST CASE", "1 comparison (0.000002 ms)", "1 comparison (0.000002 ms)", "O(1) vs O(1) [Tie]"),
    ("AVERAGE CASE", "N / 2 comparisons", "log2 N - 1 comparisons", "Binary wins ~500x"),
    ("WORST CASE (N=10,000)", "10,000 comp (0.0072 ms)", "14 comp (0.000036 ms)", "Binary wins 714.3x"),
    ("AUXILIARY SPACE", "O(1) [0 bytes extra]", "O(1) [0 bytes extra]", "O(1) vs O(1) [Tie]")
]

sb_y = Inches(1.8)
row_h = Inches(1.1)
for idx, (title, lin_val, bin_val, summary) in enumerate(rows_data):
    cy = sb_y + idx * row_h
    add_box(s30, f"!!ScoreRow{idx+1}", Inches(1.0), cy, Inches(11.333), Inches(0.9), PANEL_COLOR, HAIRLINE_COLOR, 1)
    
    add_text(s30, f"!!ScoreTitle{idx+1}", Inches(1.3), cy + Inches(0.12), Inches(3.0), Inches(0.3), title, 14, MUTED_COLOR, True, font_name=FONT_CODE)
    add_text(s30, f"!!ScoreLin{idx+1}", Inches(1.3), cy + Inches(0.42), Inches(4.5), Inches(0.35), lin_val, 18, ACCENT_LIN, True, font_name=FONT_CODE)
    add_text(s30, f"!!ScoreBin{idx+1}", Inches(6.0), cy + Inches(0.42), Inches(4.0), Inches(0.35), bin_val, 18, ACCENT_BIN, True, font_name=FONT_CODE)
    add_text(s30, f"!!ScoreWin{idx+1}", Inches(9.5), cy + Inches(0.25), Inches(2.6), Inches(0.4), summary, 14, ACCENT_SUCCESS, True, PP_ALIGN.RIGHT, FONT_CODE)

add_notes(s30, "This scoreboard synthesizes our empirical results and theoretical bounds. While both algorithms achieve O(1) best-case performance and require zero auxiliary memory, binary search delivers a three-hundred-to-seven-hundred-fold advantage across average and worst-case scenarios.")

# -------------------------------------------------------------
# SLIDE 31: THE VERDICT
# -------------------------------------------------------------
s31 = prs.slides.add_slide(blank_layout)
set_bg(s31)
add_text(s31, "!!VerdictHeader", Inches(1.0), Inches(0.8), Inches(11.333), Inches(0.5), "THE ARCHITECTURAL VERDICT", 28, TEXT_COLOR, True)

add_text(s31, "!!VerdictLine1", Inches(1.0), Inches(2.0), Inches(11.333), Inches(1.2), 
    "Sorted + Many Queries + Big N  =  Binary", 38, ACCENT_BIN, True, font_name=FONT_HEAD)

add_text(s31, "!!VerdictLine2", Inches(1.0), Inches(3.4), Inches(11.333), Inches(1.2), 
    "Unsorted or Single Query  =  Linear", 38, ACCENT_LIN, True, font_name=FONT_HEAD)

add_text(s31, "!!VerdictLine3", Inches(1.0), Inches(4.8), Inches(11.333), Inches(1.2), 
    "Sorting Costs O(N log N): Amortize or Lose.", 32, MUTED_COLOR, True, font_name=FONT_HEAD)

add_notes(s31, "Our engineering verdict establishes three governing principles. Binary search is indispensable when data is pre-sorted, queries are frequent, and N is large. Conversely, linear search remains superior for unsorted collections or single queries, because sorting an array requires O(N log N) time, which negates search gains unless amortized over many lookups.")

# -------------------------------------------------------------
# SLIDE 32: FUTURE SCOPE & TEAM SIGN-OFF
# -------------------------------------------------------------
s32 = prs.slides.add_slide(blank_layout)
set_bg(s32)
add_text(s32, "!!FutureHeader", Inches(1.0), Inches(0.8), Inches(11.333), Inches(0.5), "FUTURE RESEARCH SCOPE", 28, TEXT_COLOR, True)

fut_w = Inches(3.5)
fut_h = Inches(3.6)
fut_y = Inches(1.8)

add_box(s32, "!!FutureBox1", Inches(1.0), fut_y, fut_w, fut_h, PANEL_COLOR, HAIRLINE_COLOR, 1)
add_text(s32, "!!FutureTerm1", Inches(1.3), fut_y + Inches(0.4), fut_w - Inches(0.6), Inches(0.8), "INTERPOLATION\nSEARCH", 24, ACCENT_BIN, True)
add_text(s32, "!!FutureDesc1", Inches(1.3), fut_y + Inches(1.4), fut_w - Inches(0.6), Inches(1.8), "O(log log N) lookup for uniformly distributed numerical datasets.", 18, MUTED_COLOR, False, font_name=FONT_BODY)

add_box(s32, "!!FutureBox2", Inches(4.9), fut_y, fut_w, fut_h, PANEL_COLOR, HAIRLINE_COLOR, 1)
add_text(s32, "!!FutureTerm2", Inches(5.2), fut_y + Inches(0.4), fut_w - Inches(0.6), Inches(0.8), "CACHE-AWARE\nLAYOUTS", 24, ACCENT_LIN, True)
add_text(s32, "!!FutureDesc2", Inches(5.2), fut_y + Inches(1.4), fut_w - Inches(0.6), Inches(1.8), "Branch-free binary search and Eytzinger layout for CPU L1/L2 efficiency.", 18, MUTED_COLOR, False, font_name=FONT_BODY)

add_box(s32, "!!FutureBox3", Inches(8.8), fut_y, fut_w, fut_h, PANEL_COLOR, HAIRLINE_COLOR, 1)
add_text(s32, "!!FutureTerm3", Inches(9.1), fut_y + Inches(0.4), fut_w - Inches(0.6), Inches(0.8), "EXPONENTIAL\nSEARCH", 24, ACCENT_SUCCESS, True)
add_text(s32, "!!FutureDesc3", Inches(9.1), fut_y + Inches(1.4), fut_w - Inches(0.6), Inches(1.8), "Sublinear searches on unbounded or infinite streaming data structures.", 18, MUTED_COLOR, False, font_name=FONT_BODY)

# Team credentials and registration numbers (Only on slide 1 and slide 32)
add_box(s32, "!!FinalTeamBox", Inches(1.0), Inches(5.8), Inches(11.333), Inches(0.8), PANEL_COLOR, HAIRLINE_COLOR, 1)
add_text(s32, "!!FinalTeamReg", Inches(1.2), Inches(6.05), Inches(11.0), Inches(0.4), TEAM_REGS, 16, TEXT_COLOR, True, PP_ALIGN.CENTER, FONT_CODE)

add_notes(s32, "For future research, we propose benchmarking Interpolation Search for uniformly distributed keys, evaluating cache line pre-fetching with branch-free binary search, and analyzing Exponential Search for unbounded streams. Thank you for your time; we are now ready for your questions.")

# -------------------------------------------------------------
# SAVE RAW PRESENTATION
# -------------------------------------------------------------
raw_pptx = "temp_v2_raw.pptx"
prs.save(raw_pptx)
print(f"Generated {len(prs.slides)} slides in raw presentation.")

# -------------------------------------------------------------
# 4. INJECT OPENXML MORPH TRANSITIONS (Slides 2 to 32)
# -------------------------------------------------------------
final_pptx = "project_presentation_v2.pptx"
extract_dir = "temp_pptx_v2_extract"

if os.path.exists(extract_dir):
    shutil.rmtree(extract_dir)

with zipfile.ZipFile(raw_pptx, 'r') as zip_ref:
    zip_ref.extractall(extract_dir)

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
P159_NS = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"

slides_dir = os.path.join(extract_dir, "ppt", "slides")
num_slides = len(prs.slides)

for idx in range(2, num_slides + 1):
    slide_xml_path = os.path.join(slides_dir, f"slide{idx}.xml")
    if not os.path.exists(slide_xml_path):
        continue

    tree = ET.parse(slide_xml_path)
    root = tree.getroot()

    # Register namespaces
    ET.register_namespace("p", P_NS)
    ET.register_namespace("p159", P159_NS)

    # Check for existing transition
    existing_trans = root.find(f"{{{P_NS}}}transition")
    if existing_trans is not None:
        root.remove(existing_trans)

    # Create transition element with morph
    trans_elem = ET.Element(f"{{{P_NS}}}transition", {
        "spd": "med",
        "advClick": "1"
    })
    morph_elem = ET.SubElement(trans_elem, f"{{{P159_NS}}}morph", {
        "option": "byObject"
    })

    # Transition must be placed before p:timing or at the end of sld
    timing_elem = root.find(f"{{{P_NS}}}timing")
    if timing_elem is not None:
        timing_idx = list(root).index(timing_elem)
        root.insert(timing_idx, trans_elem)
    else:
        root.append(trans_elem)

    tree.write(slide_xml_path, xml_declaration=True, encoding="utf-8")
    print(f"Injected Morph transition into slide {idx}")

# Repackage into final_pptx
with zipfile.ZipFile(final_pptx, 'w', zipfile.ZIP_DEFLATED) as zip_out:
    for foldername, subfolders, filenames in os.walk(extract_dir):
        for filename in filenames:
            filepath = os.path.join(foldername, filename)
            arcname = os.path.relpath(filepath, extract_dir)
            zip_out.write(filepath, arcname)

# Clean temporary files
if os.path.exists(extract_dir):
    shutil.rmtree(extract_dir)
if os.path.exists(raw_pptx):
    os.remove(raw_pptx)

print(f"Final presentation successfully created: {final_pptx}")
