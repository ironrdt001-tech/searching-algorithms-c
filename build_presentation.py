import os
import zipfile
import re
import pptx
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE

# ------------------------------------------------------------------------------
# PALETTE DEFINITIONS (Directly Reused from Project UI)
# ------------------------------------------------------------------------------
C_BG_DARK     = RGBColor(13, 14, 17)     # #0D0E11 Page background
C_CARD_DARK   = RGBColor(22, 24, 29)     # #16181D Card surface
C_BORDER_DARK = RGBColor(46, 49, 54)     # #2E3136 Structural hairline
C_TEXT_LIGHT  = RGBColor(237, 237, 235)  # #EDEDEB Primary ink
C_TEXT_MUTED  = RGBColor(142, 145, 150) # #8E9196 Secondary / captions
C_TEXT_DIM    = RGBColor(90, 93, 100)    # #5A5D64 Faint / grid
C_LINEAR_WARM = RGBColor(197, 48, 48)    # #C53030 Vermilion O(N)
C_BINARY_COOL = RGBColor(37, 99, 235)    # #2563EB Royal Navy O(log2 N)
C_GREEN       = RGBColor(34, 197, 94)    # #22C55E ANSI Success Green
C_AMBER       = RGBColor(245, 158, 11)   # #F59E0B ANSI Amber Warning

FONT_SANS = "IBM Plex Sans"
FONT_MONO = "JetBrains Mono"

def set_shape_flat(shape, fill_color, border_color=None, border_width=1):
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if border_color:
        shape.line.color.rgb = border_color
        shape.line.width = Pt(border_width)
    else:
        shape.line.fill.background()

def add_header(slide, title_text, category="C99 STD • LABORATORY BENCHMARK REPORT • CSE"):
    # Header metadata badge
    meta = slide.shapes.add_textbox(Inches(0.8), Inches(0.4), Inches(11.7), Inches(0.4))
    meta.name = "!!HeaderMeta"
    tf = meta.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = f"{category}   |   REG: AP26110200118 • AP26110200076 • AP26110200117"
    p.font.name = FONT_MONO
    p.font.size = Pt(10)
    p.font.bold = True
    p.font.color.rgb = C_TEXT_MUTED

    # Section Title
    title = slide.shapes.add_textbox(Inches(0.8), Inches(0.75), Inches(11.7), Inches(0.7))
    title.name = "!!Title"
    tf2 = title.text_frame
    tf2.word_wrap = True
    p2 = tf2.paragraphs[0]
    p2.text = title_text
    p2.font.name = FONT_SANS
    p2.font.size = Pt(26)
    p2.font.bold = True
    p2.font.color.rgb = C_TEXT_LIGHT

def create_deck():
    prs = pptx.Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    # ==========================================================================
    # SLIDE 1: HERO (RACE TRACK INTRO)
    # ==========================================================================
    s1 = prs.slides.add_slide(blank_layout)
    bg1 = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(7.5))
    set_shape_flat(bg1, C_BG_DARK)
    bg1.name = "!!Background"

    meta1 = s1.shapes.add_textbox(Inches(1.0), Inches(1.0), Inches(11.3), Inches(0.4))
    meta1.name = "!!HeaderMeta"
    p = meta1.text_frame.paragraphs[0]
    p.text = "C99 STD • LABORATORY BENCHMARK REPORT • CSE   |   REG: AP26110200118 • AP26110200076 • AP26110200117"
    p.font.name = FONT_MONO
    p.font.size = Pt(11)
    p.font.bold = True
    p.font.color.rgb = C_TEXT_MUTED

    t1 = s1.shapes.add_textbox(Inches(1.0), Inches(1.5), Inches(11.3), Inches(1.5))
    t1.name = "!!Title"
    p = t1.text_frame.paragraphs[0]
    p.text = "Linear vs Binary Search"
    p.font.name = FONT_SANS
    p.font.size = Pt(46)
    p.font.bold = True
    p.font.color.rgb = C_TEXT_LIGHT

    sub1 = s1.shapes.add_textbox(Inches(1.0), Inches(2.7), Inches(11.3), Inches(0.6))
    sub1.name = "!!Subtitle"
    p = sub1.text_frame.paragraphs[0]
    p.text = "Empirical Evaluation of Discrete Comparison Operations and CPU Execution Time in C (C99)"
    p.font.name = FONT_SANS
    p.font.size = Pt(16)
    p.font.color.rgb = C_TEXT_MUTED

    # Race track shapes
    bar_lin1 = s1.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1.0), Inches(3.8), Inches(5.4), Inches(2.2))
    bar_lin1.name = "!!BarLinear"
    set_shape_flat(bar_lin1, C_CARD_DARK, C_LINEAR_WARM, 2)
    tf = bar_lin1.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "LINEAR SEARCH\nO(N) Sequential Access\n\nIterates index 0 to N-1.\nOptimal for unsorted or small datasets."
    p.font.name = FONT_MONO
    p.font.size = Pt(13)
    p.font.bold = True
    p.font.color.rgb = C_TEXT_LIGHT

    bar_bin1 = s1.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(6.9), Inches(3.8), Inches(5.4), Inches(2.2))
    bar_bin1.name = "!!BarBinary"
    set_shape_flat(bar_bin1, C_CARD_DARK, C_BINARY_COOL, 2)
    tf = bar_bin1.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "BINARY SEARCH\nO(log2 N) Divide & Conquer\n\nBisects search window at mid.\nOptimal for large sorted collections."
    p.font.name = FONT_MONO
    p.font.size = Pt(13)
    p.font.bold = True
    p.font.color.rgb = C_TEXT_LIGHT

    # ==========================================================================
    # SLIDE 2: RESEARCH QUESTION & HYPOTHESIS
    # ==========================================================================
    s2 = prs.slides.add_slide(blank_layout)
    bg2 = s2.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(7.5))
    set_shape_flat(bg2, C_BG_DARK)
    bg2.name = "!!Background"

    add_header(s2, "Research Question & Experimental Hypothesis")

    # Hypothesis Card
    hypo_card = s2.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(1.8), Inches(7.2), Inches(4.8))
    hypo_card.name = "!!HypothesisCard"
    set_shape_flat(hypo_card, C_CARD_DARK, C_BORDER_DARK, 1)
    tf = hypo_card.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "PROBLEM STATEMENT & FORMULATION\n"
    p.font.name = FONT_MONO
    p.font.size = Pt(13)
    p.font.bold = True
    p.font.color.rgb = C_AMBER

    items = [
        ("Fundamental Dilemma: ", "Sequential iteration requires 0 preprocessing but scales as O(N). Binary search achieves exponential logarithmic speed O(log2 N) but demands a strictly ordered dataset A = [1, 2, ... N]."),
        ("Research Question: ", "At what dataset scale N does logarithmic bisection justify its maintenance overhead, and how does real hardware CPU caching affect single-pass linear scans?"),
        ("Controlled Variables: ", "Array size N in [100, 10,000], 4 test cases (Beginning, Middle, End, Not Present), 10,000 loop timing repetitions via clock()."),
        ("Key Metric: ", "Discrete element comparisons via thread-safe pointer accumulators (int *comparisons) + execution time in milliseconds.")
    ]
    for label, desc in items:
        p2 = tf.add_paragraph()
        p2.text = f"• {label}{desc}\n"
        p2.font.name = FONT_SANS
        p2.font.size = Pt(12.5)
        p2.font.color.rgb = C_TEXT_LIGHT

    # Morphed race track bars on right
    bar_lin2 = s2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(8.4), Inches(1.8), Inches(4.1), Inches(2.25))
    bar_lin2.name = "!!BarLinear"
    set_shape_flat(bar_lin2, C_CARD_DARK, C_LINEAR_WARM, 2)
    tf = bar_lin2.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "LINEAR HYPOTHESIS\n\nComparisons = N (Worst Case)\nComparisons = 1 (Best Case)\nTime scales strictly linearly with N."
    p.font.name = FONT_MONO
    p.font.size = Pt(12)
    p.font.color.rgb = C_TEXT_LIGHT

    bar_bin2 = s2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(8.4), Inches(4.35), Inches(4.1), Inches(2.25))
    bar_bin2.name = "!!BarBinary"
    set_shape_flat(bar_bin2, C_CARD_DARK, C_BINARY_COOL, 2)
    tf = bar_bin2.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "BINARY HYPOTHESIS\n\nComparisons = floor(log2 N) + 1\nAt N=10,000, max operations <= 14.\nExponentially crushes Linear Search."
    p.font.name = FONT_MONO
    p.font.size = Pt(12)
    p.font.color.rgb = C_TEXT_LIGHT

    # ==========================================================================
    # SLIDE 3: LINEAR SEARCH TRACE (16-CELL ARRAY)
    # ==========================================================================
    s3 = prs.slides.add_slide(blank_layout)
    bg3 = s3.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(7.5))
    set_shape_flat(bg3, C_BG_DARK)
    bg3.name = "!!Background"

    add_header(s3, "Linear Search: Sequential Step-by-Step Traversal")

    # Array container
    arr_box = s3.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(1.6), Inches(11.7), Inches(1.5))
    arr_box.name = "!!ArrayContainer"
    set_shape_flat(arr_box, C_CARD_DARK, C_BORDER_DARK, 1)

    # 16 Cells: 1 to 16, Target = 11 (index 10)
    cell_w = Inches(0.66)
    cell_h = Inches(0.66)
    start_x = Inches(1.1)
    cell_y = Inches(2.1)

    for i in range(16):
        val = i + 1
        cx = start_x + (i * Inches(0.71))
        c = s3.shapes.add_shape(MSO_SHAPE.RECTANGLE, cx, cell_y, cell_w, cell_h)
        c.name = f"!!Cell{val}"
        if val < 11:
            set_shape_flat(c, RGBColor(35, 20, 20), C_LINEAR_WARM, 1) # Checked cells
        elif val == 11:
            set_shape_flat(c, C_LINEAR_WARM, RGBColor(255, 255, 255), 2) # Found target
        else:
            set_shape_flat(c, C_CARD_DARK, C_BORDER_DARK, 1)
        tf = c.text_frame
        p = tf.paragraphs[0]
        p.text = str(val)
        p.alignment = PP_ALIGN.CENTER
        p.font.name = FONT_MONO
        p.font.size = Pt(14)
        p.font.bold = True
        p.font.color.rgb = C_TEXT_LIGHT

    # Pointer indicating traversal to 11
    ptr = s3.shapes.add_shape(MSO_SHAPE.DOWN_ARROW, start_x + (10 * Inches(0.71)) + Inches(0.18), Inches(1.68), Inches(0.3), Inches(0.35))
    ptr.name = "!!Pointer"
    set_shape_flat(ptr, C_LINEAR_WARM)

    # Counter Box
    cnt = s3.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(3.3), Inches(4.5), Inches(3.4))
    cnt.name = "!!CounterBox"
    set_shape_flat(cnt, C_CARD_DARK, C_BORDER_DARK, 1)
    tf = cnt.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "EXECUTION METRICS\n"
    p.font.name = FONT_MONO
    p.font.size = Pt(13)
    p.font.bold = True
    p.font.color.rgb = C_AMBER
    p2 = tf.add_paragraph()
    p2.text = "Target Element: 11\nFound At Index: 10\n\nComparisons Made: 11\nTime Complexity: O(N)\n\nEach element must be checked sequentially. Worst-case requires N full comparisons if element is terminal or absent."
    p2.font.name = FONT_SANS
    p2.font.size = Pt(13)
    p2.font.color.rgb = C_TEXT_LIGHT

    # Real C Code snippet
    code = s3.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(5.6), Inches(3.3), Inches(6.9), Inches(3.4))
    code.name = "!!Terminal"
    set_shape_flat(code, C_CARD_DARK, C_BORDER_DARK, 1)
    tf = code.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "VERIFIED C SOURCE (linearSearch.c)\n"
    p.font.name = FONT_MONO
    p.font.size = Pt(12)
    p.font.bold = True
    p.font.color.rgb = C_TEXT_MUTED
    p2 = tf.add_paragraph()
    p2.text = (
        "int linearSearch(int arr[], int n, int target, int *comparisons)\n"
        "{\n"
        "    int i;\n"
        "    *comparisons = 0;\n\n"
        "    for (i = 0; i < n; i++) {\n"
        "        *comparisons = *comparisons + 1;\n"
        "        if (arr[i] == target) return i;\n"
        "    }\n"
        "    return -1;\n"
        "}"
    )
    p2.font.name = FONT_MONO
    p2.font.size = Pt(12)
    p2.font.color.rgb = C_TEXT_LIGHT

    # ==========================================================================
    # SLIDE 4: BINARY SEARCH — STEP 1 (HALVING THE SEARCH SPACE)
    # ==========================================================================
    s4 = prs.slides.add_slide(blank_layout)
    bg4 = s4.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(7.5))
    set_shape_flat(bg4, C_BG_DARK)
    bg4.name = "!!Background"

    add_header(s4, "Binary Search: Halving Step 1 (Search Space / 2)")

    arr_box4 = s4.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(1.6), Inches(11.7), Inches(1.5))
    arr_box4.name = "!!ArrayContainer"
    set_shape_flat(arr_box4, C_CARD_DARK, C_BORDER_DARK, 1)

    # Low=0 (Cell 1), Mid=7 (Cell 8, val 8), High=15 (Cell 16)
    for i in range(16):
        val = i + 1
        cx = start_x + (i * Inches(0.71))
        c = s4.shapes.add_shape(MSO_SHAPE.RECTANGLE, cx, cell_y, cell_w, cell_h)
        c.name = f"!!Cell{val}"
        if i <= 7:
            # Eliminated left half! (15% visual weight)
            set_shape_flat(c, RGBColor(22, 23, 26), RGBColor(38, 40, 45), 1)
        elif i == 7: # Mid
            set_shape_flat(c, C_BINARY_COOL, RGBColor(255, 255, 255), 2)
        else:
            set_shape_flat(c, C_CARD_DARK, C_BORDER_DARK, 1)
        tf = c.text_frame
        p = tf.paragraphs[0]
        p.text = str(val)
        p.alignment = PP_ALIGN.CENTER
        p.font.name = FONT_MONO
        p.font.size = Pt(14)
        p.font.bold = True
        p.font.color.rgb = RGBColor(90, 93, 100) if i < 7 else C_TEXT_LIGHT

    # Pointers
    low4 = s4.shapes.add_shape(MSO_SHAPE.DOWN_ARROW, start_x + (0 * Inches(0.71)) + Inches(0.18), Inches(1.68), Inches(0.3), Inches(0.35))
    low4.name = "!!Low"
    set_shape_flat(low4, C_AMBER)

    mid4 = s4.shapes.add_shape(MSO_SHAPE.DOWN_ARROW, start_x + (7 * Inches(0.71)) + Inches(0.18), Inches(1.68), Inches(0.3), Inches(0.35))
    mid4.name = "!!Mid"
    set_shape_flat(mid4, C_BINARY_COOL)

    high4 = s4.shapes.add_shape(MSO_SHAPE.DOWN_ARROW, start_x + (15 * Inches(0.71)) + Inches(0.18), Inches(1.68), Inches(0.3), Inches(0.35))
    high4.name = "!!High"
    set_shape_flat(high4, C_AMBER)

    cnt4 = s4.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(3.3), Inches(4.5), Inches(3.4))
    cnt4.name = "!!CounterBox"
    set_shape_flat(cnt4, C_CARD_DARK, C_BORDER_DARK, 1)
    tf = cnt4.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "BISECTION STEP 1\n"
    p.font.name = FONT_MONO
    p.font.size = Pt(13)
    p.font.bold = True
    p.font.color.rgb = C_AMBER
    p2 = tf.add_paragraph()
    p2.text = (
        "Range: [low=0, high=15]\n"
        "Midpoint: mid = (0 + 15) / 2 = 7\n"
        "Mid Value: arr[7] = 8\n\n"
        "Comparison: 8 < 11 (Target)\n"
        "Outcome: Target is in right half.\n"
        "Low advances to mid + 1 = 8.\n\n"
        "50% of the dataset (8 elements) eliminated in 1 single comparison!"
    )
    p2.font.name = FONT_SANS
    p2.font.size = Pt(13)
    p2.font.color.rgb = C_TEXT_LIGHT

    code4 = s4.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(5.6), Inches(3.3), Inches(6.9), Inches(3.4))
    code4.name = "!!Terminal"
    set_shape_flat(code4, C_CARD_DARK, C_BORDER_DARK, 1)
    tf = code4.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "VERIFIED C SOURCE (binarySearch.c)\n"
    p.font.name = FONT_MONO
    p.font.size = Pt(12)
    p.font.bold = True
    p.font.color.rgb = C_TEXT_MUTED
    p2 = tf.add_paragraph()
    p2.text = (
        "int binarySearch(int arr[], int n, int target, int *comparisons)\n"
        "{\n"
        "    int low = 0, high = n - 1, mid;\n"
        "    *comparisons = 0;\n"
        "    while (low <= high) {\n"
        "        mid = (low + high) / 2;\n"
        "        *comparisons = *comparisons + 1;\n"
        "        if (arr[mid] == target) return mid;\n"
        "        else if (arr[mid] < target) low = mid + 1; // <--- STEP 1\n"
        "        else high = mid - 1;\n"
        "    }\n"
        "    return -1;\n"
        "}"
    )
    p2.font.name = FONT_MONO
    p2.font.size = Pt(11)
    p2.font.color.rgb = C_TEXT_LIGHT

    # ==========================================================================
    # SLIDE 5: BINARY SEARCH — STEP 2 (HALVING STEP 2)
    # ==========================================================================
    s5 = prs.slides.add_slide(blank_layout)
    bg5 = s5.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(7.5))
    set_shape_flat(bg5, C_BG_DARK)
    bg5.name = "!!Background"

    add_header(s5, "Binary Search: Halving Step 2 (Quartering Search Space)")

    arr_box5 = s5.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(1.6), Inches(11.7), Inches(1.5))
    arr_box5.name = "!!ArrayContainer"
    set_shape_flat(arr_box5, C_CARD_DARK, C_BORDER_DARK, 1)

    # Active range: low=8 (Cell 9), high=15 (Cell 16), mid = (8+15)/2 = 11 (Cell 12, val 12)
    for i in range(16):
        val = i + 1
        cx = start_x + (i * Inches(0.71))
        c = s5.shapes.add_shape(MSO_SHAPE.RECTANGLE, cx, cell_y, cell_w, cell_h)
        c.name = f"!!Cell{val}"
        if i < 8 or i >= 11:
            # Eliminated cells!
            set_shape_flat(c, RGBColor(22, 23, 26), RGBColor(38, 40, 45), 1)
        elif i == 11: # Mid
            set_shape_flat(c, C_BINARY_COOL, RGBColor(255, 255, 255), 2)
        else:
            set_shape_flat(c, C_CARD_DARK, C_BORDER_DARK, 1)
        tf = c.text_frame
        p = tf.paragraphs[0]
        p.text = str(val)
        p.alignment = PP_ALIGN.CENTER
        p.font.name = FONT_MONO
        p.font.size = Pt(14)
        p.font.bold = True
        p.font.color.rgb = RGBColor(90, 93, 100) if (i < 8 or i >= 11) else C_TEXT_LIGHT

    # Pointers morph
    low5 = s5.shapes.add_shape(MSO_SHAPE.DOWN_ARROW, start_x + (8 * Inches(0.71)) + Inches(0.18), Inches(1.68), Inches(0.3), Inches(0.35))
    low5.name = "!!Low"
    set_shape_flat(low5, C_AMBER)

    mid5 = s5.shapes.add_shape(MSO_SHAPE.DOWN_ARROW, start_x + (11 * Inches(0.71)) + Inches(0.18), Inches(1.68), Inches(0.3), Inches(0.35))
    mid5.name = "!!Mid"
    set_shape_flat(mid5, C_BINARY_COOL)

    high5 = s5.shapes.add_shape(MSO_SHAPE.DOWN_ARROW, start_x + (15 * Inches(0.71)) + Inches(0.18), Inches(1.68), Inches(0.3), Inches(0.35))
    high5.name = "!!High"
    set_shape_flat(high5, C_AMBER)

    cnt5 = s5.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(3.3), Inches(4.5), Inches(3.4))
    cnt5.name = "!!CounterBox"
    set_shape_flat(cnt5, C_CARD_DARK, C_BORDER_DARK, 1)
    tf = cnt5.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "BISECTION STEP 2\n"
    p.font.name = FONT_MONO
    p.font.size = Pt(13)
    p.font.bold = True
    p.font.color.rgb = C_AMBER
    p2 = tf.add_paragraph()
    p2.text = (
        "Range: [low=8, high=15]\n"
        "Midpoint: mid = (8 + 15) / 2 = 11\n"
        "Mid Value: arr[11] = 12\n\n"
        "Comparison: 12 > 11 (Target)\n"
        "Outcome: Target is in left partition.\n"
        "High retreats to mid - 1 = 10.\n\n"
        "Elements 12 to 16 eliminated! Only 3 candidate cells remain."
    )
    p2.font.name = FONT_SANS
    p2.font.size = Pt(13)
    p2.font.color.rgb = C_TEXT_LIGHT

    code5 = s5.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(5.6), Inches(3.3), Inches(6.9), Inches(3.4))
    code5.name = "!!Terminal"
    set_shape_flat(code5, C_CARD_DARK, C_BORDER_DARK, 1)
    tf = code5.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "LOGARITHMIC PARTITIONING\n"
    p.font.name = FONT_MONO
    p.font.size = Pt(12)
    p.font.bold = True
    p.font.color.rgb = C_TEXT_MUTED
    p2 = tf.add_paragraph()
    p2.text = (
        "At step 1: Search interval = 16 elements\n"
        "At step 2: Search interval = 8 elements\n"
        "At step 3: Search interval = 3 elements\n\n"
        "Mathematical Guarantee:\n"
        "Number of remaining elements <= N / 2^k\n"
        "At k = 4, interval <= 1 element.\n"
        "Maximum iterations = floor(log2 16) + 1 = 4 comparisons."
    )
    p2.font.name = FONT_MONO
    p2.font.size = Pt(12)
    p2.font.color.rgb = C_TEXT_LIGHT

    # ==========================================================================
    # SLIDE 6: BINARY SEARCH — STEP 3 & 4 (TARGET RESOLVED)
    # ==========================================================================
    s6 = prs.slides.add_slide(blank_layout)
    bg6 = s6.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(7.5))
    set_shape_flat(bg6, C_BG_DARK)
    bg6.name = "!!Background"

    add_header(s6, "Binary Search: Target Resolved in 4 Comparisons")

    arr_box6 = s6.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(1.6), Inches(11.7), Inches(1.5))
    arr_box6.name = "!!ArrayContainer"
    set_shape_flat(arr_box6, C_CARD_DARK, C_BORDER_DARK, 1)

    for i in range(16):
        val = i + 1
        cx = start_x + (i * Inches(0.71))
        c = s6.shapes.add_shape(MSO_SHAPE.RECTANGLE, cx, cell_y, cell_w, cell_h)
        c.name = f"!!Cell{val}"
        if i == 10: # MATCH!
            set_shape_flat(c, C_GREEN, RGBColor(255, 255, 255), 2)
        else:
            set_shape_flat(c, RGBColor(22, 23, 26), RGBColor(38, 40, 45), 1)
        tf = c.text_frame
        p = tf.paragraphs[0]
        p.text = str(val)
        p.alignment = PP_ALIGN.CENTER
        p.font.name = FONT_MONO
        p.font.size = Pt(14)
        p.font.bold = True
        p.font.color.rgb = C_TEXT_LIGHT if i == 10 else RGBColor(90, 93, 100)

    # Converged pointers
    low6 = s6.shapes.add_shape(MSO_SHAPE.DOWN_ARROW, start_x + (10 * Inches(0.71)) + Inches(0.18), Inches(1.68), Inches(0.3), Inches(0.35))
    low6.name = "!!Low"
    set_shape_flat(low6, C_GREEN)

    mid6 = s6.shapes.add_shape(MSO_SHAPE.DOWN_ARROW, start_x + (10 * Inches(0.71)) + Inches(0.18), Inches(1.68), Inches(0.3), Inches(0.35))
    mid6.name = "!!Mid"
    set_shape_flat(mid6, C_GREEN)

    high6 = s6.shapes.add_shape(MSO_SHAPE.DOWN_ARROW, start_x + (10 * Inches(0.71)) + Inches(0.18), Inches(1.68), Inches(0.3), Inches(0.35))
    high6.name = "!!High"
    set_shape_flat(high6, C_GREEN)

    cnt6 = s6.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(3.3), Inches(4.5), Inches(3.4))
    cnt6.name = "!!CounterBox"
    set_shape_flat(cnt6, C_CARD_DARK, C_BORDER_DARK, 1)
    tf = cnt6.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "TARGET RESOLUTION\n"
    p.font.name = FONT_MONO
    p.font.size = Pt(13)
    p.font.bold = True
    p.font.color.rgb = C_GREEN
    p2 = tf.add_paragraph()
    p2.text = (
        "Match Found at Index: 10\n"
        "Total Comparisons: 4\n\n"
        "Efficiency Comparison:\n"
        "• Linear Search: 11 comparisons\n"
        "• Binary Search: 4 comparisons\n"
        "• Operation Savings: 63.6% reduction!\n\n"
        "As N increases to 10,000, savings surpass 99.8%!"
    )
    p2.font.name = FONT_SANS
    p2.font.size = Pt(13)
    p2.font.color.rgb = C_TEXT_LIGHT

    code6 = s6.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(5.6), Inches(3.3), Inches(6.9), Inches(3.4))
    code6.name = "!!Terminal"
    set_shape_flat(code6, C_CARD_DARK, C_BORDER_DARK, 1)
    tf = code6.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "FINAL ALGORITHM VERDICT\n"
    p.font.name = FONT_MONO
    p.font.size = Pt(12)
    p.font.bold = True
    p.font.color.rgb = C_TEXT_MUTED
    p2 = tf.add_paragraph()
    p2.text = (
        "Algorithm            Comparisons     Time (ms)\n"
        "------------------------------------------\n"
        "Linear Search        11              0.0002\n"
        "Binary Search        4               0.0001\n"
        "------------------------------------------\n"
        "Resolution complete: Binary search guarantees upper bound\n"
        "<= floor(log2 N) + 1 for all element searches."
    )
    p2.font.name = FONT_MONO
    p2.font.size = Pt(12)
    p2.font.color.rgb = C_TEXT_LIGHT

    # ==========================================================================
    # SLIDE 7: LIVE DEMO PLACEHOLDER
    # ==========================================================================
    s7 = prs.slides.add_slide(blank_layout)
    bg7 = s7.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(7.5))
    set_shape_flat(bg7, C_BG_DARK)
    bg7.name = "!!Background"

    add_header(s7, "Interactive Visualizer & Real-time Benchmark Suite")

    demo_card = s7.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(1.6), Inches(11.7), Inches(5.1))
    demo_card.name = "!!TerminalDemo"
    set_shape_flat(demo_card, C_CARD_DARK, C_BORDER_DARK, 1)
    tf = demo_card.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "./search.exe — Interactive Shell & Web UI (localhost:3456)"
    p.font.name = FONT_MONO
    p.font.size = Pt(12)
    p.font.color.rgb = C_TEXT_MUTED

    # Video placeholder area
    vid_ph = s7.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1.5), Inches(2.2), Inches(10.3), Inches(4.0))
    vid_ph.name = "!!VideoPlaceholder"
    set_shape_flat(vid_ph, RGBColor(16, 17, 20), C_BINARY_COOL, 2)
    tf = vid_ph.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    p.text = "\n[ 10-15s SCREEN RECORDING VIDEO PLACEHOLDER ]\n"
    p.font.name = FONT_MONO
    p.font.size = Pt(18)
    p.font.bold = True
    p.font.color.rgb = C_AMBER
    p2 = tf.add_paragraph()
    p2.alignment = PP_ALIGN.CENTER
    p2.text = (
        "Drop live screen recording of http://localhost:3456/ here.\n"
        "Demonstrates: Array Size Slider (N=1000) • Target Input (750) • Live Curve Projections • Morphing Code Tabs\n\n"
        "Clicking 'Run Search' invokes compiled C engine simulation with real-time ANSI terminal output."
    )
    p2.font.name = FONT_SANS
    p2.font.size = Pt(13)
    p2.font.color.rgb = C_TEXT_LIGHT

    # ==========================================================================
    # SLIDE 8: FOUR CHARACTERISTIC TEST VECTORS
    # ==========================================================================
    s8 = prs.slides.add_slide(blank_layout)
    bg8 = s8.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(7.5))
    set_shape_flat(bg8, C_BG_DARK)
    bg8.name = "!!Background"

    add_header(s8, "Four Characteristic Test Conditions (N = 1,000 Elements)")

    cards = [
        ("!!Cond1", Inches(0.8), Inches(1.7), Inches(5.6), Inches(2.3), "1. BEGINNING (K = 1)",
         "Linear Search: 1 comparison (0.0000 ms)\nBinary Search: 9 comparisons (0.0018 ms)\n\nOptimal Algorithm: Linear Search\nReason: Index 0 resolved on very first iteration loop.", C_LINEAR_WARM),
        ("!!Cond2", Inches(6.9), Inches(1.7), Inches(5.6), Inches(2.3), "2. MIDDLE (K = 500)",
         "Linear Search: 500 comparisons (0.0100 ms)\nBinary Search: 1 comparison (0.0002 ms)\n\nOptimal Algorithm: Binary Search (500x fewer!)\nReason: Midpoint (0+999)/2 lands directly on target.", C_BINARY_COOL),
        ("!!Cond3", Inches(0.8), Inches(4.3), Inches(5.6), Inches(2.3), "3. END (K = 1,000)",
         "Linear Search: 1,000 comparisons (0.0200 ms)\nBinary Search: 10 comparisons (0.0020 ms)\n\nOptimal Algorithm: Binary Search (100x fewer!)\nReason: Worst-case linear traversal vs 10 bisections.", C_BINARY_COOL),
        ("!!Cond4", Inches(6.9), Inches(4.3), Inches(5.6), Inches(2.3), "4. NOT PRESENT (K = 1,001)",
         "Linear Search: 1,000 comparisons (0.0200 ms)\nBinary Search: 10 comparisons (0.0020 ms)\n\nOptimal Algorithm: Binary Search (100x fewer!)\nReason: Exhaustive range bisection stops in ceil(log2 N).", C_BINARY_COOL),
    ]

    for name, x, y, w, h, title, desc, border_col in cards:
        c = s8.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h)
        c.name = name
        set_shape_flat(c, C_CARD_DARK, border_col, 2)
        tf = c.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = f"{title}\n"
        p.font.name = FONT_MONO
        p.font.size = Pt(13)
        p.font.bold = True
        p.font.color.rgb = border_col
        p2 = tf.add_paragraph()
        p2.text = desc
        p2.font.name = FONT_SANS
        p2.font.size = Pt(11.5)
        p2.font.color.rgb = C_TEXT_LIGHT

    # ==========================================================================
    # SLIDE 9: EMPIRICAL BENCHMARK — SIZE VS COMPARISONS
    # ==========================================================================
    s9 = prs.slides.add_slide(blank_layout)
    bg9 = s9.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(7.5))
    set_shape_flat(bg9, C_BG_DARK)
    bg9.name = "!!Background"

    add_header(s9, "Empirical Benchmark: Operation Counts vs Array Size (N)")

    chart_box9 = s9.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(1.6), Inches(11.7), Inches(5.2))
    chart_box9.name = "!!ChartContainer"
    set_shape_flat(chart_box9, C_CARD_DARK, C_BORDER_DARK, 1)

    tf = chart_box9.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "FIGURE 1: WORST-CASE OPERATION COMPARISON ACROSS N [100 - 10,000]"
    p.font.name = FONT_MONO
    p.font.size = Pt(11)
    p.font.bold = True
    p.font.color.rgb = C_TEXT_MUTED

    # Bar chart groups for N = [100, 1000, 5000, 10000]
    bar_data = [
        ("N = 100", 100, 7, Inches(2.2), "14x fewer"),
        ("N = 1,000", 1000, 10, Inches(4.8), "100x fewer"),
        ("N = 5,000", 5000, 13, Inches(7.4), "385x fewer"),
        ("N = 10,000", 10000, 14, Inches(10.0), "714x fewer")
    ]

    max_h = Inches(3.2)
    base_y = Inches(5.8)

    for i, (label, lin_val, bin_val, col_x, ratio) in enumerate(bar_data):
        # N label
        lbl = s9.shapes.add_textbox(col_x, Inches(6.0), Inches(2.2), Inches(0.4))
        p = lbl.text_frame.paragraphs[0]
        p.text = label
        p.alignment = PP_ALIGN.CENTER
        p.font.name = FONT_MONO
        p.font.size = Pt(12)
        p.font.bold = True
        p.font.color.rgb = C_TEXT_LIGHT

        # Linear Bar (scaled logarithmically for display visual power)
        h_lin = Inches(0.8 + (i * 0.75))
        b_lin = s9.shapes.add_shape(MSO_SHAPE.RECTANGLE, col_x + Inches(0.2), base_y - h_lin, Inches(0.7), h_lin)
        b_lin.name = f"!!BarLin{i+1}"
        set_shape_flat(b_lin, C_LINEAR_WARM)
        p = b_lin.text_frame.paragraphs[0]
        p.text = f"{lin_val:,}"
        p.alignment = PP_ALIGN.CENTER
        p.font.name = FONT_MONO
        p.font.size = Pt(10)
        p.font.bold = True
        p.font.color.rgb = C_TEXT_LIGHT

        # Binary Bar (constant low bar)
        h_bin = Inches(0.4)
        b_bin = s9.shapes.add_shape(MSO_SHAPE.RECTANGLE, col_x + Inches(1.1), base_y - h_bin, Inches(0.7), h_bin)
        b_bin.name = f"!!BarBin{i+1}"
        set_shape_flat(b_bin, C_BINARY_COOL)
        p = b_bin.text_frame.paragraphs[0]
        p.text = str(bin_val)
        p.alignment = PP_ALIGN.CENTER
        p.font.name = FONT_MONO
        p.font.size = Pt(10)
        p.font.bold = True
        p.font.color.rgb = C_TEXT_LIGHT

        # Ratio badge above
        rat = s9.shapes.add_textbox(col_x, base_y - h_lin - Inches(0.35), Inches(2.0), Inches(0.3))
        p = rat.text_frame.paragraphs[0]
        p.text = ratio
        p.alignment = PP_ALIGN.CENTER
        p.font.name = FONT_MONO
        p.font.size = Pt(10)
        p.font.bold = True
        p.font.color.rgb = C_GREEN

    # Legend
    leg = s9.shapes.add_textbox(Inches(7.5), Inches(1.7), Inches(4.5), Inches(0.4))
    p = leg.text_frame.paragraphs[0]
    p.text = "■ Linear: O(N)    ■ Binary: O(log2 N)"
    p.font.name = FONT_MONO
    p.font.size = Pt(11)
    p.font.color.rgb = C_TEXT_LIGHT

    # ==========================================================================
    # SLIDE 10: EMPIRICAL BENCHMARK — SIZE VS EXECUTION TIME
    # ==========================================================================
    s10 = prs.slides.add_slide(blank_layout)
    bg10 = s10.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(7.5))
    set_shape_flat(bg10, C_BG_DARK)
    bg10.name = "!!Background"

    add_header(s10, "Empirical Benchmark: CPU Execution Time (Milliseconds)")

    chart_box10 = s10.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(1.6), Inches(11.7), Inches(5.2))
    chart_box10.name = "!!ChartContainer"
    set_shape_flat(chart_box10, C_CARD_DARK, C_BORDER_DARK, 1)

    tf = chart_box10.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "FIGURE 2: CPU RUNTIME MEASURED VIA CLOCK() OVER 10,000 REPETITIONS"
    p.font.name = FONT_MONO
    p.font.size = Pt(11)
    p.font.bold = True
    p.font.color.rgb = C_TEXT_MUTED

    time_data = [
        ("N = 100", "0.0020 ms", "0.0014 ms", Inches(2.2), "1.4x faster"),
        ("N = 1,000", "0.0200 ms", "0.0020 ms", Inches(4.8), "10.0x faster"),
        ("N = 5,000", "0.1000 ms", "0.0024 ms", Inches(7.4), "41.6x faster"),
        ("N = 10,000", "0.2000 ms", "0.0028 ms", Inches(10.0), "71.4x faster")
    ]

    for i, (label, lin_time, bin_time, col_x, speedup) in enumerate(time_data):
        lbl = s10.shapes.add_textbox(col_x, Inches(6.0), Inches(2.2), Inches(0.4))
        p = lbl.text_frame.paragraphs[0]
        p.text = label
        p.alignment = PP_ALIGN.CENTER
        p.font.name = FONT_MONO
        p.font.size = Pt(12)
        p.font.bold = True
        p.font.color.rgb = C_TEXT_LIGHT

        h_lin = Inches(0.8 + (i * 0.75))
        b_lin = s10.shapes.add_shape(MSO_SHAPE.RECTANGLE, col_x + Inches(0.2), base_y - h_lin, Inches(0.7), h_lin)
        b_lin.name = f"!!BarLin{i+1}"
        set_shape_flat(b_lin, C_LINEAR_WARM)
        p = b_lin.text_frame.paragraphs[0]
        p.text = lin_time.replace(" ms", "")
        p.alignment = PP_ALIGN.CENTER
        p.font.name = FONT_MONO
        p.font.size = Pt(9.5)
        p.font.bold = True
        p.font.color.rgb = C_TEXT_LIGHT

        h_bin = Inches(0.4)
        b_bin = s10.shapes.add_shape(MSO_SHAPE.RECTANGLE, col_x + Inches(1.1), base_y - h_bin, Inches(0.7), h_bin)
        b_bin.name = f"!!BarBin{i+1}"
        set_shape_flat(b_bin, C_BINARY_COOL)
        p = b_bin.text_frame.paragraphs[0]
        p.text = bin_time.replace(" ms", "")
        p.alignment = PP_ALIGN.CENTER
        p.font.name = FONT_MONO
        p.font.size = Pt(9.5)
        p.font.bold = True
        p.font.color.rgb = C_TEXT_LIGHT

        rat = s10.shapes.add_textbox(col_x, base_y - h_lin - Inches(0.35), Inches(2.0), Inches(0.3))
        p = rat.text_frame.paragraphs[0]
        p.text = speedup
        p.alignment = PP_ALIGN.CENTER
        p.font.name = FONT_MONO
        p.font.size = Pt(10)
        p.font.bold = True
        p.font.color.rgb = C_GREEN

    # ==========================================================================
    # SLIDE 11: ASYMPTOTIC COMPLEXITY TABLE
    # ==========================================================================
    s11 = prs.slides.add_slide(blank_layout)
    bg11 = s11.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(7.5))
    set_shape_flat(bg11, C_BG_DARK)
    bg11.name = "!!Background"

    add_header(s11, "Theoretical Complexity vs Empirical Reality")

    # Table container
    t_box = s11.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(1.6), Inches(11.7), Inches(5.2))
    t_box.name = "!!ComplexityTable"
    set_shape_flat(t_box, C_CARD_DARK, C_BORDER_DARK, 1)

    table_shape = s11.shapes.add_table(5, 4, Inches(1.2), Inches(2.0), Inches(10.9), Inches(4.3))
    t = table_shape.table
    t.columns[0].width = Inches(2.7)
    t.columns[1].width = Inches(2.7)
    t.columns[2].width = Inches(2.7)
    t.columns[3].width = Inches(2.8)

    headers = ["Metric / Scenario", "Linear Search", "Binary Search", "Empirical Evaluation"]
    for col_idx, h in enumerate(headers):
        cell = t.cell(0, col_idx)
        cell.text = h
        p = cell.text_frame.paragraphs[0]
        p.font.name = FONT_MONO
        p.font.size = Pt(13)
        p.font.bold = True
        p.font.color.rgb = C_AMBER

    rows_data = [
        ("Best Case Time", "Ω(1) [Index 0 match]", "Ω(1) [Midpoint match]", "Linear wins on first element (0.0000 ms)"),
        ("Average Case Time", "Θ(N / 2) sequential steps", "Θ(log2 N) bisections", "Binary wins by 500x at N=1,000"),
        ("Worst Case Time", "O(N) [End or Missing]", "O(log2 N) [Ceil bound]", "Binary wins by 714x at N=10,000"),
        ("Auxiliary Space", "O(1) Iterative pointers", "O(1) Iterative pointers", "Both preserve minimal stack footprint")
    ]

    for row_idx, r in enumerate(rows_data, start=1):
        for col_idx, text in enumerate(r):
            cell = t.cell(row_idx, col_idx)
            cell.text = text
            p = cell.text_frame.paragraphs[0]
            p.font.name = FONT_SANS
            p.font.size = Pt(12)
            p.font.color.rgb = C_TEXT_LIGHT if col_idx < 3 else C_GREEN

    # ==========================================================================
    # SLIDE 12: CONCLUSION & FUTURE SCOPE
    # ==========================================================================
    s12 = prs.slides.add_slide(blank_layout)
    bg12 = s12.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(7.5))
    set_shape_flat(bg12, C_BG_DARK)
    bg12.name = "!!Background"

    add_header(s12, "Engineering Conclusions & Architectural Takeaways")

    c1 = s12.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(1.8), Inches(5.6), Inches(4.8))
    c1.name = "!!ConclusionCard"
    set_shape_flat(c1, C_CARD_DARK, C_BORDER_DARK, 1)
    tf = c1.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "CORE ALGORITHMIC TAKEAWAYS\n"
    p.font.name = FONT_MONO
    p.font.size = Pt(13)
    p.font.bold = True
    p.font.color.rgb = C_GREEN

    points1 = [
        ("Amortized Preprocessing: ", "Binary search requires sorted data. If doing only 1 query on an unsorted array, sorting first takes O(N log N), making Linear Search O(N) faster overall."),
        ("Threshold Crossing: ", "When query count Q > log2 N, pre-sorting + binary searching yields exponential computational speedups."),
        ("Hardware Cache Lines: ", "For tiny arrays (N <= 32), Linear Search sequential access exploits CPU L1/L2 spatial cache pre-fetching without branch prediction mispredicts.")
    ]
    for h, b in points1:
        p = tf.add_paragraph()
        p.text = f"• {h}{b}\n"
        p.font.name = FONT_SANS
        p.font.size = Pt(12)
        p.font.color.rgb = C_TEXT_LIGHT

    c2 = s12.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(6.9), Inches(1.8), Inches(5.6), Inches(4.8))
    c2.name = "!!FutureScopeCard"
    set_shape_flat(c2, C_CARD_DARK, C_BORDER_DARK, 1)
    tf = c2.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "FUTURE RESEARCH & EXTENSIONS\n"
    p.font.name = FONT_MONO
    p.font.size = Pt(13)
    p.font.bold = True
    p.font.color.rgb = C_AMBER

    points2 = [
        ("Interpolation Search: ", "For uniformly distributed numerical arrays, mid probe = low + ((target-arr[low])*(high-low))/(arr[high]-arr[low]), achieving O(log log N) lookup!"),
        ("Exponential / Galloping Search: ", "Bisections on unbounded or streaming arrays by jumping in powers of 2 (1, 2, 4, 8, ...)."),
        ("SIMD Vectorization: ", "Parallelizing linear search across 512-bit registers using AVX-512 intrinsic instructions in C."),
        ("Project Team Sign-Off: ", "B.Tech CSE Semester 1 • Reg: AP26110200118, AP26110200076, AP26110200117.")
    ]
    for h, b in points2:
        p = tf.add_paragraph()
        p.text = f"• {h}{b}\n"
        p.font.name = FONT_SANS
        p.font.size = Pt(12)
        p.font.color.rgb = C_TEXT_LIGHT

    # Save initial PPTX
    pptx_path = "project_presentation_temp.pptx"
    prs.save(pptx_path)
    print("Initial PPTX generated successfully.")

    # ==========================================================================
    # POST-PROCESSING: DIRECT XML INJECTION OF POWERPOINT MORPH TRANSITIONS
    # ==========================================================================
    final_pptx = "project_presentation.pptx"
    morph_xml = (
        '<p:transition xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" '
        'spd="med" advClick="1">\n'
        '  <p159:morph option="byObject"/>\n'
        '</p:transition>'
    )

    with zipfile.ZipFile(pptx_path, 'r') as zin:
        with zipfile.ZipFile(final_pptx, 'w', compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                content = zin.read(item.filename)
                # Apply Morph transition to slides 2 through 12
                if re.match(r'^ppt/slides/slide([2-9]|1[0-2])\.xml$', item.filename):
                    xml_str = content.decode('utf-8')
                    if '</p:sld>' in xml_str and '<p:transition' not in xml_str:
                        xml_str = xml_str.replace('</p:sld>', f'{morph_xml}\n</p:sld>')
                        content = xml_str.encode('utf-8')
                        print(f"Applied Morph transition to {item.filename}")
                zout.writestr(item, content)

    if os.path.exists(pptx_path):
        os.remove(pptx_path)

    print(f"Final presentation saved: {final_pptx}")

if __name__ == "__main__":
    create_deck()
