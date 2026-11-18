import os
import sys
import re
import json
import math
from pptx import Presentation
from pptx.util import Inches, Pt

print("=======================================================")
print("RUNNING STRICT QA & VERIFICATION SUITE ON project_presentation_v3.pptx")
print("=======================================================")

prs_path = "project_presentation_v3.pptx"
if not os.path.exists(prs_path):
    print("FATAL: project_presentation_v3.pptx not found!")
    sys.exit(1)

prs = Presentation(prs_path)
print(f"Total slides found: {len(prs.slides)} (Expected: 32)")
assert len(prs.slides) == 32, f"Expected 32 slides, got {len(prs.slides)}"

# 1. VERIFY 16-CELL TRACE LOGIC
print("\n--- 1. VERIFYING 16-CELL SEARCH TRACE ---")
arr = list(range(1, 17))
target = 11

lin_steps = 0
for i, v in enumerate(arr):
    lin_steps += 1
    if v == target:
        break
print(f"Linear Search target {target}: found in {lin_steps} comparisons.")
assert lin_steps == 11, f"Expected 11 linear comparisons, got {lin_steps}"

low = 0
high = 15
mids_visited = []
bin_steps = 0
while low <= high:
    mid = (low + high) // 2
    mids_visited.append(mid)
    bin_steps += 1
    if arr[mid] == target:
        break
    elif arr[mid] < target:
        low = mid + 1
    else:
        high = mid - 1

print(f"Binary Search target {target}: midpoints visited = {mids_visited}, total comparisons = {bin_steps}")
expected_mids = [7, 11, 9, 10]
assert mids_visited == expected_mids, f"Expected mids {expected_mids}, got {mids_visited}"
assert bin_steps == 4, f"Expected 4 binary comparisons, got {bin_steps}"
pct_fewer = ((lin_steps - bin_steps) / lin_steps) * 100.0
print(f"Relative comparison savings: {pct_fewer:.1f}% fewer (Expected: 63.6%)")
assert abs(pct_fewer - 63.636) < 0.1, f"Expected ~63.6% fewer, got {pct_fewer}%"

# 2. VERIFY BENCHMARK NUMBERS & SCOREBOARD
print("\n--- 2. VERIFYING QUANTITATIVE NUMBERS & SCOREBOARD RATIO ---")
with open("measured_data.json", "r") as f:
    bench_data = json.load(f)

benchmarks = {b["n"]: b for b in bench_data["benchmarks"]}

# Check deterministic formulas
for n in [100, 500, 1000, 2500, 5000, 7500, 10000]:
    b = benchmarks[n]
    expected_bin_comp = math.floor(math.log2(n)) + 1
    assert b["linear_comparisons"] == n, f"Linear comp mismatch at N={n}"
    assert b["binary_comparisons"] == expected_bin_comp, f"Binary comp mismatch at N={n}"
    ratio = n / expected_bin_comp
    print(f"N = {n:5d}: Linear = {n:5d} comp, Binary = {expected_bin_comp:2d} comp | Ratio: {ratio:6.1f}x fewer | Measured CPU: Lin = {b['linear_time_ms']*1000.0:6.2f} us, Bin = {b['binary_time_ms']*1000.0:6.2f} us")

# Average case ratio at N=10,000
avg_lin = (10000 + 1) / 2.0
avg_bin = math.log2(10000) - 1.0
computed_avg_ratio = avg_lin / avg_bin
print(f"Computed average-case ratio at N=10,000: {computed_avg_ratio:.2f}x (Expected: ~407x)")
assert round(computed_avg_ratio) == 407, f"Expected 407x, got {computed_avg_ratio:.2f}x"

# Verify Scoreboard Slide 29 text contains 407x
s29 = prs.slides[28]
s29_texts = [shape.text_frame.text for shape in s29.shapes if shape.has_text_frame]
s29_full = " ".join(s29_texts)
assert "407x" in s29_full, f"Scoreboard text on Slide 29 does not contain '407x'! Found: {s29_full}"
print("  -> PASSED: Scoreboard accurately contains the verified 407x average case ratio.")

# 3. VERIFY REPETITION COUNT IN NOTES
print("\n--- 3. VERIFYING REPETITION COUNT IN SPEAKER NOTES ---")
rep_count_checked = 0
for s_idx, slide in enumerate(prs.slides):
    notes = slide.notes_slide.notes_text_frame.text
    if "repetition" in notes.lower():
        assert "100,000" in notes, f"Slide {s_idx+1} notes mention repetitions but not '100,000': {notes}"
        rep_count_checked += 1
print(f"  -> PASSED: Checked {rep_count_checked} benchmark slide speaker notes; all state 100,000 repetitions.")

# 4. VERIFY OBJECT NAME CONTINUITY ACROSS CONSECUTIVE SLIDE PAIRS
print("\n--- 4. VERIFYING MORPH OBJECT CONTINUITY (!! NAMES) ---")
slide_shapes = []
for i, slide in enumerate(prs.slides):
    names = set()
    for shape in slide.shapes:
        if shape.name and shape.name.startswith("!!"):
            names.add(shape.name)
    slide_shapes.append((i + 1, names))

# Sections where persistent scenes must exist
persistent_sections = [
    ("Persistent Line Chart 1 Framework", list(range(18, 25)), ["!!ChartFrame", "!!AxisX", "!!AxisY", "!!AxisTitleX", "!!AxisTitleY", "!!InsetBox", "!!TopSliderTrack", "!!TopSliderThumb", "!!FloatTagBox"]),
    ("Grouped Bars Framework", [26], ["!!GbAxisX", "!!GbAxisY", "!!GbLegLin", "!!GbLegBin"]),
    ("Measured CPU Time Scene", [27], ["!!TmAxisX", "!!TmAxisY", "!!TmCardBox"]),
    ("Linear Trace Section", [4, 5, 6], ["!!ArrayLabel", "!!Pointer", "!!CounterLinear", "!!CounterLabel", "!!CodePanel"] + [f"!!Cell{c}" for c in range(1, 17)]),
    ("Binary Trace Section", [7, 8, 9, 10], ["!!ArrayLabel", "!!Low", "!!Mid", "!!High", "!!CounterBinary", "!!CounterLabel", "!!CodePanel"] + [f"!!Cell{c}" for c in range(1, 17)])
]

for section_name, slide_nums, req_shapes in persistent_sections:
    for s_idx in slide_nums:
        s_names = slide_shapes[s_idx - 1][1]
        for req in req_shapes:
            assert req in s_names, f"Slide {s_idx} missing required Morph shape '{req}' in {section_name}"
    print(f"  -> PASSED: All {len(req_shapes)} persistent shapes exist across slides {slide_nums}.")

# 5. VERIFY PROHIBITED WORDS
print("\n--- 5. VERIFYING REMOVAL OF PROHIBITED ELEMENTS ---")
for s_idx, slide in enumerate(prs.slides):
    for shape in slide.shapes:
        if shape.has_text_frame:
            text = shape.text_frame.text
            assert "thread-safe" not in text.lower(), f"Slide {s_idx+1} contains 'thread-safe'!"
            assert "drop video" not in text.lower(), f"Slide {s_idx+1} contains 'drop video'!"
            assert "10-15s screen recording" not in text.lower(), f"Slide {s_idx+1} contains screen recording placeholder!"

print("  -> PASSED: All prohibited words cleanly eliminated.")

# 6. VERIFY PROGRESS BAR ON ALL SLIDES
print("\n--- 6. VERIFYING PERSISTENT PROGRESS BAR ---")
for s_idx, slide in enumerate(prs.slides):
    names = [s.name for s in slide.shapes]
    assert "!!Progress" in names, f"Slide {s_idx+1} missing '!!Progress' bar!"
print("  -> PASSED: Persistent progress bar present across all 32 slides.")

# 7. VERIFY CLOSING LOOP (SLIDE 32)
print("\n--- 7. VERIFYING CLOSING LOOP ON SLIDE 32 ---")
s32_names = [s.name for s in prs.slides[31].shapes]
assert "!!WordLinear" in s32_names and "!!WordBinary" in s32_names, "Slide 32 missing returning Hero words !!"
print("  -> PASSED: Slide 32 completes the cinematic loop back to Slide 1.")

print("\n=======================================================")
print("ALL VERIFICATION CHECKS PASSED WITH 100% SUCCESS!")
print("=======================================================")
