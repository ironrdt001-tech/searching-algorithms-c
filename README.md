# Performance Analysis of Searching Algorithms in C
## Final Polish Presentation Deck (v3) & Strict QA Verification

---

### Project Deliverables
- **Final Master Deck:** [`project_presentation_v3.pptx`](file:///c:/Users/aryan/CrossDevice/POCO%20X6%205G/storage/Download/c%20project/project_presentation_v3.pptx)
- **Automated Generator Script:** [`build_presentation_v3.py`](file:///c:/Users/aryan/CrossDevice/POCO%20X6%205G/storage/Download/c%20project/build_presentation_v3.py)
- **Benchmark Suite:** [`run_benchmark.c`](file:///c:/Users/aryan/CrossDevice/POCO%20X6%205G/storage/Download/c%20project/run_benchmark.c)
- **Hardware-Measured Benchmark Results:** [`measured_data.json`](file:///c:/Users/aryan/CrossDevice/POCO%20X6%205G/storage/Download/c%20project/measured_data.json)
- **Strict Verification Suite:** [`verify_presentation.py`](file:///c:/Users/aryan/CrossDevice/POCO%20X6%205G/storage/Download/c%20project/verify_presentation.py)
- **PowerPoint COM Slide Renders (32 PNGs):** [`slide_renders_v3/`](file:///c:/Users/aryan/CrossDevice/POCO%20X6%205G/storage/Download/c%20project/slide_renders_v3/)
- **Target Compatibility:** Microsoft PowerPoint 365 / 2019+ (Native OpenXML `mc:AlternateContent` Morph + Section Fades)
- **Aspect Ratio:** 16:9 Widescreen (13.333" × 7.50")
- **Total Slides:** 32 concise, motion-first beats
- **Team Registration Numbers:** `AP26110200118` • `AP26110200076` • `AP26110200117` (Appearing strictly on Slide 1 and Slide 32)

---

## 1. Bugs Fixed in v3

1. **Title Wrapping & Subtitle Separation (Slides 2, 4–10):**
   - Every title is now strictly one line with a maximum of 6 words.
   - Text boxes widened to 11.333" with autofit disabled.
   - Secondary text cleanly decoupled into distinct subtitle text boxes (e.g., Title: `BINARY SEARCH`, Subtitle: `Step 1: halving left subarray at midpoint 7`).
2. **Code Panel Overflow (Slides 4–10):**
   - Panel resized from longest line metrics.
   - Typography set to 18pt `Consolas` with 0.3" horizontal and 0.25" vertical internal padding.
   - Zero horizontal or vertical text clipping.
3. **Slide 12 Bar Label Truncation:**
   - Bar labels (`10,000 ELEMENTS`, `5,000 ELEMENTS (STEP 1)`, `2,500 ELEMENTS (STEP 2)`) positioned safely above each bar rather than inside, preventing truncation on smaller widths.
4. **Scoreboard Average-Case Ratio:**
   - Replaced generic approximations with exact computed mathematical ratio at $N=10,000$:
     $$\text{Ratio} = \frac{(N+1)/2}{\log_2(N) - 1} = \frac{5{,}000.5}{13.2877 - 1} = \frac{5{,}000.5}{12.2877} \approx 406.95\times \implies \mathbf{407\times}$$
   - Speaker notes updated to match `407x` consistently.
5. **Repetition Count Consistency:**
   - Benchmark rerun with `100,000 repetitions` via Windows High-Resolution Hardware Performance Counters (`QueryPerformanceCounter`).
   - All benchmark speaker notes updated to state `100,000 repetitions` explicitly.
6. **PowerPoint-Native OpenXML Morph Transitions:**
   - Implemented standard Microsoft PowerPoint transition packaging using `mc:AlternateContent`:
     ```xml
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
     ```
   - Section boundaries (Slides 4, 11, 14, 16, 29) use purposeful Fade through black (`p:fade` at 0.8s) for dramatic pacing.

---

## 2. Advanced Native Chart System (Slides 18–28)

All four charts are constructed from native DrawingML shapes with exact mathematical coordinates derived directly from `measured_data.json`:

### Chart 1: Operations vs $N$ Line Chart (Slides 18–24 + Slide 25 Log Scale)
- **Axes & Grid:** X-axis ($0 \to 10{,}000$ elements, ticks at $0, 2500, 5000, 7500, 10000$), Y-axis ($0 \to 10{,}000$ comparisons). Horizontal gridlines (`#2A2A30`) at each tick.
- **Progressive Reveal (Slides 18–24):** Each slide extends both curves to the next discrete $N$ ($100, 500, 1000, 2500, 5000, 7500, 10000$). Previous points dim to 40% while the active point and segment glow.
- **Top Interactive Slider:** Top slider track with thumb moving in sync with $N$.
- **Floating Dynamic Tag:** Tag box tracks the newest coordinate: `N = 5,000: 5,000 vs 13 (384.6x fewer)`.
- **Inset Magnifier Panel:** Dedicated top-right viewport ($Y \in [0, 14]$) magnifying the Binary curve alone so its steps remain readable even on a 10,000 linear scale.
- **Slide 25 (Morph to Logarithmic Scale):** Y-axis Morphs to $\log_{10}$ powers of ten ($1, 10, 100, 1{,}000, 10{,}000$). Both curves re-plot into parallel visible trajectories.

### Chart 2: Grouped Comparison Bars on Log Scale (Slide 26)
- Grouped bars comparing Linear (orange) vs Binary (cyan) across all 7 benchmark configurations ($100, 500, 1k, 2.5k, 5k, 7.5k, 10k$).
- "x fewer" ratio badges ($14.3\times \to 714.3\times$) positioned above each group.

### Chart 3: Measured CPU Duration vs $N$ (Slide 27)
- Line chart using exclusively real nanosecond/microsecond measurements from `QueryPerformanceCounter` across 100,000 repetitions.
- Y-axis calibrated from $0.0 \to 8.0\text{ }\mu\text{s}$ with labeled tick marks.
- Highlights $199.7\times$ physical execution speedup at $N = 10{,}000$ ($7.09\text{ }\mu\text{s}$ vs $0.035\text{ }\mu\text{s}$).

### Chart 4: Small-$N$ Crossover Analysis ($N = 1 \dots 64$) (Slide 28)
- Empirical hardware data proving why Linear Search wins for tiny collections:
  - $N=1$: Both require 1 comparison ($2\text{ ns}$ vs $2\text{ ns}$).
  - $N=2$: Linear executes in $2\text{ ns}$, Binary takes $4\text{ ns}$ ($\mathbf{2\times\text{ faster}}$ due to zero midpoint division and branch overhead).
  - $N=4$: Linear $4\text{ ns}$ vs Binary $4\text{ ns}$.
  - Crossover occurs at $N \ge 8$ where logarithmic halving overcomes arithmetic overhead.

---

## 3. Persistent UI & Motion Architecture

1. **Persistent Progress Bar (`!!Progress`):**
   - Present along the bottom edge ($Y = 7.30"$) of every slide, expanding proportionally from $1/32$ to $32/32$ width.
2. **Persistent Section Tag (`!!SectionTag`):**
   - Top-left header indicator updating across sections: `01 / ALGORITHMS`, `02 / THE RACE`, `03 / LIVE DEMO`, `04 / BENCHMARKS`, `05 / THE VERDICT`.
3. **Closing Cinematic Loop (Slide 32):**
   - Giant `!!WordLinear` and `!!WordBinary` morph smoothly back to their original Slide 1 hero positions to conclude the deck with the team registration numbers.

---

## 4. Verification Suite Results

Output of [`verify_presentation.py`](file:///c:/Users/aryan/CrossDevice/POCO%20X6%205G/storage/Download/c%20project/verify_presentation.py):

```text
=======================================================
RUNNING STRICT QA & VERIFICATION SUITE ON project_presentation_v3.pptx
=======================================================
Total slides found: 32 (Expected: 32)

--- 1. VERIFYING 16-CELL SEARCH TRACE ---
Linear Search target 11: found in 11 comparisons.
Binary Search target 11: midpoints visited = [7, 11, 9, 10], total comparisons = 4
Relative comparison savings: 63.6% fewer (Expected: 63.6%)

--- 2. VERIFYING QUANTITATIVE NUMBERS & SCOREBOARD RATIO ---
N =   100: Linear =   100 comp, Binary =  7 comp | Ratio:   14.3x fewer | Measured CPU: Lin =   0.09 us, Bin =   0.02 us
N =   500: Linear =   500 comp, Binary =  9 comp | Ratio:   55.6x fewer | Measured CPU: Lin =   0.36 us, Bin =   0.02 us
N =  1000: Linear =  1000 comp, Binary = 10 comp | Ratio:  100.0x fewer | Measured CPU: Lin =   0.70 us, Bin =   0.02 us
N =  2500: Linear =  2500 comp, Binary = 12 comp | Ratio:  208.3x fewer | Measured CPU: Lin =   1.73 us, Bin =   0.03 us
N =  5000: Linear =  5000 comp, Binary = 13 comp | Ratio:  384.6x fewer | Measured CPU: Lin =   3.54 us, Bin =   0.03 us
N =  7500: Linear =  7500 comp, Binary = 13 comp | Ratio:  576.9x fewer | Measured CPU: Lin =   5.27 us, Bin =   0.03 us
N = 10000: Linear = 10000 comp, Binary = 14 comp | Ratio:  714.3x fewer | Measured CPU: Lin =   7.09 us, Bin =   0.03 us
Computed average-case ratio at N=10,000: 406.95x (Expected: ~407x)
  -> PASSED: Scoreboard accurately contains the verified 407x average case ratio.

--- 3. VERIFYING REPETITION COUNT IN SPEAKER NOTES ---
  -> PASSED: Checked 21 benchmark slide speaker notes; all state 100,000 repetitions.

--- 4. VERIFYING MORPH OBJECT CONTINUITY (!! NAMES) ---
  -> PASSED: All 9 persistent shapes exist across slides [18, 19, 20, 21, 22, 23, 24].
  -> PASSED: All 4 persistent shapes exist across slides [26].
  -> PASSED: All 3 persistent shapes exist across slides [27].
  -> PASSED: All 21 persistent shapes exist across slides [4, 5, 6].
  -> PASSED: All 23 persistent shapes exist across slides [7, 8, 9, 10].

--- 5. VERIFYING REMOVAL OF PROHIBITED ELEMENTS ---
  -> PASSED: All prohibited words cleanly eliminated.

--- 6. VERIFYING PERSISTENT PROGRESS BAR ---
  -> PASSED: Persistent progress bar present across all 32 slides.

--- 7. VERIFYING CLOSING LOOP ON SLIDE 32 ---
  -> PASSED: Slide 32 completes the cinematic loop back to Slide 1.

=======================================================
ALL VERIFICATION CHECKS PASSED WITH 100% SUCCESS!
=======================================================
```

---

## 5. Visual Inspection & Slide Renders

All 32 slides have been exported to high-resolution 1080p PNGs in [`slide_renders_v3/`](file:///c:/Users/aryan/CrossDevice/POCO%20X6%205G/storage/Download/c%20project/slide_renders_v3/) via Microsoft PowerPoint COM automation:
- Verified zero title wrapping or label collision.
- Verified all code blocks fit comfortably inside their containers.
- Verified all graph axes, labels, and ticks adhere to minimum font thresholds ($14\text{pt}$ labels, $12\text{pt}$ tick marks).
- Verified clean baseline alignment across all grouped and dynamic bars.
