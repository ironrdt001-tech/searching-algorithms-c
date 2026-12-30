# Searching Algorithms in C

A C benchmark harness and interactive zero-dependency web lab comparing linear search (`O(n)`) against binary search (`O(log n)`) on sorted arrays.

![C](https://img.shields.io/badge/Language-C-A8B9CC?style=flat-square&logo=c&logoColor=black)
![HTML/CSS/JS](https://img.shields.io/badge/Frontend-Standalone_HTML-E34F26?style=flat-square&logo=html5&logoColor=white)
![Vercel](https://img.shields.io/badge/Live-Vercel-000000?style=flat-square&logo=vercel&logoColor=white)

**Live Demo:** [searching-algorithms-c.vercel.app](https://searching-algorithms-c.vercel.app)

## Visual Preview

![Dynamic complexity chart comparing linear and binary search in C](assets/screenshots/benchmark-overview.png)

![Empirical benchmark results table at N=1000 and verified C source viewer](assets/screenshots/benchmark-table.png)

## What is this? (Explain it like I'm 12)

Imagine looking for a specific page in a sorted book. **Linear search** flips through every single page from page 1 until it finds the right one, while **binary search** jumps straight to the middle, throws away half the book, and repeats. This project measures how fast both approaches actually run in C—counting every single comparison and timing thousands of repeated lookups—and turns the results into an interactive web page where you can explore the difference visually.

## How it works (Step-by-step)

```mermaid
flowchart LR
    A["Sorted Array (1..n)"] --> B["linearSearch() & binarySearch()"]
    B --> C["Warm-up + High-Res Timing Loop"]
    C --> D["measured_data.json (Comparisons & Time ms)"]
    D --> E["Interactive HTML Lab (Chart + Terminal + Code)"]
```

1. **Generate sorted input:** Both C programs dynamically allocate a sorted integer array containing `1..n` with `malloc`.
2. **Count every comparison:** `linearSearch` and `binarySearch` track exact element checks through a `*comparisons` pointer so the algorithm's work is measured alongside wall-clock time.
3. **Repeat & time carefully:** Because a single lookup finishes in nanoseconds, `main.c` repeats each search `10,000` times with `clock()`, while `run_benchmark.c` uses Windows `QueryPerformanceCounter` over `100,000` repetitions with a `1,000`-iteration warm-up.
4. **Prevent compiler cheating:** `run_benchmark.c` accumulates search return values into a `volatile int sink` so optimizing compilers (`-O2`) cannot eliminate the benchmark loop.
5. **Explore interactively:** `index.html` presents the experimental setup, an interactive terminal shell, a dynamic complexity chart, empirical benchmark tables, and the verified C source code in one standalone file.

## The Nerdy Details (For Developers)

### Verified Tech Stack
- **Benchmark & CLI:** C (`stdio.h`, `stdlib.h`, `time.h`, Windows `windows.h` for `QueryPerformanceCounter`)
- **Interactive Frontend:** Standalone HTML/CSS/JS (`index.html`, zero external scripts) deployed on Vercel

### Files in this repo
- **`main.c`** — Interactive menu-driven CLI (`1. Linear Search`, `2. Binary Search`, `3. Compare Both Algorithms`, `4. Exit`), `REPEAT = 10000`, `clock_t` timing, dynamic `malloc`/`free` cleanup, and formatted comparison tables.
- **`run_benchmark.c`** — Automated Windows high-resolution benchmark harness (`QueryPerformanceCounter`, `REPEAT = 100000`, `volatile int sink`, 1,000-iteration warm-up) that writes `measured_data.json` with three experiment groups:
  - **Worst-case scaling (`benchmarks`):** `target = n` across `n ∈ {100, 500, 1000, 2500, 5000, 7500, 10000}`.
  - **Small-array crossover (`crossover_small_n`):** `n ∈ {1, 2, 4, 8, 16, 32, 64}`.
  - **Boundary conditions at `n = 1000` (`test_cases_1000`):** Beginning (`1`), Middle (`500`), End (`1000`), and Not Found (`1001`).
- **`index.html`** — Zero-dependency web interface featuring five sections: Experimental Setup, Interactive Terminal Shell, Dynamic Complexity Chart, Empirical Benchmark Results, and Verified C Source Code.
- **`project_presentation_v4_fixed.pptx`** — Slide deck accompanying the benchmark analysis.

### Honest Limitations
- `run_benchmark.c` includes `<windows.h>` and uses `QueryPerformanceCounter`, so it targets Windows directly (whereas `main.c` is standard portable C).
- Both programs operate on strictly sequential sorted arrays (`1..n`), so binary search's prerequisite sorting cost is not included in lookup timings.
- Input validation in `main.c` checks `n > 0` and menu range, but assumes numeric `scanf` input rather than non-numeric text.

## Run it yourself

```bash
# 1. Compile and run the interactive CLI (Windows, Linux, or macOS)
gcc main.c -o search_cli
./search_cli

# 2. Compile and run the automated benchmark harness (Windows only)
gcc -O2 run_benchmark.c -o run_benchmark
./run_benchmark
# -> writes measured_data.json in the current directory

# 3. Open the interactive web lab locally
#    Open index.html in any browser (or visit https://searching-algorithms-c.vercel.app)
```

## What I learned / What's next

Writing `run_benchmark.c` taught me how tricky micro-benchmarking really is—without high-resolution timers, warm-up passes, and a `volatile` sink, compiler optimizations and timer granularity easily distort nanosecond loops. Next up, I want to add a portable POSIX timing path (`clock_gettime`) so the benchmark harness compiles cleanly on Linux and macOS too.
