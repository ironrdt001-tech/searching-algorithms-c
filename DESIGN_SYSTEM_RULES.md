# DESIGN_SYSTEM_RULES.md
> Comprehensive integration guide for the **Performance Analysis of Searching Algorithms in C** project.  
> Generated for Figma MCP / Model Context Protocol use. Last updated: 2026-11-18.

---

## Project Overview

| Property | Value |
|---|---|
| **Type** | Single-page HTML application + multi-file C backend |
| **Purpose** | Interactive visualizer comparing Linear Search O(N) vs Binary Search O(log₂ N) |
| **Entry point** | `index.html` (68 KB, self-contained, vanilla stack) |
| **C executable** | `search.exe` (compiled from `main.c`, `linearSearch.c`, `binarySearch.c`, `fillArray.c`) |
| **Dev server** | `serve.ps1` → `http://localhost:3456` |
| **Team** | AP26110200118 · AP26110200076 · AP26110200117 |

---

## 1. Token Definitions

All design tokens are **CSS custom properties** (variables) declared inline in `index.html` inside `<style>`.  
Two theme scopes exist: `:root` (light editorial mode, default) and `[data-theme="dark"]` (dark mode).

### Surface & Canvas
```css
/* Light mode (:root) */
--surface-page:   #FBFBF9;   /* Warm ivory paper */
--surface-card:   #FFFFFF;   /* Pure white card */
--surface-subtle: #F4F3ED;   /* Recessed chart background */
--surface-inset:  #ECEAE1;   /* Inset wells & trays */
--surface-hover:  rgba(0,0,0,0.025);

/* Dark mode ([data-theme="dark"]) */
--surface-page:   #0E0F10;
--surface-card:   #151618;
--surface-subtle: #1A1B1D;
--surface-inset:  #121314;
```

### Typography Colors (WCAG AA/AAA)
```css
/* Light */
--text-primary:   #141413;   /* High-contrast ink black */
--text-secondary: #525048;   /* Editorial narrative */
--text-tertiary:  #7C786E;   /* Metadata, captions */
--text-muted:     #9E9A8E;   /* Inactive states, ticks */

/* Dark */
--text-primary:   #EDEDEB;
--text-secondary: #B0AEA5;
--text-tertiary:  #848278;
--text-muted:     #5D5B54;
```

### Algorithm Identity Colors (Semantic — Never Swap)
```css
/* Light */
--algo-linear:       #C53030;                      /* Vermilion — O(N) Linear */
--algo-linear-tint:  rgba(197, 48, 48, 0.06);
--algo-binary:       #1E40AF;                      /* Royal Navy — O(log₂N) Binary */
--algo-binary-tint:  rgba(30, 64, 175, 0.08);

/* Dark */
--algo-linear:       #E05252;
--algo-linear-tint:  rgba(224, 82, 82, 0.09);
--algo-binary:       #3B82F6;
--algo-binary-tint:  rgba(59, 130, 246, 0.12);
```

> **Rule:** `--algo-linear` = warm red/orange always maps to Linear Search. `--algo-binary` = cool blue always maps to Binary Search. Never use these for unrelated UI chrome.

### Status Colors
```css
--status-success: #15803D;  /* Found target / positive result  (dark: #22C55E) */
--status-warning: #B45309;  /* User parameter highlight        (dark: #F59E0B) */
--status-danger:  #B91C1C;  /* Not found / error state        (dark: #EF4444) */
```

### Terminal / Code Surfaces
```css
--term-surface:        #111213;   /* Deep charcoal shell background */
--term-header:         #18191B;   /* Terminal titlebar */
--term-border:         #232527;   /* 1px boundary */
--term-text:           #EDEDEB;   /* stdout off-white */
--term-text-muted:     #8E9196;   /* Prompts, brackets */
--term-highlight:      #F59E0B;   /* Amber user input echo */
```

### Border & Radius
```css
--border-subtle:   #E8E5DD;   /* Ultra-fine separator */
--border-standard: #D8D4C8;   /* Default component boundary */
--border-strong:   #141413;   /* Editorial emphasis rule */

--radius-sm: 3px;
--radius-md: 5px;
--radius-lg: 8px;
```

### Elevation / Shadow
```css
--shadow-subtle:  0 1px 3px rgba(0,0,0,0.03);
--shadow-tooltip: 0 4px 14px rgba(0,0,0,0.22);
```

### PowerPoint Presentation Tokens (build_presentation_v3/v4.py)
The slide deck maps to a **distinct dark-first palette** (charcoal black `#111113`, not matching the light-mode HTML defaults):

```python
BG_COLOR       = RGBColor(0x11,0x11,0x13)  # Charcoal Black #111113
PANEL_COLOR    = RGBColor(0x1C,0x1C,0x20)  # #1C1C20
HAIRLINE_COLOR = RGBColor(0x2A,0x2A,0x30)  # #2A2A30
TEXT_COLOR     = RGBColor(0xF2,0xF2,0xF2)  # #F2F2F2
MUTED_COLOR    = RGBColor(0x8A,0x8A,0x93)  # #8A8A93
ACCENT_LIN     = RGBColor(0xFF,0x5B,0x3A)  # Ember Orange  #FF5B3A
ACCENT_BIN     = RGBColor(0x2D,0xD4,0xFF)  # Electric Cyan #2DD4FF
ACCENT_SUCCESS = RGBColor(0x7C,0xFF,0x9B)  # Emerald Green #7CFF9B
```

---

## 2. Component Library

There is **no framework component library**. The UI is composed of hand-crafted HTML semantic sections inside `index.html`. The component architecture is **BEM-adjacent class naming** applied to plain HTML elements.

### Key "Components" (HTML patterns in index.html)

| Component | CSS class / ID | Description |
|---|---|---|
| Algorithm Complexity Chart | `#chart-container-box` / `.chart-box` | SVG canvas with inline tick math |
| Empirical Results Table | `.results-table` | Styled `<table>` with thead/tbody |
| Interactive Terminal Shell | `.terminal-block` | Styled `<pre>` output mirroring `search.exe` |
| Control Row | `.control-row` | Slider (N) + text input (target) + run button |
| Algorithm Selector | `#choice-select` | Native `<select>` with JS listener |
| Preset Buttons | `.preset-btn` | Beginning / Middle / End / Not Found |
| Code Viewer | `.code-panel` | Tabbed file display (linearSearch.c / binarySearch.c / main.c / fillArray.c) |

### No Component Framework
- **No React, Vue, Angular, or Svelte**
- **No web components / custom elements**
- **No Storybook or component documentation system**
- All "components" are single HTML blocks in one file; no import/export

---

## 3. Frameworks & Libraries

### Runtime (zero npm dependencies)
| Layer | Technology |
|---|---|
| **UI Framework** | None — vanilla HTML5 |
| **Scripting** | Vanilla JavaScript (ES2020, no transpiler) |
| **Styling** | Inline `<style>` block in `index.html` (no preprocessor) |
| **Charts** | Inline SVG with JavaScript coordinate math |
| **Fonts** | Google Fonts CDN — `IBM Plex Sans` + `JetBrains Mono` |
| **Build System** | None (no webpack, Vite, Rollup, or Parcel) |
| **Package Manager** | None (no `package.json`) |

### C Backend
| Layer | Technology |
|---|---|
| **Language** | C99 standard |
| **Compiler** | GCC (via MinGW on Windows) |
| **Build** | Direct `gcc` command (no Makefile) |
| **Timer** | `QueryPerformanceCounter` (Windows high-resolution) |
| **Source files** | `main.c`, `linearSearch.c`, `binarySearch.c`, `fillArray.c` |

### Python Toolchain (Presentation Only)
| Package | Purpose |
|---|---|
| `python-pptx` | Slide generation (python 3.12) |
| `matplotlib 3.11.2` | Chart PNG generation |
| `numpy 2.5.5` | Math for chart coordinates |
| `Pillow 13.0.0` | Image processing |
| `lxml` | XML manipulation for Morph transition injection |

---

## 4. Asset Management

### Image Assets
- **No external image CDN**
- **No local image files** (no `.png`, `.jpg`, `.svg` in the project except build outputs)
- All diagrams are **inline SVG** drawn dynamically via JavaScript coordinate math
- Chart renders (`cartesian_complexity.png`, `log_comparison_bars.png`) are generated by `fix_presentation_v2.py` at build time only

### C Executables
- `search.exe` — compiled interactive terminal app
- `run_benchmark.exe` — benchmark runner producing `measured_data.json`

### Presentation Artifacts
```
project_presentation_v4.pptx    ← Final deliverable (32 slides, Morph transitions)
measured_data.json               ← Real benchmark data (100,000 reps, 7 N-values)
slide_renders_v4/                ← PNG renders at 1920×1080
```

---

## 5. Icon System

**There is no icon system.** The project uses:
- Unicode characters inline in text (`→`, `×`, `·`, `≤`, `≥`, `⌊`, `⌋`)
- CSS pseudo-elements for decorative dots (terminal traffic-light circles)
- No SVG icon library (no Heroicons, Lucide, Feather, etc.)
- No icon font (no Font Awesome or Material Icons)

---

## 6. Styling Approach

### Methodology
- **Single embedded stylesheet** — entire CSS lives in one `<style>` block inside `index.html`
- **CSS Custom Properties** for all tokens (see Section 1)
- **BEM-adjacent naming**: `.chart-box`, `.chart-header-bar`, `.chart-tick-label`, `.terminal-block`
- **No CSS Modules**, no Styled Components, no Tailwind, no SASS/LESS

### Theme System
```html
<!-- Default: dark mode via HTML attribute -->
<html lang="en" data-theme="dark">

<!-- Toggle via JS -->
document.documentElement.setAttribute('data-theme', isDark ? 'dark' : 'light');
```

The `[data-theme="dark"]` selector overrides all `:root` custom properties. The page **defaults to dark mode** (`data-theme="dark"` on `<html>`).

### Global Styles
```css
* { box-sizing: border-box; margin: 0; padding: 0; }
body { background-color: var(--surface-page); font-family: var(--font-sans); }
```

### Responsive Design
- **No CSS Grid, no Flexbox breakpoints, no media queries for mobile**
- Layout is single-column centered editorial (max-width ~960px, `margin: auto`)
- Designed for **desktop / presentation display** only (minimum 1280px wide)
- Table scroll: `overflow-x: auto` on table wrapper for narrow screens

### Typography Scale (approximate)
| Role | Font | Size |
|---|---|---|
| Page title | IBM Plex Sans 700 | ~2rem |
| Section heading | IBM Plex Sans 600 | ~1.25rem |
| Body / narrative | IBM Plex Sans 400 | 1rem (16px) |
| Code / terminal | JetBrains Mono 400–600 | 0.85–0.95rem |
| Table header | IBM Plex Sans 700 caps | 0.72rem |
| Captions / muted | IBM Plex Sans 400 | 0.8rem |

---

## 7. Project Structure

```
c project/
├── index.html                    ← Entire web application (HTML + CSS + JS, 68 KB)
├── main.c                        ← C entry point: interactive menu, comparison mode
├── linearSearch.c                ← Linear search with *comparisons pointer
├── binarySearch.c                ← Binary search with *comparisons pointer
├── fillArray.c                   ← Array initializer [1..N]
├── search.exe                    ← Compiled interactive binary
├── run_benchmark.c               ← Benchmark runner (100,000 reps)
├── run_benchmark.exe             ← Compiled benchmark binary
├── measured_data.json            ← Real benchmark output (N=100 to 10,000)
├── serve.ps1                     ← HTTP dev server on localhost:3456
│
├── build_presentation_v4.py      ← Final PPTX generator (32 slides, Morph XML)
├── build_presentation_v3.py      ← Previous version
├── build_presentation_v2.py      ← Previous version
├── fix_presentation_v2.py        ← Text overflow repair (non-destructive)
├── verify_presentation.py        ← 7-point validation suite
│
├── project_presentation_v4.pptx  ← ✅ Current deliverable
├── project_presentation_v3.pptx  ← Previous version
├── project_presentation_fixed.pptx ← Text-fixed copy of v3
│
├── slide_renders_v4/             ← 32 × 1920×1080 PNG renders of v4
├── slide_renders_v3/             ← 32 × 1920×1080 PNG renders of v3
├── slide_renders_fixed/          ← 32 × 1920×1080 PNG renders of fixed
│
├── measured_data.json            ← Benchmark truth source
├── DESIGN_SYSTEM_RULES.md        ← This file
└── README.md                     ← Project documentation
```

### Feature Organization Pattern
There is **no feature-based folder structure** — this is a single-file web app. The HTML file is organized into numbered comment sections:
```
/* 01. DESIGN TOKENS & SYSTEM VARIABLES */
/* 02. BASE RESETS & EDITORIAL LAYOUT   */
/* 03. SECTION HEADINGS & TYPOGRAPHY    */
/* 04. EMPIRICAL RESULTS TABLE          */
/* 05. CODE VIEWER COMPONENT            */
/* 06. DYNAMIC COMPLEXITY CHART         */
/* 07. INTERACTIVE TERMINAL SHELL       */
/* 08. CONTROL ROW (Slider + Input)     */
```

---

## Figma MCP Integration Notes

### Mapping HTML Tokens → Figma Variables
When importing this project's design language into Figma:

| Token Group | Figma Collection | Mode |
|---|---|---|
| `:root` custom properties | `Web / Light` | Light |
| `[data-theme="dark"]` overrides | `Web / Dark` | Dark |
| `build_presentation_v4.py` colors | `Deck / Dark` | Presentation |

### Critical Semantic Rules for Figma
1. **Algorithm identity is color-semantic**: Linear = red/orange family, Binary = blue/cyan family. Any component representing an algorithm must use the correct identity token, never a generic accent.
2. **Terminal surfaces use their own token namespace** (`--term-*`), not the page surface tokens.
3. **The HTML app and the PowerPoint deck use different palettes** — the HTML app is light-first with a dark override; the deck is dark-first always.
4. **Font stack**: Web uses `IBM Plex Sans` + `JetBrains Mono`. Deck uses `Montserrat`/`Arial Black` (headline) + `Inter`/`Segoe UI` (body) + `Consolas` (code). These are intentionally different.

### No Code Connect Candidates
Since the project has no component framework, there are no `.figma.ts` / `.figma.js` Code Connect files to generate. If migrating to React in future, the natural unit boundaries would be:
- `<AlgorithmChart />` — the SVG chart
- `<TerminalBlock />` — the shell output display
- `<ResultsTable />` — the empirical metrics table
- `<ControlRow />` — the N-slider + target input + run button
