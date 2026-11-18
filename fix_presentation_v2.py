#!/usr/bin/env python3
"""
fix_presentation_v2.py
----------------------
Corrected repair tool for project_presentation_v3.pptx.
- Removes any previously embedded EmbeddedChart_ pictures (from bad fix run)
- Fixes text overflow: enables word wrap, caps runaway font sizes
- Does NOT embed chart images (native shapes in v3 ARE the charts)
- Preserves ALL Morph !! object names, transitions, and animations
Saves as: project_presentation_fixed.pptx
"""

import os
import sys
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import numpy as np
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
import lxml.etree as etree

BASE_DIR = os.path.dirname(os.path.abspath(__file__))


# =====================================================
# STEP 1 — Generate standalone chart PNG files
#          (for reference / PDF export, NOT embedded)
# =====================================================

def generate_cartesian_chart(output_path):
    import json
    bench = []
    data_path = os.path.join(BASE_DIR, "measured_data.json")
    if os.path.exists(data_path):
        with open(data_path) as f:
            d = json.load(f)
        bench = d.get("benchmarks", d.get("benchmark", []))

    fig, ax = plt.subplots(figsize=(8, 4.8), dpi=300)
    fig.patch.set_facecolor('#0d1117')
    ax.set_facecolor('#0d1117')

    n = np.linspace(1, 10000, 1000)
    ax.plot(n, n,          color='#ef4444', linewidth=2.5, label='Linear Search O(N)')
    ax.plot(n, np.log2(n), color='#3b82f6', linewidth=2.5, label='Binary Search O(log\u2082 N)')

    ax.axvline(x=750, color='#6e7681', linestyle='--', linewidth=1.2, alpha=0.7)
    ax.plot(750, 750, 'o', markersize=6, color='#ef4444')
    ax.text(900, 750, 'Linear: 750', color='#ef4444', fontsize=8, fontfamily='monospace')
    ax.plot(750, np.log2(750), 'o', markersize=6, color='#3b82f6')
    ax.text(900, np.log2(750) + 300, 'Binary: ~9', color='#3b82f6', fontsize=8, fontfamily='monospace')

    ax.set_xlabel('ARRAY SIZE (N)', color='#8b949e', fontsize=10, fontfamily='monospace')
    ax.set_ylabel('OPERATIONS (WORST-CASE)', color='#8b949e', fontsize=9, fontfamily='monospace')
    ax.set_title('FIGURE 1.0 \u2022 CARTESIAN COMPLEXITY PROJECTION', color='#c9d1d9',
                 fontsize=9, fontfamily='monospace', loc='left', pad=10)
    ax.set_xlim(0, 10000); ax.set_ylim(0, 10500)
    ax.tick_params(colors='#8b949e', labelsize=8)
    for sp in ax.spines.values(): sp.set_edgecolor('#30363d')
    ax.grid(True, color='#21262d', linewidth=0.8)
    legend = ax.legend(loc='upper left', framealpha=0, labelcolor='white', fontsize=8)
    for t in legend.get_texts(): t.set_fontfamily('monospace')
    plt.tight_layout(pad=1.5)
    plt.savefig(output_path, dpi=300, bbox_inches='tight', facecolor='#0d1117')
    plt.close()
    print(f"[+] Chart saved: {output_path}")


def generate_log_bars_chart(output_path):
    import json
    sizes         = [100, 500, 1000, 2500, 5000, 7500, 10000]
    linear_comps  = [100, 500, 1000, 2500, 5000, 7500, 10000]
    binary_comps  = [7,   9,   10,   12,   13,   14,   14]

    data_path = os.path.join(BASE_DIR, "measured_data.json")
    if os.path.exists(data_path):
        with open(data_path) as f:
            d = json.load(f)
        bench = d.get("benchmarks", d.get("benchmark", []))
        if bench:
            sizes        = [b["n"] for b in bench]
            linear_comps = [b.get("linear_worst", b.get("linear_comparisons_worst", b["n"])) for b in bench]
            binary_comps = [b.get("binary_worst", b.get("binary_comparisons_worst", 14)) for b in bench]
            print(f"[+] Loaded real benchmark data for bar chart")

    fig, ax = plt.subplots(figsize=(9, 5), dpi=300)
    fig.patch.set_facecolor('#0d1117'); ax.set_facecolor('#0d1117')
    x = np.arange(len(sizes)); w = 0.38
    bl = ax.bar(x - w/2, linear_comps, w, color='#ef4444', alpha=0.88, label='Linear Search', zorder=3)
    bb = ax.bar(x + w/2, binary_comps,  w, color='#3b82f6', alpha=0.88, label='Binary Search', zorder=3)
    ax.set_yscale('log')
    ax.set_xticks(x)
    ax.set_xticklabels([f'{s:,}' for s in sizes], color='#8b949e', fontsize=8, fontfamily='monospace')
    ax.tick_params(colors='#8b949e', labelsize=8)
    for sp in ax.spines.values(): sp.set_edgecolor('#30363d')
    ax.set_xlabel('ARRAY SIZE (N)', color='#8b949e', fontsize=10, fontfamily='monospace')
    ax.set_ylabel('COMPARISONS (LOG SCALE)', color='#8b949e', fontsize=9, fontfamily='monospace')
    ax.set_title('FIGURE 2.0 \u2022 COMPARISONS: LINEAR vs BINARY (LOG SCALE)',
                 color='#c9d1d9', fontsize=9, fontfamily='monospace', loc='left', pad=10)
    ax.grid(True, color='#21262d', linewidth=0.8, axis='y', zorder=0)
    for bar in bl:
        h = bar.get_height()
        ax.text(bar.get_x()+bar.get_width()/2, h*1.15, f'{int(h):,}',
                ha='center', va='bottom', color='#ef4444', fontsize=6, fontfamily='monospace')
    for bar in bb:
        h = bar.get_height()
        ax.text(bar.get_x()+bar.get_width()/2, h*1.15, f'{int(h)}',
                ha='center', va='bottom', color='#3b82f6', fontsize=6, fontfamily='monospace')
    legend = ax.legend(loc='upper left', framealpha=0, labelcolor='white', fontsize=8)
    for t in legend.get_texts(): t.set_fontfamily('monospace')
    plt.tight_layout(pad=1.5)
    plt.savefig(output_path, dpi=300, bbox_inches='tight', facecolor='#0d1117')
    plt.close()
    print(f"[+] Chart saved: {output_path}")


# =====================================================
# STEP 2 — Remove bad embedded chart pictures
# =====================================================

def remove_embedded_charts(prs):
    """Remove any picture shapes named EmbeddedChart_* added by the previous bad fix run."""
    removed = 0
    for slide in prs.slides:
        to_remove = []
        for shape in slide.shapes:
            if shape.name.startswith("EmbeddedChart_"):
                to_remove.append(shape)
        for shape in to_remove:
            sp = shape._element
            sp.getparent().remove(sp)
            removed += 1
    print(f"[+] Removed {removed} bad embedded chart picture(s)")
    return prs


# =====================================================
# STEP 3 — Fix text overflow
# =====================================================

def fix_text_overflow(prs):
    """Enable word wrap and cap runaway font sizes. Never touches shape names."""
    capped = 0
    for slide in prs.slides:
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue
            tf = shape.text_frame
            tf.word_wrap = True
            for para in tf.paragraphs:
                for run in para.runs:
                    if run.font.size and run.font.size > Pt(140):
                        run.font.size = Pt(120)
                        capped += 1
    print(f"[+] Text overflow: {capped} runaway font sizes capped, word-wrap enabled on all frames")
    return prs


# =====================================================
# MAIN
# =====================================================

def main():
    input_path  = os.path.join(BASE_DIR, "project_presentation_v3.pptx")
    output_path = os.path.join(BASE_DIR, "project_presentation_fixed.pptx")
    cart_path   = os.path.join(BASE_DIR, "cartesian_complexity.png")
    bars_path   = os.path.join(BASE_DIR, "log_comparison_bars.png")

    print(f"\n{'='*58}")
    print(f"  fix_presentation_v2.py")
    print(f"  Input : {os.path.basename(input_path)}")
    print(f"  Output: {os.path.basename(output_path)}")
    print(f"{'='*58}\n")

    # Generate chart PNGs (standalone reference files)
    generate_cartesian_chart(cart_path)
    generate_log_bars_chart(bars_path)

    # Load the v3 presentation
    if not os.path.exists(input_path):
        print(f"[ERROR] Not found: {input_path}")
        sys.exit(1)
    prs = Presentation(input_path)
    print(f"[+] Loaded: {input_path} ({len(prs.slides)} slides)")

    # Remove any embedded chart images from the previous bad fix run
    prs = remove_embedded_charts(prs)

    # Fix text overflow
    prs = fix_text_overflow(prs)

    # Save
    prs.save(output_path)
    size_kb = os.path.getsize(output_path) // 1024
    print(f"\n[✓] Presentation repaired and saved successfully")
    print(f"    Output : {output_path}")
    print(f"    Size   : {size_kb} KB")
    print(f"    Slides : {len(prs.slides)}")
    print(f"\n{'='*58}\n")


if __name__ == "__main__":
    main()
