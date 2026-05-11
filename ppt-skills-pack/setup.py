#!/usr/bin/env python3
"""
One-time setup for the Tinybird Slides Pack.
Run this once after copying the pack to your machine.

What it does:
  1. Detects the pack's absolute path
  2. Writes a customised SKILL.md to ~/.claude/skills/ppt/
     so Claude Code can find the template and helpers

Usage:
  python3 setup.py
"""

import os
import sys

PACK_DIR   = os.path.dirname(os.path.abspath(__file__))
SKILL_DIR  = os.path.expanduser("~/.claude/skills/ppt")
SKILL_FILE = os.path.join(SKILL_DIR, "SKILL.md")

SKILL_TEMPLATE = '''---
description: Build a PowerPoint deck using the Tinybird 2025 Master Template. Use when asked to create slides, charts, or a presentation matching the Tinybird dark theme.
---

# Build a Tinybird-themed PowerPoint deck

Generate a `.pptx` file using the 2025 Tinybird Master Template. Your job is to select the right
slides, populate them with data, and output a clean deck.

## Key files

| File | Purpose |
|---|---|
| `{pack}/2025 Master Template Deck — SHARED (1).pptx` | Full 89-slide master template |
| `{pack}/slide_catalog.json` | Index: all 89 slides with types, descriptions, placeholder hints, thumbnail paths |
| `{pack}/slide_helpers.py` | Reusable Python helpers — always import this, never rewrite the mechanics |
| `{pack}/PPT Images/NN_name.png` | Thumbnail of every slide — read before selecting |

## Design system

One palette, always consistent: **Black background (`#0A0A0A`), White text, Green accent (`#27F795`),
two Grey shades**. Font is **Roboto Normal** — no bold, ever.

## Workflow: data in chat → deck

1. **Understand the data** — parse what the user shared and what kind of presentation it is
2. **Classify each slide** — does a suitable layout exist in the template, or is it a custom layout?
3. **View thumbnails** — read `{pack}/PPT Images/NN_name.png` to confirm visual fit before selecting
4. **Write a build script** — import `slide_helpers`, mix template copies + custom slides as needed
5. **Run the script** — output to `~/Downloads/` with a descriptive filename

## When to copy from the master template

Use `copy_template_slide()` for any slide whose layout exists in the template. Always check the
thumbnail first.

| Type | Best for | Indices |
|---|---|---|
| `cover` | Opening slide | 3 (standard), 4–12 |
| `toc` | Agenda / table of contents | 14–18 |
| `section_header` | Section dividers | 20 (standard), 21–23 |
| `content` | Text, bullets, split layouts | 25–36 |
| `numbers` | KPIs, large stats | 48–54 |
| `chart` | Trend lines, bar/area charts | 56–61 |
| `quote` | Testimonials, pull quotes | 63–64 |
| `visual_grid` | Feature grids, logos, code+text | 66–77 |
| `closing` | Thank you / end slide | 81 (standard), 80–88 |

`copy_template_slide()` strips background photos by default but keeps the Tinybird logo.
Pass `strip_pics=False` only for diagram slides where the image is the actual content.

**Never use** slides where `"use": false` in the catalog (indices 0–2, 13, 19, 24, 37, 43, 47,
55, 62, 65, 79).

## When to build from scratch

For layouts that don\'t exist in the template, use `blank_slide()` as the base:
- Background: `dark_bg(slide)` → `BLACK` (`#0A0A0A`)
- Card fills: `GRAY_DARK` (`#222222`)
- Accent: `GREEN` only

## Build script pattern

```python
import sys
sys.path.insert(0, "{pack}")
from slide_helpers import *
from pptx import Presentation

OUTPUT = "/Users/your-name/Downloads/my_deck.pptx"

tmpl = Presentation(TEMPLATE_PATH)
dst  = Presentation(TEMPLATE_PATH)
clear_slides(dst)

# Cover (idx 3)
slide = copy_template_slide(tmpl, 3, dst)
s = find_shape_by_text(slide, "analytics backend")
if s: set_shape_text(s, [("My Title", 60, False, WHITE)])
s = find_shape_by_text(slide, "Date or text caption")
if s: set_shape_text(s, [("May 2026", 8, False, GRAY)])

# Section header (idx 20)
slide = copy_template_slide(tmpl, 20, dst)
s = find_shape_by_text(slide, "Eyebrow if necessary")
if s: set_shape_text(s, [("SECTION 01", 8, False, GREEN)])
s = find_shape_by_text(slide, "Data infrastructure")
if s: set_shape_text(s, [("My Section", 40, False, WHITE)])

# Custom slide
slide = blank_slide(dst, date="May 2026", brand="Tinybird")
txtbox(slide, "Custom content", 0.55, 1.0, 9.0, 0.6, size=22, bold=False, color=WHITE)

# Closing (idx 81)
slide = copy_template_slide(tmpl, 81, dst)

save_clean(dst, OUTPUT)
```

## Chart slides: shapes only, never native pptx charts

```python
chart_top, chart_bottom = 1.20, 4.55
chart_height = chart_bottom - chart_top
bar_w = 8.5 / len(data)

for i, (label, value) in enumerate(data):
    max_val = max(v for _, v in data)
    bar_h = (value / max_val) * chart_height
    bar_x = 0.75 + i * bar_w
    rect(slide, bar_x, chart_bottom - bar_h, bar_w - 0.1, bar_h, GREEN)
    txtbox(slide, str(value), bar_x, chart_bottom - bar_h - 0.3, bar_w - 0.1, 0.28,
           size=10, bold=False, color=WHITE, align=PP_ALIGN.CENTER)
    txtbox(slide, label, bar_x, chart_bottom + 0.05, bar_w - 0.1, 0.28,
           size=9, color=GRAY, align=PP_ALIGN.CENTER)
```

## Style constants

```
GREEN      #27F795   WHITE      #FFFFFF
BLACK      #0A0A0A   GRAY       #A0A0A0
GRAY_LIGHT #F8F9FA   GRAY_DARK  #222222
```

## Output

- Save to `~/Downloads/` with a descriptive filename (never overwrite the template)
- Run immediately with `python3`
- Print the save path when done
'''

def main():
    print(f"Pack location: {PACK_DIR}")
    print(f"Installing skill to: {SKILL_FILE}")

    template_path = os.path.join(PACK_DIR, "2025 Master Template Deck — SHARED (1).pptx")
    if not os.path.exists(template_path):
        print(f"\nERROR: Template not found at:\n  {template_path}")
        sys.exit(1)

    os.makedirs(SKILL_DIR, exist_ok=True)
    with open(SKILL_FILE, "w") as f:
        f.write(SKILL_TEMPLATE.replace("{pack}", PACK_DIR))

    print("\nDone. To test, open Claude Code in any folder and run:")
    print("  /ppt")
    print("\nOr paste this prompt:")
    print("""
  Build a 4-slide test presentation:
  - Cover: title "Tinybird Q2 2026", subtitle "GTM Review"
  - Section header: label "METRICS", title "Quarter at a Glance"
  - Metrics slide with 3 stats: 576K queries/sec, 99.9% uptime, 3ms p99 latency
  - Closing slide
""")

if __name__ == "__main__":
    main()
