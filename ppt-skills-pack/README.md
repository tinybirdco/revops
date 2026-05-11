# Tinybird Slides Pack

Build Tinybird-branded presentations from Claude Code. Describe your data in chat — Claude selects the right slides from the 89-slide master template, fills them, and outputs a `.pptx` to your Downloads folder.

---

## Requirements

- [Claude Code](https://claude.ai/code) installed
- Python 3 with python-pptx: `pip3 install python-pptx`
- macOS (thumbnail export uses Keynote)

---

## Setup (one time)

1. **Copy this folder** anywhere on your machine.

2. **Run setup:**
   ```bash
   python3 setup.py
   ```
   This writes the skill file to `~/.claude/skills/ppt/` with your local path baked in.

3. **Done.** Open Claude Code in any project and type `/ppt`.

---

## Usage

Open Claude Code and paste a prompt like:

```
/ppt

Build a 4-slide presentation:
- Cover: "Q2 2026 GTM Review"
- Section header: "Pipeline"
- Metrics: 23 deals closed, $420K net new ARR, 4 PoCs active
- Closing slide
```

Claude will select slides from the template, write a build script, run it, and save the deck to `~/Downloads/`.

---

## What's in the pack

| File | Purpose |
|---|---|
| `2025 Master Template Deck — SHARED (1).pptx` | The 89-slide master template |
| `slide_helpers.py` | Reusable Python functions for building decks |
| `slide_catalog.json` | Index of all 89 slides with types, descriptions, and thumbnail paths |
| `PPT Images/` | PNG thumbnail of every slide — Claude views these to pick layouts |
| `export_thumbnails.py` | Re-exports thumbnails if you update the template (macOS + Keynote) |
| `setup.py` | One-time setup — installs the Claude skill |

---

## Design rules

- Font: **Roboto Normal** — no bold
- Colors: Black `#0A0A0A` · White `#FFFFFF` · Green `#27F795` · two greys
- No blue, orange, teal, or purple

---

## Re-exporting thumbnails

If you update the master template, re-run:
```bash
python3 export_thumbnails.py
```
This opens the template in Keynote, exports all slides as PNGs, and renames them to match the catalog.
