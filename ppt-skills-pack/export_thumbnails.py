#!/usr/bin/env python3
"""
Export all slides from the master template as PNG thumbnails.
Uses AppleScript + Keynote (macOS). Run once to populate PPT Images/.
"""

import os
import subprocess
import shutil
import glob

_PACK_DIR = os.path.dirname(os.path.abspath(__file__))
TEMPLATE  = os.path.join(_PACK_DIR, "2025 Master Template Deck — SHARED (1).pptx")
OUT_DIR   = os.path.join(_PACK_DIR, "PPT Images")

# Slug labels for each slide index (skip info/divider slides with *)
SLIDE_NAMES = {
    0:  "00_master_info",
    1:  "01_template_info",
    2:  "02_section_covers_info",
    3:  "03_cover_v1",
    4:  "04_cover_v2",
    5:  "05_cover_v3",
    6:  "06_cover_v4",
    7:  "07_cover_v5",
    8:  "08_cover_v6",
    9:  "09_cover_v7",
    10: "10_cover_v8",
    11: "11_cover_v9",
    12: "12_cover_v10",
    13: "13_section_toc_info",
    14: "14_toc_v1",
    15: "15_toc_v2_numbered",
    16: "16_toc_v3_two_col",
    17: "17_toc_v4",
    18: "18_toc_v5_timeline",
    19: "19_section_subcover_info",
    20: "20_section_header_v1",
    21: "21_section_header_v2",
    22: "22_section_header_v3",
    23: "23_section_header_v4_body",
    24: "24_section_content_info",
    25: "25_content_title_body",
    26: "26_content_body",
    27: "27_content_two_body",
    28: "28_content_split_v1",
    29: "29_content_split_v2",
    30: "30_content_split_v3",
    31: "31_content_split_v4",
    32: "32_content_list",
    33: "33_content_list_v2",
    34: "34_content_list_v3",
    35: "35_content_with_image_v1",
    36: "36_content_with_image_v2",
    37: "37_section_code_info",
    38: "38_code_with_body",
    39: "39_code_with_quote",
    40: "40_code_file_tree",
    41: "41_code_hero",
    42: "42_code_file_tree_v2",
    43: "43_section_diagrams_info",
    44: "44_diagram_v1",
    45: "45_diagram_v2",
    46: "46_diagram_v3",
    47: "47_section_numbers_info",
    48: "48_numbers_4stat_v1",
    49: "49_numbers_4stat_v2",
    50: "50_numbers_4stat_v3",
    51: "51_numbers_grid_v1",
    52: "52_numbers_grid_v2",
    53: "53_numbers_grid_v3",
    54: "54_numbers_grid_v4",
    55: "55_section_charts_info",
    56: "56_chart_line_v1",
    57: "57_chart_line_v2",
    58: "58_chart_area_v1",
    59: "59_chart_area_v2",
    60: "60_chart_area_v3",
    61: "61_chart_with_body",
    62: "62_section_quotes_info",
    63: "63_quote_v1",
    64: "64_quote_v2",
    65: "65_section_visual_grids_info",
    66: "66_visual_grid_v1",
    67: "67_visual_grid_v2",
    68: "68_visual_grid_v3",
    69: "69_visual_grid_v4",
    70: "70_visual_grid_logo",
    71: "71_visual_grid_v5",
    72: "72_visual_grid_code_v1",
    73: "73_visual_grid_v6",
    74: "74_visual_grid_code_v2",
    75: "75_visual_grid_code_v3",
    76: "76_visual_grid_minimal",
    77: "77_visual_grid_hero",
    78: "78_blank",
    79: "79_section_closing_info",
    80: "80_closing_v1",
    81: "81_closing_v2",
    82: "82_closing_v3",
    83: "83_closing_v4",
    84: "84_closing_v5",
    85: "85_closing_v6",
    86: "86_closing_v7",
    87: "87_closing_v8",
    88: "88_closing_v9",
}

def export_via_keynote():
    os.makedirs(OUT_DIR, exist_ok=True)
    tmp_dir = OUT_DIR + "/_keynote_export"
    os.makedirs(tmp_dir, exist_ok=True)

    print("Opening template in Keynote and exporting slides…")
    script = f'''
tell application "Keynote"
    set doc to open POSIX file "{TEMPLATE}"
    delay 3
    export doc to POSIX file "{tmp_dir}" as slide images with properties {{image format:PNG, skipped slides:false}}
    close doc saving no
end tell
'''
    result = subprocess.run(["osascript", "-e", script], capture_output=True, text=True)
    if result.returncode != 0:
        print(f"AppleScript error: {result.stderr}")
        return False

    # Keynote exports as Slide1.png, Slide2.png, etc. (1-indexed)
    exported = sorted(glob.glob(os.path.join(tmp_dir, "*.png")))
    print(f"  Keynote exported {len(exported)} files")

    renamed = 0
    for png_path in exported:
        basename = os.path.basename(png_path)  # e.g. "Slide1.png"
        num_str = ''.join(filter(str.isdigit, basename))
        if not num_str:
            continue
        slide_idx = int(num_str) - 1  # convert 1-indexed to 0-indexed
        slug = SLIDE_NAMES.get(slide_idx, f"{slide_idx:02d}_unknown")
        dest = os.path.join(OUT_DIR, f"{slug}.png")
        shutil.move(png_path, dest)
        renamed += 1

    shutil.rmtree(tmp_dir, ignore_errors=True)
    print(f"  Renamed and moved {renamed} PNGs to {OUT_DIR}")
    return renamed > 0


if __name__ == "__main__":
    print(f"Template: {TEMPLATE}")
    print(f"Output:   {OUT_DIR}")

    if not os.path.exists(TEMPLATE):
        print("ERROR: Template file not found.")
        exit(1)

    success = export_via_keynote()
    if success:
        files = sorted(glob.glob(os.path.join(OUT_DIR, "*.png")))
        print(f"\nDone. {len(files)} PNGs in {OUT_DIR}")
    else:
        print("\nExport failed — check that Keynote is installed.")
