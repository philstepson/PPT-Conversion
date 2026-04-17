# CLAUDE.md — Oracle PPT Conversion Project

## Overview

Automates conversion of PPTX presentations produced by Google Notebook LLM into the
Oracle Corporate PowerPoint theme. Source slides are typically fully image-based (each
slide is a single full-bleed picture). The conversion script handles theme selection,
title extraction, image cropping, and adds Oracle cover/closing slides automatically.

---

## Key Paths

| Item | Path |
|------|------|
| Conversion script | `/Users/PWSTEPHE/Claude/PPT-Conversion/convert_pptx.py` |
| Oracle template | `/Users/PWSTEPHE/Claude/PPT-Conversion/Oracle-Corp-Template26.potx` |
| Source PPTX files | `/Users/PWSTEPHE/Claude/PPT-Conversion/` |
| Finished output | `/Users/PWSTEPHE/Claude/PPT-Conversion/Finished_PPT/` |

---

## Usage

```bash
# Basic — title derived from filename
python3 convert_pptx.py MyDeck.pptx

# With explicit cover-slide title and subtitle
python3 convert_pptx.py MyDeck.pptx --title "My Presentation Title" --subtitle "Oracle Confidential"

# Custom output directory
python3 convert_pptx.py MyDeck.pptx --output-dir /some/other/path
```

Output file is named `<source-basename>_Oracle.pptx` and saved to `Finished_PPT/`.

---

## What the Script Does — Step by Step

1. **Loads** the source PPTX and the Oracle `.potx` template (stripping its 142 demo
   slides so we start with a clean master/layout set).

2. **Determines overall theme** — scans every slide image and counts dark vs. light;
   majority wins. Used for the cover and closing slides.

3. **Adds an Oracle cover slide** — layout `Dark/Light - Title_Pillar` with:
   - Title: `--title` argument, or filename prettified (underscores → spaces)
   - Subhead: `--subtitle` argument (optional)

4. **Converts each content slide:**
   - Extracts the embedded image from the source slide.
   - Detects dark vs. light background (mean pixel brightness vs. threshold 128).
   - **Title detection** — font-agnostic, positional:
     - OCRs only the top 28% of the image (pytesseract `image_to_data`, PSM 3).
     - Builds the topmost contiguous word cluster (stops at first blank-line gap).
     - Takes up to 2 lines, sorts left-to-right within each line.
     - Cleans OCR noise via longest-run-of-real-words filter.
     - If a source slide has **actual PowerPoint text shapes**, those are used directly
       (bypasses OCR entirely — preferred path for future slides).
   - **If title found:**
     - Uses `Dark/Light - Title 1 Column` layout (title placeholder + large content area).
     - Sets title text in the Oracle title placeholder (24pt Oracle Sans / Arial).
     - Crops the title band out of the image and places the remainder in the content area.
   - **If no title found:**
     - Uses `Dark/Light - Blank` layout.
     - Places the full image filling the slide (leaving ~0.47" for the Oracle footer bar).
   - Images are centred and aspect-ratio-preserved within their target area.

5. **Adds an Oracle closing slide** — layout `Dark/Light - Thank You`, theme matching
   the overall presentation.

---

## Oracle Template Layout Index (key layouts)

| Index | Name | Used for |
|-------|------|----------|
| 0 | Dark - Title_Pillar | Cover slide (dark theme) |
| 1 | Light - Title_Pillar | Cover slide (light theme) |
| 62 | Light - Title 1 Column | Content slide with title (light) |
| 63 | Dark - Title 1 Column | Content slide with title (dark) |
| 84 | Dark - Blank | Content slide, no title (dark) |
| 85 | Light - Blank | Content slide, no title (light) |
| 34 | Dark - Thank You | Closing slide (dark theme) |
| 35 | Light - Thank You | Closing slide (light theme) |

The template has **112 layouts** and **1 slide master**. All layouts follow a
`Dark - <name>` / `Light - <name>` naming convention.

---

## Oracle Template Fonts

- **Primary font:** Oracle Sans / Oracle Sans Tab (proprietary, may not be installed)
- **Fallback font:** Arial (explicitly defined in the template)
- **Content slide title size:** 24pt (from `txStyles`)
- **Cover slide title size:** 40pt

---

## Source Slide Recommendations (Google Notebook LLM)

For best OCR title detection, request slides formatted as:

| Element | Font | Size | Style |
|---------|------|------|-------|
| Slide title | Arial | 28pt | **Bold** |
| Body / bullets | Arial | 14–16pt | Regular |
| Sub-headings | Arial | 18pt | Bold |

**Why 28pt Bold:** gives a ~2× pixel-height ratio over 14pt body text, ensuring
reliable cluster detection. A subtle grey background band (`#F5F5F5`) behind the title
row also helps.

**Even better:** if the source slides can use actual PowerPoint text shapes for the
title (not just embedded in the image), the script detects them directly and skips OCR
entirely — zero detection failures.

---

## Python Dependencies

```bash
pip3 install python-pptx Pillow pytesseract
# tesseract binary also required:
brew install tesseract   # macOS
```

Tested with Python 3.8.10 on macOS.

---

## Known Limitations / Edge Cases

- OCR tail artefacts: the last word of a title can be truncated or garbled if content
  runs immediately below without a blank-line gap. Edit in PowerPoint after conversion.
- Slides with multi-column card layouts (equal-height headers in a grid) may produce
  title text that combines column headings rather than the slide title. These are best
  fixed by adding a real text-shape title to the source slide.
- The `.potx` template cannot be opened directly by python-pptx; the script patches its
  `[Content_Types].xml` header at load time.
- PowerPoint on macOS (v16.107.4) differs from Windows — VBA/AppleScript paths would
  differ if ever needed. The current pure-Python approach avoids this entirely.
