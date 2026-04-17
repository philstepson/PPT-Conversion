#!/usr/bin/env python3
"""
Oracle PPT Conversion Tool
Converts Google Notebook LLM PPTX presentations to Oracle Corporate theme.

Usage:
    python3 convert_pptx.py <source.pptx> [--title "My Title"] [--subtitle "Subtitle"] [--output-dir <dir>]
"""

import sys
import os
import io
import re
import zipfile
import argparse
import numpy as np
from PIL import Image, ImageEnhance
import pytesseract
from pptx import Presentation
from pptx.util import Inches
from pptx.enum.shapes import MSO_SHAPE_TYPE
from lxml import etree

# ── paths ──────────────────────────────────────────────────────────────────────
TEMPLATE_PATH = "/Users/PWSTEPHE/Claude/PPT-Conversion/Oracle-Corp-Template26.potx"
OUTPUT_DIR    = "/Users/PWSTEPHE/Claude/PPT-Conversion/Finished_PPT"

# Oracle template layout indices (inside slide_masters[0].slide_layouts)
LAYOUT_DARK_COVER       = 0    # Dark  - Title_Pillar   (opening title slide)
LAYOUT_LIGHT_COVER      = 1    # Light - Title_Pillar   (opening title slide)
LAYOUT_DARK_TITLE_1COL  = 63   # Dark  - Title 1 Column (content slides with title)
LAYOUT_LIGHT_TITLE_1COL = 62   # Light - Title 1 Column (content slides with title)
LAYOUT_DARK_BLANK       = 84   # Dark  - Blank          (content slides, no title)
LAYOUT_LIGHT_BLANK      = 85   # Light - Blank          (content slides, no title)
LAYOUT_DARK_CLOSING     = 34   # Dark  - Thank You      (closing slide)
LAYOUT_LIGHT_CLOSING    = 35   # Light - Thank You      (closing slide)

# Brightness threshold: mean < this → "dark" slide
DARK_THRESHOLD = 128

# Title detection: only look in the top fraction of the slide image
TITLE_ZONE_FRAC = 0.28   # never search below 28% of slide height

PML = 'http://schemas.openxmlformats.org/presentationml/2006/main'


# ── template loading ───────────────────────────────────────────────────────────

def potx_to_clean_pptx_bytes(potx_path: str) -> bytes:
    """
    Convert .potx to a .pptx-compatible byte stream with:
      - fixed content-type header
      - all existing slides stripped (blank slate)
    """
    SLIDE_PREFIX = 'ppt/slides/'

    # First pass: find media referenced by slides (candidates for removal)
    slide_media_refs = set()
    with zipfile.ZipFile(potx_path, 'r') as z:
        names = set(z.namelist())
        for name in names:
            if name.startswith(SLIDE_PREFIX + '_rels/') and name.endswith('.rels'):
                root = etree.fromstring(z.read(name))
                for rel in root:
                    target = rel.get('Target', '')
                    if target.startswith('../media/'):
                        slide_media_refs.add('ppt/media/' + target[len('../media/'):])

    buf = io.BytesIO()
    with zipfile.ZipFile(potx_path, 'r') as zin, \
         zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as zout:

        # Keep media that is also used by the master or layouts
        master_media = set()
        for name in names:
            if (name.startswith('ppt/slideMasters/_rels/') or
                    name.startswith('ppt/slideLayouts/_rels/')):
                root = etree.fromstring(zin.read(name))
                for rel in root:
                    target = rel.get('Target', '')
                    if target.startswith('../media/'):
                        master_media.add('ppt/media/' + target[len('../media/'):])
        skip_media = (slide_media_refs & names) - master_media

        for item in zin.infolist():
            name = item.filename

            # Drop existing slide XML and their rels
            if name.startswith(SLIDE_PREFIX) and not name.startswith(SLIDE_PREFIX + '_rels'):
                if name != SLIDE_PREFIX:
                    continue
            if name.startswith(SLIDE_PREFIX + '_rels/'):
                continue
            if name in skip_media:
                continue

            data = zin.read(name)

            if name == '[Content_Types].xml':
                data = data.replace(
                    b'presentationml.template.main+xml',
                    b'presentationml.presentation.main+xml'
                )
                root = etree.fromstring(data)
                for override in list(root):
                    part = override.get('PartName', '')
                    if part.startswith('/ppt/slides/slide') and part.endswith('.xml'):
                        root.remove(override)
                data = etree.tostring(root, xml_declaration=True,
                                      encoding='UTF-8', standalone=True)

            if name == 'ppt/presentation.xml':
                root = etree.fromstring(data)
                sldIdLst = root.find(f'{{{PML}}}sldIdLst')
                if sldIdLst is not None:
                    for child in list(sldIdLst):
                        sldIdLst.remove(child)
                data = etree.tostring(root, xml_declaration=True,
                                      encoding='UTF-8', standalone=True)

            if name == 'ppt/_rels/presentation.xml.rels':
                root = etree.fromstring(data)
                slide_rel_type = (
                    'http://schemas.openxmlformats.org/officeDocument'
                    '/2006/relationships/slide'
                )
                for rel in list(root):
                    if rel.get('Type', '') == slide_rel_type:
                        root.remove(rel)
                data = etree.tostring(root, xml_declaration=True,
                                      encoding='UTF-8', standalone=True)

            zout.writestr(item, data)

    return buf.getvalue()


def load_template(potx_path: str) -> Presentation:
    """Load the Oracle .potx as a clean, slide-free python-pptx Presentation."""
    return Presentation(io.BytesIO(potx_to_clean_pptx_bytes(potx_path)))


# ── image analysis ─────────────────────────────────────────────────────────────

def extract_slide_image(slide):
    """Return the first PICTURE shape as a PIL RGB Image, or None."""
    for shape in slide.shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
            return Image.open(io.BytesIO(shape.image.blob)).convert("RGB")
    return None


def is_dark_slide(img: Image.Image) -> bool:
    return float(np.array(img).mean()) < DARK_THRESHOLD


def dominant_theme(src_prs: Presentation) -> bool:
    """
    Return True (dark) if more than half of the slide images are dark,
    False (light) otherwise.
    """
    dark_count = light_count = 0
    for slide in src_prs.slides:
        img = extract_slide_image(slide)
        if img is None:
            continue
        if is_dark_slide(img):
            dark_count += 1
        else:
            light_count += 1
    return dark_count > light_count


def text_shape_title(slide, slide_height_emu: int) -> str:
    """
    Extract a title from actual PowerPoint text shapes on the slide.
    Checks title placeholders first, then any text box in the top 25%.
    Returns the title string, or "" if nothing useful found.
    """
    # 1. Prefer explicit title placeholder (idx 0 or 1)
    try:
        for ph in slide.placeholders:
            if ph.placeholder_format.idx in (0, 1):
                txt = ph.text_frame.text.strip()
                if len(txt) >= 3:
                    return txt
    except Exception:
        pass

    # 2. Fall back: any text box in the top 25% of the slide
    top_threshold = slide_height_emu * 0.25
    candidates = []
    for shape in slide.shapes:
        try:
            if shape.has_text_frame and shape.top < top_threshold:
                txt = shape.text_frame.text.strip()
                if len(txt) >= 3:
                    candidates.append((shape.top, txt))
        except Exception:
            pass

    if candidates:
        candidates.sort(key=lambda x: x[0])
        return candidates[0][1]

    return ""


def _clean_ocr_words(raw: str) -> str:
    """
    From raw OCR text, extract the longest contiguous run of real English words
    and return it as a clean title string.
    """
    classified = []
    for tok in raw.split():
        letters = re.sub(r'\W', '', tok)
        alpha   = re.sub(r'[^A-Za-z]', '', letters)
        is_real = (
            len(letters) >= 3
            and sum(c.isalpha() for c in letters) >= len(letters) * 0.7
            and len(set(alpha.lower())) > 1      # reject "eee", "aaa" artefacts
        )
        classified.append((tok, is_real))

    best_run, cur_run = [], []
    for tok, is_real in classified:
        if is_real:
            clean = re.sub(r'^[^A-Za-z]+|[^A-Za-z0-9)]+$', '', tok)
            if clean:
                cur_run.append(clean)
        else:
            if len(cur_run) > len(best_run):
                best_run = cur_run
            cur_run = []
    if len(cur_run) > len(best_run):
        best_run = cur_run

    title = ' '.join(best_run).strip()
    if title and title[0].islower():
        title = title[0].upper() + title[1:]
    return title


def detect_title_from_image(img: Image.Image):
    """
    Detect the title text and its bottom boundary row in a slide image.

    Strategy: OCR only the top 28% of the slide, find the topmost contiguous
    cluster of words (stopped at the first blank-line gap), take up to 2 lines,
    and return cleaned text + the pixel row where the title ends.

    Font-agnostic: works regardless of font family or size because it uses
    vertical position rather than relative word height.

    Returns (title_text: str, boundary_row: int) or ("", None).
    """
    w, h   = img.size
    scale  = max(2, 3000 // w)
    cap_h  = int(h * 0.28)          # never look below 28% of slide height

    top_crop = img.crop((0, 0, w, cap_h))
    big      = top_crop.resize((w * scale, cap_h * scale), Image.LANCZOS)
    big      = ImageEnhance.Contrast(big).enhance(1.4)

    data = pytesseract.image_to_data(big, config='--psm 3 --oem 3',
                                     output_type=pytesseract.Output.DICT)

    words = []
    for i in range(len(data['text'])):
        txt  = data['text'][i].strip()
        conf = int(data['conf'][i])
        wh   = data['height'][i]
        if conf > 40 and txt and wh > 6:
            words.append({'text': txt,
                          'x': data['left'][i],  'y': data['top'][i],
                          'w': data['width'][i],  'h': wh})

    if not words:
        return "", None

    # Build the topmost cluster: seed with the highest word, grow downward
    # as long as the next word starts within 0.9× the current word's height
    words.sort(key=lambda x: x['y'])
    cluster_bottom = words[0]['y'] + words[0]['h']
    gap_tolerance  = words[0]['h'] * 0.9

    cluster = [words[0]]
    for wd in words[1:]:
        if wd['y'] <= cluster_bottom + gap_tolerance:
            cluster.append(wd)
            cluster_bottom = max(cluster_bottom, wd['y'] + wd['h'])
        else:
            break   # blank-line gap — title cluster is complete

    # Arrange cluster into lines, sort each line left-to-right, cap at 2 lines
    lines, cur = [], [cluster[0]]
    for wd in cluster[1:]:
        if wd['y'] <= cur[-1]['y'] + cur[-1]['h'] * 0.6:
            cur.append(wd)
        else:
            lines.append(sorted(cur, key=lambda x: x['x']))
            cur = [wd]
    lines.append(sorted(cur, key=lambda x: x['x']))
    title_lines = lines[:2]

    raw      = ' '.join(wd['text'] for line in title_lines for wd in line)
    title_str = _clean_ocr_words(raw)

    if title_str:
        last_bottom = max(wd['y'] + wd['h'] for line in title_lines for wd in line)
        boundary    = last_bottom // scale + 10
        boundary    = min(boundary, cap_h)
        return title_str, boundary

    return "", None


# ── slide helpers ──────────────────────────────────────────────────────────────

def add_image_to_slide(slide, img: Image.Image,
                        left: float, top: float,
                        max_w: float, max_h: float):
    """Place img centred within the given box (inches), preserving aspect ratio."""
    img_aspect  = img.width / img.height
    area_aspect = max_w / max_h

    if img_aspect > area_aspect:
        fit_w    = max_w
        fit_h    = max_w / img_aspect
        fit_top  = top + (max_h - fit_h) / 2
        fit_left = left
    else:
        fit_h    = max_h
        fit_w    = max_h * img_aspect
        fit_left = left + (max_w - fit_w) / 2
        fit_top  = top

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    slide.shapes.add_picture(buf,
                              Inches(fit_left), Inches(fit_top),
                              Inches(fit_w), Inches(fit_h))


def set_placeholder_text(slide, ph_idx: int, text: str):
    """Set text on a placeholder by its idx, ignoring missing placeholders."""
    try:
        slide.placeholders[ph_idx].text = text
    except KeyError:
        pass


def add_cover_slide(out_prs, master, dark: bool,
                    title: str, subtitle: str = ""):
    """Prepend an Oracle title/cover slide."""
    layout_idx = LAYOUT_DARK_COVER if dark else LAYOUT_LIGHT_COVER
    slide = out_prs.slides.add_slide(master.slide_layouts[layout_idx])
    set_placeholder_text(slide, 0, title)       # CENTER_TITLE
    if subtitle:
        set_placeholder_text(slide, 33, subtitle)  # Subhead
    theme = "Dark" if dark else "Light"
    print(f"  [COVER ]  {theme} - Title_Pillar  →  \"{title}\"")
    return slide


def add_closing_slide(out_prs, master, dark: bool):
    """Append an Oracle closing/thank-you slide."""
    layout_idx = LAYOUT_DARK_CLOSING if dark else LAYOUT_LIGHT_CLOSING
    slide = out_prs.slides.add_slide(master.slide_layouts[layout_idx])
    theme = "Dark" if dark else "Light"
    print(f"  [CLOSE ]  {theme} - Thank You")
    return slide


# ── main conversion ────────────────────────────────────────────────────────────

def filename_to_title(path: str) -> str:
    """Turn 'My_Great_File.pptx' → 'My Great File'."""
    base = os.path.splitext(os.path.basename(path))[0]
    return re.sub(r'[_\-]+', ' ', base).strip()


def convert_presentation(source_path: str,
                          output_dir: str = OUTPUT_DIR,
                          title: str = "",
                          subtitle: str = "") -> str:
    os.makedirs(output_dir, exist_ok=True)

    print(f"Loading source  : {source_path}")
    src_prs = Presentation(source_path)

    print(f"Loading template: {TEMPLATE_PATH}")
    out_prs = load_template(TEMPLATE_PATH)
    master  = out_prs.slide_masters[0]

    slide_w = out_prs.slide_width.inches   # 13.33"
    slide_h = out_prs.slide_height.inches  # 7.50"

    # Determine overall theme from the majority of slide images
    dark_overall = dominant_theme(src_prs)
    theme_label  = "DARK" if dark_overall else "LIGHT"
    print(f"Overall theme   : {theme_label}")
    print(f"Processing {len(src_prs.slides)} content slides …\n")

    # ── Opening title slide ────────────────────────────────────────────────────
    prs_title = title or filename_to_title(source_path)
    add_cover_slide(out_prs, master, dark_overall, prs_title, subtitle)

    # ── Content slides ─────────────────────────────────────────────────────────
    for slide_num, src_slide in enumerate(src_prs.slides, start=1):
        print(f"  Slide {slide_num:2d}:", end="  ")

        img = extract_slide_image(src_slide)
        if img is None:
            print("no image — skipped")
            continue

        dark = is_dark_slide(img)
        print(f"{'DARK ' if dark else 'LIGHT'}", end="  ")

        # 1. Prefer actual text shapes on the slide (future-proof path)
        title_text = text_shape_title(src_slide, int(src_prs.slide_height))
        boundary   = None
        if title_text:
            print(f'text: "{title_text[:55]}"', end="  ")
        else:
            # 2. Word-height OCR detection (primary image path)
            title_text, boundary = detect_title_from_image(img)
            if title_text:
                print(f'ocr: "{title_text[:55]}"', end="  ")

        if title_text:
            layout_idx = LAYOUT_DARK_TITLE_1COL if dark else LAYOUT_LIGHT_TITLE_1COL
        else:
            layout_idx = LAYOUT_DARK_BLANK if dark else LAYOUT_LIGHT_BLANK

        layout    = master.slide_layouts[layout_idx]
        new_slide = out_prs.slides.add_slide(layout)
        print(f"→ {layout.name}")

        if title_text:
            new_slide.placeholders[0].text = title_text
            # Crop below the image title band; use full image if title was a text shape
            content_img = (img.crop((0, boundary, img.width, img.height))
                           if boundary else img)
            add_image_to_slide(new_slide, content_img,
                               left=0.84, top=1.75,
                               max_w=11.67, max_h=4.93)
        else:
            usable_h = slide_h - 0.47
            add_image_to_slide(new_slide, img,
                               left=0.0, top=0.0,
                               max_w=slide_w, max_h=usable_h)

    # ── Closing slide ──────────────────────────────────────────────────────────
    add_closing_slide(out_prs, master, dark_overall)

    # ── Save ───────────────────────────────────────────────────────────────────
    base     = os.path.splitext(os.path.basename(source_path))[0]
    out_path = os.path.join(output_dir, f"{base}_Oracle.pptx")
    out_prs.save(out_path)
    print(f"\nSaved → {out_path}")
    return out_path


# ── CLI ────────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="Convert Google Notebook LLM PPTX to Oracle Corporate theme"
    )
    parser.add_argument("source", help="Source .pptx file")
    parser.add_argument("--title", default="",
                        help="Presentation title for the cover slide "
                             "(default: derived from filename)")
    parser.add_argument("--subtitle", default="",
                        help="Subtitle / subhead for the cover slide")
    parser.add_argument("--output-dir", default=OUTPUT_DIR,
                        help=f"Output directory (default: {OUTPUT_DIR})")
    args = parser.parse_args()

    if not os.path.isfile(args.source):
        print(f"Error: not found: {args.source}", file=sys.stderr)
        sys.exit(1)

    convert_presentation(args.source, args.output_dir, args.title, args.subtitle)


if __name__ == "__main__":
    main()
