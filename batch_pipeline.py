#!/usr/bin/env python3
"""
Batch pipeline: Steps 2–4.

Reads the "Spons list new" sheet from Sponsorship_Main Doc.xlsx.
Columns used:
  Col 1 – Company name
  Col 2 – POC / contact person name
  Col 3 – Role / position
  Col 6 – Email (comma-separated → first address used)
  Col 9 – Relevancy

Generates WHY slide bullets via Gemini, then fills PITCHDECK.pdf via
pymupdf (text replacement only — all design, fonts, images preserved).
Outputs one PDF per sponsor directly; no LibreOffice required.

Prerequisites:
  - PITCHDECK.pdf in the same directory as this script
  - fonts/HelveticaNeue-Regular.ttf and fonts/HelveticaNeue-Bold.ttf
    (auto-extracted from macOS system TTC on first run)
  - ~/Downloads/Sponsorship_Main Doc.xlsx
  - GOOGLE_API_KEY set in environment (free at aistudio.google.com)

Usage:
  python3 batch_pipeline.py
  python3 batch_pipeline.py --limit 3   # process only first N rows
"""

import argparse
import io
import os
import re
import sys
import time
from pathlib import Path

import fitz  # pymupdf
from google import genai
from google.genai import types as genai_types
import pandas as pd

# ── Paths ─────────────────────────────────────────────────────────────────────
BASE_DIR   = Path(__file__).parent
TEMPLATE   = BASE_DIR / "PITCHDECK.pdf"
EXCEL      = Path("~/Downloads/Sponsorship_Main Doc.xlsx").expanduser()
OUTPUT_DIR = BASE_DIR / "output"
FONTS_DIR  = BASE_DIR / "fonts"

# ── Placeholders ──────────────────────────────────────────────────────────────
COMPANY_PH  = "{{COMPANY}}"
WHY_PH      = "WHY {{COMPANY}}"
BULLET_PHs  = ["{{WHY_BULLET_1}}", "{{WHY_BULLET_2}}", "{{WHY_BULLET_3}}"]

# ── Known geometry of slide 6 (page index 5) ─────────────────────────────────
# Measured from the PDF template; used to set insertion positions.
# Template's logo slot (full 210×210). Painted over with slide bg so the
# original placeholder image doesn't peek around the smaller sponsor logo.
_LOGO_SLOT          = fitz.Rect(1230.2, 600.2, 1440.2, 810.2)
# General image slot — enlarged to ~440×440 (≈60% bigger than the template
# placeholder) while keeping clearance from the heading, the center sparkle
# (which starts at x≈586), and the slide bottom.
_GENERAL_IMG_RECT   = fitz.Rect(115.0, 283.0, 555.0, 723.0)
GENERAL_IMAGES_DIR  = Path(__file__).parent / "general_images"
# Where the sponsor logo + white card actually render — 136×136, bottom-right
# corner pinned to the slide's bottom-right corner (1440 × 810).
_LOGO_RECT          = fitz.Rect(1304.0, 674.0, 1440.0, 810.0)
LOGOS_DIR           = Path(__file__).parent / "logos"
_HEADING_RECT       = fitz.Rect(32.4, 120.6, 1152.4, 238.5)  # WHY {{COMPANY}}
# Bullet dot centers — spaced 130pt to give visible breathing room even when
# every bullet wraps to the maximum of 3 lines.
_BULLET_DOT_CENTERS = [350.0, 480.0, 610.0]
_BULLET_MAX_LINES   = 3
_BULLET_DOT_X       = 815.0     # original column position
_BULLET_DOT_RADIUS  = 8.0
_SLIDE6_BG          = (23 / 255, 23 / 255, 23 / 255)
_BULLET_X0          = 832.5     # left edge of bullet text (original position)
_BULLET_X1_WIDE     = 1408.0    # right edge for slots 1 & 2 (no logo interference)
_BULLET_X1_NARROW   = 1290.0    # right edge for slot 3 — clears the corner-pinned logo
_BULLET_FONTSIZE    = 30.2      # original template size — preserved
_BULLET_LINE_GAP    = 0.95      # line-to-line baseline gap (× fontsize) for wrapped lines

WHITE    = (1.0, 1.0, 1.0)
BLACK    = (0.0, 0.0, 0.0)
PILL_RED = (164 / 255, 50 / 255, 50 / 255)

# ── Gemini ────────────────────────────────────────────────────────────────────
# 2.5-flash is required for Google Search grounding (flash-lite doesn't support tools).
MODEL = "gemini-2.5-flash"
_gemini_client = None

# ── Fonts (loaded once at startup) ───────────────────────────────────────────
_reg_font_path:  str | None = None
_bold_font_path: str | None = None
_reg_font:  fitz.Font | None = None   # for text_length measurements
_bold_font: fitz.Font | None = None
_reg_ascender:  float = 0.952         # Helvetica Neue ascender (em units)
_bold_ascender: float = 0.952


def _setup_fonts():
    """Extract Helvetica Neue from macOS system TTC if not already cached."""
    global _reg_font_path, _bold_font_path, _reg_font, _bold_font
    global _reg_ascender, _bold_ascender

    FONTS_DIR.mkdir(exist_ok=True)
    reg_path  = FONTS_DIR / "HelveticaNeue-Regular.ttf"
    bold_path = FONTS_DIR / "HelveticaNeue-Bold.ttf"

    if not reg_path.exists() or not bold_path.exists():
        ttc_path = Path("/System/Library/Fonts/HelveticaNeue.ttc")
        if not ttc_path.exists():
            print("  WARNING: HelveticaNeue.ttc not found; falling back to built-in Helvetica.")
            return

        try:
            from fontTools.ttLib import TTCollection
            ttc = TTCollection(str(ttc_path))
            for idx, out_path in [(0, reg_path), (1, bold_path)]:
                buf = io.BytesIO()
                ttc.fonts[idx].save(buf)
                out_path.write_bytes(buf.getvalue())
            print("  Extracted Helvetica Neue fonts from macOS system TTC.")
        except Exception as e:
            print(f"  WARNING: Font extraction failed ({e}); using built-in Helvetica.")
            return

    _reg_font_path  = str(reg_path)
    _bold_font_path = str(bold_path)

    # Cache font objects for text_length calculations
    _reg_font  = fitz.Font(fontfile=_reg_font_path)
    _bold_font = fitz.Font(fontfile=_bold_font_path)
    _reg_ascender  = _reg_font.ascender
    _bold_ascender = _bold_font.ascender
    print(f"  Font ascenders: Regular={_reg_ascender:.3f}  Bold={_bold_ascender:.3f}")


# ─────────────────────────────────────────────────────────────────────────────
# Step 2: Read Excel
# ─────────────────────────────────────────────────────────────────────────────

BULLET_COLS = (12, 13, 14)   # columns L, M, N — one bullet per column


def load_sponsors(path: Path) -> list[dict]:
    df = pd.read_excel(path, sheet_name="Spons list new", header=0)

    col_map = {
        df.columns[1]:  "Company",
        df.columns[2]:  "POC",
        df.columns[3]:  "Role",
        df.columns[6]:  "Email",
        df.columns[9]:  "Relevancy",
        df.columns[11]: "Bullet1" if len(df.columns) > 11 else "_b1",
        df.columns[12]: "Bullet2" if len(df.columns) > 12 else "_b2",
        df.columns[13]: "Bullet3" if len(df.columns) > 13 else "_b3",
    } if len(df.columns) > 13 else {
        df.columns[1]:  "Company",
        df.columns[2]:  "POC",
        df.columns[3]:  "Role",
        df.columns[6]:  "Email",
        df.columns[9]:  "Relevancy",
    }
    df = df.rename(columns=col_map)
    df = df.iloc[1:].reset_index(drop=True)
    df = df.dropna(subset=["Company"])
    df = df[df["Company"].astype(str).str.strip().str.lower() != "nan"]

    def clean(val):
        v = str(val or "").strip()
        return "" if v.lower() in ("nan", "") else v

    records = []
    for orig_idx, row in df.iterrows():
        company = clean(row.get("Company"))
        if not company:
            continue

        raw_email = clean(row.get("Email"))
        email = raw_email.split(",")[0].strip() if raw_email else ""

        # Excel row number: header is row 1, example row is row 2, data starts row 3.
        excel_row = orig_idx + 3

        bullets = []
        for key in ("Bullet1", "Bullet2", "Bullet3"):
            b = clean(row.get(key)) if key in row else ""
            if b:
                bullets.append(b)

        records.append({
            "Company":  company,
            "Email":    email,
            "POC":      clean(row.get("POC")),
            "Role":     clean(row.get("Role")),
            "Relevant": clean(row.get("Relevancy")),
            "ExcelRow": excel_row,
            "Bullets":  bullets,    # may be empty if column not yet populated
        })

    with_bullets = sum(1 for r in records if r["Bullets"])
    print(f"[Excel] Loaded {len(records)} rows "
          f"({sum(1 for r in records if r['Email'])} have email, "
          f"{with_bullets} have pre-written bullets).")
    return records


def write_bullets_to_excel(path: Path, results: list[dict]) -> None:
    """Write 3 bullets per sponsor into Excel columns L / M / N."""
    from openpyxl import load_workbook
    wb = load_workbook(str(path))
    ws = wb["Spons list new"]

    headers = ("WHY Bullet 1", "WHY Bullet 2", "WHY Bullet 3")
    for col, header in zip(BULLET_COLS, headers):
        if not ws.cell(row=1, column=col).value:
            ws.cell(row=1, column=col).value = header

    for r in results:
        for col, bullet in zip(BULLET_COLS, r["bullets"] + ["", "", ""]):
            ws.cell(row=r["ExcelRow"], column=col).value = bullet

    wb.save(str(path))
    print(f"[Excel] Wrote bullets for {len(results)} sponsor(s) → columns L/M/N.")


# ─────────────────────────────────────────────────────────────────────────────
# Step 3: Generate WHY bullets via Gemini
# ─────────────────────────────────────────────────────────────────────────────

def generate_why_bullets(sponsor: dict) -> list[str]:
    """Returns a list of exactly 3 bullet strings (plain text, no leading symbols)."""
    company  = sponsor["Company"]
    poc      = sponsor["POC"]
    role     = sponsor["Role"]
    relevant = sponsor["Relevant"]

    contact_line   = f"The contact is {poc} ({role}) at {company}." if poc else ""
    relevance_hint = (
        "This company has been flagged as particularly relevant to IKE's engineering talent pipeline."
        if "relevant" in relevant.lower() and "not" not in relevant.lower() else ""
    )

    prompt = f"""You are the outreach lead for Inspired Karters Electric (IKE), BITS Pilani's Formula Student EV team competing at Formula Bharat 2027.

IKE's concrete needs right now:
  • Components / parts (motors, motor controllers, BMS, batteries, sensors, MCUs, wiring, CNC parts, composites, brakes, suspension)
  • Manufacturing & prototyping (CNC machining, sheet metal, 3D printing, PCB fab, harness assembly)
  • Tools & software (CAD, simulation, embedded toolchains, test equipment)
  • Engineering mentorship from working professionals in EV / motorsport / embedded
  • Brand visibility on the car, suit, and at Formula Bharat (industry judges + 20k attendees)
  • Recruitment funnel for {company} into BITS Pilani engineering talent

Use Google Search NOW to find specific facts about {company}: their actual products, technologies, customer base, recent initiatives, hiring focus, CSR / STEM programs.
{contact_line}
{relevance_hint}

Then write exactly 3 bullets that ANSWER THE QUESTION "Why should {company} sponsor IKE?" Each bullet must explicitly link one researched {company} fact to one IKE need above — it must read as a REASON, not a description of {company}.

Bad (describes the company, no link):
  "Robocraze sells robotics kits to students"
Good (links a company fact to an IKE need):
  "Robocraze sensors fit our telemetry stack"
  "Direct pipeline to BITS embedded talent"
  "Reach 20k engineers at Formula Bharat"

HARD CONSTRAINTS:
- MAX 7 WORDS per bullet. Six is better.
- MAX 50 CHARACTERS per bullet.
- One concrete reason per bullet. No "via", no "to enable", no "while".
- Do NOT just describe {company}. Every bullet must reference a real IKE benefit.
- Do NOT mention money, sponsorship tiers, or pricing.
- Do NOT use the digits 4, 6, 9 or the slash character.
- Do NOT start with "Aligning…", "As a leading…", "We believe…", "Their…", "{company}'s …" (start with the noun directly).
- Output ONLY the 3 bullets, one per line. No numbers, no dashes, no bullet chars, no preamble.
"""

    # Use Google Search grounding so Gemini actually researches the company.
    config = genai_types.GenerateContentConfig(
        tools=[genai_types.Tool(google_search=genai_types.GoogleSearch())],
        temperature=0.7,
    )

    for attempt in range(5):
        try:
            response = _gemini_client.models.generate_content(
                model=MODEL,
                contents=prompt,
                config=config,
            )
            break
        except Exception as e:
            if attempt == 4:
                raise
            wait = 30 * (attempt + 1)
            print(f"  API error ({e.__class__.__name__}), retrying in {wait}s...")
            time.sleep(wait)

    raw = response.text.strip()

    # Strip ALL leading bullet-like / numbering chars (the model sometimes
    # prefixes with •, ‣, ⁃, ◦, ▸, ▪, ►, ●, ◗, ◆, ★, 1., 2., a), etc.)
    _bullet_prefix = re.compile(
        r"^[\s•‣⁃·◦▪▸▶■●"
        r"◆★☆⋅*\-–—−>]+"
        r"|^\s*\(?[a-zA-Z0-9]{1,3}[\.\)]\s+"
    )
    bullets = []
    for line in raw.splitlines():
        line = line.strip()
        if not line:
            continue
        # Apply twice in case there's a number AND a bullet char.
        line = _bullet_prefix.sub("", line)
        line = _bullet_prefix.sub("", line)
        line = line.strip()
        if line:
            bullets.append(line)

    if len(bullets) < 3:
        print(f"  WARNING: Only {len(bullets)} bullet(s) returned; padding with fallback.")
        while len(bullets) < 3:
            bullets.append(f"{company}'s expertise aligns with IKE's engineering mission.")

    return bullets[:3]


# ─────────────────────────────────────────────────────────────────────────────
# Step 4: Fill PDF via pymupdf
# ─────────────────────────────────────────────────────────────────────────────

def _insert_text_at_baseline(page: fitz.Page, x: float, baseline_y: float,
                              text: str, fontsize: float, color: tuple,
                              font_path: str | None, fontname: str) -> None:
    """Insert single-line text at an exact baseline position."""
    kwargs = dict(fontsize=fontsize, color=color)
    if font_path:
        kwargs["fontfile"] = font_path
        kwargs["fontname"] = fontname
    else:
        kwargs["fontname"] = "hebo" if color == WHITE else "helv"
    page.insert_text(fitz.Point(x, baseline_y), text, **kwargs)


def _find_image_for(company: str, directory: Path) -> Path | None:
    """Return an image file matching a company's first-word stem, or None."""
    if not directory.exists() or not company:
        return None
    stem = re.sub(r"[^a-z0-9]", "", company.lower().split()[0])
    if not stem:
        return None
    for ext in (".png", ".jpg", ".jpeg", ".webp"):
        for candidate in directory.glob(f"*{ext}"):
            cstem = re.sub(r"[^a-z0-9]", "", candidate.stem.lower())
            if cstem.startswith(stem) or stem.startswith(cstem):
                return candidate
    return None


def _find_sponsor_logo(company: str) -> Path | None:
    return _find_image_for(company, LOGOS_DIR)


def _find_general_image(company: str) -> Path | None:
    return _find_image_for(company, GENERAL_IMAGES_DIR)


def _place_general_image(page: fitz.Page, image_path: Path) -> None:
    """Cover the template's left-middle image slot and insert the sponsor's
    general image in its place, keeping aspect ratio."""
    shape = page.new_shape()
    shape.draw_rect(_GENERAL_IMG_RECT)
    shape.finish(color=_SLIDE6_BG, fill=_SLIDE6_BG, width=0)
    shape.commit()
    page.insert_image(_GENERAL_IMG_RECT, filename=str(image_path), keep_proportion=True)


def _place_sponsor_logo(page: fitz.Page, logo_path: Path) -> None:
    """Cover the full template logo slot with the slide background, then place
    a smaller white card with the sponsor's logo centered inside it."""
    shape = page.new_shape()
    # 1. Black out the template's placeholder image so it doesn't peek around.
    shape.draw_rect(_LOGO_SLOT)
    shape.finish(color=_SLIDE6_BG, fill=_SLIDE6_BG, width=0)
    # 2. White card behind the new logo so light-bg logos look intentional.
    shape.draw_rect(_LOGO_RECT)
    shape.finish(color=WHITE, fill=WHITE, width=0)
    shape.commit()
    page.insert_image(_LOGO_RECT, filename=str(logo_path), keep_proportion=True)


def _draw_red_bullet_chain(page: fitz.Page) -> None:
    """Draw a red vertical line through the three bullet centers with filled
    red circles on top. Template no longer has its own dot graphics."""
    shape = page.new_shape()
    shape.draw_line(
        fitz.Point(_BULLET_DOT_X, _BULLET_DOT_CENTERS[0]),
        fitz.Point(_BULLET_DOT_X, _BULLET_DOT_CENTERS[-1]),
    )
    shape.finish(color=PILL_RED, width=3.0, lineCap=1)
    for cy in _BULLET_DOT_CENTERS:
        shape.draw_circle(fitz.Point(_BULLET_DOT_X, cy), _BULLET_DOT_RADIUS)
    shape.finish(color=PILL_RED, fill=PILL_RED, width=0)
    shape.commit()


def _draw_brand_check(page: fitz.Page, rect: fitz.Rect) -> None:
    """Draw a brand-red rounded square containing a white check, sized to rect."""
    # Square pad — use the smaller dimension to keep it square, anchored top-left.
    size = min(rect.width, rect.height)
    cx   = rect.x0 + size / 2
    cy   = rect.y0 + size / 2
    half = size / 2
    box  = fitz.Rect(cx - half, cy - half, cx + half, cy + half)

    shape = page.new_shape()
    # Rounded red square background
    shape.draw_rect(box, radius=0.22)
    shape.finish(color=PILL_RED, fill=PILL_RED, width=0)
    # White checkmark — single polyline so corners share a miter/round join
    p1 = fitz.Point(box.x0 + size * 0.20, box.y0 + size * 0.55)
    p2 = fitz.Point(box.x0 + size * 0.42, box.y0 + size * 0.75)
    p3 = fitz.Point(box.x0 + size * 0.82, box.y0 + size * 0.32)
    shape.draw_polyline([p1, p2, p3])
    shape.finish(color=WHITE, fill=None, width=size * 0.16,
                 lineCap=1, lineJoin=1, closePath=False)
    shape.commit()


def _patch_page(page: fitz.Page, company: str, bullets: list[str]) -> None:
    """Replace all placeholders on a single page."""
    # ── Collect all rects BEFORE any annotation changes ──────────────────────
    why_rects     = page.search_for(WHY_PH)
    company_rects = page.search_for(COMPANY_PH)
    bullet_rects  = [page.search_for(ph) for ph in BULLET_PHs]
    check_rects   = page.search_for("☑")

    has_work = why_rects or company_rects or any(bullet_rects) or check_rects
    if not has_work:
        return

    # Slide 6 only (the WHY slide) — general image, sponsor logo, red chain.
    if why_rects:
        general_path = _find_general_image(company)
        if general_path:
            _place_general_image(page, general_path)
        logo_path = _find_sponsor_logo(company)
        if logo_path:
            _place_sponsor_logo(page, logo_path)
        _draw_red_bullet_chain(page)

    # Redact existing checkmark glyphs (text-only, won't disturb background)
    for rect in check_rects:
        page.add_redact_annot(rect, fill=None)

    # ── Redact: mark all placeholder text for removal ────────────────────────
    for rect in why_rects:
        page.add_redact_annot(rect, fill=None)

    # Standalone {{COMPANY}} = those NOT inside a WHY {{COMPANY}} rect
    # Sample background color BEFORE redaction to pick contrasting text color
    pill_rects = []
    pill_bgcolors = []
    for rect in company_rects:
        if not any(rect.intersects(wr) for wr in why_rects):
            sample_clip = fitz.Rect(rect.x0 - 5, rect.y0 - 5, rect.x0, rect.y0)
            pix = page.get_pixmap(clip=sample_clip, dpi=72)
            try:
                px = pix.pixel(0, 0)
            except Exception:
                px = (23, 23, 23)
            pill_bgcolors.append(px)
            page.add_redact_annot(rect, fill=None)
            pill_rects.append(rect)

    for rects in bullet_rects:
        for rect in rects:
            page.add_redact_annot(rect, fill=None)

    # Apply: removes text only; images/graphics (background shapes) preserved
    page.apply_redactions(images=fitz.PDF_REDACT_IMAGE_NONE)

    # Draw custom checkmarks in place of the redacted glyphs
    for rect in check_rects:
        _draw_brand_check(page, rect)

    reg_asc  = _reg_ascender  if _reg_font  else 0.9
    bold_asc = _bold_ascender if _bold_font else 0.9

    # ── 1. WHY heading — bold, uppercase, fixed 130pt (matches template) ────
    for rect in why_rects:
        heading_text = f"WHY {company.upper()}"
        target_width = _HEADING_RECT.width - 10
        size = 130.0
        # Only shrink if a very long company name would overflow the slide width.
        if _bold_font:
            while size > 50 and _bold_font.text_length(heading_text, fontsize=size) > target_width:
                size -= 5
        baseline_y = _HEADING_RECT.y0 + size * bold_asc
        _insert_text_at_baseline(page, _HEADING_RECT.x0 + 5, baseline_y,
                                 heading_text, size, WHITE,
                                 _bold_font_path, "hnb")

    # ── 2. Company pill — centered horizontally, contrast-aware text color ───
    # Look up the actual pill graphic (≈390pt) instead of the placeholder bbox (~142pt).
    pill_graphics = []
    for d in page.get_drawings():
        gr = d.get("rect")
        if gr and gr.height < 60 and gr.width > 100:
            pill_graphics.append(gr)

    for orig_rect, bg in zip(pill_rects, pill_bgcolors):
        # Find the smallest drawn rectangle that fully contains the placeholder.
        containing = [g for g in pill_graphics
                      if g.x0 < orig_rect.x0 + 1 and g.x1 + 1 > orig_rect.x1
                      and g.y0 < orig_rect.y0 + 1 and g.y1 + 1 > orig_rect.y1]
        pill_rect = min(containing, key=lambda r: r.width) if containing else orig_rect

        r, g, b = bg[0], bg[1], bg[2]
        pill_color = BLACK if (r > 100 and g < 100 and b < 100) else PILL_RED

        # Match the fixed 22pt size of the "Inspired Karters Electric" pill on
        # the left. Shrink only if a very long name would overflow the pill.
        target_w = pill_rect.width * 0.92
        size = 22.0
        if _reg_font:
            while size > 10 and _reg_font.text_length(company, fontsize=size) > target_w:
                size -= 1.0
            tw = _reg_font.text_length(company, fontsize=size)
        else:
            tw = size * 0.55 * len(company)
        # Center text horizontally on the pill, baseline anchored to placeholder.
        x_start    = (pill_rect.x0 + pill_rect.x1 - tw) / 2
        baseline_y = orig_rect.y0 + size * reg_asc
        _insert_text_at_baseline(page, x_start, baseline_y,
                                 company, size, pill_color,
                                 _reg_font_path, "hnr")

    # ── 3. Bullets — keep 30.2pt; auto-move shortest into slot 3 (narrow area) ─
    if any(bullet_rects):
        size = _BULLET_FONTSIZE

        # Reorder: shortest bullet → slot 3; the other two keep their original
        # relative order in slots 1 & 2.
        active = bullets[:len(_BULLET_DOT_CENTERS)]
        if len(active) >= 3:
            shortest_i = min(range(len(active)), key=lambda i: len(active[i]))
            shortest   = active[shortest_i]
            others     = [b for i, b in enumerate(active) if i != shortest_i]
            ordered    = others + [shortest]
        else:
            ordered = active

        # Per-slot available widths.
        slot_widths = [
            _BULLET_X1_WIDE   - _BULLET_X0,
            _BULLET_X1_WIDE   - _BULLET_X0,
            _BULLET_X1_NARROW - _BULLET_X0,
        ]

        def wrap_lines(text: str, avail_w: float, max_lines: int) -> list[str]:
            """Greedy wrap into ≤max_lines lines fitting avail_w; truncate if needed."""
            if not _reg_font or _reg_font.text_length(text, fontsize=size) <= avail_w:
                return [text]
            words = text.split()
            lines, current = [], []
            for w in words:
                test = (" ".join(current + [w])).strip()
                if _reg_font.text_length(test, fontsize=size) <= avail_w:
                    current.append(w)
                else:
                    if current:
                        lines.append(" ".join(current))
                        current = [w]
                    else:
                        lines.append(w)
                        current = []
            if current:
                lines.append(" ".join(current))
            if len(lines) <= max_lines:
                return lines
            # Overflow: keep first (max_lines-1) lines, then truncate the
            # remainder onto one final line with an ellipsis.
            head = lines[:max_lines - 1]
            tail = " ".join(lines[max_lines - 1:])
            while tail and _reg_font.text_length(tail + "…", fontsize=size) > avail_w:
                tail = tail.rsplit(" ", 1)[0] if " " in tail else tail[:-1]
            head.append(tail.rstrip(",.;: ") + "…")
            return head

        for i, dot_y in enumerate(_BULLET_DOT_CENTERS):
            if i >= len(ordered):
                break
            lines = wrap_lines(ordered[i], slot_widths[i], _BULLET_MAX_LINES)
            n = len(lines)
            cap_to_baseline = size * 0.355
            line_step       = size * _BULLET_LINE_GAP
            # Cap-center of each line, distributed symmetrically around dot_y.
            offsets = [(j - (n - 1) / 2) * line_step for j in range(n)]
            baselines = [dot_y + o + cap_to_baseline for o in offsets]
            for line, baseline_y in zip(lines, baselines):
                _insert_text_at_baseline(page, _BULLET_X0, baseline_y,
                                         line, size, WHITE,
                                         _reg_font_path, "hnr")


def fill_pdf(template_path: Path, sponsor: dict, bullets: list[str]) -> Path:
    """Fill the PDF template and return the output path."""
    company = str(sponsor["Company"]).strip()
    safe    = re.sub(r"[^\w\-]", "_", company)
    out_pdf = OUTPUT_DIR / f"{safe}_IKE_Pitch.pdf"

    doc = fitz.open(str(template_path))
    for page in doc:
        _patch_page(page, company, bullets)
    doc.save(str(out_pdf), garbage=4, deflate=True)
    doc.close()
    return out_pdf


# ─────────────────────────────────────────────────────────────────────────────
# Main
# ─────────────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--limit", type=int, default=None,
                        help="Process only first N rows")
    parser.add_argument("--include-no-email", action="store_true",
                        help="Also process rows with no contact email")
    parser.add_argument("--use-gemini", action="store_true",
                        help="Generate bullets with Gemini + Google Search "
                             "(default: read pre-written bullets from Excel cols L/M/N)")
    args = parser.parse_args()

    for path, label in [(TEMPLATE, "PITCHDECK.pdf"), (EXCEL, EXCEL.name)]:
        if not path.exists():
            sys.exit(f"ERROR: Missing {label} at {path}")

    global _gemini_client
    if args.use_gemini:
        api_key = os.environ.get("GOOGLE_API_KEY")
        if not api_key:
            sys.exit("ERROR: GOOGLE_API_KEY not set.\n"
                     "  Get a free key at https://aistudio.google.com → 'Get API key'")
        _gemini_client = genai.Client(api_key=api_key)

    print("[Fonts] Setting up fonts...")
    _setup_fonts()

    OUTPUT_DIR.mkdir(exist_ok=True)
    sponsors = load_sponsors(EXCEL)

    if args.limit:
        sponsors = sponsors[: args.limit]

    if not args.include_no_email:
        before = len(sponsors)
        sponsors = [s for s in sponsors if s["Email"]]
        print(f"[Filter] {before - len(sponsors)} row(s) skipped (no email). "
              f"Processing {len(sponsors)}.")

    results = []
    skipped = []
    for i, sponsor in enumerate(sponsors, 1):
        company = sponsor["Company"]
        poc     = sponsor["POC"]
        email   = sponsor["Email"]
        print(f"\n[{i}/{len(sponsors)}] {company}  |  "
              f"{poc or 'no contact name'}  |  {email or 'no email'}")

        if args.use_gemini:
            print("  Researching company + generating bullets (Gemini + Google Search)...")
            bullets = generate_why_bullets(sponsor)
        else:
            bullets = sponsor["Bullets"]
            if len(bullets) < 3:
                print(f"  SKIP: Excel cols L/M/N have only {len(bullets)} bullet(s) for "
                      f"{company}. Fill them in or rerun with --use-gemini.")
                skipped.append(company)
                continue

        print(f"  {len(bullets)} bullets:")
        for b in bullets:
            print(f"    • {b}")

        print("  Filling PDF template...")
        pdf_path = fill_pdf(TEMPLATE, sponsor, bullets)
        print(f"  Saved: {pdf_path.name}")

        results.append({"ExcelRow": sponsor["ExcelRow"], "bullets": bullets})

    # Only write back to Excel when bullets were freshly generated by Gemini.
    if results and args.use_gemini:
        try:
            write_bullets_to_excel(EXCEL, results)
        except Exception as e:
            print(f"[Excel] Failed to write bullets back: {e}")

    print(f"\n{'=' * 60}")
    print(f"Done. {len(results)} deck(s) generated in {OUTPUT_DIR}/")
    if skipped:
        print(f"Skipped {len(skipped)} (missing bullets): {', '.join(skipped)}")
    print("=" * 60)


if __name__ == "__main__":
    main()
