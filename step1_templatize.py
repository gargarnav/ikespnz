#!/usr/bin/env python3
"""
Step 1: Analyze PITCHDECK.pptx and insert {{PLACEHOLDER}} tags.

Replaces every sponsor-specific text element with a placeholder tag,
preserving all original font/size/color/bold formatting exactly.
Saves PITCHDECK_TEMPLATE.pptx and prints a verification report.
"""

import os
import sys
from pptx import Presentation

PPTX_INPUT = os.path.expanduser("~/Downloads/Copy of  PITCHDECK.pptx")
PPTX_OUTPUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "PITCHDECK_TEMPLATE.pptx")

COMPANY_PH     = "{{COMPANY}}"
WHY_TITLE_PH   = f"WHY {COMPANY_PH}"
WHY_BULLETS    = ["{{WHY_BULLET_1}}", "{{WHY_BULLET_2}}", "{{WHY_BULLET_3}}"]


def all_shapes(shapes):
    """Recursively yield shapes, entering groups."""
    for shape in shapes:
        yield shape
        if shape.shape_type == 6:  # MSO_SHAPE_TYPE.GROUP
            yield from all_shapes(shape.shapes)


def replace_run(run, new_text, report, slide_num, shape_name, context):
    old = run.text
    run.text = new_text
    report.append(dict(slide=slide_num, shape=shape_name, context=context, old=old, new=new_text))


def main():
    if not os.path.exists(PPTX_INPUT):
        sys.exit(f"ERROR: Cannot find input file:\n  {PPTX_INPUT}")

    prs = Presentation(PPTX_INPUT)
    report = []

    for slide_num, slide in enumerate(prs.slides, 1):
        for shape in all_shapes(slide.shapes):
            if not shape.has_text_frame:
                continue

            tf   = shape.text_frame
            name = shape.name
            full = tf.text.strip()

            # ── WHY slide title: "WHY FOURIER" → "WHY {{COMPANY}}" ────────────
            if full == "WHY FOURIER":
                run = tf.paragraphs[0].runs[0]
                replace_run(run, WHY_TITLE_PH, report, slide_num, name, "WHY slide title")
                continue

            # ── Sponsor pill on every slide: single para "Fourier" → {{COMPANY}}
            if full == "Fourier" and len(tf.paragraphs) == 1 and tf.paragraphs[0].runs:
                run = tf.paragraphs[0].runs[0]
                replace_run(run, COMPANY_PH, report, slide_num, name, "Sponsor name pill")
                continue

            # ── WHY body bullets (slide 6, 3 paragraphs starting with Fellow BITSian)
            if slide_num == 6 and "Fellow BITSian" in full:
                for p_idx, para in enumerate(tf.paragraphs):
                    if p_idx < len(WHY_BULLETS) and para.runs:
                        replace_run(
                            para.runs[0],
                            WHY_BULLETS[p_idx],
                            report, slide_num, name,
                            f"WHY body bullet {p_idx + 1}"
                        )
                continue

    prs.save(PPTX_OUTPUT)

    # ── Print report ────────────────────────────────────────────────────────────
    print("=" * 72)
    print("  PLACEHOLDER INSERTION REPORT")
    print("=" * 72)
    print(f"  Input : {PPTX_INPUT}")
    print(f"  Output: {PPTX_OUTPUT}")
    print(f"  Total replacements: {len(report)}")
    print()

    for item in report:
        print(f"  Slide {item['slide']:2d}  |  {item['shape']:<22}  |  {item['context']}")
        print(f"           OLD: \"{item['old']}\"")
        print(f"           NEW: \"{item['new']}\"")
        print()

    company_count = sum(1 for r in report if COMPANY_PH in r["new"])
    bullet_count  = sum(1 for r in report if "WHY_BULLET" in r["new"])
    slides_with_company = sorted(set(r["slide"] for r in report if COMPANY_PH in r["new"]))

    print("=" * 72)
    print("  SUMMARY")
    print(f"  {{{{COMPANY}}}}     : {company_count} occurrences on slides {slides_with_company}")
    print(f"  WHY body bullets : {bullet_count} paragraphs on slide 6")
    print()
    print("  Verify the above, then run batch_pipeline.py to generate all decks.")
    print("=" * 72)


if __name__ == "__main__":
    main()
