#!/usr/bin/env python3
"""Example: Review a PPTX, fix issues, add notes, save as new version.

This demonstrates the typical workflow used to evolve a presentation
through multiple versions (v1 → v2 → ... → v6) with Claude Code.
"""

from pptx import Presentation

from openpptx import (
    audit_presentation,
    replace_slide_text,
    replace_in_notes,
    set_notes,
    renumber_all_slides,
)


def main():
    # ── 1. Load & audit ──────────────────────────────────────────────
    prs = Presentation("input.pptx")
    report = audit_presentation(prs)

    print(f"Slides: {len(report['slides'])}")
    print(f"Issues: {len(report['issues'])}")
    for issue in report["issues"]:
        icon = {"critical": "🔴", "medium": "🟡", "minor": "🟢"}[issue["severity"]]
        print(f"  {icon} Slide {issue['slide']}: {issue['message']}")

    # ── 2. Fix text errors across all slides ─────────────────────────
    for slide in prs.slides:
        replace_slide_text(slide, "old incorrect text", "corrected text")
        replace_in_notes(slide, "old incorrect text", "corrected text")

    # ── 3. Add speaker notes to slides that lack them ────────────────
    for info in report["slides"]:
        if not info["has_notes"] and info["title"]:
            slide = prs.slides[info["index"]]
            set_notes(slide, f"[Speaker notes for: {info['title']}]")

    # ── 4. Fix page numbers ──────────────────────────────────────────
    renumber_all_slides(prs, start=1, skip_first=True)

    # ── 5. Save ──────────────────────────────────────────────────────
    prs.save("output_fixed.pptx")
    print("Saved: output_fixed.pptx")


if __name__ == "__main__":
    main()
