#!/usr/bin/env python3
"""Example: Create a presentation from scratch with plots and notes."""

from openpptx import (
    create_presentation,
    add_title_slide,
    add_section_slide,
    add_content_slide,
    add_image_slide,
    add_two_image_slide,
    set_notes,
    renumber_all_slides,
)


def main():
    prs = create_presentation()  # 16:9 widescreen

    # Title slide
    slide = add_title_slide(
        prs,
        title="Proteomics Analysis Results",
        subtitle="GO Enrichment & Pathway Analysis",
        author="Your Name",
        date="2026-03-14",
    )
    set_notes(slide, "Welcome everyone. Today I'll present our proteomics findings.")

    # Section divider
    slide = add_section_slide(prs, "Results", "Volcano Plots & Heatmaps")
    set_notes(slide, "Let's move to the results section.")

    # Content slide
    slide = add_content_slide(
        prs,
        title="Key Findings",
        bullets=[
            "46 differentially expressed proteins identified",
            "All 46 DEPs are down-regulated in the disease group",
            "GO enrichment reveals immune and ECM pathways",
            "Cross-validated with two independent tools (R + Python)",
        ],
    )
    set_notes(slide, "Here are our four main findings from this analysis.")

    # Image slides (uncomment with real paths)
    # add_image_slide(prs, "Volcano Plot", "volcano.png",
    #                 notes="This volcano plot shows...")
    # add_two_image_slide(prs, "PCA & UMAP", "pca.png", "umap.png",
    #                     label_left="PCA", label_right="UMAP",
    #                     notes="Comparing linear vs non-linear...")

    # Page numbers
    renumber_all_slides(prs, start=1, skip_first=True)

    prs.save("presentation.pptx")
    print("Saved: presentation.pptx")


if __name__ == "__main__":
    main()
