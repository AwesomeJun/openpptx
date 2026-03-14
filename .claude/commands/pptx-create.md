---
description: Create a new PowerPoint presentation from data, images, or outline
---

# PPTX Creator

Create a new PowerPoint presentation from scratch based on user input.

## Input modes

1. **From outline** — User provides a text outline or bullet points
2. **From images** — User provides a directory of images/plots to arrange into slides
3. **From data** — User provides data files; generate plots and build slides around them
4. **From existing** — User provides a base PPTX to extend with new slides

## Slide types

Use these helper functions to create consistent slides:

```python
from openpptx.helpers import (
    create_presentation,
    add_title_slide,
    add_section_slide,
    add_content_slide,
    add_image_slide,
    add_two_image_slide,
    add_stats_slide,
    set_notes,
    add_page_number,
)
```

### Title slide
```python
add_title_slide(prs, title, subtitle, author="", date="")
```

### Section divider
```python
add_section_slide(prs, title, subtitle="")
```

### Content slide (text)
```python
add_content_slide(prs, title, bullets=["point 1", "point 2"])
```

### Image slide (1 or 2 images)
```python
add_image_slide(prs, title, image_path, notes="")
add_two_image_slide(prs, title, img_left, img_right,
                    label_left="", label_right="", notes="")
```

## Style defaults
- Slide size: widescreen 13.33" x 7.5" (standard 16:9)
- Background: white with light accent bar
- Title: 18-24pt bold
- Body: 12-14pt
- Page numbers: bottom-right, 10pt gray

## Workflow
1. Understand the user's content and purpose
2. Propose a slide outline (titles + content summary)
3. After user approval, generate the PPTX
4. Add speaker notes to all slides
5. Add sequential page numbers
6. Save and report file path

$ARGUMENTS
