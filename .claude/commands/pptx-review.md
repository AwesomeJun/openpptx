---
description: Review and audit a PowerPoint (.pptx) file for issues
---

# PPTX Review & Audit

Review the PowerPoint file at the path provided by the user. If no path is given, ask for one.

## Steps

1. **Load the PPTX** using `python-pptx`. Print total slide count.

2. **Extract slide inventory** — For each slide, report:
   - Slide number
   - Title (first non-empty text)
   - Image count
   - Whether speaker notes exist (and their length)
   - Page number text if present

3. **Scan for common issues:**

   **Content issues:**
   - Inconsistent terminology (e.g., same concept described differently across slides)
   - Empty text shapes or placeholder text still present
   - Duplicate slides (same images + same text)

   **Structure issues:**
   - Slides without speaker notes
   - Orphan slides at the end (images only, no title/text/notes)
   - Page number gaps, duplicates, or missing numbers
   - Section divider slides without notes

   **Formatting issues:**
   - Slides with no images where images are expected
   - Text that appears to be slide numbers vs actual content

4. **Output a structured report** with severity levels:
   - 🔴 Critical — factual errors, contradictions
   - 🟡 Medium — missing notes, orphan slides, numbering issues
   - 🟢 Minor — typos, formatting inconsistencies

## Python template

```python
from pptx import Presentation
from pptx.util import Emu

prs = Presentation(PPTX_PATH)

for i, slide in enumerate(prs.slides, 1):
    texts, imgs = [], 0
    page_num = None
    for shape in slide.shapes:
        if shape.has_text_frame:
            for para in shape.text_frame.paragraphs:
                t = para.text.strip()
                if t:
                    if t.isdigit() and len(t) <= 3:
                        page_num = t
                    else:
                        texts.append(t)
        if shape.shape_type == 13:
            imgs += 1
    has_notes = (slide.has_notes_slide and
                 slide.notes_slide.notes_text_frame and
                 slide.notes_slide.notes_text_frame.text.strip())
    # Report per slide...
```

$ARGUMENTS
