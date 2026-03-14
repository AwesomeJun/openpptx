---
description: Edit PowerPoint (.pptx) content — fix text, notes, page numbers, slides
---

# PPTX Edit

Edit the PowerPoint file based on user instructions. Always read the file first before making changes. Save to a new filename (e.g., `_v2.pptx`) unless user says otherwise.

## Capabilities

Use the `openpptx` helper library when available (`from openpptx import helpers`). Otherwise, use inline python-pptx code with the patterns below.

### 1. Text replacement
Find and replace text across all slides (shapes + speaker notes):

```python
from openpptx.helpers import replace_slide_text, replace_in_notes

for slide in prs.slides:
    replace_slide_text(slide, old_text, new_text)
    replace_in_notes(slide, old_text, new_text)
```

### 2. Speaker notes (3-layer fallback)
Some PPTX files have broken notes placeholders. Always use the robust setter:

```python
from openpptx.helpers import set_notes
set_notes(slide, "Speaker notes text here")
```

This handles: (1) notes_text_frame, (2) placeholder idx=1, (3) XML sp injection.

### 3. Page numbering
Add or update sequential page numbers:

```python
from openpptx.helpers import update_page_number, add_page_number

for idx in range(1, len(prs.slides)):
    slide = prs.slides[idx]
    if not update_page_number(slide, idx):
        add_page_number(slide, str(idx))
```

### 4. Slide reordering
Move slides using XML manipulation:

```python
from openpptx.helpers import move_slide

move_slide(prs, from_index=5, to_index=2)
```

### 5. Delete orphan slides
Remove slides that have no text and no notes (images only):

```python
from openpptx.helpers import delete_slide

delete_slide(prs, slide_index)  # 0-based index
```

## Workflow
1. Read the PPTX and show current state
2. Confirm changes with the user
3. Apply changes
4. Verify the result
5. Save to new file

$ARGUMENTS
