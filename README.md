# openpptx

Python helpers + Claude Code skills for PowerPoint (.pptx) manipulation.

Born from real-world scientific presentation workflows — reviewing, editing, creating data-driven slides, and generating speaker notes with AI assistance.

## Features

**Python Library** (`openpptx`)
- **Robust speaker notes** — 3-layer fallback handles broken PPTX templates where `notes_text_frame` returns `None`
- **Text replacement** — find/replace across all slides and speaker notes
- **Page numbering** — add, update, or renumber all slides sequentially
- **Slide manipulation** — reorder and delete slides via XML
- **Presentation creation** — title slides, section dividers, image layouts, content slides
- **Audit** — scan for missing notes, orphan slides, numbering issues

**Claude Code Skills** (`.claude/commands/`)
- `/pptx-review` — Audit a PPTX for issues (missing notes, duplicates, errors)
- `/pptx-edit` — Fix text, notes, page numbers, and structure
- `/pptx-notes` — Generate speaker notes for all slides
- `/pptx-create` — Create a new presentation from outline, images, or data

## Install

```bash
pip install -e .
```

For plot generation support:
```bash
pip install -e ".[plots]"
```

## Quick Start

### Review a presentation
```python
from pptx import Presentation
from openpptx import audit_presentation

prs = Presentation("talk.pptx")
report = audit_presentation(prs)

for issue in report["issues"]:
    print(f"Slide {issue['slide']}: {issue['message']}")
```

### Fix speaker notes on broken templates
```python
from openpptx import set_notes

# Works even when notes_text_frame is None
set_notes(slide, "These are my speaker notes")
```

### Create a presentation
```python
from openpptx import (
    create_presentation,
    add_title_slide,
    add_image_slide,
    renumber_all_slides,
    set_notes,
)

prs = create_presentation()
slide = add_title_slide(prs, "My Talk", subtitle="Subtitle here")
set_notes(slide, "Welcome everyone.")

add_image_slide(prs, "Results", "plot.png", notes="Here we see...")
renumber_all_slides(prs)
prs.save("output.pptx")
```

### Use with Claude Code

Copy the `.claude/commands/` directory to your project:

```bash
cp -r .claude/commands/ /your/project/.claude/commands/
```

Then use the slash commands in Claude Code:
```
/pptx-review path/to/presentation.pptx
/pptx-notes path/to/presentation.pptx
/pptx-edit path/to/presentation.pptx "fix all typos"
```

## Why this exists

`python-pptx` is excellent but has gaps in real-world editing workflows:

1. **Notes placeholders break** when slides are copied between templates or edited in PowerPoint. `set_notes()` handles this with XML-level fallback.

2. **No slide reorder API** — `move_slide()` manipulates `<p:sldIdLst>` XML directly.

3. **Repetitive audit patterns** — checking every presentation for missing notes, broken numbering, orphan slides. `audit_presentation()` automates this.

4. **AI-assisted content** — Claude Code skills provide structured prompts for generating speaker notes, reviewing content, and creating slides.

## API Reference

| Function | Description |
|----------|-------------|
| `set_notes(slide, text)` | Set speaker notes (3-layer fallback) |
| `get_notes(slide)` | Extract speaker notes text |
| `replace_slide_text(slide, old, new)` | Replace text in slide shapes |
| `replace_in_notes(slide, old, new)` | Replace text in speaker notes |
| `add_page_number(slide, num)` | Add page number text box |
| `update_page_number(slide, num)` | Update existing page number |
| `renumber_all_slides(prs)` | Sequential numbering for all slides |
| `move_slide(prs, from_idx, to_idx)` | Reorder slides |
| `delete_slide(prs, idx)` | Remove a slide |
| `create_presentation()` | New blank 16:9 presentation |
| `add_title_slide(prs, ...)` | Title slide with subtitle/author/date |
| `add_section_slide(prs, ...)` | Section divider slide |
| `add_content_slide(prs, ...)` | Bullet-point content slide |
| `add_image_slide(prs, ...)` | Single image slide |
| `add_two_image_slide(prs, ...)` | Side-by-side image slide |
| `audit_presentation(prs)` | Full audit with issue report |

## License

MIT
