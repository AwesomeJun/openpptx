---
description: Generate or update speaker notes for PowerPoint slides
---

# PPTX Speaker Notes Generator

Generate speaker notes for slides in a PowerPoint file. Notes are written as a presentation script — suitable for reading aloud during a talk.

## Instructions

1. **Read the PPTX** — extract all slide text and images to understand content.

2. **Identify slides without notes** (or with insufficient notes).

3. **Generate notes** following these principles:
   - **Conversational tone** — written to be spoken aloud, not read silently
   - **B2 English level** — clear, not overly complex vocabulary (unless user specifies otherwise)
   - **Content-aware** — reference specific data, numbers, and findings shown on the slide
   - **Transition phrases** — connect to previous and next slides naturally
   - **Duration target** — ~1-2 minutes of speaking per slide (~150-300 words)

4. **Handle technical slides** specially:
   - Statistics/methods slides: explain the "why" not just the "what"
   - Data visualization slides: guide the audience through what to look at
   - Results slides: highlight the key takeaway first, then details
   - Section dividers: brief transition (2-3 sentences)

5. **Use robust notes insertion** — some PPTX files have broken note placeholders:

```python
from openpptx.helpers import set_notes
set_notes(slide, notes_text)
```

## Output format

For each slide, show:
```
--- Slide N: [Title] ---
[Generated notes]
```

Then ask user to confirm before writing to the PPTX.

## Options
- Language: default English B2, can be changed (e.g., Korean, Japanese)
- Length: "brief" (3-5 sentences), "standard" (1-2 min), "detailed" (2-3 min)
- Style: "academic", "casual", "clinical"

$ARGUMENTS
