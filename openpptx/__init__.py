"""openpptx — Python helpers for PowerPoint manipulation with Claude Code."""

__version__ = "0.1.0"

from openpptx.helpers import (
    set_notes,
    get_notes,
    replace_slide_text,
    replace_in_notes,
    add_page_number,
    update_page_number,
    renumber_all_slides,
    move_slide,
    delete_slide,
    create_presentation,
    add_title_slide,
    add_section_slide,
    add_content_slide,
    add_image_slide,
    add_two_image_slide,
    extract_slide_info,
    audit_presentation,
)
