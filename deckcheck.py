"""Structural self-check for a built academic deck.

Usage:
    python deckcheck.py deck.pptx report-dir

Reads the real pptx (not the preview images) and reports what the scoring
rubric asks about but a human eye misses: page count, template inheritance,
text that runs outside the canvas, type below a readable floor, pictures
stretched away from their native aspect ratio, missing title slots and missing
page numbers. Writes deck-audit.json next to the report and exits non-zero when
a hard defect is present.

This is a structural check. It cannot judge whether a number matches the paper;
that still needs a human or agent read against the source.
"""
import json
import sys
from datetime import datetime, timezone
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER, MSO_SHAPE_TYPE
from pptx.util import Emu

EMU_PER_INCH = 914400
MIN_TYPE_PT = 8.0
MAX_PICTURE_DISTORTION = 0.05
TOLERANCE = Emu(9525)  # 1/100 inch


def page_numbers_present(slides):
    found = 0
    for slide in slides:
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue
            text = shape.text_frame.text.strip()
            if text.isdigit() and len(text) <= 3:
                found += 1
                break
    return found


def audit(deck_path, report_dir):
    deck_path = Path(deck_path)
    report_dir = Path(report_dir)
    report_dir.mkdir(parents=True, exist_ok=True)
    presentation = Presentation(deck_path)
    width, height = presentation.slide_width, presentation.slide_height
    slides = list(presentation.slides)
    hard, soft, pages = [], [], []

    for number, slide in enumerate(slides, 1):
        overflow, pictures, texts = [], [], []
        smallest = None
        has_title = False
        for shape in slide.shapes:
            left = shape.left or 0
            top = shape.top or 0
            box_w = shape.width or 0
            box_h = shape.height or 0
            if (left < -TOLERANCE or top < -TOLERANCE or
                    left + box_w > width + TOLERANCE or top + box_h > height + TOLERANCE):
                overflow.append(shape.name)
            if shape.has_text_frame and shape.text_frame.text.strip():
                sizes = [run.font.size.pt for para in shape.text_frame.paragraphs
                         for run in para.runs if run.font.size is not None]
                if sizes:
                    smallest = min(sizes) if smallest is None else min(smallest, min(sizes))
                texts.append({'name': shape.name, 'chars': len(shape.text_frame.text.strip()),
                              'min_pt': min(sizes) if sizes else None})
            if shape.is_placeholder:
                try:
                    if shape.placeholder_format.type in (PP_PLACEHOLDER.TITLE,
                                                         PP_PLACEHOLDER.CENTER_TITLE):
                        has_title = True
                except (KeyError, ValueError):
                    pass
            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                try:
                    native_w, native_h = shape.image.size
                    if native_h and shape.height:
                        native = native_w / native_h
                        shown = shape.width / shape.height
                        distortion = abs(shown - native) / native
                        pictures.append({'name': shape.name, 'distortion': round(distortion, 4)})
                        if distortion > MAX_PICTURE_DISTORTION:
                            hard.append(f'slide {number}: picture "{shape.name}" stretched {distortion:.1%}')
                except (AttributeError, ValueError):
                    pass
        if overflow:
            hard.append(f'slide {number}: {len(overflow)} shape(s) outside the canvas: {overflow[:4]}')
        if smallest is not None and smallest < MIN_TYPE_PT:
            hard.append(f'slide {number}: smallest type {smallest} pt (floor {MIN_TYPE_PT})')
        if not has_title:
            soft.append(f'slide {number}: no title placeholder')
        pages.append({'page': number, 'shapes': len(slide.shapes), 'text_runs': len(texts),
                      'min_pt': smallest, 'title_slot': has_title, 'overflow': overflow,
                      'pictures': pictures})

    notes = page_numbers_present(slides)
    if len(slides) >= 3 and notes < len(slides) - 1:
        soft.append(f'page numbers found on {notes}/{len(slides)} slides')
    if len(slides) == 0:
        hard.append('deck has no slides')

    report = {
        'deck': str(deck_path),
        'checked_at': datetime.now(timezone.utc).isoformat(timespec='seconds'),
        'slides': len(slides),
        'size_inch': [round(width / EMU_PER_INCH, 2), round(height / EMU_PER_INCH, 2)],
        'masters': len(presentation.slide_masters),
        'layout_count': sum(len(master.slide_layouts) for master in presentation.slide_masters),
        'page_number_slides': notes,
        'hard_defects': hard,
        'warnings': soft,
        'ok': not hard,
        'pages': pages,
    }
    out = report_dir / 'deck-audit.json'
    out.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')
    print(json.dumps({'ok': report['ok'], 'slides': len(slides),
                      'hard_defects': hard, 'warnings': soft}, ensure_ascii=False, indent=2))
    return report


def main():
    if len(sys.argv) != 3:
        raise SystemExit('usage: python deckcheck.py deck.pptx report-dir')
    report = audit(sys.argv[1], sys.argv[2])
    sys.exit(0 if report['ok'] else 1)


if __name__ == '__main__':
    main()
