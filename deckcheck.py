"""Structural self-check for a built academic deck.

Usage:
    python deckcheck.py deck.pptx report-dir

Reads the real pptx (not the preview images) and reports what the scoring
rubric asks about but a human eye misses: page count, template inheritance,
text running outside its box, type below a readable floor, pictures stretched
away from their native aspect ratio, shapes sitting on top of each other,
empty placeholders, missing title slots and missing page numbers. Writes
deck-audit.json next to the report and exits non-zero when a hard defect is
present.

The text-fit check is an estimate: it wraps each paragraph greedily at the
character widths stored in the XML and compares the resulting height with the
box the shape actually owns. It is deliberately slightly pessimistic, so a
clean audit means the layout should hold when rendered - but it still cannot
judge whether a number matches the paper. That needs a human or agent read
against the source.
"""
import json
import sys
from datetime import datetime, timezone
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER, MSO_SHAPE_TYPE
from pptx.oxml.ns import qn
from pptx.util import Emu

EMU_PER_INCH = 914400
EMU_PER_PT = 12700.0
MIN_TYPE_PT = 8.0
MAX_PICTURE_DISTORTION = 0.05
TOLERANCE = Emu(9525)  # 1/100 inch
LINE_FACTOR = 1.25
WIDTH_SAFETY = 1.06
OVERLAP_MIN_IN2 = 0.05
OVERLAP_MIN_SHARE = 0.03
DEFAULT_PT = 18.0


# ---------------------------------------------------------------------------
# Text metrics, mirroring slides.py so build and audit agree
# ---------------------------------------------------------------------------

def char_units(text):
    return sum(1.0 if ord(ch) > 0x2E7F else 0.52 for ch in text)


def tokens(line):
    out, buf = [], ''
    for ch in line:
        if ord(ch) > 0x2E7F:
            if buf:
                out.append(buf)
                buf = ''
            out.append(ch)
        elif ch == ' ':
            if buf:
                out.append(buf)
                buf = ''
            out.append(' ')
        else:
            buf += ch
    if buf:
        out.append(buf)
    return out


def count_lines(text, size_pt, width_pt):
    usable = max(12.0, width_pt / WIDTH_SAFETY)
    total = 0
    for para in str(text).split('\n'):
        cur, lines = 0.0, 1
        for tok in tokens(para):
            w = char_units(tok) * size_pt
            if tok == ' ':
                cur += w
                continue
            if cur == 0 or cur + w <= usable:
                cur += w
            else:
                lines += 1
                cur = w
        total += lines
    return max(1, total)


A_NS = {'a': 'http://schemas.openxmlformats.org/drawingml/2006/main'}


def _first_sz(element):
    try:
        vals = element.xpath('.//a:lstStyle/a:lvl1pPr/a:defRPr/@sz', namespaces=A_NS)
        if vals:
            return float(vals[0]) / 100.0
        vals = element.xpath('.//a:lvl1pPr/a:defRPr/@sz', namespaces=A_NS)
        if vals:
            return float(vals[0]) / 100.0
    except Exception:
        pass
    return None


def inherited_pt(shape):
    """Type size inherited from the layout placeholder and then the master style."""
    try:
        idx = shape.placeholder_format.idx
        ph_type = str(shape.placeholder_format.type)
    except Exception:
        return None
    try:
        for ph in shape.part.slide.slide_layout.placeholders:
            if ph.placeholder_format.idx == idx:
                pt = _first_sz(ph._element)
                if pt:
                    return pt
    except Exception:
        pass
    try:
        styles = shape.part.slide.slide_layout.slide_master._element.find(qn('p:txStyles'))
        if styles is not None:
            order = ('p:titleStyle',) if 'TITLE' in ph_type else ('p:bodyStyle', 'p:otherStyle')
            for tag in order:
                node = styles.find(qn(tag))
                if node is not None:
                    pt = _first_sz(node)
                    if pt:
                        return pt
    except Exception:
        pass
    return None


def shrink_autofit(shape):
    """(font scale, PowerPoint-will-shrink-later)."""
    try:
        body_pr = shape.text_frame._txBody.find(qn('a:bodyPr'))
        node = body_pr.find(qn('a:normAutofit')) if body_pr is not None else None
        if node is None:
            return 1.0, False
        scale = node.get('fontScale')
        if scale is None:
            return 1.0, True
        return int(scale) / 100000.0, False
    except Exception:
        return 1.0, False


def text_fit(shape):
    """(needed height pt, available height pt) for one text frame."""
    frame = shape.text_frame
    ml = frame.margin_left or 0
    mr = frame.margin_right or 0
    mt = frame.margin_top or 0
    mb = frame.margin_bottom or 0
    default = inherited_pt(shape) or DEFAULT_PT
    scale, pending = shrink_autofit(shape)
    if pending:
        return 0.0, 0.0
    needed = 0.0
    for paragraph in frame.paragraphs:
        sizes = [run.font.size.pt for run in paragraph.runs if run.font.size is not None]
        size = (max(sizes) if sizes else default) * scale
        mar_l = 0
        p_pr = paragraph._p.pPr
        if p_pr is not None:
            try:
                mar_l = int(p_pr.get('marL') or 0)
            except (TypeError, ValueError):
                mar_l = 0
        width_pt = max(24.0, (shape.width - ml - mr - mar_l) / EMU_PER_PT)
        needed += count_lines(paragraph.text, size, width_pt) * size * LINE_FACTOR
    available = max(0.0, (shape.height - mt - mb) / EMU_PER_PT)
    return needed, available


# ---------------------------------------------------------------------------
# Geometry
# ---------------------------------------------------------------------------

def overlap_in2(a, b):
    dx = min(a[0] + a[2], b[0] + b[2]) - max(a[0], b[0])
    dy = min(a[1] + a[3], b[1] + b[3]) - max(a[1], b[1])
    return dx * dy if dx > 0 and dy > 0 else 0.0


def shape_box(shape):
    """Box in EMU; a table is as tall as the sum of its rows, which is what renders."""
    height = shape.height or 0
    try:
        if shape.has_table:
            height = max(height, sum(row.height for row in shape.table.rows))
    except Exception:
        pass
    return (shape.left or 0, shape.top or 0, shape.width or 0, height)


def has_visible_content(shape):
    try:
        if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
            return True
        if shape.has_chart or shape.has_table:
            return True
        if shape.has_text_frame and shape.text_frame.text.strip():
            return True
    except Exception:
        return False
    return False


def explicit_fonts(presentation):
    names = set()
    for slide in presentation.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                for paragraph in shape.text_frame.paragraphs:
                    for run in paragraph.runs:
                        if run.font.name:
                            names.add(run.font.name)
            if shape.has_table:
                for row in shape.table.rows:
                    for cell in row.cells:
                        for paragraph in cell.text_frame.paragraphs:
                            for run in paragraph.runs:
                                if run.font.name:
                                    names.add(run.font.name)
    return sorted(names)


def theme_info(deck_path):
    """Major/minor theme fonts and the colour scheme, read straight from the package."""
    import zipfile
    import xml.etree.ElementTree as ET
    info = {}
    ns = {'a': 'http://schemas.openxmlformats.org/drawingml/2006/main'}
    try:
        with zipfile.ZipFile(deck_path) as package:
            parts = sorted(n for n in package.namelist() if n.startswith('ppt/theme/') and n.endswith('.xml'))
            if not parts:
                return info
            root = ET.fromstring(package.read(parts[0]))
            info['part'] = parts[0]
            for key, path in (('fonts_major', './/a:majorFont/a:latin'), ('fonts_minor', './/a:minorFont/a:latin'),
                              ('fonts_major_ea', './/a:majorFont/a:ea'), ('fonts_minor_ea', './/a:minorFont/a:ea')):
                node = root.find(path, ns)
                info[key] = node.get('typeface') if node is not None else None
            colors = {}
            scheme = root.find('.//a:clrScheme', ns)
            if scheme is not None:
                for child in scheme:
                    tag = child.tag.split('}')[-1]
                    value = None
                    for sub in child:
                        if sub.tag.endswith('}srgbClr'):
                            value = '#' + sub.get('val')
                        elif sub.tag.endswith('}sysClr'):
                            value = '#' + (sub.get('lastClr') or '')
                    if value:
                        colors[tag] = value
            info['colors'] = colors
    except Exception as exc:
        info['error'] = str(exc)
    return info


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


def audit(deck_path, report_dir, require_page_numbers=False):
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
        shapes = list(slide.shapes)
        for shape in shapes:
            left, top, box_w, box_h = shape_box(shape)
            if (left < -TOLERANCE or top < -TOLERANCE or
                    left + box_w > width + TOLERANCE or top + box_h > height + TOLERANCE):
                overflow.append(shape.name)
            if shape.has_text_frame:
                text = shape.text_frame.text.strip()
                if text:
                    sizes = [run.font.size.pt for para in shape.text_frame.paragraphs
                             for run in para.runs if run.font.size is not None]
                    if sizes:
                        smallest = min(sizes) if smallest is None else min(smallest, min(sizes))
                    needed, available = text_fit(shape)
                    if needed > available * 1.03 + 3.0:
                        hard.append(
                            'slide %d: text overflows its box in "%s" (needs ~%.0f pt, box holds %.0f pt)'
                            % (number, shape.name, needed, available)
                        )
                    texts.append({'name': shape.name, 'chars': len(text),
                                  'min_pt': min(sizes) if sizes else None,
                                  'needed_pt': round(needed, 1), 'available_pt': round(available, 1)})
            if shape.is_placeholder:
                try:
                    if shape.placeholder_format.type in (PP_PLACEHOLDER.TITLE,
                                                         PP_PLACEHOLDER.CENTER_TITLE):
                        has_title = True
                except (KeyError, ValueError):
                    pass
                if not (shape.has_text_frame and shape.text_frame.text.strip()):
                    soft.append('slide %d: empty placeholder "%s" left on the slide' % (number, shape.name))
            if shape.has_table:
                table = shape.table
                col_w = [c.width / 914400.0 for c in table.columns]
                for ri, row in enumerate(table.rows):
                    row_h = row.height / 914400.0
                    need_row = 0.0
                    for ci, cell in enumerate(row.cells):
                        sizes = [r.font.size.pt for p in cell.text_frame.paragraphs
                                 for r in p.runs if r.font.size is not None]
                        size = max(sizes) if sizes else 13.0
                        lines = count_lines(cell.text, size, max(12.0, (col_w[ci] - 0.22) * 72.0))
                        need_row = max(need_row, lines * size * LINE_FACTOR / 72.0 + 0.14)
                    if need_row > row_h + 0.08:
                        hard.append(
                            'slide %d: table row %d is too short for its text (needs ~%.2f in, row is %.2f in)'
                            % (number, ri, need_row, row_h)
                        )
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

        visible = [(s.name, shape_box(s)) for s in shapes if has_visible_content(s)]
        for i in range(len(visible)):
            for j in range(i + 1, len(visible)):
                name_a, box_a = visible[i]
                name_b, box_b = visible[j]
                area = overlap_in2(box_a, box_b) / (914400.0 ** 2)
                smaller = min(box_a[2] * box_a[3], box_b[2] * box_b[3]) / (914400.0 ** 2)
                if area > OVERLAP_MIN_IN2 and area > smaller * OVERLAP_MIN_SHARE:
                    hard.append('slide %d: "%s" overlaps "%s" by %.2f in2' % (number, name_a, name_b, area))

        if overflow:
            hard.append(f'slide {number}: {len(overflow)} shape(s) outside the canvas: {overflow[:4]}')
        if smallest is not None and smallest < MIN_TYPE_PT:
            hard.append(f'slide {number}: smallest type {smallest} pt (floor {MIN_TYPE_PT})')
        if not has_title:
            soft.append(f'slide {number}: no title placeholder')
        pages.append({'page': number, 'shapes': len(slide.shapes), 'text_runs': len(texts),
                      'min_pt': smallest, 'title_slot': has_title, 'overflow': overflow,
                      'pictures': pictures, 'texts': texts})

    notes = page_numbers_present(slides)
    expected_numbered = max(0, len(slides) - 1)  # a cover is normally left unnumbered
    if len(slides) >= 3 and notes < expected_numbered:
        message = f'page numbers found on {notes}/{len(slides)} slides'
        if require_page_numbers:
            hard.append(message)
        else:
            soft.append(message)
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
        'fonts_explicit': explicit_fonts(presentation),
        'theme': theme_info(deck_path),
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
    args = sys.argv[1:]
    require_pages = '--require-page-numbers' in args
    args = [a for a in args if a != '--require-page-numbers']
    if len(args) != 2:
        raise SystemExit('usage: python deckcheck.py deck.pptx report-dir [--require-page-numbers]')
    report = audit(args[0], args[1], require_pages)
    sys.exit(0 if report['ok'] else 1)


if __name__ == '__main__':
    main()
