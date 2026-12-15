"""Build or revise native PowerPoint slides from a short evidence plan.

Usage: python slides.py inspect TEMPLATE.pptx OUT.json
       python slides.py build PLAN.json OUT.pptx [--template TEMPLATE.pptx]
       python slides.py revise START.pptx EDITS.json OUT.pptx
       python slides.py render PRESENTATION.pptx OUT_DIR
Requires python-pptx; render uses LibreOffice or Microsoft PowerPoint.
"""
import argparse
import hashlib
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
from copy import deepcopy

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

EMU_PER_PT = 12700.0
LINE_FACTOR = 1.25
WIDTH_SAFETY = 1.06
VISUAL_TYPES = ('image', 'table', 'bar', 'line')


def digest(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


# ---------------------------------------------------------------------------
# Text metrics: enough to keep type inside the box it was given
# ---------------------------------------------------------------------------

def char_units(text):
    """Approximate advance width in em: CJK/full-width glyphs are 1 em, Latin ~0.52."""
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
    """Greedy wrap estimate; erring on the side of more lines is intentional."""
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


def text_height_pt(text, size_pt, width_pt):
    return count_lines(text, size_pt, width_pt) * size_pt * LINE_FACTOR


def usable_box(shape, pad_in=0.0):
    """(width, height) of the text area in EMU, after insets and optional bullet pad."""
    frame = shape.text_frame
    w = (shape.width or 0) - (frame.margin_left or 0) - (frame.margin_right or 0) - Inches(pad_in)
    h = (shape.height or 0) - (frame.margin_top or 0) - (frame.margin_bottom or 0)
    return max(w, Inches(1.0)), max(h, Inches(0.2))


def fit_size(text, box_w, box_h, start, minimum):
    """Largest size <= start that keeps `text` inside box_w x box_h (EMU)."""
    width_pt = box_w / EMU_PER_PT
    height_pt = box_h / EMU_PER_PT
    size = float(start)
    while size > minimum:
        if text_height_pt(text, size, width_pt) <= height_pt:
            break
        size -= 1.0
    return max(float(minimum), size)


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


def inherited_pt(shape, default):
    """Type size the shape inherits from its layout placeholder, then the master style."""
    try:
        idx = shape.placeholder_format.idx
        ph_type = str(shape.placeholder_format.type)
    except Exception:
        return default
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
    return default


# ---------------------------------------------------------------------------
# Geometry guards: nothing may land on top of existing content
# ---------------------------------------------------------------------------

def shape_box(shape):
    return (shape.left / 914400.0, shape.top / 914400.0, shape.width / 914400.0, shape.height / 914400.0)


def overlap_area(a, b):
    dx = min(a[0] + a[2], b[0] + b[2]) - max(a[0], b[0])
    dy = min(a[1] + a[3], b[1] + b[3]) - max(a[1], b[1])
    return dx * dy if dx > 0 and dy > 0 else 0.0


def has_visible_content(shape):
    if shape.width is None or shape.height is None:
        return False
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


def occupied_boxes(slide):
    return [shape_box(s) for s in slide.shapes if has_visible_content(s)]


def _is_free(box, occupied, gap=0.0):
    grown = (box[0] - gap, box[1] - gap, box[2] + 2 * gap, box[3] + 2 * gap)
    return all(overlap_area(grown, other) <= 1e-4 for other in occupied)


def resolve_box(box, occupied, slide_w, slide_h, gap=0.10):
    """Keep the requested box when it is free; otherwise slide it to the nearest free spot."""
    if _is_free(box, occupied):
        return box, None
    x, y, w, h = box
    step = 0.25
    best = None
    i_max = int(max(0.0, slide_w - w) / step)
    j_max = int(max(0.0, slide_h - h) / step)
    for i in range(i_max + 1):
        cx = min(i * step, max(0.0, slide_w - w))
        for j in range(j_max + 1):
            cy = min(j * step, max(0.0, slide_h - h))
            cand = (cx, cy, w, h)
            if not _is_free(cand, occupied, gap):
                continue
            dist = (cx - x) ** 2 + (cy - y) ** 2
            if best is None or dist < best[0]:
                best = (dist, cand)
    if best is None:
        raise ValueError(
            'No free position for the visual: the requested box %s collides with existing content '
            'and no non-overlapping position fits on the slide. Resize the visual or shorten the slide text.'
            % (list(round(v, 2) for v in box),)
        )
    return best[1], 'moved visual from %s to %s to avoid overlapping existing content' % (
        [round(v, 2) for v in box], [round(v, 2) for v in best[1]])


def drop_empty_placeholders(slide):
    """Template layouts may inject extra empty placeholders; they show prompts when edited."""
    removed = []
    for shape in list(slide.placeholders):
        try:
            if not shape.has_text_frame:
                continue
            if shape.text_frame.text.strip():
                continue
            removed.append(shape.name)
            shape._element.getparent().remove(shape._element)
        except Exception:
            continue
    return removed


# ---------------------------------------------------------------------------
# Commands
# ---------------------------------------------------------------------------

def inspect(path, out):
    deck = open_deck(path, 'pptx')
    report = {'source_sha256': digest(path), 'slide_size_inches': [deck.slide_width / 914400, deck.slide_height / 914400],
              'masters': len(deck.slide_masters), 'layouts': [], 'slides': []}
    for index, layout in enumerate(deck.slide_layouts):
        report['layouts'].append({'index': index, 'name': layout.name,
                                  'placeholders': [{'idx': p.placeholder_format.idx, 'name': p.name, 'type': str(p.placeholder_format.type),
                                                    'box': [round(v / 914400, 2) for v in (p.left, p.top, p.width, p.height)]}
                                                   for p in layout.placeholders]})
    for number, slide in enumerate(deck.slides, 1):
        report['slides'].append({'page': number, 'layout': slide.slide_layout.name,
                                 'notes': slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else '',
                                 'shapes': [shape_record(i, shape) for i, shape in enumerate(slide.shapes)]})
    Path(out).write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')
    print(json.dumps({'layouts': len(report['layouts']), 'slides': len(report['slides'])}))


def shape_record(index, shape):
    result = {'index': index, 'name': shape.name, 'type': str(shape.shape_type),
              'box': [round(v / 914400, 3) for v in (shape.left, shape.top, shape.width, shape.height)]}
    if shape.has_text_frame:
        result['text'] = shape.text
        result['runs'] = [{'text': r.text, 'font': r.font.name, 'size': r.font.size.pt if r.font.size else None,
                           'bold': r.font.bold} for p in shape.text_frame.paragraphs for r in p.runs]
    if shape.has_table:
        result['rows'] = [[c.text for c in row.cells] for row in shape.table.rows]
    if shape.has_chart:
        result['chart_type'] = str(shape.chart.chart_type)
        try:
            result['categories'] = [c.label for c in shape.chart.plots[0].categories]
            result['series'] = [{'name': s.name, 'values': list(s.values)} for s in shape.chart.series]
        except (AttributeError, IndexError, TypeError):
            result['chart_data'] = 'not available through python-pptx'
    if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
        result['children'] = [shape_record(i, s) for i, s in enumerate(shape.shapes)]
    return result


def blank_layout(deck):
    for layout in deck.slide_layouts:
        if 'blank' in layout.name.lower():
            return layout
    return deck.slide_layouts[-1]


def clear_example_slides(deck):
    for slide_id in list(deck.slides._sldIdLst):
        deck.part.drop_rel(slide_id.rId)
        deck.slides._sldIdLst.remove(slide_id)


def write_text(box, text, size=None, bold=None, color=None):
    frame = box.text_frame
    first = frame.paragraphs[0]
    paragraph_style = deepcopy(first._p.pPr)
    run_style = deepcopy(first.runs[0]._r.rPr) if first.runs else None
    frame.clear()
    frame.word_wrap = True
    for index, line in enumerate(str(text).split('\n')):
        p = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        if paragraph_style is not None and index:
            p._p.insert(0, deepcopy(paragraph_style))
        p.text = line
        for run in p.runs:
            if run_style is not None:
                run._r.insert(0, deepcopy(run_style))
            if size is not None:
                run.font.size = Pt(size)
            if bold is not None:
                run.font.bold = bold
            if color:
                run.font.color.rgb = RGBColor(*color)


def find_placeholder(slide, kind):
    candidates = []
    for shape in slide.placeholders:
        typ = str(shape.placeholder_format.type)
        if kind == 'title' and ('TITLE' in typ or 'CENTER_TITLE' in typ):
            candidates.append(shape)
        if kind == 'body' and any(t in typ for t in ('BODY', 'OBJECT', 'CONTENT', 'TEXT')):
            candidates.append(shape)
        if kind == 'subtitle' and 'SUBTITLE' in typ:
            candidates.append(shape)
    return max(candidates, key=lambda shape: shape.width * shape.height) if candidates else None


def add_chart(slide, visual, x, y, w, h):
    data = CategoryChartData()
    data.categories = visual['categories']
    for series in visual['series']:
        data.add_series(series['name'], series['values'])
    kind = XL_CHART_TYPE.COLUMN_CLUSTERED if visual.get('type') == 'bar' else XL_CHART_TYPE.LINE_MARKERS
    chart = slide.shapes.add_chart(kind, x, y, w, h, data).chart
    chart.has_legend = len(visual['series']) > 1
    chart.value_axis.has_major_gridlines = True


def table_layout(rows, box_w_in):
    """Per-row heights (inches) a PowerPoint table needs, so rows are not auto-grown later."""
    ncols = max(len(r) for r in rows)
    col_w = box_w_in / float(ncols)
    heights = []
    for ri, row in enumerate(rows):
        size = 15.0 if ri == 0 else 13.0
        need = 0.0
        for ci in range(ncols):
            text = str(row[ci]) if ci < len(row) else ''
            usable_pt = max(12.0, (col_w - 0.22) * 72.0)
            lines = count_lines(text, size, usable_pt)
            need = max(need, lines * size * LINE_FACTOR / 72.0 + 0.14)
        heights.append(max(0.30, need))
    return heights


def add_visual(slide, visual, base, canvas, occupied, slide_w, slide_h):
    """Place a visual inside `canvas`, sliding it clear of existing content when needed.

    Returns (final_box_inches, warnings). Raises when there is no free position at all.
    """
    x, y, w, h = [Inches(v) for v in canvas]
    if w <= 0 or h <= 0 or x < 0 or y < 0:
        raise ValueError('Visual box must have a positive size and nonnegative origin.')
    warnings = []
    kind = visual['type']
    table_heights = None
    if kind == 'image':
        path = (base / visual['path']).resolve()
        if not path.is_file():
            raise FileNotFoundError(
                'image not found: %s (resolved relative to %s); fix "path" or add the file' % (path, base))
        from PIL import Image
        with Image.open(path) as image:
            ratio = image.width / image.height
        if w / h > ratio:
            x += int((w - h * ratio) / 2)
            w = int(h * ratio)
        else:
            y += int((h - w / ratio) / 2)
            h = int(w / ratio)
    elif kind == 'table':
        # PowerPoint grows a table's rows to fit their text, so size the box to what the
        # rows actually need before looking for a free position; a nominal 1.2 in table
        # box would silently render 1.56 in tall and clip at the canvas edge.
        table_heights = table_layout(visual['rows'], w / 914400.0)
        needed = sum(table_heights)
        if needed > h / 914400.0:
            h = Inches(needed)
    box = [x / 914400.0, y / 914400.0, w / 914400.0, h / 914400.0]
    box, moved = resolve_box(box, occupied, slide_w, slide_h)
    if moved:
        warnings.append(moved)
    X, Y, Wv, Hv = [Inches(v) for v in box]
    if kind == 'image':
        slide.shapes.add_picture(str(path), X, Y, width=Wv, height=Hv)
    elif kind == 'table':
        rows = visual['rows']
        frame = slide.shapes.add_table(len(rows), max(map(len, rows)), X, Y, Wv, Hv)
        table = frame.table
        for ri, row in enumerate(rows):
            table.rows[ri].height = Inches(table_heights[ri])
            for ci, value in enumerate(row):
                cell = table.cell(ri, ci)
                cell.text = str(value)
                for p in cell.text_frame.paragraphs:
                    for run in p.runs:
                        run.font.size = Pt(15 if ri == 0 else 13)
                        run.font.bold = ri == 0
        frame.height = Inches(sum(table_heights))
    elif kind in {'bar', 'line'}:
        add_chart(slide, visual, X, Y, Wv, Hv)
    else:
        raise ValueError('unsupported visual type %r; allowed: %s' % (visual['type'], ', '.join(VISUAL_TYPES)))
    return [round(v, 3) for v in box], warnings


def choose_layout(deck, page):
    if 'layout_index' in page:
        return deck.slide_layouts[int(page['layout_index'])]
    role = page.get('role', 'body').lower()
    words = ('title', 'cover') if role in {'cover', 'title'} else ('two content', 'picture') if page.get('visual') else ('title and content', 'content')
    for word in words:
        for layout in deck.slide_layouts:
            if word in layout.name.lower():
                return layout
    return blank_layout(deck)


def make_notes(page):
    evidence = ', '.join(str(e) for e in page.get('evidence', []))
    parts = [page.get('notes', ''), 'Sources: ' + evidence if evidence else '',
             'Transition: ' + page.get('transition', '') if page.get('transition') else '']
    return '\n'.join(p for p in parts if p)


def replace_in_frame(frame, before, after):
    """Replace one paragraph-local match, retaining unrelated runs and formatting."""
    if not before:
        raise ValueError('Text selector cannot be empty.')
    hits = []
    for paragraph in frame.paragraphs:
        runs = paragraph.runs
        original = ''.join(run.text for run in runs)
        start = original.find(before)
        if start >= 0:
            hits.append((runs, start, start + len(before), original.count(before)))
    if len(hits) != 1 or hits[0][3] != 1:
        raise ValueError('Text selector must occur once within one paragraph.')
    runs, start, end, _ = hits[0]
    position = 0
    inserted = False
    for run in runs:
        old = run.text
        run_start, run_end = position, position + len(old)
        position = run_end
        if run_end <= start or run_start >= end:
            continue
        left = old[:max(0, start - run_start)]
        right = old[max(0, end - run_start):] if run_end >= end else ''
        run.text = left + (after if not inserted else '') + right
        inserted = True
    if not inserted:
        raise ValueError('Unable to replace selector.')


def open_deck(path, what='deck'):
    p = Path(path)
    if not p.is_file():
        raise ValueError('%s file not found: %s' % (what, p))
    try:
        return Presentation(str(p))
    except Exception as exc:
        raise ValueError('cannot open %s %s as .pptx (%s); check it is a real PowerPoint file' % (what, p, exc)) from None


def validate_plan(plan):
    """Fail early with a message naming the slide and the bad field."""
    if not isinstance(plan, dict):
        raise ValueError('plan must be a JSON object with a "slides" array')
    pages = plan.get('slides')
    if not isinstance(pages, list) or not pages:
        raise ValueError('plan needs a non-empty "slides" array')
    required = plan.get('required_slides')
    if required is not None and len(pages) != required:
        raise ValueError('slide count %d does not match required_slides %s' % (len(pages), required))
    for number, page in enumerate(pages, 1):
        if not isinstance(page, dict):
            raise ValueError('slide %d must be an object' % number)
        if not str(page.get('title', '')).strip():
            raise ValueError('slide %d: missing non-empty "title"' % number)
        visual = page.get('visual')
        if visual is None:
            continue
        if not isinstance(visual, dict):
            raise ValueError('slide %d: "visual" must be an object' % number)
        kind = visual.get('type')
        if kind not in VISUAL_TYPES:
            raise ValueError('slide %d: unknown visual type %r; allowed: %s' % (number, kind, ', '.join(VISUAL_TYPES)))
        if kind == 'image' and not visual.get('path'):
            raise ValueError('slide %d: image visual needs "path"' % number)
        if kind == 'table':
            rows = visual.get('rows')
            if not isinstance(rows, list) or not rows or not all(isinstance(r, list) for r in rows):
                raise ValueError('slide %d: table visual needs a non-empty "rows" array of arrays' % number)
        if kind in {'bar', 'line'}:
            cats, series = visual.get('categories'), visual.get('series')
            if not isinstance(cats, list) or not cats:
                raise ValueError('slide %d: %s visual needs a non-empty "categories" array' % (number, kind))
            if not isinstance(series, list) or not series:
                raise ValueError('slide %d: %s visual needs a non-empty "series" array' % (number, kind))
            for item in series:
                if not isinstance(item, dict) or 'name' not in item or not isinstance(item.get('values'), list):
                    raise ValueError('slide %d: each %s series needs "name" and a "values" array' % (number, kind))
                if len(item['values']) != len(cats):
                    raise ValueError('slide %d: series %r has %d values for %d categories'
                                     % (number, item.get('name'), len(item['values']), len(cats)))
        if 'box' in visual and not (isinstance(visual['box'], list) and len(visual['box']) == 4):
            raise ValueError('slide %d: "box" must be [left, top, width, height] in inches' % number)


def has_number_placeholder(slide):
    for shape in slide.placeholders:
        try:
            if 'SLIDE_NUMBER' in str(shape.placeholder_format.type):
                return True
        except Exception:
            continue
    return False


def add_page_number(slide, number, W, H):
    """Draw the page number the layout expects but add_slide never clones."""
    text = str(number)
    for shape in slide.shapes:
        if shape.has_text_frame and shape.text_frame.text.strip() == text:
            return False
    frame = slide.shapes.add_textbox(Inches(W - 1.30), Inches(H - 0.45), Inches(0.85), Inches(0.30)).text_frame
    frame.word_wrap = False
    paragraph = frame.paragraphs[0]
    paragraph.alignment = PP_ALIGN.RIGHT
    run = paragraph.add_run()
    run.text = text
    run.font.size = Pt(10)
    return True


def _build_page(deck, page, number, plan_file, template, W, H, add_numbers):
    slide = deck.slides.add_slide(choose_layout(deck, page))
    page_warnings = []
    title = find_placeholder(slide, 'title')
    if title is None:
        title = slide.shapes.add_textbox(Inches(0.55), Inches(0.3), Inches(W - 1.1), Inches(0.75))
        tw, th = usable_box(title)
        write_text(title, page['title'], fit_size(page['title'], tw, th, 26 if len(page['title']) < 48 else 22, 16), True)
    else:
        # Template titles inherit the master size, which can be far too large for the
        # placeholder box. Keep the inherited size when it fits; shrink only when needed.
        tw, th = usable_box(title)
        inherited = inherited_pt(title, 44.0)
        fitted = fit_size(page['title'], tw, th, inherited, 16)
        if fitted < inherited - 0.01:
            write_text(title, page['title'], fitted, None)
            page_warnings.append('title reduced from %.0f pt to %.0f pt to fit its placeholder' % (inherited, fitted))
        else:
            write_text(title, page['title'], None, None)
    visual = page.get('visual')
    body = page.get('body', [])
    if isinstance(body, list):
        body = '\n'.join(str(p) for p in body)
    if body:
        placeholder = find_placeholder(slide, 'subtitle' if page.get('role') in {'cover', 'title'} else 'body')
        body_from_template = template is not None and placeholder is not None and placeholder != title
        if placeholder is None or placeholder == title:
            box = [0.65, 1.45, W * (0.42 if visual else 0.85), H - 2.0]
            placeholder = slide.shapes.add_textbox(*[Inches(v) for v in box])
        elif visual and placeholder.width / 914400 > W * 0.58:
            placeholder.width = Inches(W * 0.42)
        bw, bh = usable_box(placeholder, pad_in=0.30)
        area = (bw / 914400) * (bh / 914400)
        start = max(14, min(22, int(16 + area / 7 - len(body) / 95)))
        if body_from_template:
            start = min(inherited_pt(placeholder, 18.0), 22.0)
        size = fit_size(body, bw, bh, start, 11)
        if size < start - 0.01:
            page_warnings.append('body reduced from %.0f pt to %.0f pt to fit its placeholder' % (start, size))
        write_text(placeholder, body, size)
    box_in = None
    if visual:
        canvas = visual.get('box') or ([W * 0.50, 1.45, W * 0.43, H - 2.25] if body else [0.85, 1.35, W - 1.7, H - 2.1])
        box_in, visual_warnings = add_visual(slide, visual, plan_file.parent, canvas, occupied_boxes(slide), W, H)
        page_warnings.extend(visual_warnings)
        if visual.get('caption'):
            cap_w = box_in[2]
            cap_pt = 10.0
            cap_lines = count_lines(visual['caption'], cap_pt, max(24.0, cap_w * 72 - 14.4))
            cap_h = max(0.30, cap_lines * cap_pt * LINE_FACTOR / 72.0 + 0.08)
            cap_top = box_in[1] + box_in[3] + 0.05
            if cap_top + cap_h > H - 0.05:
                cap_top = max(0.05, H - 0.05 - cap_h)
            cap = slide.shapes.add_textbox(Inches(box_in[0]), Inches(cap_top), Inches(cap_w), Inches(cap_h))
            write_text(cap, visual['caption'], cap_pt)
    removed = drop_empty_placeholders(slide)
    if removed:
        page_warnings.append('removed empty placeholders: ' + ', '.join(removed))
    number_added = False
    if add_numbers and page.get('role') not in {'cover', 'title'} and not has_number_placeholder(slide):
        number_added = add_page_number(slide, number, W, H)
    if page.get('notes') or page.get('evidence'):
        slide.notes_slide.notes_text_frame.text = make_notes(page)
    return {'page': number, 'role': page.get('role'), 'title': page['title'],
            'layout': slide.slide_layout.name, 'evidence': page.get('evidence', []),
            'seconds': page.get('seconds'), 'visual_type': visual.get('type') if visual else None,
            'visual_box': box_in, 'page_number': number_added, 'warnings': page_warnings}


def build(plan_file, target, template=None):
    plan_file = Path(plan_file)
    if not plan_file.is_file():
        raise ValueError('plan file not found: %s' % plan_file)
    try:
        plan = json.loads(plan_file.read_text(encoding='utf-8'))
    except json.JSONDecodeError as exc:
        raise ValueError('plan is not valid JSON (%s): %s' % (plan_file, exc)) from None
    validate_plan(plan)
    pages = plan['slides']
    deck = open_deck(template, 'template') if template else Presentation()
    if template:
        clear_example_slides(deck)
    else:
        deck.slide_width = Inches(13.333)
        deck.slide_height = Inches(7.5)
    W, H = deck.slide_width / 914400, deck.slide_height / 914400
    add_numbers = bool(plan.get('page_numbers', len(pages) >= 3))
    report = {'plan_sha256': digest(plan_file), 'template_sha256': digest(template) if template else None,
              'page_numbers': add_numbers, 'pages': []}
    for number, page in enumerate(pages, 1):
        try:
            info = _build_page(deck, page, number, plan_file, template, W, H, add_numbers)
        except (ValueError, FileNotFoundError, KeyError) as exc:
            raise ValueError('slide %d ("%s"): %s' % (number, str(page.get('title', ''))[:48], exc)) from None
        report['pages'].append(info)
    target = Path(target)
    target.parent.mkdir(parents=True, exist_ok=True)
    deck.save(target)
    report['deck_sha256'] = digest(target)
    Path(str(target) + '.report.json').write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')
    print(json.dumps({'status': 'built', 'slides': len(pages), 'output': str(target),
                      'warnings': [w for p in report['pages'] for w in p['warnings']]}))


def revise(start, edits_file, target):
    if Path(start).resolve() == Path(target).resolve():
        raise ValueError('Write a new version; retain the starting deck.')
    deck = open_deck(start, 'starting deck')
    try:
        actions = json.loads(Path(edits_file).read_text(encoding='utf-8'))
    except json.JSONDecodeError as exc:
        raise ValueError('edits file is not valid JSON (%s): %s' % (edits_file, exc)) from None
    if not isinstance(actions, list) or not actions:
        raise ValueError('edits file must be a non-empty JSON array of {page, type, ...} objects')
    DECK_W, DECK_H = deck.slide_width / 914400, deck.slide_height / 914400
    changes = []
    for action in actions:
        if not isinstance(action, dict):
            raise ValueError('each edit must be an object')
        page = action.get('page')
        kind = action.get('type')
        try:
            if not isinstance(page, int) or not 1 <= page <= len(deck.slides):
                raise ValueError('page must be an integer within 1..%d' % len(deck.slides))
            slide = deck.slides[page - 1]
            extra = {}
            if kind == 'replace_text':
                for key in ('before', 'after'):
                    if key not in action:
                        raise ValueError('replace_text needs "%s"' % key)
                matches = [(i, shape) for i, shape in enumerate(slide.shapes)
                           if shape.has_text_frame and action['before'] in shape.text
                           and ('shape_index' not in action or i == action['shape_index'])]
                if len(matches) != 1:
                    raise ValueError('expected exactly one matching text shape, got %d (add shape_index from inspect)' % len(matches))
                replace_in_frame(matches[0][1].text_frame, action['before'], action['after'])
            elif kind == 'notes':
                if 'after' not in action:
                    raise ValueError('notes edit needs "after"')
                frame = slide.notes_slide.notes_text_frame
                if action.get('before') and action['before'] not in frame.text:
                    raise ValueError('notes selector "before" not found in the starting notes')
                frame.text = frame.text.replace(action.get('before', ''), action['after']) if action.get('before') else action['after']
            elif kind == 'table_cell':
                for key in ('row', 'column', 'before', 'after'):
                    if key not in action:
                        raise ValueError('table_cell needs "%s"' % key)
                tables = [(i, shape.table) for i, shape in enumerate(slide.shapes) if shape.has_table
                          and ('shape_index' not in action or i == action['shape_index'])]
                if len(tables) != 1:
                    raise ValueError('expected exactly one table, got %d' % len(tables))
                try:
                    cell = tables[0][1].cell(action['row'], action['column'])
                except IndexError:
                    raise ValueError('table has no cell at row %s, column %s' % (action['row'], action['column']))
                if cell.text != action['before']:
                    raise ValueError('table cell text does not match "before"')
                replace_in_frame(cell.text_frame, action['before'], action['after'])
            elif kind == 'chart_data':
                for key in ('before_categories', 'before_series', 'categories', 'series'):
                    if key not in action:
                        raise ValueError('chart_data needs "%s"' % key)
                matches = [(i, shape.chart) for i, shape in enumerate(slide.shapes) if shape.has_chart
                           and ('shape_index' not in action or i == action['shape_index'])]
                if len(matches) != 1:
                    raise ValueError('expected exactly one chart, got %d' % len(matches))
                chart = matches[0][1]
                old_categories = [c.label for c in chart.plots[0].categories]
                old_series = [{'name': s.name, 'values': list(s.values)} for s in chart.series]
                if old_categories != action['before_categories'] or old_series != action['before_series']:
                    raise ValueError('chart source differs from the edit plan snapshot')
                if len(chart.series) != len(action['series']):
                    raise ValueError('series count changed; use a native edit')
                data = CategoryChartData()
                data.categories = action['categories']
                for series in action['series']:
                    data.add_series(series['name'], series['values'])
                chart.replace_data(data)
            elif kind in {'add_table', 'add_bar'}:
                if kind == 'add_table':
                    if not isinstance(action.get('rows'), list) or not action['rows']:
                        raise ValueError('add_table needs a non-empty "rows" array of arrays')
                    visual = {'type': 'table', 'rows': action['rows']}
                else:
                    if not isinstance(action.get('categories'), list) or not action.get('series'):
                        raise ValueError('add_bar needs "categories" and "series"')
                    visual = {'type': 'bar', 'categories': action['categories'], 'series': action['series']}
                box_in, warnings = add_visual(slide, visual, Path(edits_file).parent,
                                              action.get('box', [7.0, 1.6, 5.0, 4.5]),
                                              occupied_boxes(slide), DECK_W, DECK_H)
                extra = {'box': box_in, 'warnings': warnings}
            else:
                raise ValueError('unsupported edit type %r; allowed: replace_text, notes, table_cell, chart_data, add_table, add_bar' % (kind,))
        except (ValueError, FileNotFoundError, KeyError) as exc:
            raise ValueError('edit %s on page %s failed: %s' % (kind, page, exc)) from None
        change = {'page': page, 'type': kind, 'evidence': action.get('evidence')}
        change.update(extra)
        changes.append(change)
    target = Path(target)
    target.parent.mkdir(parents=True, exist_ok=True)
    deck.save(target)
    report = {'start_sha256': digest(start), 'updated_sha256': digest(target), 'edits_sha256': digest(edits_file), 'changes': changes,
              'slide_count': len(deck.slides)}
    Path(str(target) + '.report.json').write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')
    print(json.dumps({'status': 'revised', 'changes': len(changes), 'output': str(target),
                      'warnings': [w for c in changes for w in c.get('warnings', [])]}))


def render(presentation, destination):
    destination = Path(destination).resolve()
    destination.mkdir(parents=True, exist_ok=True)
    presentation = Path(presentation).resolve()
    soffice = shutil.which('soffice') or shutil.which('libreoffice')
    if soffice:
        profile = destination / '.lo-profile'
        command = [soffice, '-env:UserInstallation=' + profile.as_uri(), '--headless', '--convert-to', 'pdf',
                   '--outdir', str(destination), str(presentation)]
        subprocess.run(command, check=True, timeout=180)
    elif sys.platform == 'win32':
        script = ("$app=New-Object -ComObject PowerPoint.Application; "
                  "$deck=$app.Presentations.Open($env:SLIDE_SOURCE, $true, $false, $false); "
                  "try {$deck.SaveAs($env:SLIDE_PDF, 32)} finally {$deck.Close(); $app.Quit()}")
        env = dict(os.environ, SLIDE_SOURCE=str(presentation), SLIDE_PDF=str(destination / (presentation.stem + '.pdf')))
        subprocess.run(['powershell', '-NoProfile', '-Command', script], check=True, env=env, timeout=180)
    else:
        raise RuntimeError('No Office renderer found; install LibreOffice and mark preview incomplete.')
    pdf = destination / (presentation.stem + '.pdf')
    if not pdf.is_file():
        raise RuntimeError('Renderer did not create a PDF.')
    try:
        import fitz
        with fitz.open(pdf) as doc:
            if len(doc) != len(Presentation(presentation).slides):
                raise RuntimeError('PDF page count differs from PowerPoint slide count.')
            for number, page in enumerate(doc, 1):
                page.get_pixmap(matrix=fitz.Matrix(1.4, 1.4), alpha=False).save(destination / f'slide-{number:02}.png')
    except ImportError:
        pass
    print(json.dumps({'status': 'rendered', 'pdf': str(pdf)}))


def main():
    parser = argparse.ArgumentParser()
    modes = parser.add_subparsers(dest='mode', required=True)
    for name in ('inspect', 'build', 'revise', 'render'):
        cmd = modes.add_parser(name)
        cmd.add_argument('source')
        cmd.add_argument('target')
        if name == 'build':
            cmd.add_argument('--template')
        if name == 'revise':
            cmd.add_argument('output')
    args = parser.parse_args()
    if args.mode == 'inspect':
        inspect(args.source, args.target)
    elif args.mode == 'build':
        build(args.source, args.target, args.template)
    elif args.mode == 'revise':
        revise(args.source, args.target, args.output)
    else:
        render(args.source, args.target)


if __name__ == '__main__':
    main()
