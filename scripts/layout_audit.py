"""重开后核对固定装饰和同版式页面的几何一致性。"""
from collections import Counter, defaultdict
from math import cos, radians, sin

from pptx.enum.shapes import MSO_SHAPE_TYPE as Shape, PP_PLACEHOLDER as PH

_PT = 12700
_TRUE = ('1', 'true', 'on')


def _transform(shape, parent):
    # 先从组内坐标映射到父坐标，再绕中心翻转、旋转。
    x, y, w, h = shape.left, shape.top, shape.width, shape.height
    cx, cy = x + w / 2, y + h / 2
    angle = radians(shape.rotation)
    c, s = cos(angle), sin(angle)
    xf = shape._element.xpath('./p:grpSpPr/a:xfrm | ./p:spPr/a:xfrm')
    attrs = xf[0].attrib if xf else {}
    sx = -1 if attrs.get('flipH') in _TRUE else 1
    sy = -1 if attrs.get('flipV') in _TRUE else 1
    if shape.shape_type == Shape.GROUP and xf:
        off, ext = xf[0].chOff, xf[0].chExt
        if off is not None and ext is not None and ext.cx and ext.cy:
            cx, cy = off.x + ext.cx / 2, off.y + ext.cy / 2
            sx *= w / ext.cx
            sy *= h / ext.cy

    def point(u, v):
        dx, dy = (u - cx) * sx, (v - cy) * sy
        return parent(x + w / 2 + c * dx - s * dy, y + h / 2 + s * dx + c * dy)
    return point


def _items(shapes, fixed=False, parent=lambda x, y: (x, y), tilted=False):
    for shape in shapes:
        if fixed and shape.is_placeholder:
            continue
        if any(n.get('hidden') in _TRUE for n in shape._element.xpath('./*/p:cNvPr')):
            continue
        group = shape.shape_type == Shape.GROUP
        text = shape.has_text_frame and shape.text.strip()
        if not group and not text and shape.shape_type not in (Shape.PICTURE, Shape.LINKED_PICTURE):
            continue
        x, y, w, h = shape.left, shape.top, shape.width, shape.height
        if None in (x, y, w, h) or min(w, h) <= 0:
            continue
        point = _transform(shape, parent)
        skew = tilted or bool(shape.rotation % 90)
        if group:
            yield from _items(shape.shapes, fixed, point, skew)
            continue
        xs, ys = zip(*(point(u, v) for u in (x, x + w) for v in (y, y + h)))
        yield shape, (round(min(xs)), round(min(ys)), round(max(xs)), round(max(ys))), skew


def _fixed(slide, prs):
    layout = slide.slide_layout
    layers = [('layout', layout)]
    if all(obj._element.get('showMasterSp', '1') in _TRUE for obj in (slide, layout)):
        layers.append(('master', layout.slide_master))
    w, h = prs.slide_width, prs.slide_height
    for source, layer in layers:
        for shape, (x, y, r, b), tilted in _items(layer.shapes, True):
            rect = max(x, 0), max(y, 0), min(r, w), min(b, h)
            width, height = rect[2] - rect[0], rect[3] - rect[1]
            # 忽略画布外对象和近满版底图。
            if min(width, height) <= 0 or (width >= .94 * w and height >= .94 * h):
                continue
            yield source, shape.shape_id, rect, tilted


def obstacles(slide, prs):
    """可见固定图文的外接矩形，按左、上、右、下返回 EMU。"""
    return [rect for _, _, rect, _ in _fixed(slide, prs)]


def _compare(rows, field, tolerance, threshold, issues):
    values = [(rec, rec['layout_audit'][field]) for rec in rows]
    values = [(rec, v) for rec, v in values if v is not None]
    if len(values) < 2:
        return
    expected, count = Counter(v for _, v in values).most_common(1)[0]
    majority = count * 2 > len(values)
    for rec, value in values:
        if value == expected:
            continue
        delta = max((abs(a - b) for a, b in zip(value, expected)), default=0)
        if len(value) == len(expected) and delta <= tolerance:
            continue
        event = dict(page=rec['page'], kind=field + '_inconsistent', actual=value, reference=expected)
        # 页脚数量和正文边距随内容变化，单凭差异不阻断交付。
        if majority and len(value) == len(expected) and delta >= threshold and field != 'margins_pt':
            issues.append(event)
        else:
            rec['layout_audit']['review'].append(event)


def audit_layout(prs, pages, records, issues):
    groups = defaultdict(list)
    w, h = prs.slide_width, prs.slide_height
    for slide, page, rec in zip(prs.slides, pages, records):
        groups[rec['master_part'], rec['layout_part']].append(rec)
        fixed = list(_fixed(slide, prs))
        info = rec['layout_audit'] = dict(fixed_emu=[r for _, _, r, _ in fixed], review=[],
                                         title_position_pt=None, title_font_pt=None, margins_pt=None)
        title = slide.shapes.title
        body, footer = [], []
        for shape, (x, y, r, b), tilted in _items(slide.shapes):
            sid = shape.shape_id
            text = shape.text.strip() if shape.has_text_frame else ''
            is_title = (title is not None and sid == title.shape_id) or (
                title is None and text and text == str(page.get('title', '')).strip())
            if is_title:
                info['title_position_pt'] = (round(x / _PT, 2), round(y / _PT, 2))
                # 不把 measure 的继承字号回退值当成真实字号。
                sizes = {run.font.size.pt for p in shape.text_frame.paragraphs for run in p.runs
                         if run.text.strip() and run.font.size is not None}
                if sizes:
                    info['title_font_pt'] = tuple(sorted(sizes))
            elif text and ((shape.is_placeholder and shape.placeholder_format.type in (PH.FOOTER, PH.SLIDE_NUMBER))
                           or (y >= .85 * h and b - y <= .1 * h)):
                footer.append((x, b))
            else:
                body.append((x, y, r, b))
            for source, fid, (a, t, c, d), skew in fixed:
                dx, dy = min(r, c) - max(x, a), min(b, d) - max(y, t)
                if min(dx, dy) <= _PT:
                    continue
                area = (r - x) * (b - y)
                ratio = dx * dy / min(area, (c - a) * (d - t))
                event = dict(page=rec['page'], kind='fixed_decoration_overlap', shape_id=sid,
                             source=source, fixed_id=fid, overlap_ratio=round(ratio, 3))
                # 斜向外接框和宽文本框的空白处可能并无可见遮挡。
                if not (tilted or skew) and ratio >= .5 and (not text or dx * dy >= .25 * area):
                    issues.append(event)
                else:
                    info['review'].append(event)
        info['footer_position_pt'] = tuple(round(v / _PT, 2) for pair in sorted(footer) for v in pair)
        if body:
            left, top, right, bottom = zip(*body)
            margins = min(left), min(top), w - max(right), h - max(bottom)
            info['margins_pt'] = tuple(round(v / _PT, 2) for v in margins)
    for rows in groups.values():
        _compare(rows, 'title_position_pt', 2, 10, issues)
        _compare(rows, 'title_font_pt', .5, 3, issues)
        _compare(rows, 'footer_position_pt', 3, 12, issues)
        _compare(rows, 'margins_pt', 24, float('inf'), issues)
