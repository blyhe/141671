"""离线盘点演示稿、提取全文和裁剪 PDF 原图。"""
import hashlib
import json
import math
from pathlib import Path


def _sha(path):
    digest = hashlib.sha256()
    with open(path, 'rb') as source:
        for block in iter(lambda: source.read(1024 * 1024), b''):
            digest.update(block)
    return digest.hexdigest()


def _save(out, data):
    out = Path(out)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding='utf-8')
    return data


def _theme(master):
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    from pptx.oxml import parse_xml

    theme = {'fonts': {}, 'colors': {}}
    for rel in master.part.rels.values():
        if rel.reltype != RT.THEME or rel.is_external:
            continue
        root = parse_xml(rel.target_part.blob)
        theme['name'] = root.get('name')
        for role in ('majorFont', 'minorFont'):
            # 东亚字体槽可能为空，保留 Hans、Hant 等脚本的实际字体。
            theme['fonts'][role] = {
                node.get('script') or node.tag.split('}')[-1]: node.get('typeface')
                for node in root.findall(f'.//{{*}}fontScheme/{{*}}{role}/*')
                if 'typeface' in node.attrib
            }
        for slot in root.findall('.//{*}themeElements/{*}clrScheme/*'):
            if len(slot):
                theme['colors'][slot.tag.split('}')[-1]] = slot[0].get('lastClr') or slot[0].get('val')
        break
    return theme


def _chart(chart):
    # 直接读缓存，保留组合图、散点图、气泡图的各个数据通道与缺失点。
    result = {'series': []}
    if chart.has_title:
        result['title'] = ''.join(t.text or '' for t in chart._element.findall('.//{*}chart/{*}title//{*}t'))
    for ser in chart._element.findall('.//{*}plotArea/*/{*}ser'):
        item = {'type': ser.getparent().tag.split('}')[-1], 'name': ser.findtext('{*}tx//{*}v', '')}
        for tag in ('cat', 'val', 'xVal', 'yVal', 'bubbleSize'):
            channel = ser.find('{*}' + tag)
            if channel is None:
                continue
            key = {'cat': 'categories', 'val': 'values'}.get(tag, tag)
            formula = channel.findtext('.//{*}f')
            if formula:
                item[key + '_formula'] = formula
            count = channel.find('.//{*}ptCount')
            size = int(count.get('val')) if count is not None else 0
            levels = channel.findall('.//{*}lvl')
            columns = []
            for level in levels or [channel]:
                points = {}
                for pt in level.findall('.//{*}pt'):
                    value = pt.findtext('{*}v')
                    if tag != 'cat' and value:
                        try:
                            number = float(value)
                            if math.isfinite(number):
                                value = number
                        except ValueError:
                            pass  # 保留 #N/A 等原始错误值。
                    points[int(pt.get('idx'))] = value
                columns.append([points.get(i) for i in range(max(size, max(points, default=-1) + 1))])
            item[key] = columns if levels else columns[0]
        result['series'].append(item)
    return result


def _shape(s, images):
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    row = {'name': s.name, 'shape_id': s.shape_id, 'type': str(s.shape_type)}
    # 单位为英寸；组内坐标属于父组，不能当作页面绝对坐标。
    for key, length in zip('xywh', (s.left, s.top, s.width, s.height)):
        row[key] = length / 914400 if length is not None else None
    if s.is_placeholder:
        row.update(placeholder_idx=s.placeholder_format.idx, placeholder_type=str(s.placeholder_format.type))
    if s.has_text_frame and s.text:
        row['text'] = s.text
    if s.has_table:
        row['table'] = [[cell.text for cell in r.cells] for r in s.table.rows]
    if s.has_chart:
        row['chart'] = _chart(s.chart)
    if s.shape_type == MSO_SHAPE_TYPE.GROUP:
        row['children'] = [_shape(child, images) for child in s.shapes]
    else:
        refs = s._element.xpath('.//a:blip/@r:embed')
        if refs:
            row['images'] = [images[rid] for rid in refs if rid in images]
            if row['images'] and 'size' in row['images'][0]:
                row['image_size'] = row['images'][0]['size']
    return row


def inspect(path, out, assets=None):
    from pptx import Presentation
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    from PIL import Image, UnidentifiedImageError
    from io import BytesIO

    deck = Presentation(str(path))
    data = {'path': str(path), 'sha256': _sha(path), 'slide_count': len(deck.slides),
            'slide_size': [deck.slide_width / 914400, deck.slide_height / 914400],
            'masters': [], 'layouts': [], 'slides': []}
    if assets is not None:
        assets = Path(assets)
        assets.mkdir(parents=True, exist_ok=True)
    cache = {}

    def inventory(owner):
        # 从部件关系提取原始字节，覆盖背景、填充及矢量图，不访问外部链接。
        images = {}
        for rel in owner.part.rels.values():
            if rel.reltype != RT.IMAGE or rel.is_external:
                continue
            part = rel.target_part
            if part not in cache:
                blob = part.blob
                digest = hashlib.sha256(blob).hexdigest()
                info = {'part': str(part.partname), 'sha256': digest}
                try:
                    with Image.open(BytesIO(blob)) as image:
                        info['size'] = list(image.size)
                except UnidentifiedImageError:
                    pass  # 不支持解码的矢量图仍可原样保存。
                if assets is not None:
                    ext = part.partname.ext
                    target = assets / (digest + '.' + (ext if ext.isalnum() else 'bin'))
                    target.write_bytes(blob)
                    info['path'] = str(target)
                cache[part] = info
            images[rel.rId] = cache[part]
        return {'shapes': [_shape(s, images) for s in owner.shapes], 'images': images}

    # 版式索引在每个母版内从零起算；名称不唯一，按实际部件回查。
    indices = {}
    for mi, master in enumerate(deck.slide_masters):
        data['masters'].append({'master_index': mi, 'name': master.name,
                                'theme': _theme(master), **inventory(master)})
        for li, layout in enumerate(master.slide_layouts):
            indices[layout.part] = {'master_index': mi, 'layout_index': li}
            data['layouts'].append({**indices[layout.part], 'name': layout.name, **inventory(layout)})
    for page, slide in enumerate(deck.slides, 1):
        layout = slide.slide_layout
        frame = slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
        data['slides'].append({'page': page, 'layout': layout.name, **indices[layout.part],
                               'notes': frame.text if frame is not None else '', **inventory(slide)})
    return _save(out, data)


def _pdf(inp):
    try:
        import pymupdf as pdf
    except ImportError:
        import fitz as pdf
    doc = pdf.open(str(inp))
    if doc.needs_pass:
        doc.close()
        raise ValueError('PDF 需要密码')
    return doc


def extract(inp, out):
    path = Path(inp)
    result = {'path': str(path), 'sha256': _sha(path), 'kind': path.suffix.lower(), 'pages': []}
    if result['kind'] == '.pdf':
        with _pdf(path) as doc:
            for i, page in enumerate(doc, 1):
                result['pages'].append({'page': i, 'size_pt': [page.rect.width, page.rect.height],
                                        'text': page.get_text('text')})
    else:
        result['text'] = path.read_bytes().decode('utf-8-sig')
    return _save(out, result)


def crop(inp, page, rect, out):
    # 按物理页左上角的 x0、y0、x1、y1（pt）裁剪，越界时报错而非静默截断。
    with _pdf(inp) as doc:
        if not 1 <= page <= len(doc):
            raise ValueError(f'物理页码应在 1 到 {len(doc)} 之间')
        source = doc[page - 1]
        x0, y0, x1, y1 = rect
        if not (0 <= x0 < x1 <= source.rect.width and 0 <= y0 < y1 <= source.rect.height):
            raise ValueError('裁剪矩形为空或超出页面范围')
        pix = source.get_pixmap(clip=tuple(rect), dpi=300, alpha=False)
        out = Path(out)
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_bytes(pix.tobytes('png'))
        return out
