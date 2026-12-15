"""离线导出演示文稿，核对 PDF 并生成逐页预览。"""

import hashlib
import os
from pathlib import Path
import shutil
import subprocess
import tempfile
import unicodedata


def _office():
    for name in ('soffice', 'libreoffice'):
        binary = shutil.which(name)
        if binary:
            return binary
    for key in ('ProgramW6432', 'ProgramFiles', 'ProgramFiles(x86)'):
        if os.getenv(key):
            binary = Path(os.environ[key]) / 'LibreOffice/program/soffice.exe'
            if binary.is_file():
                return str(binary)
    mac = Path('/Applications/LibreOffice.app/Contents/MacOS/soffice')
    return str(mac) if mac.is_file() else None


def _libreoffice(binary, src, pdf):
    # 使用独立配置，避免命令转交给用户已打开的 LibreOffice。
    profile = (src.parent / 'profile').as_uri()
    subprocess.run([binary, f'-env:UserInstallation={profile}', '--headless',
                    '--convert-to', 'pdf:impress_pdf_Export', '--outdir',
                    str(pdf.parent), str(src)], check=True, timeout=120,
                   capture_output=True)


def _reg_value(path):
    """读取 HKCR 默认值，兼顾 32/64 位视图；只读注册表，不启动任何进程。"""
    import winreg

    for flag in (0, winreg.KEY_WOW64_64KEY, winreg.KEY_WOW64_32KEY):
        try:
            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, path, 0, winreg.KEY_READ | flag) as key:
                return str(winreg.QueryValue(key, None))
        except OSError:
            continue
    return ''


def _com_engine():
    """按 COM 注册的本地服务器判断实际导出软件，不创建探测实例，也不关闭用户演示文稿。"""
    if os.name != 'nt':
        return None
    try:
        import win32com.client  # 只确认组件可加载，不创建实例
    except Exception:
        return None
    clsid = _reg_value(r'PowerPoint.Application\CLSID')
    server = _reg_value(rf'CLSID\{clsid}\LocalServer32').strip().strip('"').lower() if clsid else ''
    if 'powerpnt.exe' in server:
        return 'PowerPoint COM'
    if 'wpp.exe' in server or 'wps.exe' in server or 'kingsoft' in server:
        return 'WPS COM'
    return 'unknown Office COM'


def _powerpoint(src, pdf):
    import win32com.client

    # PowerPoint 可能复用已有进程，只关闭本次打开的临时副本，不调用 Quit。
    app = win32com.client.DispatchEx('PowerPoint.Application')
    deck = app.Presentations.Open(str(src), ReadOnly=True, WithWindow=False)
    try:
        deck.SaveAs(str(pdf), 32)
    finally:
        deck.Close()


def _normal(text):
    return ''.join(unicodedata.normalize('NFKC', text).split()).replace('\u00ad', '')


def _layout(slide, width, height):
    # 先转为页面比例。组合内部坐标、表格单元格和旋转对象不套用外框。
    texts, pictures = [], []
    for shape in slide.shapes:
        grouped = hasattr(shape, 'shapes')
        box = None
        if not grouped and not shape.rotation:
            x, y, w, h = shape.left, shape.top, shape.width, shape.height
            if None not in (x, y, w, h) and w > 0 and h > 0 and width and height:
                box = (x / width, y / height, (x + w) / width, (y + h) / height)
        for p in shape.element.xpath('.//a:p'):
            text = _normal(''.join(p.xpath('./a:r/a:t/text()')))
            if text:
                texts.append((text, shape.shape_id, box if shape.has_text_frame else None))
        for pic in shape.element.xpath('self::p:pic | .//p:pic'):
            pictures.append((shape.shape_id, box))
    return texts, pictures


def _characters(page, fitz):
    # 保留规范化字符到 PDF 字框的映射，换行和拆分字体不影响匹配。
    chars, boxes = [], []
    raw = page.get_text('rawdict', flags=fitz.TEXTFLAGS_RAWDICT & ~fitz.TEXT_PRESERVE_IMAGES)
    for block in raw['blocks']:
        for line in block.get('lines', []):
            for span in line['spans']:
                for char in span['chars']:
                    value = _normal(char['c'])
                    chars.extend(value)
                    boxes.extend([fitz.Rect(char['bbox']) * page.rotation_matrix] * len(value))
    return ''.join(chars), boxes


def _compare(page, layout, issues, fitz):
    texts, pictures = layout
    number = page.number + 1
    scale = fitz.Matrix(page.rect.width, page.rect.height)

    def report(kind, sid, expected, actual=None, detail=None):
        item = {'kind': kind, 'page': number, 'shape_id': sid}
        for key, rect in [('expected', expected), ('actual', actual)]:
            if rect is not None:
                item[key] = [round(v, 2) for v in rect]
        if detail:
            item['detail'] = detail
        issues.append(item)

    content, boxes = _characters(page, fitz)
    groups = {}
    for text, sid, box in texts:
        groups.setdefault(text, []).append((sid, fitz.Rect(box) * scale if box else None))
    missing = 0
    # 长段优先，同文按越界距离最小配对，每个字符只用一次。
    for text in sorted(groups, key=len, reverse=True):
        hits = {}
        start = content.find(text)
        while start >= 0:
            rect = fitz.Rect()
            for char in boxes[start:start + len(text)]:
                rect |= char
            hits[start] = rect
            start = content.find(text, start + len(text))
        pairs = []
        for idx, (_, expected) in enumerate(groups[text]):
            for start, rect in hits.items():
                distance = max(expected.x0 - rect.x0, expected.y0 - rect.y0,
                               rect.x1 - expected.x1, rect.y1 - expected.y1, 0) if expected else float('inf')
                pairs.append((distance, idx, start))
        used = set()
        for distance, idx, start in sorted(pairs):
            if idx in used or start not in hits:
                continue
            used.add(idx)
            rect = hits.pop(start)
            content = content[:start] + '\0' * len(text) + content[start + len(text):]
            sid, expected = groups[text][idx]
            # 字框含字体升降部，给字号留余量。完全分离时无法确认同名文本归属。
            tolerance = max(2, max(b.height for b in boxes[start:start + len(text)]) * .22)
            if not expected or rect.is_empty or not rect.intersects(expected):
                report('pdf_layout_unverified', sid, expected, rect, '文字无法可靠归属或形状坐标不可用')
            elif distance > tolerance:
                report('pdf_text_overflow', sid, expected, rect)
        missing += len(groups[text]) - len(used)
    if missing:
        issues.append({'kind': 'pdf_text_mismatch', 'page': number,
                       'missing_paragraphs': missing, 'paragraphs': len(texts),
                       'detail': '未匹配段落无法核对边界，可能涉及转曲或提取顺序'})

    if not pictures:
        return
    # 只看实际绘制的图像。双向覆盖率排除整页背景和小图标。
    try:
        images = [fitz.Rect(info['bbox']) * page.rotation_matrix & page.rect
                  for info in page.get_image_info()]
    except (AttributeError, RuntimeError, ValueError) as exc:
        report('pdf_layout_unverified', None, None, detail=f'无法提取图片位置：{exc}')
        return
    candidates, pending = [], {}
    for sid, box in pictures:
        expected = fitz.Rect(box) * scale & page.rect if box else None
        if not expected or expected.is_empty:
            report('pdf_layout_unverified', sid, expected, detail='图片坐标不可用')
            continue
        pending[sid] = expected
        for idx, rect in enumerate(images):
            score = (expected & rect).get_area() / max(expected.get_area(), rect.get_area())
            if score >= .55:
                # 整页背景与局部图的交集不能证明局部图真实导出。
                if rect.width >= .94 * page.rect.width and rect.height >= .94 * page.rect.height:
                    continue
                candidates.append((score, sid, idx))
    used = set()
    for _, sid, idx in sorted(candidates, reverse=True):
        if sid in pending and idx not in used:
            used.add(idx)
            del pending[sid]
    if not pending:
        return
    try:
        drawings = page.get_drawings()
    except (AttributeError, RuntimeError, ValueError) as exc:
        for sid, expected in pending.items():
            report('pdf_layout_unverified', sid, expected, detail=f'无法提取矢量绘图位置：{exc}')
        return
    vectors = []
    for path in drawings:
        # 单条斜线的外接框也可能覆盖整幅图片，只考虑矩形、四边形或闭合、填充的路径。
        items = path['items']
        closed = len(items) > 1 and (path.get('closePath') or path.get('fill') is not None
                                     or items[0][1] == items[-1][-1])
        if not closed and not any(item[0] in ('re', 'qu') for item in items):
            continue
        rect = fitz.Rect(path['rect']) * page.rotation_matrix & page.rect
        if rect.width >= .94 * page.rect.width and rect.height >= .94 * page.rect.height:
            continue
        vectors.append(rect)
    for sid, expected in pending.items():
        for idx, rect in enumerate(vectors):
            score = (expected & rect).get_area() / max(expected.get_area(), rect.get_area())
            if score >= .8:
                report('pdf_layout_unverified', sid, expected, vectors.pop(idx), '图片框内有相符的矢量绘图，需人工确认内容')
                break
        else:
            report('pdf_image_mismatch', sid, expected, detail='预期位置未匹配独立位图，裁剪、转矢量或合并需人工复核')


def _verify(pdf, slides, issues):
    try:
        import pymupdf as fitz
    except ImportError:
        import fitz

    fonts = set()
    previews = pdf.parent / 'previews'
    with fitz.open(str(pdf)) as doc:
        if not doc.is_pdf or doc.needs_pass or doc.is_repaired or not len(doc):
            raise ValueError('PDF 无效、损坏、加密或无页面')
        if len(doc) != len(slides):
            raise ValueError(f'PDF 页数 {len(doc)} 与 PPTX 页数 {len(slides)} 不符')
        previews.mkdir()
        for i, (page, layout) in enumerate(zip(doc, slides), 1):
            fonts.update(font[3].split('+', 1)[-1] for font in page.get_fonts())
            _compare(page, layout, issues, fitz)
            pix = page.get_pixmap(matrix=fitz.Matrix(1.5, 1.5), alpha=False)
            pix.save(str(previews / f'page-{i:03d}.png'))
    return sorted(fonts)


def render(pptx: Path, out: Path, issues: list) -> dict:
    from pptx import Presentation

    errors = []
    try:
        prs = Presentation(str(pptx))
        # 依照演示顺序读取幻灯片正文（含组合形状和表格），排除备注与动态字段。
        slides = [_layout(slide, prs.slide_width, prs.slide_height) for slide in prs.slides]
        out = out.resolve()
        out.mkdir(parents=True, exist_ok=True)
        binary = _office()
        engines = ['LibreOffice'] if binary else []
        com_engine = _com_engine()
        if com_engine:
            engines.append(com_engine)
        for engine in engines:
            pending = []
            try:
                # 每次尝试都在新目录中生成并验证，不把历史输出当成本次成果。
                with tempfile.TemporaryDirectory(dir=out) as tmp:
                    src = Path(tmp) / 'presentation.pptx'
                    pdf = src.with_suffix('.pdf')
                    shutil.copyfile(pptx, src)
                    if engine == 'LibreOffice':
                        _libreoffice(binary, src, pdf)
                    elif engine in ('PowerPoint COM', 'WPS COM', 'unknown Office COM'):
                        _powerpoint(src, pdf)
                    fonts = _verify(pdf, slides, pending)
                    digest = hashlib.sha256(pdf.read_bytes()).hexdigest()
                    target = out / pdf.name
                    previews = out / 'previews'
                    previews.mkdir(exist_ok=True)
                    # 只归档约定文件名，保留其他用户文件和超出本次页数的旧预览。
                    if previews.is_symlink() or previews.resolve() != previews:
                        raise ValueError('预览目录指向其他位置')
                    old = [p for p in previews.glob('page-*.png') if p.stem[5:].isdigit() and p.is_file()]
                    if target.is_file():
                        old.append(target)
                    if old:
                        backup = Path(tempfile.mkdtemp(prefix='previous-', dir=out))
                        for path in old:
                            path.rename(backup / path.name)
                    for png in (pdf.parent / 'previews').glob('*.png'):
                        png.rename(previews / png.name)
                    pdf.rename(target)
                issues.extend(pending)
                return {'status': 'rendered', 'pdf': str(target), 'pdf_sha256': digest,
                        'pdf_pages': len(slides), 'engine': engine, 'fonts': fonts}
            except Exception as exc:
                errors.append(f'{engine}: {exc}')
    except Exception as exc:
        errors.append(str(exc))
    reason = '; '.join(errors) or '未找到可用的 LibreOffice 或 PowerPoint COM'
    issues.append({'kind': 'render_unavailable', 'detail': reason})
    return {'status': 'unavailable', 'reason': reason, 'pdf': None, 'pdf_sha256': None,
            'pdf_pages': 0, 'engine': None, 'fonts': []}
