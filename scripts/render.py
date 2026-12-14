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
        for i, (page, paragraphs) in enumerate(zip(doc, slides), 1):
            fonts.update(font[3].split('+', 1)[-1] for font in page.get_fonts())
            # 按段落核对，允许换行和不同形状的读取顺序变化，保留重复段落计数。
            actual = _normal(page.get_text())
            missing = 0
            for text in sorted(paragraphs, key=len, reverse=True):
                if text not in actual:
                    missing += 1
                else:
                    actual = actual.replace(text, '\0', 1)
            if missing:
                issues.append({'kind': 'pdf_text_mismatch', 'page': i,
                               'missing_paragraphs': missing, 'paragraphs': len(paragraphs)})
            pix = page.get_pixmap(matrix=fitz.Matrix(1.5, 1.5), alpha=False)
            pix.save(str(previews / f'page-{i:03d}.png'))
    return sorted(fonts)


def render(pptx: Path, out: Path, issues: list) -> dict:
    from pptx import Presentation

    errors = []
    try:
        prs = Presentation(str(pptx))
        # 依照演示顺序读取幻灯片正文（含组合形状和表格），排除备注与动态字段。
        slides = [[text for p in slide.shapes._spTree.xpath('.//a:p')
                   if (text := _normal(''.join(p.xpath('./a:r/a:t/text()'))))]
                  for slide in prs.slides]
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
                    for png in (pdf.parent / 'previews').glob('*.png'):
                        png.replace(previews / png.name)
                    pdf.replace(target)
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
