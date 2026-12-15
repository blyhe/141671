"""离线模板适配、逐页核验与交付入口。"""
import argparse
import csv
import json
import re
import unicodedata
from datetime import datetime, timezone
from pathlib import Path

from render import render
from sources import inspect, extract, crop, _sha, _save, _pdf
from science import audit_science, evidence_page, references, compatible

VERSION = 'weekly-skill-offline-0.4'


def write_text(shape, value, size):
    from pptx.enum.text import MSO_AUTO_SIZE
    from pptx.util import Pt

    frame = shape.text_frame
    frame.word_wrap = True
    frame.auto_size = MSO_AUTO_SIZE.NONE
    frame.text = str(value)
    # 只设置字号，不覆盖母版的字体族和主题色，也不自动缩字。
    for paragraph in frame.paragraphs:
        for run in paragraph.runs:
            run.font.size = Pt(size)


def picture(slide, figure, path):
    from PIL import Image
    from pptx.util import Inches

    x, y, w, h = (float(figure['box'][k]) for k in 'xywh')
    if min(w, h) <= 0:
        raise ValueError('图片容器宽高必须为正')
    with Image.open(path) as image:
        iw, ih = image.size
    mode = figure.get('fit', 'contain')
    if mode not in ('contain', 'crop'):
        raise ValueError('fit 只支持 contain 或 crop')
    scale = (min if mode == 'contain' else max)(w / iw, h / ih)
    nw, nh = iw * scale, ih * scale
    if mode == 'contain':
        x, y, w, h = x + (w - nw) / 2, y + (h - nh) / 2, nw, nh
    shape = slide.shapes.add_picture(str(path), Inches(x), Inches(y), Inches(w), Inches(h))
    # 在原图两侧等量裁去超出部分，而不是把整张图拉伸至容器比例。
    if mode == 'crop':
        shape.crop_left = shape.crop_right = max(0, (1 - w / nw) / 2)
        shape.crop_top = shape.crop_bottom = max(0, (1 - h / nh) / 2)
    return {'shape_id': shape.shape_id, 'path': str(path), 'fit': mode,
            'crop_ltrb': [shape.crop_left, shape.crop_top, shape.crop_right, shape.crop_bottom]}


def measure(shape, minimum, report):
    frame = shape.text_frame
    width = (shape.width - frame.margin_left - frame.margin_right) / 12700
    height = (shape.height - frame.margin_top - frame.margin_bottom) / 12700
    sizes = []
    needed = 0
    widest = 0
    # 按实际写入的字号和内边距估算换行；字形宽度和行距并非排版引擎实测。
    for para in frame.paragraphs:
        size = max((r.font.size.pt for r in para.runs if r.font.size), default=14)
        sizes.append(size)
        for line in para.text.split('\v'):
            used = 0
            needed += size * 1.2
            for token in re.findall(r'[A-Za-z0-9_.%-]+|.', line):
                length = sum(size * (1 if unicodedata.east_asian_width(c) in 'WF' else .55) for c in token)
                widest = max(widest, length)
                if used and used + length > width:
                    used = 0
                    needed += size * 1.2
                used += length
    info = {'shape_id': shape.shape_id, 'font_pt': sorted(set(sizes)),
            'available_pt': [round(width, 2), round(height, 2)],
            'estimated_pt': [round(widest, 2), round(needed, 2)]}
    if min(sizes) < minimum:
        report('font_below_minimum', **info)
    if widest > width:
        report('text_overflow_width', **info)
    if needed > height:
        report('text_overflow_height', **info)
    return info


def _hidden(shape):
    from layout_audit import _TRUE
    return any(n.get('hidden') in _TRUE for n in shape._element.xpath('./*/p:cNvPr'))


def expand_body(slide, prs, candidates, number, minimum, report=None):
    from pptx.util import Pt
    changes = []
    fixed = None
    for shape in candidates:
        errors = []
        metric = measure(shape, minimum, lambda kind, **kw: errors.append(kind))
        if errors != ['text_overflow_height'] or shape.is_placeholder or shape.rotation:
            continue
        for other in slide.shapes:
            if other.shape_id == shape.shape_id or _hidden(other):
                continue
            if None in (other.left, other.top, other.width, other.height) or other.rotation:
                errors.append('unknown_geometry')
                break
            overlaps = (shape.left < other.left + other.width and shape.left + shape.width > other.left
                        and shape.top < other.top + other.height and shape.top + shape.height > other.top)
            if overlaps:
                errors.append('geometry_overlap')
                break
        if len(errors) != 1:
            continue
        if fixed is None:
            try:
                from layout_audit import obstacles
                fixed = list(obstacles(slide, prs))
            except Exception as exc:
                if report is None:
                    raise
                report('repair_incomplete', check='obstacles', shape_id=shape.shape_id, detail=str(exc))
                return changes
        frame = shape.text_frame
        height = Pt(metric['estimated_pt'][1] + 5) + frame.margin_top + frame.margin_bottom
        x, y, right, bottom = shape.left, shape.top, shape.left + shape.width, shape.top + height
        if min(x, y) < 0 or right > prs.slide_width or bottom + Pt(12) > prs.slide_height:
            continue
        occupied = list(fixed)
        for other in slide.shapes:
            if other.shape_id == shape.shape_id or _hidden(other):
                continue
            if None in (other.left, other.top, other.width, other.height) or other.rotation:
                break
            occupied.append((other.left, other.top, other.left + other.width, other.top + other.height))
        else:
            if any(x < c and right > a and y < d and bottom + Pt(3) > b for a, b, c, d in occupied):
                continue
            changes.append({'action': 'expand_body', 'page': number, 'shape_id': shape.shape_id,
                            'before_pt': shape.height.pt, 'after_pt': height / 12700})
            shape.height = height
    return changes


def check_slide(slide, page, rec, prs, minimum, report):
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    layout = slide.slide_layout
    master = prs.slide_masters[rec['master_index']]
    expected = master.slide_layouts[rec['layout_index']]
    rec.update(layout_part=str(layout.part.partname), master_part=str(layout.slide_master.part.partname),
               placeholders=[], text_metrics=[])
    if layout.part != expected.part or layout.slide_master.part != master.part:
        report('broken_layout_master_chain')
    valid = {s.placeholder_format.idx for s in layout.placeholders}
    rects, text = [], []
    for s in slide.shapes:
        if s.is_placeholder:
            idx = s.placeholder_format.idx
            rec['placeholders'].append(idx)
            if idx not in valid:
                report('broken_placeholder_chain', idx=idx)
        if _hidden(s):
            continue
        has_text = s.has_text_frame and s.text.strip()
        if not has_text and s.shape_type != MSO_SHAPE_TYPE.PICTURE:
            continue
        if has_text:
            text.append(s.text)
        if None in (s.left, s.top, s.width, s.height):
            report('unknown_geometry', shape_id=s.shape_id)
            continue
        if has_text:
            rec['text_metrics'].append(measure(s, minimum, report))
        x, y, right, bottom = s.left, s.top, s.left + s.width, s.top + s.height
        if min(x, y) < 0 or min(s.width, s.height) <= 0 or right > prs.slide_width or bottom > prs.slide_height:
            report('out_of_bounds', shape_id=s.shape_id)
        for a, b, c, d, sid in rects:
            if min(right, c) > max(x, a) and min(bottom, d) > max(y, b):
                report('geometry_overlap', shape_ids=[sid, s.shape_id])
        rects.append((x, y, right, bottom, s.shape_id))
    if not rects:
        report('blank_slide')
    notes = slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
    if not notes or not notes.text.strip():
        report('missing_notes')
    elif notes.text != page.get('notes'):
        report('notes_mismatch')
    rec['visible_text'] = '\n'.join(text)
    rec['notes'] = notes.text if notes else ''
    visible = references(rec['visible_text'])
    cited = set()
    for entry in page.get('evidence', []):
        cited.update(references(entry.get('locator')))
    for ref in sorted(r for r in visible if not compatible(r, cited)):
        report('uncited_figure_table_reference', reference=ref)
    for f in page.get('figures', []):
        ref = references(f.get('ref', ''))
        if not ref or not ref <= visible or not all(compatible(r, cited) for r in ref):
            report('figure_reference_mismatch', path=f['path'], reference=f.get('ref'))


def migration_csv(out, rows, old_count, count, issues):
    old, new, deleted = set(), set(), []
    valid_rows = []
    with (out / 'migration.csv').open('w', newline='', encoding='utf-8-sig') as file:
        writer = csv.writer(file)
        writer.writerow(['old_page', 'new_pages', 'action', 'reason', 'deleted'])
        for row in rows:
            if not isinstance(row, dict):
                issues.append({'kind': 'invalid_migration', 'row': row})
                writer.writerow([str(row), '', 'invalid', 'migration 行不是对象', False])
                continue
            src, raw = row.get('old_page'), row.get('new_pages', [])
            action, reason = row.get('action'), row.get('reason')
            # new_pages 必须是数组；类型写错只把该行记为无效，不中断整轮构建。
            malformed = not isinstance(raw, list)
            dst = [] if malformed else raw
            duplicate = any(dst.count(target) > 1 for target in dst)
            remove = action in ('delete', '删除')
            added = src is None and action in ('add', '新增') and dst
            if malformed:
                issues.append({'kind': 'invalid_migration', 'row': row, 'detail': 'new_pages 必须是数组'})
            elif not action or not reason or remove != (not dst) or duplicate:
                issues.append({'kind': 'invalid_migration', 'row': row})
            valid_src = added or (type(src) is int and 1 <= src <= old_count and src not in old)
            if not added:
                if not valid_src:
                    issues.append({'kind': 'invalid_old_page', 'old_page': src})
            valid_targets = [target for target in dst if type(target) is int and 1 <= target <= count]
            if len(valid_targets) != len(dst):
                for target in dst:
                    if type(target) is not int or not 1 <= target <= count:
                        issues.append({'kind': 'invalid_new_page', 'new_page': target})
            valid_row = bool(not malformed and action and reason and remove == (not dst) and not duplicate
                             and valid_src and len(valid_targets) == len(dst)
                             and (not added or action in ('add', '新增')))
            if valid_row:
                valid_rows.append(row)
                new.update(valid_targets)
                if not added:
                    old.add(src)
                    if remove:
                        deleted.append(src)
            writer.writerow([src, ';'.join(map(str, dst)), action, reason, remove and not dst])
    for side, seen, total in [('old', old, old_count), ('new', new, count)]:
        missing = sorted(set(range(1, total + 1)) - seen)
        if missing:
            issues.append({'kind': f'migration_{side}_page_coverage', f'missing_{side}_pages': missing})
    return deleted, valid_rows


def _contract_value_valid(value, spec):
    if not isinstance(spec, dict):
        spec = {'type': spec}
    expected = spec.get('type')
    expected_types = {'array': list, 'object': dict, 'integer': int, 'number': (int, float),
                      'string': str, 'boolean': bool}
    if expected in expected_types:
        if expected == 'integer' and type(value) is not int:
            return False
        if expected == 'number' and type(value) not in (int, float):
            return False
        if expected not in ('integer', 'number') and not isinstance(value, expected_types[expected]):
            return False
    if 'enum' in spec and value not in spec['enum']:
        return False
    if isinstance(value, dict):
        if any(key not in value for key in spec.get('required', [])):
            return False
        return all(key not in value or _contract_value_valid(value[key], child)
                   for key, child in spec.get('properties', {}).items())
    if isinstance(value, list) and isinstance(spec.get('items'), dict):
        return all(_contract_value_valid(item, spec['items']) for item in value)
    return True


def _normalize(key):
    """把字段名归一成下划线小写，便于比对别名。"""
    return re.sub(r'(?<=[a-z])(?=[A-Z])', '_', str(key)).lower().replace('-', '_')


def _aliases(key):
    """返回字段名的几种写法：原样小写、下划线小写、去掉 _path/_file 后缀。"""
    name = _normalize(key)
    return {str(key).lower(), name, re.sub(r'_(path|file)$', '', name)}


# 核心事实字段只能取真实值，不接受计划或契约字段覆盖。
PROTECTED = {'case_id', 'status', 'run_status', 'runstatus', 'state', 'version', 'artifacts',
             'pptx_path', 'pdf_path', 'pptx_output', 'pdf_output', 'editable_pptx', 'presentation',
             'slide_count', 'pages', 'pptx', 'pdf', 'main_result', 'input_id'}
STATUS_ALIASES = {'status', 'run_status', 'runstatus', 'state'}


def _contract_specs(contract):
    # 原样保留字段名；支持直接字段表、字段列表和常见的对象结构声明。
    specs = contract
    if isinstance(contract, dict):
        specs = contract.get('properties', contract.get('fields', contract.get('required_fields', contract)))
        if specs is contract and set(contract) <= {'type', 'required'}:
            specs = contract.get('required', [])
    if isinstance(specs, list):
        specs = {v if isinstance(v, str) else v.get('name', v.get('field')): v if isinstance(v, dict) else {} for v in specs}
    return specs


def map_contract(contract, result, explicit, issues, *, rendered=None):
    specs = _contract_specs(contract)
    if not isinstance(specs, dict):
        issues.append({'kind': 'unsupported_contract'})
        return
    paths = result['artifacts']
    values = {**paths, **result, 'result': result['main_result'], 'outputs': paths,
              'run_status': result['status'], 'state': result['status'],
              'editable_pptx': paths['pptx'], 'presentation': paths['pptx'], 'slide_count': result['main_result']['pages'],
              'evidence_map': result['page_evidence'], 'preview_pngs': paths['previews'],
              'pptx_output': paths['pptx'], 'pdf_output': paths['pdf'], 'evidence_csv': paths['evidence'],
              'source_files': result['sources'], 'changes': result['change_record'],
              'change_log': result['change_record'], 'change_records': result['change_record'],
              'rendering': result['render'], 'render_record': result['render'],
              'limitations': result['uncertainty'], 'skill_version': VERSION, 'input_id': result['case_id']}
    real = {'case_id': result['case_id'], 'input_id': result['case_id'], 'status': result['status'], 'run_status': result['status'],
            'runstatus': result['status'], 'state': result['status'], 'version': result['version'],
            'artifacts': result['artifacts'], 'main_result': result['main_result'],
            'pptx': paths['pptx'], 'pptx_path': paths['pptx'], 'pptx_output': paths['pptx'],
            'editable_pptx': paths['pptx'], 'presentation': paths['pptx'],
            'pdf': paths['pdf'], 'pdf_path': paths['pdf'], 'pdf_output': paths['pdf'],
            'slide_count': result['main_result']['pages'], 'pages': result['main_result']['pages']}

    def real_value(key):
        for alias in _aliases(key):
            if alias in real:
                return real[alias]
        return None

    reserved = PROTECTED | set(values)
    for key, value in explicit.items():
        if _aliases(key) & reserved:
            # 试图覆盖核心事实时记录问题，不静默忽略，也不写入伪造值。
            issues.append({'kind': 'protected_field_override_rejected', 'field': key})
        else:
            result[key] = value
    status_specs = {}
    for key, spec in specs.items():
        if not isinstance(key, str) or not key:
            issues.append({'kind': 'invalid_contract_field'})
            continue
        name = re.sub(r'_(path|file)$', '', _normalize(key))
        if key not in result:
            # 核心字段一律取真实值，其余字段才允许由 result_fields 补充。
            result[key] = real_value(key) if _aliases(key) & PROTECTED else values.get(name, values.get(key.lower()))
        if _aliases(key) & STATUS_ALIASES:
            status_specs[key] = spec
            continue
        value = result.get(key)
        field_spec = spec if isinstance(spec, dict) else {'type': spec}
        expected = field_spec.get('type')
        if value is None:
            issues.append({'kind': 'unmapped_contract_field', 'field': key})
        elif not _contract_value_valid(value, field_spec):
            issues.append({'kind': 'contract_type_mismatch', 'field': key, 'expected': expected,
                           'enum': field_spec.get('enum')})
    required = contract.get('required', []) if isinstance(contract, dict) else []
    if isinstance(required, list):
        for key in required:
            if key not in specs or result.get(key) is None:
                issues.append({'kind': 'missing_required_contract_field', 'field': key})

    # 先依据所有非状态检查和导出结果确定候选值，再验证所有状态别名。
    candidate = 'complete' if rendered is True and not issues else 'partial'
    for key, spec in status_specs.items():
        if not _contract_value_valid(candidate, spec):
            field = spec if isinstance(spec, dict) else {'type': spec}
            issues.append({'kind': 'contract_type_mismatch', 'field': key, 'expected': field.get('type'),
                           'enum': field.get('enum'), 'actual': candidate})
    status = 'partial' if rendered is not None and issues else candidate
    for key in result:
        if _aliases(key) & STATUS_ALIASES:
            result[key] = status


def _build(plan_path, out):
    from pptx import Presentation
    from layout_audit import audit_layout
    from pptx.util import Inches

    plan_path, out = Path(plan_path).resolve(), Path(out).resolve()
    plan = json.loads(plan_path.read_text(encoding='utf-8-sig'))
    root = Path(plan.get('base_dir', plan_path.parent))
    plan['base_dir'] = str(root)
    pages = plan['pages']
    if not pages:
        raise ValueError('pages 不得为空')
    issues, files, records, evidence = [], {}, [], []
    _save(out / 'plan.used.json', plan)

    def source(name, role):
        path = (root / name).resolve()
        if path not in files:
            files[path] = {'path': str(path), 'sha256': _sha(path) if path.is_file() else None, 'roles': []}
        if role not in files[path]['roles']:
            files[path]['roles'].append(role)
            if not files[path]['sha256']:
                issues.append({'kind': 'missing_' + role, 'path': str(path)})
        return path

    case = {}
    if plan.get('case'):
        path = source(plan['case'], 'case')
        if path.is_file():
            case = json.loads(path.read_text(encoding='utf-8-sig'))
            if 'output_contract' not in case:
                issues.append({'kind': 'missing_case_contract'})
    case_id = case.get('case_id', plan.get('case_id'))
    if not case_id or case_id != plan.get('case_id', case_id):
        issues.append({'kind': 'invalid_case_id'})
    for item in plan.get('sources', []):
        source(item['path'] if isinstance(item, dict) else item, 'source')
    template = source(plan['template'], 'template')
    inventory = inspect(template, out / 'template.json')
    old_count = 0
    if plan.get('start'):
        start = source(plan['start'], 'start_deck')
        if start.is_file():
            old_count = inspect(start, out / 'start.json')['slide_count']
    rows = plan.get('migration', [])
    if not isinstance(rows, list):
        issues.append({'kind': 'invalid_migration', 'detail': 'migration 必须是数组'})
        rows = []
    deleted, valid_rows = migration_csv(out, rows, old_count, len(pages) if plan.get('start') or rows else 0, issues)
    constraints = plan.get('constraints', {})
    for key, actual in [('slide_count', len(pages)), ('seconds', sum(p.get('seconds', 0) for p in pages))]:
        if key in constraints and actual != constraints[key]:
            issues.append({'kind': key + '_mismatch', 'expected': constraints[key], 'actual': actual})
    prs = Presentation(str(template))
    # 保留目标包的主题、母版与版式；移除样例页及其关系。
    ids = prs.slides._sldIdLst
    for sid in list(ids):
        prs.part.drop_rel(sid.rId)
        ids.remove(sid)
    # 两轮均按同一页序收集问题。
    def report(kind, **kw):
        issues.append({'page': number, 'kind': kind, **kw})

    for number, page in enumerate(pages, 1):
        mi, li = page.get('master', 0), page.get('layout', 0)
        if isinstance(li, list):
            mi, li = li
        matches = [r for r in inventory['layouts'] if r['master_index'] == mi and li in (r['layout_index'], r['name'])]
        if len(matches) != 1:
            report('missing_or_ambiguous_layout', master=mi, layout=li)
            matches = inventory['layouts']
        mi, li = matches[0]['master_index'], matches[0]['layout_index']
        slide = prs.slides.add_slide(prs.slide_masters[mi].slide_layouts[li])
        rec = {'page': number, 'master_index': mi, 'layout_index': li, 'figures': [],
               'old_pages': [r.get('old_page') for r in valid_rows if number in r.get('new_pages', []) and type(r.get('old_page')) is int]}
        records.append(rec)
        slots = dict(page.get('slots', {}))
        title = slide.shapes.title
        if page.get('title'):
            if title is None:
                report('missing_title_slot')
            else:
                slots.setdefault(str(title.placeholder_format.idx), page['title'])
        size = page.get('font_size', 18)
        for s in slide.placeholders:
            key = str(s.placeholder_format.idx)
            if key in slots and s.has_text_frame:
                is_title = title is not None and s.shape_id == title.shape_id
                write_text(s, slots.pop(key), page.get('title_font_size', 28) if is_title else size)
        if slots:
            report('missing_slots', indices=list(slots))
        candidates = []
        for box in page.get('boxes', []):
            if min(box['w'], box['h']) <= 0:
                report('invalid_box', box=box)
                continue
            shape = slide.shapes.add_textbox(*(Inches(box[k]) for k in 'xywh'))
            write_text(shape, box['text'], box.get('font_size', size))
            if box.get('role', 'body') == 'body' and not box.get('locked') and not constraints.get('fixed_geometry'):
                candidates.append(shape)
        for f in page.get('figures', []):
            path = source(f['path'], 'image')
            if not path.is_file():
                report('missing_figure', path=str(path))
                continue
            try:
                rec['figures'].append(picture(slide, f, path))
            except (OSError, ValueError, KeyError) as exc:
                report('bad_image', path=str(path), detail=str(exc))
        rec['repairs'] = expand_body(slide, prs, candidates, number, constraints.get('min_font_pt', 12), report)
        if page.get('notes'):
            frame = slide.notes_slide.notes_text_frame
            if frame is not None:
                frame.text = page['notes']
        if not page.get('evidence'):
            report('missing_evidence')
        for e in page.get('evidence', []):
            if not all(e.get(k) for k in ('source', 'locator', 'excerpt', 'supports')):
                report('incomplete_evidence')
            if e.get('source'):
                evidence_source = source(e['source'], 'source')
                physical = evidence_page(e.get('locator', ''))
                if physical is not None and evidence_source.is_file() and evidence_source.suffix.lower() == '.pdf':
                    try:
                        with _pdf(evidence_source) as document:
                            if physical < 1 or physical > len(document):
                                report('evidence_locator_page_out_of_range', locator=e.get('locator'),
                                       source=str(evidence_source), pdf_pages=len(document))
                    except Exception as exc:
                        report('evidence_locator_pdf_unreadable', path=str(evidence_source), detail=str(exc))
            evidence.append({**e, 'page': number})
    pptx = out / 'presentation.pptx'
    prs.save(pptx)
    # 重开落盘文件核对真实继承链、文字、备注与内容框，而不是仅核对计划。
    saved = Presentation(str(pptx))
    for number, slide in enumerate(saved.slides, 1):
        check_slide(slide, pages[number - 1], records[number - 1], saved, constraints.get('min_font_pt', 12), report)
    with (out / 'evidence.csv').open('w', newline='', encoding='utf-8-sig') as file:
        writer = csv.writer(file)
        keys = ['page', 'source', 'locator', 'excerpt', 'supports', 'uncertainty']
        writer.writerow(keys)
        for e in evidence:
            writer.writerow(['; '.join(map(str, e[k])) if isinstance(e.get(k), list) else e.get(k, '') for k in keys])
    for audit, args in [(audit_layout, (saved, pages, records, issues)),
                        (audit_science, (pages, records, root, issues))]:
        try:
            audit(*args)
        except Exception as exc:
            issues.append({'kind': 'audit_incomplete', 'check': audit.__name__, 'detail': str(exc)})
    exported = render(pptx, out, issues)
    paths = {key: str(out / filename) for key, filename in {
        'pptx': pptx.name, 'template': 'template.json', 'plan': 'plan.used.json', 'run': 'run.json',
        'preflight': 'preflight.json', 'migration': 'migration.csv', 'evidence': 'evidence.csv'}.items()}
    if plan.get('start') and start.is_file():
        paths['start'] = str(out / 'start.json')
    paths['pdf'] = exported['pdf']
    paths['previews'] = [str(out / 'previews' / f'page-{i:03d}.png') for i in range(1, exported['pdf_pages'] + 1)]
    changes = rows + plan.get('changes', []) + [fix for rec in records for fix in rec['repairs']]
    if not changes:
        changes = [{'action': 'build', 'new_pages': list(range(1, len(pages) + 1))}]
    result = {'case_id': case_id, 'status': 'partial', 'version': VERSION, 'artifacts': paths,
              'main_result': {'pptx': str(pptx), 'pages': len(saved.slides), 'pdf': exported['pdf']},
              'sources': list(files.values()), 'evidence': paths['evidence'], 'page_evidence': evidence,
              'slides': records, 'render': exported, 'uncertainty': list(plan.get('uncertainty', [])),
              'change_record': changes, 'deleted_pages': deleted, 'issues': issues}
    contract = case.get('output_contract', plan.get('output_contract', {}))
    map_contract(contract, result, plan.get('result_fields', {}), issues, rendered=exported['status'] == 'rendered')
    if result['status'] != 'complete':
        result['uncertainty'].append({'kind': 'preflight', 'issues': issues})
    _save(out / 'preflight.json', {'status': 'issues' if issues else 'pass', 'issues': issues, 'slides': records,
                                   'scope': '版式与装饰矩形、字号估算、来源核对及导出检查。仍需逐页核对科学语义和视觉效果。'})
    _save(out / 'run.json', {'version': VERSION, 'time_utc': datetime.now(timezone.utc).isoformat(),
                             'sources': result['sources'], 'plan': str(plan_path), 'plan_sha256': _sha(plan_path),
                             'template_sha256': inventory['sha256'], 'pptx_sha256': _sha(pptx),
                             'render': exported, 'change_record': changes})
    return _save(out / 'result.json', result)


def build(plan_path, out):
    out = Path(out).resolve()
    try:
        return _build(plan_path, out)
    except Exception as exc:
        out.mkdir(parents=True, exist_ok=True)
        status = 'failed'
        # 失败时只引用当前计划，避免沿用上一次成功运行的产物和证据。
        case_id, contract = None, {}
        try:
            path = Path(plan_path).resolve()
            plan = json.loads(path.read_text(encoding='utf-8-sig'))
            case_id = plan.get('case_id')
            contract = plan.get('output_contract', {})
            if plan.get('case'):
                case_path = Path(plan.get('base_dir', path.parent)) / plan['case']
                case = json.loads(case_path.read_text(encoding='utf-8-sig'))
                case_id = case.get('case_id', case_id)
                contract = case.get('output_contract', contract)
        except (ValueError, OSError, AttributeError, TypeError):
            pass
        partial = {'case_id': case_id, 'version': VERSION, 'artifacts': {}, 'main_result':
                       {'pptx': None, 'pdf': None, 'pages': 0}, 'sources': [], 'page_evidence': [],
                       'slides': [], 'render': {'status': 'unavailable', 'pdf': None, 'pdf_pages': 0,
                                                'engine': None, 'fonts': []}, 'uncertainty': [],
                       'change_record': [], 'deleted_pages': []}
        partial['status'] = status
        partial['issues'] = partial.get('issues', []) + [{'kind': 'build_failed', 'detail': str(exc)}]
        partial['uncertainty'] = partial.get('uncertainty', []) + [{'kind': 'build_failed'}]
        try:
            specs = _contract_specs(contract)
        except (AttributeError, TypeError):
            specs = {}
        if isinstance(specs, dict):
            for key in specs:
                if isinstance(key, str) and _aliases(key) & STATUS_ALIASES:
                    partial[key] = status
        return _save(out / 'result.json', partial)


def main():
    parser = argparse.ArgumentParser()
    commands = parser.add_subparsers(dest='cmd', required=True)
    for cmd, flag in [('inspect', '--deck'), ('extract', '--input'), ('crop', '--input'), ('build', '--plan')]:
        sub = commands.add_parser(cmd)
        sub.add_argument(flag, required=True)
        sub.add_argument('--out', required=True)
        if cmd == 'inspect':
            sub.add_argument('--assets')
        if cmd == 'crop':
            sub.add_argument('--page', required=True, type=int)
            sub.add_argument('--rect', required=True, nargs=4, type=float)
    args = parser.parse_args()
    if args.cmd == 'inspect':
        inspect(args.deck, args.out, args.assets)
    elif args.cmd == 'extract':
        extract(args.input, args.out)
    elif args.cmd == 'crop':
        crop(args.input, args.page, args.rect, args.out)
    else:
        print(json.dumps(build(args.plan, args.out), indent=2))


if __name__ == '__main__':
    main()
