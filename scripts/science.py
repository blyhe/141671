"""逐条核对文本标记，不判断科学结论是否成立。"""
import re
import unicodedata
from contextlib import ExitStack
from decimal import Decimal
from functools import lru_cache

import sources


def _text(value):
    if isinstance(value, list):
        value = '\n'.join(map(str, value))
    value = re.sub(r'(?<=[a-zA-Zμµ])(?=[⁻⁺][⁰¹²³⁴⁵⁶⁷⁸⁹])', '^', str(value or ''))
    return unicodedata.normalize('NFKC', value).replace('−', '-')


_REF = re.compile(
    r'(?P<s>补充材料|补充|补|supplementary|supplemental|suppl\.?)?[ \t]*'
    r'(?P<label>图|表|(?<![a-z])fig(?:ure)?s?|(?<![a-z])tables?)\.?\s*'
    r'(?P<num>s?\s*\d+)(?P<panels>[ \t]*(?:\([a-z]\)|[a-z](?![a-z0-9]))'
    r'(?:[ \t]*(?:[-–—,、/&]|and|和|至)[ \t]*\(?[a-z]\)?(?![a-z0-9]))*)?', re.I)


_REF_LIST = re.compile(
    rf'(?P<head>{_REF.pattern})(?P<tail>(?:[ \t]*[,、][ \t]*s?\d+'
    r'(?:[a-z](?![a-z0-9])|\([a-z]\)|(?=[ \t]*(?:[,、;:。；)]|\Z))))+)', re.I)


def _expand_refs(text):
    # 仅在明确的连续编号前补标签，避免把逗号后的测量值当图号。
    def expand(m):
        label = (m['s'] or '') + m['label'] + ' '
        return m['head'] + re.sub(r'[,、][ \t]*', lambda sep: sep[0] + label, m['tail'])


    return _REF_LIST.sub(expand, text)

_PAGE = re.compile(r'(?:物理页(?:码)?|(?:physical|pdf)\s*pages?|pdf\s*p\.|pdf\s*页码?)'
                   r'\s*[:#]?\s*(\d+)|(?:pdf|物理)\s*第?\s*(\d+)\s*页', re.I)


def evidence_page(locator):
    match = _PAGE.search(_text(locator))
    return int(match[1] or match[2]) if match else None


def references(text):
    found = set()
    for m in _REF.finditer(_expand_refs(_text(text))):
        label = '表' if m['label'].lower().startswith(('表', 'tab')) else '图'
        number = re.sub(r'\s', '', m['num']).upper()
        if m['s'] and not number.startswith('S'):
            number = 'S' + number
        base = label + number
        panels = (m['panels'] or '').lower().replace('and', ',')
        if not panels:
            found.add(base)
        last = None
        for sep, letter in re.findall(r'([^a-z]*)([a-z])', panels):
            end = ord(letter.upper())
            start = last if last and re.search('[-–—至]', sep) else end
            found.update(base + chr(i) for i in range(min(start, end), end + 1))
            last = end
    return found


_ALIASES = {
    'h': '小时 时 hrs hr hours hour', 'min': '分钟 分 mins minutes minute',
    's': '秒 secs sec seconds second', 'd': '天 日 days day', '°C': '摄氏度',
    '%': 'percent', '倍': 'fold ×', 'mg': '毫克', 'g': '克', 'kg': '千克 公斤',
    'μg': '微克 ug', 'ml': '毫升 mL', 'μl': '微升 ul uL μL', 'l': '升 L', 'nm': '纳米',
    'μM': 'uM',
    'μm': '微米 um', 'mm': '毫米', 'cm': '厘米', 'm': '米', 'μmol': 'umol',
}
_UNITS = {alias: key for key, names in _ALIASES.items() for alias in [key, *names.split()]}
_UNIT = '|'.join(sorted(_UNITS, key=len, reverse=True)) + (
    r'|[pnumμk]?mol|[pnumμk]?g|[mk]?pa|[mk]?hz|[μmk]?v|[μmk]?a|[mk]?w|ms|rpm|ppm|ppb|k|例|次|人|个|组')
_NUM = r'[+-]?(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?'
_POWER = r'(?:\s*\^\s*[+-]?\d+|\d+)?'
_SYMBOL = rf'(?:°[ \t]*c|{_UNIT}|[pnumμk]?M)(?![a-zμ])'
_FACTOR = rf'(?:{_SYMBOL}|[a-zμΩ]+|[\u4e00-\u9fff]+){_POWER}'
_MEASURE = (rf'(?:{_SYMBOL}|(?-i:[a-zμ]*[A-ZΩ][a-zA-ZμΩ]*\b)){_POWER}'
            rf'(?:[ \t]*[/·⋅*][ \t]*(?:{_FACTOR}|\([^()\n]+\)))*')
_AMOUNT = re.compile(
    r'(?<![a-z0-9.])(?:(?P<tag>ph|n|p(?=\s*[<>=≤≥])|样本量|r2)\s*)?(?P<op>[<>]=?|[≤≥=:])?\s*'
    rf'(?P<num>{_NUM})(?:[ \t]*-?(?P<unit>{_MEASURE}))?'
    rf'(?:[ \t]*(?:[-–—~至到]|to\b)[ \t]*(?P<end>{_NUM})(?:[ \t]*(?P<endunit>{_MEASURE}))?)?', re.I)


def _unit(value):
    if not value:
        return ''
    # 只合并明列的别名；保留大小写、运算符和各因子的幂次，不做量纲换算。
    compact = re.sub(r'\s+', '', value)
    compact = re.sub(r'(?<=[^\d^+\-])(?=\d)', '^', compact)
    return re.sub(r'[^/·⋅*^+\d-]+', lambda m: _UNITS.get(m[0], m[0]), compact)


def _numbers(text):
    # 不把页码、图号和无单位的普通整数当作实验数值。
    text = _PAGE.sub(' ', _REF.sub(' ', _expand_refs(_text(text))))
    text = re.sub(r'(?<=\d),(?=\d{3}(?!\d))', '', text)
    text = re.sub(r'(?:第\s*\d+\s*页|(?:19|20)\d{2}年|\b(?:pages?|pp?\.)\s*\d+(?!\.\d))', ' ', text, flags=re.I)
    result = {}
    for m in _AMOUNT.finditer(text):
        tag = (m['tag'] or '').lower().replace('样本量', 'n')
        op = {'≤': '<=', '≥': '>=', '=': '', ':': ''}.get(m['op'], m['op'] or '')
        unit = _unit(m['unit'])
        number = Decimal(m['num'])
        if m['end']:
            # 区间整体核对；仅允许末端单位向前共享，不拆成可独立命中的端点。
            endunit = _unit(m['endunit'])
            if not (tag or op or unit or endunit or re.search(r'[.eE]', m[0])):
                continue
            number = (number, Decimal(m['end']))
            unit = (unit or endunit, endunit)
        elif not (tag or unit or op or re.search(r'[.eE]', m['num'])):
            continue
        result[tag, op, number, unit] = m[0].strip()
    return result


def compatible(ref, refs):
    # 图注常只标整图；不能用另一面板替代目标面板。
    base = ref.rstrip('ABCDEFGHIJKLMNOPQRSTUVWXYZ')
    return ref in refs or base in refs or (base == ref and any(
        r.rstrip('ABCDEFGHIJKLMNOPQRSTUVWXYZ') == base for r in refs))


def audit_science(pages, records, root, issues):
    with ExitStack() as stack:
        documents = {}

        @lru_cache(None)
        def read(path, physical):
            try:
                if path.suffix.lower() == '.txt':
                    text = path.read_text(encoding='utf-8-sig')
                elif path.suffix.lower() == '.pdf':
                    if physical is None:
                        return {}, set(), '未指明物理页'
                    if path not in documents:
                        documents[path] = stack.enter_context(sources._pdf(path))
                    doc = documents[path]
                    if not 1 <= physical <= len(doc):
                        return {}, set(), '物理页越界'
                    text = doc[physical - 1].get_text('text')
                else:
                    return {}, set(), '仅核对 PDF/TXT'
                return _numbers(text), references(text), '' if text.strip() else '无文本层'
            except (OSError, ValueError, RuntimeError, ImportError) as exc:
                return {}, set(), str(exc)

        for index, (page, rec) in enumerate(zip(pages, records), 1):
            checked, review, rows = [], [], []
            rec['science'] = {'checked': checked, 'review': review,
                              'scope': '仅比对文字标记；定性结论、条件归属及语义需人工复核'}

            def issue(kind, **item):
                review.append(dict(kind=kind, **item))
                issues.append(dict(page=rec.get('page', index), kind=kind, **item))

            for i, e in enumerate(page.get('evidence', []), 1):
                locator = e.get('locator', '')
                path = (root / (e.get('source') or '')).resolve()
                physical = evidence_page(locator) if path.suffix.lower() == '.pdf' else None
                numbers, actual, reason = read(path, physical)
                excerpt = e.get('excerpt', '')
                quoted, cited, labels = _numbers(excerpt), references(locator), references(excerpt)
                rows.append((i, quoted, numbers, cited, labels, actual))
                if reason or not quoted:
                    review.append({'evidence': i, 'reason': reason or '摘录无可自动核对的数值'})
                if not reason:
                    for key, token in quoted.items():
                        if key not in numbers:
                            issue('science_excerpt_number_not_found', evidence=i, value=token)
                    for ref in sorted(cited | labels):
                        if (actual and not compatible(ref, actual)) or (
                                ref in cited and labels and not compatible(ref, labels)):
                            issue('science_evidence_reference_mismatch', evidence=i, reference=ref)

            for field in ('visible_text', 'notes'):
                text = rec.get(field)
                if text is None:
                    review.append({'field': field, 'reason': '未提供落盘文本'})
                    continue
                for line in re.split(r'[\n。；;]', _text(text)):
                    refs = references(line)
                    candidates = [r for r in rows if not refs or any(
                        compatible(ref, r[3]) and all(not labels or compatible(ref, labels) for labels in r[4:])
                        for ref in refs)]
                    for ref in sorted(refs):
                        matches = [r for r in rows if compatible(ref, r[3])]
                        item = {'field': field, 'reference': ref}
                        if not matches:
                            issue('science_uncited_reference', **item)
                        elif not any(all(not labels or compatible(ref, labels) for labels in r[4:]) for r in matches):
                            issue('science_panel_mismatch', **item)
                        elif any(ref in r[5] and (not r[4] or ref in r[4]) for r in matches):
                            checked.append(item)
                        else:
                            review.append(dict(item, reason='图号或面板需对照原图'))
                    # 摘录和原文必须在同一条证据中命中，不跨来源拼接。
                    for key, token in _numbers(line).items():
                        ids = [i for i, quote, source, *_ in candidates if key in quote and key in source]
                        item = {'field': field, 'value': token}
                        if ids:
                            checked.append(dict(item, evidence=ids))
                        else:
                            issue('science_unsupported_number', **item)
            if not checked and not review:
                review.append({'reason': '无可自动核对的项目'})
