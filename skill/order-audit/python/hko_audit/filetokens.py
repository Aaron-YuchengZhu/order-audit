# -*- coding: utf-8 -*-
"""PO 文件名技术 token 核对，2.7.0。

业务改单时会直接改 PO 文件名（如去掉 UV++），但单元格品名可能没同步。
旧版只拿「单元格品名」当权威，文件名技术位不进判定，因而漏报。

本模块只做高置信 token：
    膜层 UV++ / UV400 / UV420 / HCT / HMC / PMC / EMI
    材质 MR-8 / MR8 / CR-8 ...
判定条件保守：token 在 PO 单元格品名 + 二维表品名同时出现，才算文件名漏写；
反向（文件名写、单元格和二维表都没写）也算文件名多写。
只有 PO 单元格或只有二维表出现的差异交给 namecheck，避免重复报。
"""
import os
import re
import unicodedata

from .fivestep import STEPS, _diameters

# (canonical, regex) —— display 取原文，canonical 只用于跨写法归并
_COAT_TOKENS = [
    ('UV400', r'UV\s*\+{2,3}|UV\s*-?\s*400'),
    ('UV420', r'UV\s*-?\s*420'),
    # 中文品名紧邻膜层码（如「高散HCT MR7」）时 \b 不成立，改用前后非字母数字断言。
    ('HCT', r'(?<![A-Za-z0-9])HCT(?![A-Za-z0-9])'),
    ('HMC', r'(?<![A-Za-z0-9])HMC(?![A-Za-z0-9])'),
    ('PMC', r'(?<![A-Za-z0-9])PMC(?![A-Za-z0-9])'),
    ('EMI', r'(?<![A-Za-z0-9])EMI(?![A-Za-z0-9])'),
]
_MAT_TOKENS = [
    ('MR', r'\bMR\s*[-– ]?\s*(\d{1,2})\b'),
    ('CR', r'\bCR\s*[-– ]?\s*(\d{1,2})\b'),
]


def _norm(s):
    s = unicodedata.normalize('NFKC', str(s or ''))
    return s.replace('＋', '+').replace('－', '-').upper()


def _tokens(text):
    """返回 {canonical: display_raw}。"""
    t = _norm(text)
    out = {}
    for canonical, pat in _COAT_TOKENS:
        m = re.search(pat, t, re.I)
        if m:
            raw = re.sub(r'\s+', '', m.group(0)).upper()
            if canonical in ('UV400', 'UV420'):
                raw = canonical if '+' not in raw else raw
            out[canonical] = raw
    for family, pat in _MAT_TOKENS:
        for m in re.finditer(pat, t, re.I):
            out['%s%s' % (family, m.group(1))] = '%s-%s' % (family, m.group(1))
    return out


def _po_cell_text(po_file):
    try:
        from .namecheck import po_product
        info = po_product(po_file)
        return (info or {}).get('name', '') or ''
    except Exception:
        return ''


def _merge_token_info(merge_file):
    """返回 (全量 token, 同 sheet 品名冲突 token)。

    只把「同一 sheet 的品名格里有的写 UV++、有的没写」视为真实改单证据；
    历史基线里大量文件名写 UV、单元格统一写 UV++ 属业务惯用简写，不能报。
    """
    all_tokens, conflicts = {}, set()
    try:
        from .namecheck import scan_merge
        for sh in scan_merge(merge_file):
            cells = [pc.get('value') or '' for pc in (sh.get('prod_cells') or [])]
            if not cells:
                continue
            per = [_tokens(v) for v in cells]
            for t in per:
                for k, v in t.items():
                    all_tokens.setdefault(k, v)
            # 同为直径 65 与 75 的系列冲突不是 UV++ 改单证据；只在
            # 所有品名格直径一致、仅技术 token 有无不一致时才算冲突。
            dia_sets = {frozenset(_diameters(v)) for v in cells}
            if len(dia_sets) != 1:
                continue
            for k in set().union(*[set(t) for t in per]) if per else set():
                hits = [k in t for t in per]
                if any(hits) and not all(hits):
                    conflicts.add(k)
    except Exception:
        pass
    return all_tokens, conflicts


def _finding(field, raw, should_is_empty, po_leaf, merge_leaf):
    should = raw if should_is_empty else '空'
    actual = '空' if should_is_empty else raw
    label = 'PO文件名%s' % field
    detail = '%s：%s → %s' % (label, should, actual)
    return {
        'step_name': STEPS['3'],
        'level': '不一致',
        'detail': detail,
        'should': should,
        'actual': actual,
        'fields': [label],
        'kind': 'product',
        'area': '客户PO文件名',
        'locations': [po_leaf, merge_leaf],
    }


def check_order(po_file, merge_file):
    """返回 (findings, covered_canonicals)；covered 用于抑制 namecheck 重复膜层行。"""
    if not po_file or not os.path.isfile(po_file):
        return [], set()
    po_leaf = os.path.basename(po_file)
    merge_leaf = os.path.basename(merge_file) if merge_file else ''
    fname = os.path.splitext(po_leaf)[0]
    fname_tokens = _tokens(fname)
    po_tokens = _tokens(_po_cell_text(po_file))
    mg_tokens, mg_conflicts = _merge_token_info(merge_file)

    findings, covered = [], set()
    for canonical in sorted(set(fname_tokens) | set(po_tokens) | set(mg_tokens)):
        in_fname = canonical in fname_tokens
        in_po = canonical in po_tokens
        in_mg = canonical in mg_tokens
        # 2.7.0 保守口径：文件名 token 差异必须同时有「二维表同 sheet 品名冲突」
        # 才报。历史基线里文件名 UV / 单元格 UV++ 是惯用简写，不视为改单。
        if canonical not in mg_conflicts:
            continue
        # 文件名漏写：PO 单元格 + 二维表都有，只有文件名没有
        if in_po and in_mg and not in_fname:
            raw = po_tokens.get(canonical) or mg_tokens[canonical]
            field = '膜层' if canonical in dict(_COAT_TOKENS) else '材质'
            findings.append(_finding(field, raw, True, po_leaf, merge_leaf))
            covered.add(canonical)
            continue
        # 文件名多写：文件名有，PO 单元格和二维表都没有
        if in_fname and not in_po and not in_mg:
            raw = fname_tokens[canonical]
            field = '膜层' if canonical in dict(_COAT_TOKENS) else '材质'
            findings.append(_finding(field, raw, False, po_leaf, merge_leaf))
            covered.add(canonical)
    return findings, covered


def suppress_namecheck_coat(findings, canonicals):
    """namecheck 已报「膜层：UV400 → 空」时，用原始 UV++ 行替换，避免重复。"""
    if not canonicals:
        return findings
    out = []
    for f in findings:
        fields = list(f.get('fields') or [])
        if '膜层' not in fields:
            out.append(f)
            continue
        shoulds = str(f.get('should') or '').split('；')
        actuals = str(f.get('actual') or '').split('；')
        details = str(f.get('detail') or '').split('；')
        keep = []
        for i, name in enumerate(fields):
            old = shoulds[i] if i < len(shoulds) else ''
            new = actuals[i] if i < len(actuals) else ''
            if name == '膜层' and old in canonicals and new == '空':
                continue
            keep.append(i)
        if len(keep) == len(fields):
            out.append(f)
            continue
        if not keep:
            f['hidden'] = True
            out.append(f)
            continue
        f['fields'] = [fields[i] for i in keep]
        f['should'] = '；'.join(shoulds[i] if i < len(shoulds) else '' for i in keep)
        f['actual'] = '；'.join(actuals[i] if i < len(actuals) else '' for i in keep)
        f['detail'] = '；'.join(details[i] if i < len(details) else '' for i in keep)
        out.append(f)
    return out
