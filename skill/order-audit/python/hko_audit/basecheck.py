# -*- coding: utf-8 -*-
"""Base（弯度）明细核对，2.7.0。

客户 PO 的 `Diameter | Base | Order QTY` 明细型模板，以前进不了 po_groups，
A 段只能降级「包内无可解析的客户 PO」。本模块直接按数量档位比较：

    PO Base 501 / 数量 10  ->  业务口径 500
    二维表 Base 300 / 数量 10 -> 300
    报：Base（数量10）：500 → 300

口径：501/601/1001 的个位尾缀是 PO 编码位，业务弯度取去掉个位后的整数；
已是整百的 300/600/1000 原样保留。
"""
import os
import re

from .excel import read_sheets, cell_text
from .fivestep import STEPS

_BASE_HDR = {'base', 'base curve', 'basecurve', '弯度', '基弯'}
_QTY_HDR = {
    'qty', 'quantity', '数量', 'order qty', 'order quantity',
    'ordered qty', 'ordered quantity', 'order quantity in pcs',
}


def _num(v):
    s = str(cell_text(v) or '').strip().replace(',', '')
    if not re.fullmatch(r'\d+(?:\.\d+)?', s):
        return None
    n = float(s)
    return n if n > 0 else None


def _canon_base(v):
    """501→500、601→600、1001→1000；300/600 原样。"""
    s = str(cell_text(v) or '').strip().replace(',', '')
    m = re.fullmatch(r'(\d+)(?:\.0+)?', s)
    if not m:
        return None
    n = int(m.group(1))
    # 个位是 PO 编码位，业务弯度一律抹掉个位：
    # 1→0、59→50、501→500、601→600、707→700、1007→1000；300/600 原样。
    return str(n - (n % 10))


def _find_base_header(rows):
    for i, row in enumerate(rows[:30]):
        low = [str(cell_text(v) or '').strip().lower().rstrip(':：') for v in row]
        bi = next((j for j, c in enumerate(low) if c in _BASE_HDR), None)
        qi = next((j for j, c in enumerate(low) if c in _QTY_HDR), None)
        if bi is not None and qi is not None and bi != qi:
            return i, bi, qi
    return None


def _parse_buckets(path, skip_per_set=False):
    """返回 {数量: set(业务弯度)}, 来源描述。"""
    buckets = {}
    src = ''
    try:
        sheets = read_sheets(path)
    except Exception:
        return buckets, src
    leaf = os.path.basename(path)
    for sname, rows in sheets.items():
        if skip_per_set and '每套' in sname:
            continue
        hdr = _find_base_header(rows)
        if not hdr:
            continue
        hi, bi, qi = hdr
        local = {}
        for row in rows[hi + 1:]:
            if bi >= len(row) or qi >= len(row):
                continue
            base = _canon_base(row[bi])
            qty = _num(row[qi])
            if base is None or qty is None:
                continue
            local.setdefault(qty, set()).add(base)
        if local:
            for qty, bases in local.items():
                buckets.setdefault(qty, set()).update(bases)
            if not src:
                src = '%s / %s' % (leaf, sname)
    return buckets, src


def _sort_bases(vals):
    return sorted(vals, key=lambda x: (float(x), x))


def check_order(po_files, merge_file):
    """按数量档位比较 PO Base 与二维表 Base；返回 (findings, notes)。"""
    po_buckets, po_src = {}, ''
    for pf in (po_files or []):
        b, s = _parse_buckets(pf)
        if b:
            po_buckets.update(b)
            po_src = po_src or s
    mg_buckets, mg_src = _parse_buckets(merge_file, skip_per_set=True)
    if not po_buckets or not mg_buckets:
        return [], []

    findings, notes = [], []
    for qty in sorted(set(po_buckets) & set(mg_buckets)):
        po_bases = po_buckets[qty]
        mg_bases = mg_buckets[qty]
        if po_bases == mg_bases:
            continue
        should = '/'.join(_sort_bases(po_bases))
        actual = '/'.join(_sort_bases(mg_bases))
        qty_txt = '%g' % qty
        label = 'Base（数量%s）' % qty_txt
        findings.append({
            'step_name': STEPS['3'],
            'level': '不一致',
            'detail': '%s：%s → %s' % (label, should, actual),
            'should': should,
            'actual': actual,
            'fields': [label],
            'kind': 'product',
            'area': '合并二维表 Base区',
            'locations': [mg_src or os.path.basename(merge_file)],
        })
    if findings:
        notes.append('Base 明细来源：%s；二维表来源：%s' % (
            po_src or '客户PO', mg_src or os.path.basename(merge_file)))
    return findings, notes
