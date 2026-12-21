# -*- coding: utf-8 -*-
"""数量五类判定（全 Python 迁移·阶段 2.1）。

移植 legacy audit.ps1 的 Get-SheetQty（L439–845）与订单级聚合（L1727–1894、
2198–2264）：二维表 sheet 内部三重校验（SUB/小计行、数量标签、明细矩阵逐列
求和，镜像表按成对列合并成光度桶），加双光（BASE/ADD）矩阵逐格 vs 客户 PO。
产出核对报告最终文案（build-report.ps1 Describe「数量」分支同模板）：
  二维表小计实为「X」，应为「Y」（原因：明细合计为应填口径）
  二维表数量标签实为「X」，应为「Y」（原因：明细合计为应填口径）
  二维表数量实为「X」，应为「Y」（原因：客户PO为数量来源）
弱证据（多个数量标签、矩阵异常值、超 2000 行）只进 notes 不硬判（legacy 会
把这类挂成 Type=数量 的待确认 issue；28/32 单无此类单，Python 统一作软处理）。
"""
import os
import re

from .excel import read_sheets, cell_text
from . import power_matrix

_MAX_ROWS = 2000
_RE_FIRST_NUM = re.compile(r'[+]?\d+(\.\d+)?')


def _col_letter(n):
    s = ''
    while n > 0:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def _fmt(v):
    """legacy "$double" 插值：60.0 → '60'，2.5 → '2.5'。"""
    if v is None:
        return ''
    return '%g' % float(v)


def _plain_num(t):
    r"""legacy '^\s*[+]?\d+(\.\d+)?\s*$'：SUB 格/矩阵格可当片数的值。"""
    if re.fullmatch(r'[+]?\d+(\.\d+)?', (t or '').strip()):
        return float(t.strip())
    return None


def convert_num(s):
    """Convert-Num 移植（L1063）：普通/西语千分位点+小数逗号/千分位逗号/逗号小数。"""
    if s is None:
        return None
    t = str(s).strip()
    if not t:
        return None
    if re.fullmatch(r'[-+]?\d+(\.\d+)?', t):
        return float(t)
    # 西语：千分位点 + 小数逗号，例 1.234,56 → 1234.56
    if re.fullmatch(r'[-+]?\d{1,3}(?:\.\d{3})+(?:,\d{1,2})?', t):
        return float(t.replace('.', '').replace(',', '.'))
    # 国际千分位（无小数），例 1,200 → 1200
    if re.fullmatch(r'[-+]?\d{1,3}(?:,\d{3})+', t):
        return float(t.replace(',', ''))
    # 美式：千分位逗号 + 小数点，例 1,234.56 → 1234.56
    if re.fullmatch(r'[-+]?\d{1,3}(?:,\d{3})+(?:\.\d+)?', t):
        return float(t.replace(',', ''))
    # 逗号小数（1–2 位），例 2,50 → 2.5
    if re.fullmatch(r'[-+]?\d+,\d{1,2}', t):
        return float(t.replace(',', '.'))
    return None


def _cells_of(row, cols):
    out = []
    for c in range(cols):
        v = row[c] if c < len(row) else None
        out.append(cell_text(v).strip())
    return out


def _cell_at(rows, r, c):
    """1-based (r,c) 取格子原文（trim 后）。"""
    if r < 1 or c < 1 or r > len(rows):
        return ''
    row = rows[r - 1]
    if c > len(row):
        return ''
    return cell_text(row[c - 1]).strip()


def _after_label(cells, targets):
    """Get-AfterLabel 移植：列尾冒号后整格等于标签的最后一处，取其右第一个非空格。"""
    idx = -1
    for i, c in enumerate(cells):
        cc = c.rstrip(':：').strip() if c else ''
        if cc in targets:
            idx = i
    if idx < 0:
        return ''
    for i in range(idx + 1, len(cells)):
        if cells[i] and cells[i] not in targets:
            return cells[i]
    return ''


def sheet_qty(rows, strict=False, profile='hko'):
    """Get-SheetQty 移植：单个 sheet 的三重数量校验 + 三条光度规则。"""
    total_rows_all = len(rows)
    rows = rows[:_MAX_ROWS]
    total_rows = len(rows)
    cols = max((len(r) for r in rows), default=0)
    info = {
        'matrix_found': False, 'dual': False, 'header_row': -1, 'sub_row': -1,
        'qty_cols': {}, 'hdr_label': {}, 'hdr_add': {},
        'sub_cols': {}, 'sub_qty': None,
        'label_qtys': [], 'label_qty': None, 'label_conflict': False,
        'matrix_col_sum': {}, 'matrix_cells': {}, 'matrix_rows': {},
        'cell_tags': {}, 'row_labels': {}, 'row_head_col': -1,
        'cell_map': {}, 'cell_tag_items': {}, 'marker': '',
        'col_diff_tagtxts': [], 'col_diff_data': [], 'col_diff_tagitems': [],
        'bad_cells': [], 'row_capped': False,
        'cell_qty': {}, 'base_rows': {}, 'add_cols': {},
        'matrix_sum': 0.0, 'mirror_center': -1,
        'mirror_left_qty': 0.0, 'mirror_right_qty': 0.0,
        'mirror_left_cells': [], 'mirror_right_cells': [],
        'power_header_issue': '', 'power_header_location': '',
        'power_header_evidence': '',
        'subtotal_power_issue': '', 'subtotal_power_location': '',
        'subtotal_power_evidence': '',
        'col_mismatch': False,
        'col_diffs': [], 'col_diff_locs': [], 'col_diff_briefs': [],
        'sum_diff_text': '', 'mismatch': False,
    }
    if total_rows < 1 or cols < 1:
        return info
    info['row_capped'] = total_rows_all > _MAX_ROWS

    # ---- 第一遍：表头（≥3 负光度列 或 BASE/ADD 双光标记）/ SUB 行 / 数量标签 ----
    for r in range(1, total_rows + 1):
        cells = _cells_of(rows[r - 1], cols)
        joined = '|'.join(cells)
        if not info['matrix_found']:
            dual_mark = -1
            neg_degs, deg_cols = [], []
            for i, c in enumerate(cells):
                if re.fullmatch(r'(BASE\s*/\s*ADD|ADD\s*/\s*BASE|BASE\s*ADD|ADD\s*BASE)', c):
                    dual_mark = i
                if re.fullmatch(r'-\d+(\.\d+)?', c):
                    neg_degs.append(i)
                if re.fullmatch(r'-?\d+(\.\d+)?', c):
                    deg_cols.append(i + 1)
            if dual_mark >= 0:
                # 双光：列头是 ADD（+0.75…，0.5<n<30），行头是 BASE（200/400/600/800）
                shift_cols = []
                for c in range(dual_mark + 1, len(cells)):
                    n = _plain_num(cells[c])
                    if n is not None and 0.5 < n < 30:
                        shift_cols.append(c)
                if len(shift_cols) >= 2:
                    info['header_row'] = r
                    info['matrix_found'] = True
                    info['dual'] = True
                    for c in shift_cols:
                        info['qty_cols'][c + 1] = True
                        info['hdr_label'][c + 1] = cells[c]
                        info['hdr_add'][c + 1] = '%.2f' % float(cells[c])
            elif len(neg_degs) >= 3:
                info['header_row'] = r
                info['matrix_found'] = True
                for c in deg_cols:
                    info['qty_cols'][c] = True
                    info['hdr_label'][c] = cells[c - 1]
        if info['sub_row'] < 0 and re.search(r'小计|合计|SUB|TOTAL|总计', joined, re.I):
            info['sub_row'] = r
            for c in range(1, cols + 1):
                n = _plain_num(_cell_at(rows, r, c))
                if n is not None and 0 < n <= 5000:
                    info['sub_cols'][c] = n
        if re.search(r'数量|片数', joined):
            v = _after_label(cells, ('数量', '片数'))
            if v:
                m = _RE_FIRST_NUM.search(v)
                if m:
                    info['label_qtys'].append(float(m.group(0)))
    info['label_qtys'] = sorted(set(info['label_qtys']))
    if info['label_qtys']:
        info['label_qty'] = info['label_qtys'][0]
    info['label_conflict'] = len(info['label_qtys']) > 1

    # SPH 行头列（2.6.2 需求2a）：单光矩阵表头行里写着 SPH/CYL 的列即行头，
    # 行号 → SPH 值记入 row_labels，供明细格定位（如 J18(SPH-2.75/CYL0.00)）。
    if info['matrix_found'] and info['header_row'] > 0:
        if not info['dual']:
            for c in range(1, cols + 1):
                t = _cell_at(rows, info['header_row'], c)
                if t and re.search(r'SPH\s*/\s*CYL', t, re.I):
                    info['row_head_col'] = c
                    break
        # 中心标记（双区矩阵）：(-/+) / (+/-) 所在列同时是 SPH 行头列
        # （2.6.3：K6=(-/+)、K7..K31=SPH 行头，符号按 marker 加在 cell_map）。
        for c in range(1, cols + 1):
            mt = _cell_at(rows, info['header_row'], c) or ''
            if re.fullmatch(r'\(\s*[-+]\s*/\s*[-+]\s*\)', mt):
                info['mirror_center'] = c
                info['marker'] = re.sub(r'\s+', '', mt).upper()
                break
        if info['mirror_center'] > 0 and info['row_head_col'] < 0:
            info['row_head_col'] = info['mirror_center']

    # SUB 合计：只统计表头度数范围内的列
    if info['sub_row'] > 0:
        s = 0.0
        if info['qty_cols']:
            for c in info['qty_cols']:
                s += info['sub_cols'].get(c, 0)
        else:
            s = sum(info['sub_cols'].values())
        if s > 0:
            info['sub_qty'] = s

    # ---- 第二遍：矩阵区逐列求和（含 SUB 为 0/空的列） ----
    matrix_end = info['sub_row'] - 1 if info['sub_row'] > info['header_row'] else total_rows
    if info['matrix_found'] and info['header_row'] > 0:
        for r in range(info['header_row'] + 1, matrix_end + 1):
            cells = _cells_of(rows[r - 1], cols)
            non_empty = [c for c in cells if c]
            if not non_empty:
                continue
            if all(re.fullmatch(r'-?\d+\.\d{2}', c) for c in non_empty):
                continue  # 整行都是度数标签
            # 行头 SPH（2.6.2 需求2a）：行头列的度数值记入 row_labels
            if info['row_head_col'] > 0:
                hv = _cell_at(rows, r, info['row_head_col'])
                hv = hv.strip() if hv else ''
                if hv and re.fullmatch(r'-?\d+(\.\d+)?', hv):
                    info['row_labels'][r] = hv
            row_base = None
            if info['dual']:
                for c in range(min(3, cols)):
                    m = re.fullmatch(r'(\d{2,3})(\.0+)?', cells[c]) if cells[c] else None
                    if m:
                        bn = int(m.group(1))
                        if 50 <= bn <= 1000:
                            row_base = bn
                            break
                if row_base is None:
                    continue
            for c in list(info['qty_cols']):
                v = _cell_at(rows, r, c)
                if not v:
                    continue
                n = _plain_num(v)
                if n is not None and 0 < n <= 1000:
                    letter = _col_letter(c)
                    if info['dual']:
                        add_v = info['hdr_add'].get(c, '')
                        key = '%d|%s' % (int(row_base), add_v)
                        info['cell_qty'][key] = info['cell_qty'].get(key, 0) + n
                        if not info['base_rows'].get(str(int(row_base))):
                            info['base_rows'][str(int(row_base))] = r
                        if add_v and add_v not in info['add_cols']:
                            info['add_cols'][add_v] = letter
                    else:
                        info['matrix_col_sum'][c] = info['matrix_col_sum'].get(c, 0) + n
                        info['matrix_cells'].setdefault(c, []).append(
                            '%s%d=%s' % (letter, r, cell_text(_raw_at(rows, r, c)).strip()))
                        # cell_tags（2.6.2 需求2a）：带 SPH/CYL 的定位标签，与
                        # matrix_cells 平行（后者格式被镜像侧别解析依赖，不动）。
                        sph = str(info['row_labels'].get(r, '') or '').strip()
                        cyl = str(info['hdr_label'].get(c, '') or '').strip()
                        tag = ('(SPH%s/CYL%s)' % (sph, cyl)) if (sph and cyl) else ''
                        info['cell_tags'].setdefault(c, []).append(
                            '%s%d%s=%s' % (letter, r, tag,
                                           cell_text(_raw_at(rows, r, c)).strip()))
                        # cell_map / cell_tag_items（2.6.3）：归一化 (sph,cyl) 坐标
                        # → 数量，供 PO 逐格对照与箭头报位。双区符号：(-/+)=左负
                        # 右正、(+/-)=左正右负（K 行头是绝对值形式，按区加符号）。
                        if sph and cyl:
                            try:
                                cn = float(cyl)
                                sn = float(sph)
                            except (TypeError, ValueError):
                                cn = sn = None
                            if cn is not None and sn is not None:
                                ck = '0.00' if abs(cn) < 1e-9 else '%+.2f' % cn
                                if info['mirror_center'] > 0:
                                    left_neg = info['marker'] != '(+/-)'
                                    sv2 = (-abs(sn) if (c < info['mirror_center']) == left_neg
                                           else abs(sn))
                                    sk = '0.00' if abs(sn) < 1e-9 else '%+.2f' % sv2
                                else:
                                    sk = '0.00' if abs(sn) < 1e-9 else '%+.2f' % sn
                                cell_ref = '%s%d' % (letter, r)
                                info['cell_map'].setdefault((sk, ck), []).append(
                                    (cell_ref, n))
                                info['cell_tag_items'].setdefault(c, []).append(
                                    (cell_ref, sk, ck, n))
                        info['matrix_rows'].setdefault(c, []).append(r)
                elif re.search(r'\d', v):
                    if len(info['bad_cells']) < 8:
                        info['bad_cells'].append('R%d%s「%s」' % (r, _col_letter(c), v))
    if info['dual'] and info['cell_qty']:
        info['matrix_sum'] = sum(info['cell_qty'].values())
    elif info['matrix_found'] and info['matrix_col_sum']:
        info['matrix_sum'] = sum(info['matrix_col_sum'].values())

    # ---- 镜像左右臂数量/单元格（3.2 PO 极性→镜像侧别） ----
    if info['mirror_center'] > 0:
        mc = info['mirror_center']
        left_cols = [c for c in info['qty_cols'] if c < mc]
        right_cols = sorted((c for c in info['qty_cols'] if c > mc), reverse=True)
        for c in left_cols:
            info['mirror_left_qty'] += info['matrix_col_sum'].get(c, 0)
            info['mirror_left_cells'] += info['matrix_cells'].get(c, [])
        for c in right_cols:
            info['mirror_right_qty'] += info['matrix_col_sum'].get(c, 0)
            for txt in info['matrix_cells'].get(c, []):
                m = re.match(r'^([A-Z]+)(\d+)=', txt)
                if m:
                    col_n = 0
                    for ch in m.group(1):
                        col_n = col_n * 26 + (ord(ch) - 64)
                    info['mirror_right_cells'].append(
                        {'col': col_n, 'row': m.group(2), 'text': txt})

    # ---- 小计/明细跨列错位 + 光度表头梯度（3.3 / 3.4） ----
    sub_only, detail_only, cross_column_shift = [], [], False
    if not info['dual'] and info['mirror_center'] <= 0 and info['sub_row'] > 0:
        for c in sorted(info['qty_cols']):
            sv = info['sub_cols'].get(c, 0)
            ms = info['matrix_col_sum'].get(c, 0)
            if sv > 0 and ms <= 1e-4:
                sub_only.append(c)
            elif ms > 0 and sv <= 1e-4:
                detail_only.append(c)
        cross_column_shift = bool(sub_only and detail_only)
    if (not info['dual'] and info['mirror_center'] <= 0 and info['matrix_found']
            and len(info['qty_cols']) >= 4):
        deg = []
        for c in sorted(info['qty_cols']):
            h = str(info['hdr_label'].get(c, '') or '').strip()
            if re.fullmatch(r'[+-]?\d+(\.\d+)?', h):
                deg.append((c, h, float(h), info['header_row']))
        if len(deg) >= 4:
            res = power_matrix.check_header_gradient(
                deg, strict=strict, profile=profile,
                cross_column_shift=cross_column_shift)
            if res:
                info['power_header_issue'] = res['issue']
                info['power_header_location'] = res['location']
                info['power_header_evidence'] = res['evidence']
    if cross_column_shift:
        sub_txt = '/'.join(_col_letter(c) for c in sub_only)
        det_txt = '/'.join(_col_letter(c) for c in detail_only)
        sub_labels = '、'.join(
            '%s（%s）' % (_col_letter(c), str(info['hdr_label'].get(c, '') or '').strip())
            for c in sub_only)
        det_labels = '、'.join(
            '%s（%s）' % (_col_letter(c), str(info['hdr_label'].get(c, '') or '').strip())
            for c in detail_only)
        info['subtotal_power_issue'] = (
            '小计与明细光度错位：小计有值但明细为空 %s；明细有值但小计为空 %s'
            % (sub_txt, det_txt))
        info['subtotal_power_location'] = '小计 %s%d；明细 %s%d:%d' % (
            sub_txt, info['sub_row'], det_txt, info['header_row'] + 1,
            max(info['header_row'] + 1, info['sub_row'] - 1))
        info['subtotal_power_evidence'] = (
            '小计列：%s；明细列：%s' % (sub_labels, det_labels))

    # ---- 逐列对比：SUB vs 明细求和（双光无每列小计，跳过） ----
    mirror_pairs = []
    if not info['dual'] and info['matrix_found'] and info['qty_cols'] and info['sub_row'] > 0:
        if info['mirror_center'] > 0:
            left = sorted(c for c in info['qty_cols'] if c < info['mirror_center'])
            right = sorted((c for c in info['qty_cols'] if c > info['mirror_center']), reverse=True)
            for lc, rc in zip(left, right):
                mirror_pairs.append((lc, rc))
        col_mismatch = False
        if info['mirror_center'] > 0 and mirror_pairs:
            for lc, rc in mirror_pairs:
                ms = sum(info['matrix_col_sum'].get(c, 0) for c in (lc, rc))
                sv = sum(info['sub_cols'].get(c, 0) for c in (lc, rc))
                if abs(ms - sv) > 0.0001:
                    col_mismatch = True
                    break
        else:
            for c in info['qty_cols']:
                ms = info['matrix_col_sum'].get(c, 0)
                sv = info['sub_cols'].get(c, 0)
                if abs(ms - sv) > 0.0001:
                    col_mismatch = True
                    break
        info['col_mismatch'] = col_mismatch
        if col_mismatch:
            if info['mirror_center'] > 0 and mirror_pairs:
                for lc, rc in mirror_pairs:
                    ms = sum(info['matrix_col_sum'].get(c, 0) for c in (lc, rc))
                    sv = sum(info['sub_cols'].get(c, 0) for c in (lc, rc))
                    if abs(ms - sv) <= 0.0001:
                        continue
                    ll, rl = _col_letter(lc), _col_letter(rc)
                    hdr_l = str(info['hdr_label'].get(lc, '') or '').strip()
                    pair_txt = '%s/%s 列' % (ll, rl) + \
                        ('（光度 %s 镜像对）' % hdr_l if hdr_l else '（镜像对）')
                    cells_all = []
                    for c in (lc, rc):
                        cells_all += info['matrix_cells'].get(c, [])
                    shown = cells_all[:8]
                    cells_desc = ('明细格无片数' if not shown else
                                  '、'.join(shown) + (' 等 %d 格' % len(cells_all)
                                                      if len(cells_all) > 8 else ''))
                    d = ms - sv
                    dire = '明细多 %s' % _fmt(d) if d > 0 else '明细少 %s' % _fmt(abs(d))
                    info['col_diffs'].append(
                        '%s：小计 %s，明细合计 %s（%s），%s' % (pair_txt, _fmt(sv), _fmt(ms), cells_desc, dire))
                    info['col_diff_locs'].append(
                        '%s（小计主要在 %s%d，明细 %s/%s 两臂）' % (pair_txt, ll, info['sub_row'], ll, rl))
                    info['col_diff_briefs'].append(
                        '%s，小计 %s、明细合计 %s，差 %s' % (pair_txt, _fmt(sv), _fmt(ms), _fmt(abs(d))))
                    _tags = []
                    _titems = []
                    for c in (lc, rc):
                        _tags += info['cell_tags'].get(c, [])
                        _titems += info['cell_tag_items'].get(c, [])
                    info['col_diff_tagtxts'].append(
                        '、'.join(_tags[:8]) + (' 等 %d 格' % len(_tags) if len(_tags) > 8 else ''))
                    info['col_diff_tagitems'].append(_titems)
                    info['col_diff_data'].append({'sv': sv, 'ms': ms})
            else:
                for c in sorted(info['qty_cols']):
                    ms = info['matrix_col_sum'].get(c, 0)
                    sv = info['sub_cols'].get(c, 0)
                    if abs(ms - sv) <= 0.0001:
                        continue
                    letter = _col_letter(c)
                    hdr = str(info['hdr_label'].get(c, '') or '').strip()
                    hdr_txt = '（光度 %s）' % hdr if hdr else ''
                    cells_all = info['matrix_cells'].get(c, [])
                    shown = cells_all[:8]
                    cells_txt = ('明细格无片数' if not shown else
                                 '、'.join(shown) + (' 等 %d 格' % len(cells_all)
                                                     if len(cells_all) > 8 else ''))
                    rng = ''
                    rs = info['matrix_rows'].get(c) or []
                    if rs:
                        rng = '%s%d' % (letter, rs[0]) if rs[0] == rs[-1] \
                            else '%s%d:%s%d' % (letter, rs[0], letter, rs[-1])
                    d = ms - sv
                    dire = '明细多 %s' % _fmt(d) if d > 0 else '明细少 %s' % _fmt(abs(d))
                    info['col_diffs'].append(
                        '%s 列%s：小计 %s%d 填 %s，明细合计 %s（%s），%s'
                        % (letter, hdr_txt, letter, info['sub_row'], _fmt(sv), _fmt(ms), cells_txt, dire))
                    info['col_diff_locs'].append(
                        '%s 列%s（小计格 %s%d%s）'
                        % (letter, hdr_txt, letter, info['sub_row'],
                           ('，明细 %s' % rng) if rng else ''))
                    info['col_diff_briefs'].append(
                        '%s 列%s，小计 %s、明细合计 %s，差 %s'
                        % (letter, hdr_txt, _fmt(sv), _fmt(ms), _fmt(abs(d))))
                    _tags = info['cell_tags'].get(c, [])
                    info['col_diff_tagtxts'].append(
                        '、'.join(_tags[:8]) + (' 等 %d 格' % len(_tags) if len(_tags) > 8 else ''))
                    info['col_diff_tagitems'].append(info['cell_tag_items'].get(c, []))
                    info['col_diff_data'].append({'sv': sv, 'ms': ms})

    # ---- 合计层面不一致（无逐列差异时）：标签/小计/明细合计三值互校 ----
    vals = []
    if info['sub_qty'] is not None:
        vals.append(info['sub_qty'])
    vals += info['label_qtys']
    if info['matrix_found'] and info['matrix_sum'] > 0:
        vals.append(info['matrix_sum'])
    sum_mismatch = len(vals) >= 2 and len(set(vals)) > 1
    if sum_mismatch:
        parts = []
        if info['sub_qty'] is not None:
            parts.append('小计 %s' % _fmt(info['sub_qty']))
        for lq in info['label_qtys']:
            parts.append('数量标签 %s' % _fmt(lq))
        if info['matrix_found'] and info['matrix_sum'] > 0:
            parts.append('明细合计 %s' % _fmt(info['matrix_sum']))
        info['sum_diff_text'] = '合计对不上：' + ' / '.join(parts)
    info['mismatch'] = bool(info['col_mismatch'] or sum_mismatch)
    return info


def _raw_at(rows, r, c):
    if r < 1 or c < 1 or r > len(rows):
        return None
    row = rows[r - 1]
    if c > len(row):
        return None
    return row[c - 1]


def po_dual_cells(po_file):
    """PO 第一个 sheet 的 BASE/ADD 双光矩阵逐格（legacy L1662–1712）。

    返回 ({'400|3.00': 数量, ...}, 位置说明)。
    """
    if not po_file or not os.path.isfile(po_file):
        return {}, ''
    try:
        sheets = read_sheets(po_file)
    except Exception:
        return {}, ''
    if not sheets:
        return {}, ''
    sname, rows = next(iter(sheets.items()))
    rows = rows[:5000]
    for ri, row in enumerate(rows):
        mark_col = -1
        for ci, v in enumerate(row):
            if re.fullmatch(r'(ADD\s*/\s*BASE|BASE\s*/\s*ADD)', cell_text(v).strip(), re.I):
                mark_col = ci
                break
        if mark_col < 0:
            continue
        base_cols = []
        for ci in range(mark_col + 1, len(row)):
            hv = cell_text(row[ci]).strip()
            if re.fullmatch(r'\d{3}', hv):
                bv = int(hv)
                # 202/402/602/802 是「带左右眼」的 BASE 编码，对应 200/400/600/800
                base_cols.append((ci, bv - 2 if bv % 100 == 2 else bv))
        if len(base_cols) < 2:
            continue
        dv = {}
        for r2 in range(ri + 1, len(rows)):
            row_b = rows[r2]
            av = cell_text(row_b[mark_col]).strip() if mark_col < len(row_b) else ''
            if re.fullmatch(r'(TOT|TOTAL|合计|小计|总计)', av, re.I):
                break
            if not re.fullmatch(r'\d{2,4}', av):
                continue
            an = int(av)
            if an < 25 or an > 1000:
                continue
            add_key = '%.2f' % (an / 100.0)
            for ci, base_v in base_cols:
                qv = cell_text(row_b[ci]).strip() if ci < len(row_b) else ''
                n = convert_num(qv)
                if n is not None and n > 0:
                    k = '%d|%s' % (base_v, add_key)
                    dv[k] = dv.get(k, 0) + n
        if dv:
            loc = '%s / %s / 第 %d 行矩阵' % (os.path.basename(po_file), sname, ri + 1)
            return dv, loc
    return {}, ''


def _describe_qty(detail):
    """build-report.ps1 Describe「数量」分支同款正则 → 最终文案 msgs。

    返回 [(text, should, actual), ...]（按 legacy 正则顺序、文本去重）。
    """
    msgs = []
    for m in re.finditer(r'小计\s*([\d.]+)、明细合计\s*([\d.]+)', detail):
        msgs.append(('二维表小计实为「%s」，应为「%s」（原因：明细合计为应填口径）'
                     % (m.group(1), m.group(2)), m.group(2), m.group(1)))
    for m in re.finditer(r'数量标签\s*([\d.]+)\s*/\s*明细合计\s*([\d.]+)', detail):
        msgs.append(('二维表数量标签实为「%s」，应为「%s」（原因：明细合计为应填口径）'
                     % (m.group(1), m.group(2)), m.group(2), m.group(1)))
    for m in re.finditer(r'PO\s*([\d.]+)、二维表\s*([\d.]+)', detail):
        msgs.append(('二维表数量实为「%s」，应为「%s」（原因：客户PO为数量来源）'
                     % (m.group(2), m.group(1)), m.group(1), m.group(2)))
    seen, uniq = set(), []
    for t, s, a in msgs:
        if t not in seen:
            seen.add(t)
            uniq.append((t, s, a))
    return uniq


def check_order_qty(mf, po_files=None, strict=False, profile='hko',
                    source_qty=None, source_name='PO'):
    """一个订单的二维表数量判定 + 三条光度规则；返回 (findings, notes)。

    source_qty/source_name：跨单据合计比对口径（legacy L2215-2264）。
    PO 存在时用 PO 数量，否则退回 PI；与二维表 sheet 有效数量（SUB 优先）
    不等时追加「合计：来源X A、二维表 B，少/多 N」一条。

    findings 与 legacy 数量 issue 同构（每单最多一条硬判定）：
      {'step_name': '二维表填位', 'level': '不一致', 'detail': 最终文案,
       'should': ..., 'actual': ..., 'locations': [qtyLoc]}
    notes: 弱证据（数量标签冲突/矩阵异常值/行截断）。
    """
    notes = []
    if not mf:
        return [], notes
    try:
        sheets = read_sheets(mf)
    except Exception:
        return [], notes
    mismatch_details, mismatch_locs, mismatch_briefs = [], [], []
    qty_warnings = []
    power_findings = []
    mirror_items = []
    sheet_flip_ctx = []  # 2b 方向判定素材（2.6.2）
    sheet_eff_qtys = []  # legacy $mergeSheets[].Qty：SUB 优先 → 标签 → 明细合计
    merge_dv, dv_base_rows, dv_add_cols = {}, {}, {}
    merge_cell_map = {}  # (sph,cyl) → [(cell, qty)]，跨 sheet 合并（2.6.3）
    merge_leaf = os.path.basename(mf)
    for sname, rows in sheets.items():
        sname = re.sub(r'^#', '', sname)
        if '每套' in sname or '套数' in sname:
            continue  # 辅助页（每套数量）与小计 sheet 内容相同，计入会翻倍
        try:
            info = sheet_qty(rows, strict=strict, profile=profile)
        except Exception:
            continue
        if info['cell_map']:
            for k, lst in info['cell_map'].items():
                merge_cell_map.setdefault(k, []).extend(lst)
        eff = (info['sub_qty'] if info['sub_qty'] is not None and info['sub_qty'] > 0
               else info['label_qty'] if info['label_qty'] is not None and info['label_qty'] > 0
               else info['matrix_sum'] if info['matrix_found'] and info['matrix_sum'] > 0
               else None)
        if eff is not None:
            sheet_eff_qtys.append(eff)
        if info['row_capped']:
            qty_warnings.append('%s 数据超过 2000 行，仅核对前 2000 行' % sname)
        if info['label_conflict']:
            qty_warnings.append('%s 有多个数量标签（%s）' % (
                sname, ' / '.join(_fmt(x) for x in info['label_qtys'])))
        if info['bad_cells']:
            qty_warnings.append('%s 矩阵有无法当片数解析的值：%s' % (
                sname, '、'.join(info['bad_cells'])))
        # 3.3 光度列符号异常 / 3.4 小计与明细光度错位
        if info['power_header_issue']:
            # legacy audit.ps1 L2429：Detail = sheet：issue；表头：evidence。
            power_findings.append({
                'step_name': '光度正负', 'level': '不一致',
                'detail': '光度列符号或顺序与客户PO不一致；需人工复核后重测；复核位置见问题文件名处',
                'should': '—',
                'actual': '%s：%s；表头：%s' % (
                    sname, info['power_header_issue'], info['power_header_evidence']),
                'locations': ['%s / %s' % (sname, info['power_header_location'])],
                'evidence': info['power_header_evidence'],
            })
        if info['subtotal_power_issue']:
            # legacy audit.ps1 L2438：Detail = sheet：issue；证据：evidence。
            power_findings.append({
                'step_name': '光度正负', 'level': '不一致',
                'detail': '小计行与明细矩阵光度列未对齐；需人工复核后重测；复核位置见问题文件名处',
                'should': '—',
                'actual': '%s：%s；证据：%s' % (
                    sname, info['subtotal_power_issue'], info['subtotal_power_evidence']),
                'locations': ['%s / %s' % (sname, info['subtotal_power_location'])],
                'evidence': info['subtotal_power_evidence'],
            })
        if info['mirror_center'] > 0:
            mirror_items.append((sname, info))
        if info['mismatch']:
            if info['col_diffs']:
                mismatch_details.append('「%s」%s' % (sname, '；'.join(info['col_diffs'])))
                mismatch_locs.append('%s / %s' % (sname, '；'.join(info['col_diff_locs'])))
                mismatch_briefs += info['col_diff_briefs']
            elif info['sum_diff_text']:
                mismatch_details.append('「%s」%s' % (sname, info['sum_diff_text']))
                mismatch_locs.append(sname)
                mismatch_briefs.append(info['sum_diff_text'])
            else:
                mismatch_details.append('「%s」小计与数量标签/明细合计不一致' % sname)
                mismatch_locs.append(sname)
                mismatch_briefs.append('小计与数量标签/明细合计不一致')
            # 2b 方向判定素材（2.6.2）：sheet 级小计/明细合计用于方向裁定
            # （SUB 行整体 vs 明细区整体），列级数字对用于反转 msgs 文案；
            # loc_idx 对应 mismatch_locs（同一 sheet 多列共用一条 loc）。
            if not info['dual'] and info['matrix_found']:
                cols_ctx = []
                for i, cd in enumerate(info['col_diff_data']):
                    cols_ctx.append((cd['sv'], cd['ms'],
                                     info['col_diff_tagtxts'][i]
                                     if i < len(info['col_diff_tagtxts']) else None,
                                     info['col_diff_tagitems'][i]
                                     if i < len(info['col_diff_tagitems']) else None))
                if info['sub_qty'] is not None and info['matrix_sum'] > 0:
                    sheet_flip_ctx.append({'sv': info['sub_qty'], 'ms': info['matrix_sum'],
                                           'cols': cols_ctx,
                                           'loc_idx': len(mismatch_locs) - 1})
        if info['dual'] and info['cell_qty']:
            for k, v in info['cell_qty'].items():
                merge_dv[k] = merge_dv.get(k, 0) + v
            for k, r in info['base_rows'].items():
                dv_base_rows.setdefault(k, r)
            for k, letter in info['add_cols'].items():
                dv_add_cols.setdefault(k, letter)
    # ---- 3.2 PO 极性 → 镜像侧别（PO 是唯一真相源，unknown/mixed 不硬判） ----
    polarity = 'unknown'
    for pf in (po_files or []):
        try:
            p = power_matrix.po_polarity(power_matrix.parse_po_matrix(pf))
        except Exception:
            p = 'unknown'
        if p != 'unknown':
            polarity = p
            break

    def _cell_ref(txt):
        m = re.match(r'^([A-Z]+)(\d+)=', str(txt))
        if not m:
            return None
        n = 0
        for ch in m.group(1):
            n = n * 26 + (ord(ch) - 64)
        return {'col': n, 'row': m.group(2)}

    def _sph_txt(row, info, sign):
        """行头 SPH 原文 → 带符号两位小数（2.6.4 sph/cyl 报位）。"""
        try:
            ri = int(row)
        except (TypeError, ValueError):
            return None
        raw = str(info['row_labels'].get(ri, '') or '').strip()
        try:
            n = abs(float(raw))
        except (TypeError, ValueError):
            return None
        if n < 1e-9:
            return '0.00'
        return '%+.2f' % (sign * n)

    def _cyl_txt(col, info):
        """列头 CYL 原文 → 归一化两位小数。"""
        raw = str(info['hdr_label'].get(col, '') or '').strip()
        try:
            n = float(raw)
        except (TypeError, ValueError):
            return None
        return '0.00' if abs(n) < 1e-9 else '%+.2f' % n

    # ---- 2.6.3 双区矩阵逐格对照：PO(SPH×CYL) vs 二维表，共有坐标数量比对 ----
    po_cell_map, po_markers = {}, []
    for pf in (po_files or []):
        try:
            pm = power_matrix.parse_sph_cyl_matrix(pf)
        except Exception:
            pm = None
        if pm:
            po_markers.append(pm.get('marker') or '')
            for k, v in pm['cells'].items():
                po_cell_map[k] = po_cell_map.get(k, 0.0) + v
    arrow_diffs = []   # {'sph','cyl','po','mg','cell'}
    missing_extra = []  # {'sph','cyl','qty','side'}：po_only / mg_only（2.6.4）
    cellmap_notes = []
    if merge_cell_map and po_cell_map:
        for k in sorted(set(merge_cell_map) | set(po_cell_map)):
            pv = po_cell_map.get(k, 0.0)
            mvs = merge_cell_map.get(k) or []
            mv = sum(q for _c, q in mvs)
            if abs(pv - mv) <= 1e-4:
                continue
            if mvs and pv > 1e-4:
                # 双方都有该坐标且数量不等 → 硬判（箭头报位）
                arrow_diffs.append({'sph': k[0], 'cyl': k[1], 'po': pv,
                                    'mg': mv, 'cell': mvs[0][0]})
            elif mv > 0 and pv <= 1e-4:
                # PO 矩阵无此坐标（或为 0）：2.6.4 起显性进报告（光度正负）
                missing_extra.append({'sph': k[0], 'cyl': k[1], 'qty': mv,
                                      'side': 'mg_only'})
            elif not mvs and pv > 0:
                missing_extra.append({'sph': k[0], 'cyl': k[1], 'qty': pv,
                                      'side': 'po_only'})
        if (po_markers and len([m for m in po_markers if m])
                and any(m and m != po_markers[0] for m in po_markers)):
            cellmap_notes.append('PO 与二维表双区标记不一致（%s）' % '、'.join(
                m or '无' for m in po_markers))

    # 2.6.5 配对修正：po_only × mg_only 加权全局最优（不再贪心取第一个异号）。
    # 硬条件=数量相等+SPH 异号；CYL 相同/SPH 绝对值相同各 +2 强证据，微差打破平局。
    def _sph_sign(s):
        try:
            n = float(s)
        except (TypeError, ValueError):
            return 0
        return 1 if n > 1e-9 else (-1 if n < -1e-9 else 0)

    def _num(s):
        try:
            return float(str(s).strip())
        except (TypeError, ValueError):
            return None

    def _pair_score(p, q):
        ps, qs, pc, qc = (_num(p['sph']), _num(q['sph']),
                          _num(p['cyl']), _num(q['cyl']))
        if None in (ps, qs, pc, qc):
            return None
        if (abs(p['qty'] - q['qty']) > 1e-4
                or _sph_sign(p['sph']) * _sph_sign(q['sph']) >= 0):
            return None
        cyl_same = abs(pc - qc) <= 1e-4
        sph_abs_same = abs(abs(ps) - abs(qs)) <= 1e-4
        # +1 基础分保证「数量+异号」的降级配对也成立（方案「剩下降级按数量+异号配」）
        return (1 + (2 if cyl_same else 0) + (2 if sph_abs_same else 0)
                - abs(ps - qs) * 0.001)

    flip_written, rest_missing = [], []
    po_only = [p for p in missing_extra if p['side'] == 'po_only']
    mg_only = [q for q in missing_extra if q['side'] == 'mg_only']
    n_po, n_mg = len(po_only), len(mg_only)
    scores = [[_pair_score(p, q) for q in mg_only] for p in po_only]
    best_pairs = []  # [(po_idx, mg_idx)]
    if n_po and n_mg:
        if n_po <= 20 and n_mg <= 20:
            # bitmask DP 全局最大权匹配：dp(i,mask) = 前 i 个 po、已用 mg 掩码的最优
            from functools import lru_cache

            @lru_cache(maxsize=None)
            def _match(i, mask):
                if i >= n_po:
                    return (0.0, ())
                best = _match(i + 1, mask)   # 跳过该 po
                for j in range(n_mg):
                    if mask & (1 << j):
                        continue
                    sc = scores[i][j]
                    if sc is None:
                        continue
                    sub, path = _match(i + 1, mask | (1 << j))
                    if sc + sub > best[0]:
                        best = (sc + sub, ((j, i),) + path)
                return best

            _, _path = _match(0, 0)
            best_pairs = [(i, j) for j, i in _path]
        else:
            # 超大集合降级：每个 po 取当前最高分候选（保底不崩）
            used = set()
            for i in range(n_po):
                cand = [(scores[i][j], j) for j in range(n_mg)
                        if j not in used and scores[i][j] is not None]
                if cand:
                    j = max(cand)[1]
                    used.add(j)
                    best_pairs.append((i, j))
    used_po = set(i for i, _j in best_pairs)
    used_mg = set(j for _i, j in best_pairs)
    for i, j in best_pairs:
        p, q = po_only[i], mg_only[j]
        flip_written.append(
            '原单 sph=%s cyl=%s：%s → 二维表 sph=%s cyl=%s：%s（光度写反）'
            % (p['sph'], p['cyl'], _fmt(p['qty']),
               q['sph'], q['cyl'], _fmt(q['qty'])))
    rest_missing = [p for i, p in enumerate(po_only) if i not in used_po]
    rest_missing += [q for j, q in enumerate(mg_only) if j not in used_mg]

    for sname, info in mirror_items:
        if polarity not in ('minus', 'plus') or info['mirror_center'] <= 0:
            continue
        if polarity == 'minus':
            bad_qty = info['mirror_right_qty']
            bad_cells = info['mirror_right_cells']
            bad_sign, good_sign = 1, -1   # 负片错填右区(+SPH)，应填左区(-SPH)
        else:
            bad_qty = info['mirror_left_qty']
            bad_cells = [x for x in (_cell_ref(t) for t in info['mirror_left_cells']) if x]
            bad_sign, good_sign = -1, 1   # 正片错填左区(-SPH)，应填右区(+SPH)
        if bad_qty <= 1e-4 or not bad_cells:
            continue
        mc = info['mirror_center']
        qty_cols = info['qty_cols']
        if not qty_cols:
            continue
        # 2.6.5 修正 2：几何镜像列必须在有效 CYL 列内，否则拼出假格（如 -6.00）
        pairs = [(c, d) for c in bad_cells for d in [2 * mc - c['col']]
                 if 1 <= d <= max(qty_cols) and d in qty_cols]
        if not pairs:
            continue
        # 修正 2.3：配对行已覆盖的写反格，镜像行不重复逐格列（配对信息更全）
        paired = set()
        for _line in flip_written:
            _m = re.match(r'原单 sph=(\S+) cyl=(\S+)：.*二维表 sph=(\S+) cyl=(\S+)：', _line)
            if _m:
                paired.add(_m.groups())
        shown = pairs[:8]
        src_desc, dst_desc, pair_desc = [], [], []
        for c, d in shown:
            sb = _sph_txt(c['row'], info, bad_sign)
            cb = _cyl_txt(c['col'], info)
            sg = _sph_txt(c['row'], info, good_sign)
            cg = _cyl_txt(d, info)
            if not (sb and cb and sg and cg):
                continue
            # 目标格必须在 PO / 二维表 cell_map 里真实存在，否则跳过（写反交给配对行）
            if ((sg, cg) not in po_cell_map and (sg, cg) not in merge_cell_map):
                continue
            if (sg, cg, sb, cb) in paired:
                continue
            src_desc.append('sph=%s cyl=%s' % (sb, cb))
            dst_desc.append('sph=%s cyl=%s' % (sg, cg))
            # 箭头 = 正确(应填侧) → 错误(现填侧)
            pair_desc.append('sph=%s cyl=%s → sph=%s cyl=%s' % (sg, cg, sb, cb))
        if pair_desc:
            extra = '（另 %d 格）' % (len(pairs) - len(shown)) if len(pairs) > 8 else ''
            actual = '数量%s在 %s%s' % (_fmt(bad_qty), '；'.join(src_desc), extra)
            should = '数量%s在 %s%s' % (_fmt(bad_qty), '；'.join(dst_desc), extra)
            power_findings.append({
                'step_name': '光度正负', 'level': '不一致',
                'detail': '二维表光度区实为「%s」，应为「%s」' % (actual, should),
                'should': should, 'actual': actual,
                'kind': 'power', 'area': '合并二维表 光度区',
                # 2.6.4：位置 sph/cyl 化（箭头=应填侧→现填侧），不再用 R18:R22 坐标
                'locations': ['%s / %s / %s' % (
                    merge_leaf, sname, '；'.join(pair_desc))],
            })
        else:
            # 修正 3：无有效逐格（全被去重/假格过滤）→ 只报概述，避免与配对明细数字打架
            side = '右侧' if bad_sign > 0 else '左侧'
            power_findings.append({
                'step_name': '光度正负', 'level': '不一致',
                'detail': '二维表光度区有 %s 片错填在%s' % (_fmt(bad_qty), side),
                'should': '—', 'actual': '—',
                'kind': 'power', 'area': '合并二维表 光度区',
                'locations': ['%s / %s' % (merge_leaf, sname)],
            })

    for w in qty_warnings:
        notes.append(w)

    # ---- 双光矩阵逐格：二维表每格 vs PO 同格（只比总数会互相抵消） ----
    po_dv = {}
    for pf in (po_files or []):
        dv, _loc = po_dual_cells(pf)
        for k, v in dv.items():
            po_dv[k] = po_dv.get(k, 0) + v
    dv_diffs = []
    if merge_dv and po_dv:
        for k in sorted(set(merge_dv) | set(po_dv)):
            mv = merge_dv.get(k, 0)
            pv = po_dv.get(k, 0)
            if abs(mv - pv) < 0.0001:
                continue
            b_key, a_key = k.split('|', 1)
            letter = dv_add_cols.get(a_key, '')
            row_n = dv_base_rows.get(b_key, '')
            cell_ref = '%s%s' % (letter, row_n) if letter and row_n else ''
            dv_diffs.append({'base': b_key, 'add': a_key, 'merge': mv, 'po': pv,
                             'cell': cell_ref, 'delta': abs(pv - mv)})

    # 跨单据合计：legacy L2215-2264，PO 优先、无 PO 用 PI；与二维表 sheet
    # 有效数量（SUB 优先）比对。双光逐格已能定位时不再追加合计一条。
    merge_qty_total = sum(sheet_eff_qtys) if sheet_eff_qtys else None
    ext_diff = None
    if (source_qty is not None and merge_qty_total is not None
            and abs(float(source_qty) - merge_qty_total) > 1e-4):
        ext_diff = float(source_qty) - merge_qty_total

    def _arrowize(items):
        """差异明细格标签 → 箭头报位（2.6.4：位置一律 sph/cyl，无列字母）。"""
        outs = []
        for it in items:
            sk, ck, mg = it[1], it[2], it[3]
            pv = po_cell_map.get((sk, ck))
            if pv is not None and abs(pv - mg) > 1e-4:
                outs.append('sph=%s cyl=%s：%s→%s' % (sk, ck, _fmt(pv), _fmt(mg)))
            else:
                outs.append('sph=%s cyl=%s：%s' % (sk, ck, _fmt(mg)))
        return outs

    # ---- 2b 方向判定（2.6.2）：内部小计/明细不一致时，用第三方合计裁定谁被改。
    # 硬门槛保护：只在 source_qty 来自 PO（可信真值）时反转；PI 来源或缺失一律
    # 保持 legacy 原口径（「小计实为」），避免 28/32 漂移。
    flip_pairs = {}   # (_fmt(小计), _fmt(明细)) -> '明细被改'
    flip_loc_tags = {}  # loc 索引 -> [差异明细格文本，多列累积]
    if source_name == 'PO' and source_qty is not None:
        _src = float(source_qty)
        for ctx in sheet_flip_ctx:
            sv, ms = ctx['sv'], ctx['ms']
            sub_hit = abs(_src - sv) <= 0.0001
            ms_hit = abs(_src - ms) <= 0.0001
            if sub_hit and not ms_hit:
                # 小计与 PO 一致、明细不一致 → 明细被改：该 sheet 差异列的
                # 文案按「明细合计实为、小计应为」反转。
                pairs = ctx['cols'] or [(sv, ms, None, None)]
                for csv, cms, tags, items in pairs:
                    flip_pairs[(_fmt(csv), _fmt(cms))] = '明细被改'
                    if tags or items:
                        flip_loc_tags.setdefault(ctx['loc_idx'], []).append(
                            (tags, items))
            elif ms_hit and not sub_hit:
                pairs = ctx['cols'] or [(sv, ms, None, None)]
                for csv, cms, _t, _i in pairs:
                    flip_pairs[(_fmt(csv), _fmt(cms))] = '小计被改'  # 原口径，不反转
        # loc 追加必须在 qty_evidence 拷贝 mismatch_locs 之前（字符串不可变，
        # 后改 mismatch_locs 不影响已 extend 进 qty_evidence 的旧引用）。
        # 2.6.3：差异明细格标签箭头化——PO 有同坐标且数量不等时出
        # 「sph=X cyl=Y：应为→实为」，否则保留原 (SPH../CYL..)=N 格式。
        for i, entries in flip_loc_tags.items():
            outs = []
            for tags, items in entries:
                if items:
                    outs += _arrowize(items[:8])
                elif tags:
                    outs.append(tags)
            tag_txt = '；差异明细格 ' + '；'.join(o for o in outs if o)
            if i < len(mismatch_locs) and tag_txt not in mismatch_locs[i]:
                mismatch_locs[i] = mismatch_locs[i] + tag_txt

    # 2.7.0：pure written-reverse 场景只有 missing_extra，不能再早退。
    # 之前 missing_extra 的显性化在这段 return 之后，导致 +1.50/-0.25 →
    # -1.50/-0.25 这类纯写反内部已配对但报告 findings=0。
    if (not mismatch_details and not dv_diffs and ext_diff is None
            and not arrow_diffs and not missing_extra):
        return power_findings, notes

    matrix_label_mismatch = bool(mismatch_details)
    qty_items = []
    qty_extra = 0
    qty_evidence = []
    for b in mismatch_briefs:
        if len(qty_items) < 2:
            qty_items.append(b)
    if matrix_label_mismatch:
        qty_evidence += mismatch_locs
    dv_evidence = []
    for dd in sorted(dv_diffs, key=lambda x: -x['delta']):
        if dd['po'] > dd['merge']:
            dire = '少 %s' % _fmt(dd['delta'])
        elif dd['po'] < dd['merge']:
            dire = '多 %s' % _fmt(dd['delta'])
        else:
            dire = '相等'
        qty_items.append('BASE%s ADD+%s：PO %s、二维表 %s，%s（%s）' % (
            dd['base'], dd['add'], _fmt(dd['po']), _fmt(dd['merge']), dire,
            ('小计格 %s' % dd['cell']) if dd['cell'] else '该格为空'))
        pos = '二维表 %s 格' % dd['cell'] if dd['cell'] else '二维表该格为空'
        ev = '双光矩阵 BASE%s/ADD+%s（%s）：PO %s，二维表 %s，差 %s' % (
            dd['base'], dd['add'], pos, _fmt(dd['po']), _fmt(dd['merge']), _fmt(dd['delta']))
        dv_evidence.append(ev)
    qty_evidence += dv_evidence
    if ext_diff is not None and not dv_diffs:
        dir_txt = ('少 %s' % _fmt(abs(ext_diff))) if ext_diff > 0 \
            else ('多 %s' % _fmt(abs(ext_diff)))
        if len(qty_items) < 3:
            qty_items.append('合计：来源%s %s、二维表 %s，%s' % (
                source_name, _fmt(source_qty), _fmt(merge_qty_total), dir_txt))
        else:
            qty_extra += 1  # legacy $qtyExtraCount
        qty_evidence.append('合计：来源%s %s 副，二维表 %s 副' % (
            source_name, _fmt(source_qty), _fmt(merge_qty_total)))

    # ---- 三段式 detail（legacy qtyLead/qtyItems/guide），供 Describe 正则抽取 ----
    lead_parts = []
    if dv_diffs:
        lead_parts.append('双光矩阵 %d 格差 %s 副' % (
            len(dv_diffs), _fmt(sum(d['delta'] for d in dv_diffs))))
    if matrix_label_mismatch:
        lead_parts.append('内部小计与明细不等')
    if ext_diff is not None and not dv_diffs:
        lead_parts.append('合计差 %s 副' % _fmt(abs(ext_diff)))
    lead = '数量对不上：' + '、'.join(lead_parts) if lead_parts else '数量对不上'

    def _delta_key(item):
        m = re.search(r'(?:差|少|多)\s*([\d.]+)', item)
        return float(m.group(1)) if m else 0

    sorted_items = sorted(qty_items, key=_delta_key, reverse=True)
    marks = '①②③④⑤⑥⑦⑧⑨'
    num_txt = ['%s %s' % (marks[i], it) for i, it in enumerate(sorted_items[:3])]
    extra = max(0, len(sorted_items) - 3) + qty_extra
    if extra:
        num_txt.append('另 %d 处见 Excel「问题清单」页' % extra)
    guide = '需人工复核后重测；复核位置见问题文件名处'
    detail = lead + '。' + '；'.join(num_txt) + '。' + guide
    if len(detail) > 300:
        detail = detail[:297] + '…'

    msgs = _describe_qty(detail)
    # 2b 文案反转（2.6.2）：「明细被改」时把「小计实为X 应为Y」改为
    # 「明细合计实为Y 应为X」（原因：小计与来源合计一致）。
    if flip_pairs:
        new_msgs = []
        for t, s, a in msgs:
            m2 = re.fullmatch(
                r'二维表小计实为「([\d.]+)」，应为「([\d.]+)」（原因：明细合计为应填口径）', t)
            if m2 and flip_pairs.get((m2.group(1), m2.group(2))) == '明细被改':
                sv, ms = m2.group(1), m2.group(2)
                new_msgs.append(('二维表明细合计实为「%s」，应为「%s」（原因：小计与来源合计一致）'
                                 % (ms, sv), sv, ms))
            else:
                new_msgs.append((t, s, a))
        msgs = new_msgs
    locations = [' / '.join([merge_leaf] + [e for e in qty_evidence[:3] if e])]
    if msgs:
        texts = []
        shoulds, actuals = [], []
        for t, s, a in msgs:
            texts.append(t)
            if s not in shoulds:
                shoulds.append(s)
            if a not in actuals:
                actuals.append(a)
        finding = {'step_name': '二维表填位', 'level': '不一致',
                   'detail': '；'.join(texts),
                   'should': '；'.join(shoulds), 'actual': '；'.join(actuals),
                   'locations': locations}
        findings = [finding]
    elif not missing_extra:
        # 无法定位具体格子（如 PO/二维表口径差）：软短句，不套硬模板
        findings = [{'step_name': '二维表填位', 'level': '需人工复核',
                     'detail': '数量差异未能定位；需人工复核后重测；复核位置见问题文件名处',
                     'should': '—', 'actual': '—', 'locations': locations}]
    else:
        # 2.7.0：只有双向缺失/写反时，下面 missing_extra 段会出精确箭头，
        # 不再叠加「数量差异未能定位」软句。
        findings = []

    # ---- 2.6.3 逐格箭头 finding：PO 矩阵 vs 二维表共有坐标数量不等 ----
    # 问题列短句 + 位置列箭头（sph=X cyl=Y：应为→实为），≤8 格超出计数。
    # 2.6.4：位置一律 sph/cyl，去掉格坐标前缀（E9：/J18：）。
    if arrow_diffs:
        arrow_sorted = sorted(arrow_diffs,
                              key=lambda d: -abs(d['po'] - d['mg']))
        loc_parts = ['sph=%s cyl=%s：%s→%s（原单%s，二维表%s）' % (
            d['sph'], d['cyl'], _fmt(d['po']), _fmt(d['mg']),
            _fmt(d['po']), _fmt(d['mg'])) for d in arrow_sorted[:8]]
        if len(arrow_sorted) > 8:
            loc_parts.append('另 %d 格见证据页' % (len(arrow_sorted) - 8))
        arrow_finding = {
            'step_name': '二维表填位', 'level': '不一致',
            # 2.6.6：问题列逐格箭头（应为 → 实为），动作句去掉
            'detail': '\n'.join('sph=%s cyl=%s：%s → %s' % (
                d['sph'], d['cyl'], _fmt(d['po']), _fmt(d['mg']))
                for d in arrow_sorted[:8])
                      + ('\n另 %d 格见证据页' % (len(arrow_sorted) - 8)
                         if len(arrow_sorted) > 8 else ''),
            'should': '—', 'actual': '—',
            'kind': 'power', 'area': '合并二维表 光度区',
            'locations': ['%s / %s' % (merge_leaf, '；'.join(loc_parts))],
        }
        findings.append(arrow_finding)

    # ---- 2.6.4 双向缺失/多余显性化：po_only / mg_only / 光度写反配对 ----
    if missing_extra:
        lines = []       # 完整证据（locations 保留）
        detail_lines = []  # 2.6.6 问题列箭头（应为 → 实为）
        flip_details = []
        for _fw in flip_written:
            lines.append(_fw)
            _m = re.match(
                r'原单 sph=(\S+) cyl=(\S+)：([^\s（]+) → 二维表 sph=(\S+) cyl=(\S+)：([^\s（]+)（光度写反）',
                _fw)
            if _m:
                flip_details.append('%s cyl=%s：%s → %s cyl=%s：%s' % _m.groups())
            else:
                flip_details.append(_fw)
        # 与验收示例一致：三条写反按 SPH 降序（-3.75 / -2.75 / -0.75）
        detail_lines = sorted(flip_details, key=lambda x: (
            float(re.match(r'([+-]?\d+(?:\.\d+)?)', x).group(1))
            if re.match(r'([+-]?\d+(?:\.\d+)?)', x) else 0))
        for p in sorted(rest_missing, key=lambda x: -x['qty'])[:16]:
            if p['side'] == 'po_only':
                lines.append('原单 sph=%s cyl=%s：%s、二维表缺（%s→空）'
                             % (p['sph'], p['cyl'], _fmt(p['qty']), _fmt(p['qty'])))
                detail_lines.append('sph=%s cyl=%s：%s → 空'
                                    % (p['sph'], p['cyl'], _fmt(p['qty'])))
            else:
                lines.append('二维表 sph=%s cyl=%s：%s、原单无（空→%s）'
                             % (p['sph'], p['cyl'], _fmt(p['qty']), _fmt(p['qty'])))
                detail_lines.append('空 → sph=%s cyl=%s：%s'
                                    % (p['sph'], p['cyl'], _fmt(p['qty'])))
        n_rest = len(rest_missing)
        if n_rest > 16:
            extra = '另 %d 处见证据页' % (n_rest - 16)
            lines.append(extra)
            detail_lines.append(extra)
        findings.append({
            'step_name': '光度正负', 'level': '不一致',
            'detail': '\n'.join(detail_lines),
            'should': '—', 'actual': '—',
            'kind': 'power', 'area': '合并二维表 光度区',
            'locations': ['%s / %s' % (merge_leaf, ln) for ln in lines
                          if ln],
        })
    for w in cellmap_notes:
        notes.append(w)
    return power_findings + findings, notes
