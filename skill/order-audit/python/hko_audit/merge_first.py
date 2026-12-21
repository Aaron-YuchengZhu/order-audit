# -*- coding: utf-8 -*-
"""二维表优先核对路径。

业务口径：二维表（合并二维表（780））是核对数量的干净来源——每个 sheet 的
R5「数量：」就是该品名的应发数量，合计与 PI 总数量逐包一致（已实测 20/20）。
本模块在「二维表数量合计 == 某张 PI 总数量」时接管核对：
  - 用 R3「订单编号：…分单N」把 PI 归属到订单；
  - 用「二维表 sheet 数量 ↔ PI 行数量」做数量指纹配对；
  - 配对成功后用 PI 行完整信息（品名/单价/金额/小计）出结果。
配对失败或合计不符时返回 None，由 main.py 走原有 PO.C/原始PO/文档处理层路径。
"""
import os
import re

from .excel import read_sheets, cell_text
from .models import POGroup, Line, CheckResult
from . import checker


def _num(v):
    try:
        return float(str(v).strip()) if str(v).strip() else None
    except (ValueError, TypeError):
        return None


def _order_of(mf, pkg_dir, iv):
    """订单号：PI 优先；PI 没有时回退二维表所在子文件夹名（legacy 泛化口径）。"""
    if getattr(iv, 'order', ''):
        return iv.order
    rel = os.path.relpath(mf, pkg_dir)
    parent = os.path.dirname(rel)
    return os.path.basename(parent) if parent else os.path.basename(os.path.abspath(pkg_dir))


def find_merge_files(files):
    """筛出包内的二维表文件。

    优先按文件名（含「二维表」/「780」）；同时按内容识别——有些二维表叫
    「XX 订单.xls」（如 LA-722 / HLIN-287），表头同样是「有度片任务单」，
    必须认出来，否则这几包会被误判「需预处理」。
    """
    named = []
    content = []
    for f in files:
        b = os.path.basename(f)
        if not f.lower().endswith(('.xls', '.xlsx')) or '~$' in b:
            continue
        if '二维表' in b or '780' in b:
            named.append(f)
            continue
        try:
            sheets = read_sheets(f, max_rows=4)
        except Exception:
            continue
        for rows in sheets.values():
            if '有度片任务单' in ' '.join(cell_text(v) for row in rows[:3] for v in row):
                content.append(f)
                break
    # 文件名识别的优先，内容识别的补充；去重保序
    out = []
    for f in named + content:
        if f not in out:
            out.append(f)
    return out


def parse_merge(path):
    """解析二维表每个 sheet 的 R3 订单号、R5 品名/单位/数量。

    返回 [{sheet, order, name, unit, qty}, ...]，跳过非数据 sheet。
    """
    sheets = read_sheets(path)
    rows_out = []
    for sname, rows in sheets.items():
        if not rows or sname.strip().lower() in ('sheet1', 'data', '数据', '说明'):
            continue
        # 「每套数量」等辅助页是主表的分解说明（1703=131×13），同一批货，不能再加一遍
        if '每套数量' in sname or '每套' in sname:
            continue
        if '有度片任务单' not in ' '.join(cell_text(v) for row in rows[:3] for v in row):
            continue
        name = ''
        unit = ''
        order = ''
        qty = None
        name_variants = []  # R5 品名行的多种写法；C5 与 D5:H5 不一致时>1
        for row in rows[:8]:
            cells = [cell_text(v) for v in row]
            for i, c in enumerate(cells):
                cc = c.strip()
                if cc.startswith('订单编号') and i + 1 < len(cells):
                    order = cells[i + 1].strip()
                elif cc.startswith('直径') and i + 1 < len(cells):
                    name = cells[i + 1].strip()
                    # 同一「直径：」行右侧连续多个品名单元格应一致；
                    # 只改 C5 不动 D5:H5 会留下多种写法，是品名被改的直接证据。
                    # 过滤表头标签词与纯数字，只留品名候选。
                    for j in range(i + 1, len(cells)):
                        v = cells[j].strip()
                        if not v or _num(v) is not None:
                            continue
                        if v in ('直径：', '直径:', '单位：', '单位:', '数量：', '数量:',
                                 '等级：', '包装：', 'Base', '客户名称：', '订单编号：',
                                 '片', '个', 'PCS', 'pcs'):
                            continue
                        if re.search(r'\d\.\d{1,3}', v) and any(
                                t in v for t in ('球面', '模块', '片', 'UV', 'uv', 'MR',
                                                 'CR', 'TR', 'AX', 'DS', 'Single', 'SV', 'SV')):
                            if v not in name_variants:
                                name_variants.append(v)
                elif cc.startswith('单位') and i + 1 < len(cells):
                    unit = cells[i + 1].strip()
                elif cc.startswith('数量') and (qty is None):
                    for j in range(i + 1, len(cells)):
                        n = _num(cells[j])
                        if n is not None:
                            qty = n
                            break
        if not name:
            name = sname.strip()
        if qty and qty > 0:
            rows_out.append({'sheet': sname, 'order': order, 'name': name,
                             'unit': unit, 'qty': qty,
                             'name_variants': name_variants})
    return rows_out


def _base_order(s):
    """从「OPT-102分单1」/「SOLO-150(批号…)分单1」取订单号主干。"""
    if not s:
        return ''
    m = re.split(r'分单', s, 1)[0]
    m = re.sub(r'\(.*?\)|（.*?）', '', m)
    return m.strip()


def _pair_by_qty(merge_rows, inv_lines, max_group=3):
    """按数量指纹把二维表 sheet 分配给 PI 行（精确覆盖 + 回溯）。

    一张 PI 行可对应 1~max_group 个 sheet（数量相加）；每个 sheet 只用一次。
    采用「候选最少优先」回溯，避免重复数量导致贪心撞车。
    返回 [(sheet_row, line_index), ...]；无法配对返回 None。
    """
    import itertools
    n = len(merge_rows)
    if n == 0 or not inv_lines:
        return None

    # 每行候选：数量之和 == 行数量的 sheet 组合（1~max_group 个）
    candidates = []
    for ln in inv_lines:
        opts = []
        for size in range(1, min(max_group, n) + 1):
            for comb in itertools.combinations(range(n), size):
                if abs(sum(merge_rows[k]['qty'] for k in comb) - ln.qty) < 1e-6:
                    opts.append(comb)
            if opts:  # 小组合优先，避免无谓的大组合
                break
        candidates.append(opts)
    # 任何一行无候选 → 配对失败
    if any(not c for c in candidates):
        return None

    order = sorted(range(len(inv_lines)), key=lambda i: len(candidates[i]))
    assignment = [None] * len(inv_lines)
    used_sheets = set()

    def bt(pos):
        if pos == len(order):
            return len(used_sheets) == n
        li = order[pos]
        for comb in candidates[li]:
            if any(k in used_sheets for k in comb):
                continue
            for k in comb:
                used_sheets.add(k)
            assignment[li] = comb
            if bt(pos + 1):
                return True
            for k in comb:
                used_sheets.discard(k)
            assignment[li] = None
        return False

    if not bt(0):
        return None
    pairs = []
    for li, comb in enumerate(assignment):
        for k in comb:
            pairs.append((merge_rows[k], li))
    return pairs


def _matrix_fingerprint(merge_file, merge_rows, notes=None):
    """脏 PO 是「有度片任务单」光度矩阵时，用矩阵数字格合计补一个数量指纹。

    LA-722 这类包：客户 PO 无法解析，但二维表本身就是按矩阵铺的——表头
    「数量：」是一个手填口径（606），矩阵里逐格数量合计才是实际应发（655）。
    备注写明「特殊品种，只能多不能少，且多出的数量不能超过10%」，属业务
    允许差异。这里把矩阵合计、备注规则作为人工核对线索附给 A 段，不硬判错。

    返回 (matrix_total, header_qty, rule_text)；无矩阵差异则返回 (None, None, None)。
    """
    rule = None
    for nt in (notes or {}).get('text_notes', []):
        t = nt.get('text', '')
        if '只能多不能少' in t and ('10%' in t or '不超过' in t):
            rule = t.replace('\n', '；')
            break
    if not merge_file:
        return None, None, rule
    try:
        sheets = read_sheets(merge_file)
    except Exception:
        return None, None, rule
    # 表头「数量：」合计（手填口径）；矩阵格合计按 sheet 逐个对比。
    for sn, rows in sheets.items():
        if not any('BASE/ADD' in [cell_text(v).strip() for v in row] for row in rows):
            continue
        header_row = None
        base_col = add_start = add_end = None
        for ri, row in enumerate(rows):
            cells = [cell_text(v).strip() for v in row]
            if 'BASE/ADD' in cells:
                header_row = ri
                for ci, c in enumerate(cells):
                    if c == 'BASE/ADD':
                        base_col = ci
                    elif c.startswith('+'):
                        add_start = ci if add_start is None else add_start
                        add_end = ci
                if add_start is None:  # 只有 BASE/ADD 无 '+' 列，不是光度矩阵
                    break
        # 数字格在表头行以下：行号列（SPH/BASE）为纯数字，右侧 '+' 列为数量
        total = 0.0
        # 备注「只能多不能少」在含差异的那张 sheet 上——只对有该规则的 sheet 取矩阵合计
        has_rule = any('只能多不能少' in cell_text(v) for row in rows for v in row)
        sheet_qty = next((r['qty'] for r in merge_rows if r['sheet'] == sn), None)
        if not has_rule:
            continue
        for ri, row in enumerate(rows):
            if header_row is None or ri <= header_row or base_col is None or add_start is None:
                continue
            cells = [cell_text(v).strip() for v in row]
            if len(cells) <= add_end:
                continue
            head = cells[base_col].strip() if base_col < len(cells) else ''
            if not re.fullmatch(r'\d+(\.\d+)?', head):  # SPH/BASE 行号列
                continue
            for c in cells[add_start:add_end + 1]:
                n = _num(c)
                if n is not None and n > 0:
                    total += n
        if total > 0 and sheet_qty is not None and abs(total - sheet_qty) > 1e-6:
            return total, sheet_qty, rule
    return None, None, rule


def _check_po_to_merge(po_groups, merge_rows, res, pkg_dir, notes=None, merge_file=None):
    """A 段：客户 PO → 二维表 数量核对。

    客户 PO 常是脏件（PDF/截图/矩阵/EDI），解析不了就分级降级，
    不硬猜、不误报错误。返回 dict(status, detail)。
    """
    if not po_groups:
        detail = ('包内无可解析的客户 PO（脏件/截图/矩阵），'
                  '客户PO→二维表 未能自动核对；见备注/图片线索或跑 --preprocess')
        # 2.4.1：二维表本身是光度矩阵时，附矩阵数字格合计 + 备注里的业务规则，
        # 作为「人工复核数量」线索，不硬判数量错。
        matrix_total, header_total, rule = _matrix_fingerprint(merge_file, merge_rows, notes)
        if matrix_total is not None:
            diff = matrix_total - header_total
            pct = (diff / header_total * 100) if header_total else 0
            detail += ('；矩阵数字格合计 %g ≠ 二维表表头口径 %g（多 %g，约 %.1f%%）'
                       % (matrix_total, header_total, diff, pct))
            if rule:
                detail += '；客户备注：' + rule
            if diff > 0 and pct <= 10:
                detail += ('；符合「只能多不能少、不超过10%」的业务允许差异，'
                           '请人工确认后按表头数量出单')
            else:
                detail += '；超出业务允许差异，请人工核对'
        return {'status': '需人工核对', 'detail': detail}
    # 一个 PO 文件常含多个 Shipment/分单（EU 一份 PO 两个 Shipment）→ po_groups
    # 已按 Shipment 拆好。这里按数量指纹找出对应本二维表的那一组，不把整文件合并。
    merge_qty = sum(float(r['qty'] or 0) for r in merge_rows)
    tag = '（业务转写PO.C，非原始PO）' if any(getattr(g, 'is_poc_fallback', False) for g in po_groups) else ''
    for g in po_groups:
        gq = sum(float(ln.qty or 0) for ln in g.lines)
        if abs(gq - merge_qty) < 1e-6:
            return {'status': 'OK',
                    'detail': '客户PO%s（%s）数量合计 %g == 二维表合计 %g'
                              % (tag, getattr(g, 'key', '') or getattr(g, 'source', ''), gq, merge_qty)}
    # 无数量吻合组：单组才报数量不一致，多组则无法自动判定对应哪一组
    if len(po_groups) == 1:
        g = po_groups[0]
        gq = sum(float(ln.qty or 0) for ln in g.lines)
        return {'status': '数量不一致',
                'detail': '客户PO%s 数量合计 %g，二维表合计 %g，差 %g'
                          % (tag, gq, merge_qty, round(gq - merge_qty, 4))}
    qty_list = ', '.join('%s:%g' % (getattr(g, 'key', '') or '组', sum(float(ln.qty or 0) for ln in g.lines))
                         for g in po_groups[:8])
    return {'status': '需人工核对',
            'detail': '客户PO%s 有 %d 个分单（%s），无一与二维表合计 %g 吻合；'
                      '无法确定对应关系，请看备注/图片或跑 --preprocess'
                      % (tag, len(po_groups), qty_list, merge_qty)}


def _product_checks(res, mf, rows, iv, files, merges, invoices, mapping_info,
                    meta, po_groups, rec, strict_power_layout):
    """正常判定段（namecheck/fivestep 品名 + 同sheet自洽 + 光度矩阵 + 数量五类 +
    金额/价格勾稽）抽成公共函数：正常配对路径与 fallback（单二维表+单 PI 数量不符）
    都要跑——fallback 原先整段绕过品名判定且不写 steps，导致改数包 2611388 全绿漏报。
    rec 传 None 时 fivestep 无精确配对（数量已不等），品名判定靠 namecheck/自洽。
    返回 step_findings 列表；apply_to_result 由调用方执行。"""

    # ---- 五步业务员核对规则（2.4.4）：①②③ 跨单据技术参数逐级核对 ----
    # 以前这套顺序只用于报告分组；现在直径/光度/材质/膜层改动会真正影响结论。
    from . import fivestep

    # ---- 阶段 1（2.5.2）：有对照表时走 legacy 品名判定链 ----
    # namecheck 是 audit.ps1 品名匹配 + 四类判定的移植；启用时取代
    # fivestep 品名软判定与同 sheet 自洽（两者口径被其覆盖），避免重复报。
    nc_result = None
    if mapping_info and mapping_info.get('available'):
        try:
            from . import namecheck as _nc
            inv_sources = {getattr(iv, 'source', '') for iv in invoices}
            order_no = (res.order or os.path.basename(mf)).strip()
            po_candidates = [f for f in files
                             if f not in merges
                             and f.lower().endswith(('.xls', '.xlsx'))
                             and os.path.basename(f) not in inv_sources
                             and order_no in os.path.basename(f)]
            po_file = po_candidates[0] if po_candidates else None
            po_info = _nc.po_product(po_file) if po_file else None
            sheets_scan = _nc.scan_merge(mf)
            pi_lines = [{'desc': l.raw_name, 'row': _nc._line_row(l)}
                        for l in iv.lines]
            nc_result = _nc.check_order(res.order, po_file, po_info, mf,
                                         sheets_scan, iv, mapping_info,
                                         pi_lines=pi_lines)
            res.name_verdict = nc_result['verdict']
            meta.setdefault('namecheck', []).append(
                {'order': res.order, 'verdict': nc_result['verdict']})
        except Exception as e:
            nc_result = None
            meta.setdefault('namecheck_errors', []).append(
                '%s: %r' % (res.order, e))

    if nc_result:
        step_findings = []
        for f in nc_result['findings']:
            _sf = {
                'step': '', 'step_name': f['step'], 'level': f['status'],
                'detail': f['detail'], 'should': f.get('should', '—'),
                'actual': f.get('actual', '—'),
                'locations': f.get('locations', []),
            }
            # 2.6.6：品名箭头化/区域化元数据透传（勿在中间层过滤掉）
            for _k in ('kind', 'area', 'fields'):
                if _k in f:
                    _sf[_k] = f[_k]
            step_findings.append(_sf)
        # 待甄别（弱证据）：无可见需确认行时挂隐藏 steps 条目（只计数不渲染）
        has_confirm_row = any(f['step'] == '需确认'
                             for f in nc_result['findings'])
        if not has_confirm_row and nc_result['pending']:
            p = nc_result['pending'][0]
            step_findings.append({
                'step_name': '需确认', 'level': '需人工复核',
                'detail': p['text'], 'hidden': True,
                'locations': p.get('locations', []),
            })
            for p in nc_result['pending'][1:]:
                res.notes.append('【待甄别】%s' % p['text'])
        for n in nc_result['notes']:
            res.notes.append(n)
    else:
        po_lines = [ln for g in (po_groups or []) for ln in g.lines]
        step_pairs = fivestep.pairs_from_sources(
            (rec['exact_pairs'] if rec else []), rows, iv.lines, po_lines=po_lines)
        step_findings = fivestep.evaluate_pairs(step_pairs)
    # 二维表品名自洽（2.4.9）：仅在未启用 namecheck 时判定（namecheck 的
    # 同 sheet 冲突口径已覆盖：C5 与 D5:H5 不一致属「二维表品名」四类判定）。
    for r in (rows if not nc_result else []):
        nv = r.get('name_variants') or []
        if len(nv) > 1:
            # 直观展示改了什么：抽两段写法的差异片段，写成「旧→新」。
            # 例：1.499￠70球面模块 / 1.499￠75球面模块 → 「70→75」；
            #     1.60￠75球面模块 / 1.60￠75球面模块 MR-8 → 「MR-8缺失」。
            import difflib as _dl
            base_v, other_v = nv[0], nv[1]
            sm = _dl.SequenceMatcher(None, other_v, base_v)
            ops = [o for o in sm.get_opcodes() if o[0] != 'equal']
            if len(ops) == 1:
                tag, i1, i2, j1, j2 = ops[0]
                old_part, new_part = other_v[i1:i2], base_v[j1:j2]
                # 单字符数字差（如 75→70 被拆成 5→0）向左扩展成完整数字，
                # 避免显示「5→0」这种看不懂的片段。
                if (len(old_part.strip()) <= 2 and len(new_part.strip()) <= 2
                        and old_part.strip().isdigit() and new_part.strip().isdigit()):
                    while i1 > 0 and other_v[i1 - 1].isdigit(): i1 -= 1
                    while j1 > 0 and base_v[j1 - 1].isdigit(): j1 -= 1
                    old_part, new_part = other_v[i1:i2], base_v[j1:j2]
                if tag in ('delete', 'insert'):
                    gone = (old_part if tag == 'delete' else new_part).strip()
                    change = '%s缺失' % gone if gone else ' / '.join(nv[:2])
                else:
                    change = '%s→%s' % (old_part.strip(), new_part.strip())
            else:
                change = ' / '.join(nv[:2])
            step_findings.append({
                'step': '3', 'step_name': fivestep.STEPS['3'],
                'level': '需人工复核', 'group': '二维表品名自洽',
                'minority': ['二维表'],
                'detail': '二维表品名同 sheet 内不一致：%s' % change,
            })
    # 光度矩阵核对（2.5.0）：客户 PO 与二维表都带光度矩阵，
    # 以前只用于数量指纹，没逐格核对，导致列头 -2.00→+2.00 这类
    # 符号篡改多版检不出。只报符号翻转/同坐标数量差，不硬判。
    try:
        from . import power_matrix
        inv_sources = {getattr(iv, 'source', '') for iv in invoices}
        # 关键：必须先按订单号锁定同一单的 PO，不能用「第一个能解析的 PO」——
        # 整包里有几十个 PO，错配会把别的订单光度矩阵套到本单上误报。
        order_no = (res.order or os.path.basename(mf)).strip()
        po_candidates = [f for f in files
                         if f not in merges and f.lower().endswith(('.xls', '.xlsx'))
                         and os.path.basename(f) not in inv_sources
                         and order_no in os.path.basename(f)]
        if not po_candidates:
            # 文件名没带订单号时退回「名称最相近」的 PO，但仍要求唯一
            po_candidates = [f for f in files
                             if f not in merges and f.lower().endswith(('.xls', '.xlsx'))
                             and os.path.basename(f) not in inv_sources]
        for pf in po_candidates:
            pm = power_matrix.parse_po_matrix(pf)
            if not pm:
                continue
            mg = power_matrix.parse_merge_matrix(list(read_sheets(mf).items()))
            for m in mg:
                for detail in power_matrix.compare(pm, m):
                    step_findings.append({
                        'step': '2', 'step_name': fivestep.STEPS['2'],
                        'level': '需人工复核', 'group': '光度矩阵',
                        'minority': ['二维表'], 'detail': detail,
                    })
            break  # 一份 PO 矩阵即可，避免多候选重复报
    except Exception:
        pass  # 光度矩阵核对是增强项，解析失败不影响主核对
    # ---- 数量五类判定（2.5.3 阶段 2）：二维表内部小计/标签/明细矩阵 + 双光逐格 vs PO ----
    # 与品名判定正交，namecheck/fivestep 两条路径都要跑；PO 按订单号圈定（同 legacy 每单 e.POFiles）。
    _inv_srcs = {getattr(i, 'source', '') for i in invoices}
    _order_no = (res.order or os.path.basename(mf)).strip()
    _po_files_q = [f for f in files
                   if f not in merges and f.lower().endswith(('.xls', '.xlsx'))
                   and os.path.basename(f) not in _inv_srcs
                   and _order_no in os.path.basename(f)]
    try:
        from . import qtycheck
        # 跨单据合计口径（legacy L2215）：有 PO 用 PO 数量，否则退回 PI。
        _po_qty = sum(float(ln.qty or 0) for g in (po_groups or []) for ln in g.lines) \
            if po_groups else None
        if not _po_qty and _po_files_q:
            # 矩阵型 PO 进不了 po_groups：legacy 用 PO 光度矩阵数字格合计当数量
            try:
                from . import power_matrix as _pm
                for _pf in _po_files_q:
                    _mx = _pm.parse_po_matrix(_pf)
                    if _mx and _mx.get('cells'):
                        _po_qty = sum(_mx['cells'].values())
                        break
            except Exception:
                pass
        _src_qty = _po_qty if _po_qty else (iv.total_qty if iv.total_qty is not None else None)
        qty_findings, qty_notes = qtycheck.check_order_qty(
            mf, po_files=_po_files_q, strict=strict_power_layout,
            source_qty=_src_qty,
            source_name='PO' if _po_qty else 'PI')
        step_findings.extend(qty_findings)
        for _n in qty_notes:
            res.notes.append('【需确认】' + _n)
    except Exception as _e:
        res.notes.append('【数量判定异常】%r' % (_e,))

    # ---- 2.7.0 Base（弯度）明细核对：PO Diameter/Base/Order QTY vs 二维表 Base/数量 ----
    try:
        from . import basecheck as _bc
        _base_findings, _base_notes = _bc.check_order(_po_files_q, mf)
        step_findings.extend(_base_findings)
        for _n in _base_notes:
            res.notes.append('【Base明细】' + _n)
    except Exception as _e:
        res.notes.append('【Base判定异常】%r' % (_e,))

    # ---- 2.7.0 PO 文件名技术 token 核对：UV++ / HCT / MR-8 等 ----
    try:
        from . import filetokens as _ft
        _po_candidates = [f for f in files
                          if f not in merges
                          and f.lower().endswith(('.xls', '.xlsx'))
                          and os.path.basename(f) not in _inv_srcs
                          and _order_no in os.path.basename(f)]
        if not _po_candidates:
            _po_candidates = list(_po_files_q)
        if _po_candidates:
            _token_findings, _covered = _ft.check_order(_po_candidates[0], mf)
            if _covered:
                # namecheck 用归一化 UV400；文件名行保留原始 UV++，去重
                step_findings = _ft.suppress_namecheck_coat(step_findings, _covered)
            step_findings.extend(_token_findings)
    except Exception as _e:
        res.notes.append('【文件名token判定异常】%r' % (_e,))

    # 金额校验（逐行小计 + 票面合计）
    calc, amount_bad = 0.0, []
    for ln in iv.lines:
        if ln.unit_price is not None:
            expect = round((ln.qty or 0) * ln.unit_price, 2)
            if ln.amount is not None and abs(expect - ln.amount) > checker.TOL:
                amount_bad.append('%s: %g×%g=%g，票面 %g' % (
                    ln.name[:24], ln.qty, ln.unit_price, expect, ln.amount))
            calc += expect
        elif ln.amount is not None:
            calc += ln.amount
    for _n, _a in iv.adjustments:
        calc += _a
    res.calc_amount = round(calc, 2)
    if iv.total_amount is not None:
        res.amount_diff = round(res.calc_amount - iv.total_amount, 2)

    # ---- 价格勾稽（2.5.3 阶段 2.2）：总额 vs 行合计+调整（legacy 价格 issue）----
    # 总额容差 0.02（legacy 同口径）；行容差由上面 amount_bad 按 checker.TOL 把关；
    # 无 PI（total_amount 缺失）是豁免，不报价格问题。
    _pi_leaf = os.path.basename(getattr(iv, 'source', '') or '')
    _pi_loc = ' / '.join([x for x in (_pi_leaf, getattr(iv, 'sheet_name', '') or '') if x])
    if iv.total_amount is not None and res.amount_diff is not None \
            and abs(res.amount_diff) > 0.02:
        step_findings.append({
            'step_name': fivestep.STEPS['4'], 'level': '不一致',
            'detail': 'PI发票金额实为「%s」，应为「%s」（原因：数量×单价重算为应开口径）'
                      % ('%.2f' % iv.total_amount, '%.2f' % res.calc_amount),
            'should': '%.2f' % res.calc_amount,
            'actual': '%.2f' % iv.total_amount,
            'locations': [_pi_loc],
        })
    elif amount_bad:
        step_findings.append({
            'step_name': fivestep.STEPS['4'], 'level': '需人工复核',
            'detail': '发票金额差异未能定位；需人工复核后重测；复核位置见问题文件名处',
            'should': '—', 'actual': '—', 'locations': [_pi_loc],
        })
    return step_findings, amount_bad


def try_merge_first(files, invoices, pkg_dir, root_dir=None, notes=None, po_groups=None,
                    mapping_info=None, strict_power_layout=False):
    """二维表优先路径（客户 PO 为准 → 核二维表 → 核 PI）。

    判定口径（已实测：21/21 有二维表的包，R5 数量合计 == PI 总量）：
      只要某张二维表的数量合计 == 某张 PI 的总数量，就接管核对。
    配对用「分层对齐」：一对一数量精确匹配 + 剩余聚合对比；聚合也不等时
    不硬猜，输出「待人工核对」并附上文字备注/图片清单线索。

    返回 (results, meta)；二维表合计与所有 PI 都不符时返回 (None, meta)，
    由 main.py 退回原路径。
    """
    from . import alignment, fivestep

    meta = {'merge_files': [], 'used': False, 'reason': ''}
    merges = find_merge_files(files)
    meta['merge_files'] = [os.path.relpath(f, pkg_dir) for f in merges]
    if not merges or not invoices:
        meta['reason'] = '无二维表或无 PI'
        return None, meta

    groups = []
    for mf in merges:
        try:
            rows = parse_merge(mf)
        except Exception as e:
            meta['reason'] = '二维表解析失败 %s: %s' % (os.path.basename(mf), e)
            continue
        if rows:
            groups.append((mf, rows))
    if not groups:
        return None, meta

    # 每个 PI 找数量合计相符的二维表分组（一包多 PI 时各取一张）。
    # 片数相同不等于副本——35 片可能是两个不同订单（单价/金额都不同），
    # 各张 PI 按订单号认领自己那张二维表，绝不按片数去重跳过。
    used_groups = set()
    results = []
    pair_log = []
    for iv in invoices:
        chosen = None
        for gi, (mf, rows) in enumerate(groups):
            if gi in used_groups:
                continue
            total = sum(r['qty'] for r in rows)
            if abs(total - (iv.total_qty or 0)) < 1e-6:
                chosen = gi
                break
        if chosen is None:
            # 该 PI 无对应二维表——跳过，不整体失败
            continue
        used_groups.add(chosen)
        mf, rows = groups[chosen]

        # 分层对齐：精确一对一 + 剩余聚合（解决多对多）
        rec = alignment.reconcile(rows, iv.lines)
        check_lines = alignment.make_check_lines(rows, iv.lines, rec)
        for i, j in rec['exact_pairs']:
            pair_log.append('%s ↔ PI行%d' % (rows[i]['sheet'], j + 1))

        # 构造结果：数量完全来自二维表（客户 PO 口径），品名/单价/金额取 PI 行
        res = CheckResult(order=_order_of(mf, pkg_dir, iv))
        res.po_qty = sum(r['qty'] for r in rows)
        res.pi_qty = iv.total_qty
        res.qty_diff = round(res.po_qty - (iv.total_qty or 0), 4)
        res.inv_amount = iv.total_amount
        res.line_checks = check_lines
        res.price_source = 'PI'

        # ---- 公共判定段（namecheck/fivestep/自洽/光度/数量五类/金额勾稽）----
        step_findings, amount_bad = _product_checks(
            res, mf, rows, iv, files, merges, invoices, mapping_info,
            meta, po_groups, rec, strict_power_layout)

        step_hard = fivestep.apply_to_result(res, step_findings)
        for f in step_findings:
            if not f.get('minority'):
                continue  # namecheck/数量/价格 findings 无少数派定位，证据已进 notes
            res.notes.append('【%s】%s（少数派：%s）' % (
                f['step_name'], f['detail'], '、'.join(f['minority']) or '未定位'))

        # 总状态：五步硬判定优先 → 数量对齐 → 金额
        if step_hard:
            res.status = step_hard
        elif rec['status'] != 'OK':
            res.status = '待人工核对（数量多对多）'
        elif res.amount_diff is not None and abs(res.amount_diff) > checker.TOL:
            res.status = '金额不一致'
        elif amount_bad:
            res.status = '金额不一致'
        else:
            res.status = 'OK'
        # 软判定也要冒泡到状态：直径/膜层差异不硬判错，但必须让业务员看见。
        if not step_hard and res.status == 'OK':
            soft = [f['step_name'] for f in step_findings
                    if f['level'] == '需人工复核']
            if soft:
                res.status = '需人工复核（%s）' % soft[0]

        res.notes.insert(0, '二维表来源: %s（客户 PO 口径，数量合计 %s）'
                         % (os.path.relpath(mf, pkg_dir), res.po_qty))
        res.notes.insert(1, 'PI来源: %s' % iv.source)
        res.notes.append('核对链: 客户PO → 二维表 → PI；' + rec['detail'])

        # ---- 三段独立状态 ----
        # A 段：客户 PO → 二维表（数量指纹；脏件降级为需人工核对）
        stage_a = _check_po_to_merge(po_groups, rows, res, pkg_dir,
                                     notes=notes, merge_file=mf)
        # ④数量金额：以前 A 段结论只写进 stages，不进 res.status，
        # 所以「二维表小计和明细同步改」能绕过跨单据核对。现在硬判定要冒泡。
        if stage_a['status'] == '数量不一致' and not step_hard:
            pq = sum(float(ln.qty or 0) for g in (po_groups or []) for ln in g.lines)
            mq = float(res.po_qty or 0)
            rel = abs(pq - mq) / max(abs(pq), abs(mq), 1.0)
            if rel <= 0.20:
                # 小幅差异：PO 已取全，更像二维表数字被改 → 硬判
                res.status = '数量不一致（客户PO→二维表）'
            else:
                # 大幅差异：通常是 PO 只读到部分分单，不能硬判，转人工
                res.status = '需人工复核（客户PO→二维表数量）'
        elif stage_a['status'] == '需人工核对' and res.status == 'OK':
            res.notes.append('【需确认】客户PO→二维表：' + stage_a['detail'])
        # B 段：二维表 → PI（分层对齐结果）
        stage_b = {'status': rec['status'], 'detail': rec['detail']}
        # C 段：PO → PI 是前两跳的传递，暂不单独执行
        res.stages = {'A_客户PO→二维表': stage_a,
                      'B_二维表→PI': stage_b,
                      'C_PO→PI': {'status': '传递推导（未单独核对）', 'detail': 'A+B 通过即隐含通过'}}
        if amount_bad:
            res.notes.append('逐行小计有误：' + '；'.join(amount_bad[:5]))
        if res.amount_diff is not None and abs(res.amount_diff) > checker.TOL:
            res.notes.append('金额合计不符：逐行算 %g，票面 %g，差 %g'
                             % (res.calc_amount, iv.total_amount, res.amount_diff))

        # 对不上时：附文字备注 + 图片清单线索，不硬猜
        if res.status != 'OK' or rec['agg_sheets'] or rec['agg_lines']:
            if notes:
                rel = relevant_notes(notes, rows, iv.lines)
                if rel:
                    formatted = ['[%s] %s' % (x['source'], x['text'])
                                 for x in rel[:8] if isinstance(x, dict) and x.get('text')]
                    if formatted:
                        res.notes.append('【客户要求/降级备注】' + ' | '.join(formatted))
                imgs = notes.get('image_notes', [])
                if imgs:
                    res.notes.append('【图片备注，需人工查看】'
                                     + ' | '.join('%s(%s张)' % (x['source'], x['count'])
                                                  for x in imgs[:5] if isinstance(x, dict)))
        results.append(res)

    if not results:
        # 单二维表 + 单 PI 却对不上数量，不能静默退回 PO↔PI 路线（那样
        # 二维表数字被改反而显示 OK）。直接出一条硬判定，附数量合计证据。
        if len(groups) == 1 and len(invoices) == 1:
            mf, rows = groups[0]
            iv = invoices[0]
            mq = sum(r['qty'] for r in rows)
            res = CheckResult(order=_order_of(mf, pkg_dir, iv))
            res.po_qty = mq
            res.pi_qty = iv.total_qty
            res.qty_diff = round(mq - (iv.total_qty or 0), 4)
            res.inv_amount = iv.total_amount
            res.price_source = 'PI'
            res.status = '数量不一致（二维表↔PI）'
            res.notes.append('二维表来源: %s（数量合计 %g）'
                             % (os.path.relpath(mf, pkg_dir), mq))
            res.notes.append('PI来源: %s（总数量 %g）' % (iv.source, iv.total_qty or 0))
            res.notes.append('【数量金额】二维表合计 %g ≠ PI 总数量 %g，差 %g'
                             % (mq, iv.total_qty or 0, res.qty_diff))
            res.stages = {
                'A_客户PO→二维表': _check_po_to_merge(po_groups, rows, res, pkg_dir,
                                                 notes=notes, merge_file=mf),
                'B_二维表→PI': {'status': '数量不一致',
                               'detail': '二维表合计 %g ≠ PI 总数量 %g' % (mq, iv.total_qty or 0)},
                'C_PO→PI': {'status': '传递推导（未单独核对）', 'detail': 'A+B 通过即隐含通过'},
            }
            # BUG-1 修复（2.6.1）：fallback 原先整段绕过品名判定且不写 steps，
            # 报告层全绿。现在与正常路径共用同一判定段（namecheck/fivestep/
            # 同sheet自洽/光度矩阵/数量五类/金额勾稽），再补数量硬 finding。
            from . import fivestep as _fs
            step_findings, amount_bad = _product_checks(
                res, mf, rows, iv, files, merges, invoices, mapping_info,
                meta, po_groups, None, strict_power_layout)
            step_findings.append({
                'step_name': _fs.STEPS['4'], 'level': '不一致',
                'detail': '二维表合计 %g ≠ PI 总数量 %g，差 %g'
                          % (mq, iv.total_qty or 0, res.qty_diff),
                'should': '%g' % (iv.total_qty or 0),
                'actual': '%g' % mq,
                'locations': [os.path.relpath(mf, pkg_dir),
                              os.path.relpath(iv.source, pkg_dir)],
            })
            _fs.apply_to_result(res, step_findings)
            for f in step_findings:
                if not f.get('minority'):
                    continue
                res.notes.append('【%s】%s（少数派：%s）' % (
                    f['step_name'], f['detail'], '、'.join(f['minority']) or '未定位'))
            results.append(res)
            meta['used'] = True
            meta['reason'] = '二维表与 PI 数量合计不符（已出硬判定，未退回 PO↔PI）'
            return results, meta
        meta['reason'] = '无 PI 的数量合计与二维表匹配'
        return None, meta
    meta['used'] = True
    meta['pairs'] = pair_log
    meta['notes_attached'] = bool(notes)
    return results, meta


def relevant_notes(notes, rows, inv_lines, limit=8):
    """从备注池里挑与本次二维表/PI 品名相关的降级说明。"""
    from . import notes as notes_mod
    names = [r['name'] for r in rows] + [ln.name for ln in inv_lines]
    return notes_mod.relevant(notes, names, limit=limit)
