# -*- coding: utf-8 -*-
"""统一入口：按输入自动选路，三路全部 Python，交付同一份「核对报告.xlsx」。

选路规则（用户 2.5.0 口径；2.6.0 起 PowerShell 路线退役，legacy/standard
语义由 Python 线等价承接）：
  1) 标准表（已填写的标准表/标准化空表）→ standard_audit.py（标准表 ↔ PI）
  2) 规整 HKO 订单包 / 其余包 → run_audit.py（链式核对统一入口）
报告统一：无论哪条路，输出目录里都会有「核对报告.xlsx」（6 列单页）。

用法：
  python app/router.py <订单包目录> -o <输出目录> [--mapping 对照表.xlsx]
"""
import argparse
import os
import re
import subprocess
import sys

APP = os.path.dirname(os.path.abspath(__file__))
PY = os.path.join(APP, 'python')
if PY not in sys.path:
    sys.path.insert(0, PY)

try:
    import _bootstrap_path  # 零 pip：加载随包依赖（openpyxl 等）
except ImportError:
    pass


def _files(pkg):
    out = []
    for dp, _dn, fn in os.walk(pkg):
        for f in fn:
            if f.lower().endswith(('.xls', '.xlsx', '.csv', '.htm', '.html')):
                out.append(os.path.join(dp, f))
    return out


def _has_standard_table(files):
    """标准表：文件名含「标准表/标准化空表」，或 sheet 含「详细品名」+「订单编号」。"""
    from hko_audit.excel import read_sheets, cell_text
    for f in files:
        base = os.path.basename(f)
        if re.search(r'标准表|标准化空表', base):
            return f
        try:
            for _sn, rows in read_sheets(f, max_rows=5).items():
                head = ' '.join(cell_text(v) for row in rows[:5] for v in row)
                if '详细品名' in head and '订单编号' in head:
                    return f
        except Exception:
            pass
    return None


def choose_route(pkg):
    """返回 (route, info)：route ∈ {standard, python}（legacy 并入 python）。"""
    files = _files(pkg)
    std = _has_standard_table(files)
    if std:
        return 'standard', std
    return 'python', None


def _run(cmd, **kw):
    print('+ ' + ' '.join('"%s"' % c if ' ' in c else c for c in cmd))
    return subprocess.call(cmd, **kw)


def preflight():
    """运行前环境检查（2.7.2）。

    口径：用户不懂技术、反复传包，只需知道「现在能不能用」。
      - 核心依赖（openpyxl/xlrd）静默检查，就绪→不打印任何东西，直接跑；
      - 核心依赖缺失→打印一句官方话并返回 False，终止核对；
      - OCR 依赖不检查、不提示：默认核对只走 Excel/CSV，不需要 OCR。
        仅当用户显式 --preprocess 时文档处理层才需要 OCR，那种情况由
        run_docproc 自己处理，不在这里打扰普通用户。
    """
    for _mod in ('openpyxl', 'xlrd'):
        try:
            __import__(_mod)
        except ImportError:
            print('当前环境暂无法执行核对，请联系管理员处理后重试。')
            return False
    return True


def write_standard_report(json_path, out_path):
    """把 standard_audit.json 转成同格式 6 列核对报告。"""
    import json as _json
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from hko_audit.report import _arrow_problem_text, _tidy_phrase

    with open(json_path, encoding='utf-8') as f:
        data = _json.load(f)
    issues = data.get('Issues') or []
    # standard_audit.json 没有 Orders 键；标准表路线按 StandardRows[].Order 去重计单。
    orders = data.get('Orders') or []
    if not orders:
        seen = set()
        for row in (data.get('StandardRows') or []):
            o = str(row.get('Order', '') or '').strip()
            if o and o not in seen:
                seen.add(o)
                orders.append(o)
    hard = sum(1 for i in issues if i.get('Verdict') == '不一致')
    pending = sum(1 for i in issues if i.get('Verdict') == '待确认')
    wb = Workbook()
    ws = wb.active
    ws.title = '核对报告'
    ws['A1'] = '订单三方核对报告'
    ws.merge_cells('A1:F1')
    ws['A2'] = '运行情况：共 %d 单　|　有问题 %d 单　|　需确认 %d 单' % (len(orders), hard, pending)
    ws.merge_cells('A2:F2')
    ws['A3'] = '说明：确定错误计入「有问题」；模糊映射/规则不一定对错/缺单据计入「需确认」，具体原因见问题清单。'
    ws.merge_cells('A3:F3')
    for c, h in enumerate(['订单号', '问题环节', '问题', '应为', '实为', '问题文件名'], 1):
        cell = ws.cell(4, c, h)
        cell.font = Font(bold=True, color='FFFFFF')
        cell.fill = PatternFill('solid', fgColor='1F4E79')
        cell.alignment = Alignment(wrap_text=True, vertical='center')
    step_map = {'数量': '数量金额', '价格': '数量金额'}
    r = 5
    for i in issues:
        typ = i.get('Type', '')
        stage = step_map.get(typ, '需确认')
        detail = i.get('Detail', '')
        # 2.6.6：与订单包线同口径——C 列箭头化、F 列区域化、动作句统一
        detail = _arrow_problem_text({'detail': detail, 'step_name': stage})
        loc = str(i.get('Location', '') or '')
        area = ('合并二维表品名处' if '品名' in loc
                else '合并二维表 光度区' if 'sph=' in loc
                else loc)
        ws.cell(r, 1, i.get('Order', ''))
        ws.cell(r, 2, stage)
        ws.cell(r, 3, detail)
        ws.cell(r, 4, '—')
        ws.cell(r, 5, '—')
        ws.cell(r, 6, area)
        for c in range(1, 7):
            ws.cell(r, c).font = Font(color='000000')
            ws.cell(r, c).alignment = Alignment(wrap_text=True, vertical='center')
        r += 1
    ws.freeze_panes = 'A5'
    for col, w in zip('ABCDEF', [20, 14, 48, 16, 16, 36]):
        ws.column_dimensions[col].width = w
    wb.save(out_path)
    return out_path


def main(argv=None):
    ap = argparse.ArgumentParser(description='订单核对统一入口（自动选路，纯 Python）')
    ap.add_argument('package', help='订单包目录')
    ap.add_argument('-o', '--out', help='输出目录')
    ap.add_argument('--mapping', help='订单包路线可选：客户品名对照表')
    ap.add_argument('--pi', help='standard 路线可选：PI 文件')
    ap.add_argument('--preprocess', action='store_true', help='Python 路线可选：先跑 OCR 规整')
    args = ap.parse_args(argv)

    pkg = os.path.abspath(args.package)
    out = os.path.abspath(args.out or os.path.join(pkg, '核对结果'))
    os.makedirs(out, exist_ok=True)
    sys.path.insert(0, PY)

    if not preflight():
        return 1

    route, info = choose_route(pkg)
    print('选路: %s%s' % (route, ('（%s）' % os.path.basename(info)) if info else ''))

    if route == 'standard':
        sj = os.path.join(out, 'standard', 'standard_audit.json')
        cmd = [sys.executable, os.path.join(PY, 'standard_audit.py'), info,
               '-o', sj]
        if args.pi:
            cmd += ['-pi', os.path.abspath(args.pi)]
        rc = _run(cmd)
        if rc != 0:
            return rc
        if os.path.exists(sj):
            write_standard_report(sj, os.path.join(out, '核对报告.xlsx'))
        return 0

    cmd = [sys.executable, os.path.join(PY, 'run_audit.py'), pkg, '-o', out]
    if args.preprocess:
        cmd.append('--preprocess')
    if args.mapping:
        cmd += ['--mapping', os.path.abspath(args.mapping)]
    return _run(cmd)


if __name__ == '__main__':
    sys.exit(main())
