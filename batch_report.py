# -*- coding: utf-8 -*-
"""Tạo báo cáo Excel thống kê lỗi burn-in cho toàn bộ file .zip trong thư mục.

Cách dùng (mở PowerShell / cmd tại thư mục chứa các file .zip):
    python batch_report.py                  # xử lý tất cả zip, tự bỏ qua DUT đã có báo cáo
    python batch_report.py --force          # ghi đè báo cáo đã có
    python batch_report.py --limit 5        # chỉ làm 5 DUT đầu tiên (chưa có báo cáo)
    python batch_report.py --workers 6      # số tiến trình song song (mặc định 4)
    python batch_report.py --only GW24NL0A64850000 GW24NL0A6485000Q
    python batch_report.py --no-summary     # không tạo file tổng hợp

Đầu ra (cùng thư mục):
    ThongKeLoi_<serial>_<yyyymmdd>.xlsx  – báo cáo 3 sheet giống 3 báo cáo đã làm
    TongHop_AllDUT_<yyyymmdd>.xlsx        – bảng tổng hợp chéo toàn bộ DUT

Yêu cầu: Python 3 + openpyxl (pip install openpyxl)
"""
import argparse, collections, io, json, os, re, sys, time, traceback, zipfile
from concurrent.futures import ProcessPoolExecutor, as_completed
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

ROOT = os.path.dirname(os.path.abspath(__file__))

FAIL_RE = re.compile(r'^\[[\d/ ]+:[\d:]+\]\[([^\]]+)\]\s*\(Fail\)\s*TestItem:\s*(\S+)')
PP_RE = re.compile(r'^\[([^\]]+)\]\[([^\]]+)\]\s*Start PreProcess\s*$')
HDR_RE = re.compile(r'^([^:]+?)\s*:\s*(.*)$')
DATE_RE = re.compile(r'_OFF_(\d{8})_')

F = 'Arial'
title_f = Font(name=F, size=14, bold=True, color='1F4E78')
sec_f   = Font(name=F, size=11, bold=True, color='1F4E78')
hdr_f   = Font(name=F, size=10, bold=True, color='FFFFFF')
hdr_fill = PatternFill('solid', start_color='1F4E78')
lbl_f   = Font(name=F, size=10, bold=True)
val_f   = Font(name=F, size=10)
red_f   = Font(name=F, size=10, bold=True, color='C00000')
thin    = Side(style='thin', color='BFBFBF')
border  = Border(left=thin, right=thin, top=thin, bottom=thin)
center  = Alignment(horizontal='center', vertical='center')
left    = Alignment(horizontal='left', vertical='center')
wrap    = Alignment(horizontal='left', vertical='center', wrap_text=True)
note_f  = Font(name=F, size=9, italic=True, color='808080')
DEF_FONT = Font()


def grp(item):
    if item.startswith('TSM_TRIGGER_VALUE_BEFORE'): return 'TSM_TRIGGER_VALUE_BEFORE (FAN_CPU)'
    if item.startswith('TSM_TRIGGER_VALUE_AFTER'):  return 'TSM_TRIGGER_VALUE_AFTER (FAN_CPU)'
    if item.startswith('2.5G') and '_ETH_BER_PHY_' in item: return '2.5G_ETH_BER_PHY (PRBS)'
    if item.startswith('10G')  and '_ETH_BER_PHY_' in item: return '10G_ETH_BER_PHY (PRBS)'
    if item.startswith('2.5G') and '_ETH_BER_MAC_' in item: return '2.5G_ETH_BER_MAC (PRBS)'
    if item.startswith('10G')  and '_ETH_BER_MAC_' in item: return '10G_ETH_BER_MAC (PRBS)'
    if item.startswith('TEMP_'):
        return re.sub(r'_\d+$', '', item) + ' (FullTest)'
    return 'Khác'


def parse_zip(zpath):
    """Đọc thẳng file .txt bên trong zip (không giải nén ra đĩa)."""
    zipname = os.path.splitext(os.path.basename(zpath))[0]
    serial = zipname.split('_')[0]
    with zipfile.ZipFile(zpath) as z:
        txts = [n for n in z.namelist() if n.lower().endswith('.txt')]
        if len(txts) != 1:
            raise ValueError(f'expected 1 txt in zip, got {txts}')
        logbase = os.path.splitext(os.path.basename(txts[0]))[0]
        hdr = {}
        json_started = False
        json_buf = []
        sections, items = [], []
        pp = 0
        with io.TextIOWrapper(z.open(txts[0]), encoding='utf-8', errors='replace') as f:
            for i, raw in enumerate(f):
                s = raw.rstrip('\r\n')
                if i < 10:
                    m = HDR_RE.match(s.strip())
                    if m:
                        hdr[m.group(1).strip()] = m.group(2).strip()
                if not json_started and 'Burnin_UploadEEROJson] {' in s:
                    json_started = True
                    json_buf.append(s[s.index('{'):])
                    continue
                if json_started:
                    json_buf.append(s)
                    continue
                if '(Fail)' in s and 'TestItem:' in s:
                    m = FAIL_RE.match(s.strip())
                    if not m:
                        raise ValueError(f'unparseable Fail line: {s[:160]}')
                    sections.append(m.group(1))
                    items.append(m.group(2))
                elif 'Start PreProcess' in s and PP_RE.match(s.strip()):
                    pp += 1
    if not json_started:
        raise ValueError('json marker (Burnin_UploadEEROJson) not found')
    data, _ = json.JSONDecoder().raw_decode(''.join(json_buf))

    tests = data.get('tests', [])
    failed = [t for t in tests if t.get('status') != 'passed']
    aligned = len(sections) == len(failed) and items == [t['test_name'] for t in failed]
    if not aligned:
        # Log dừng sớm (vd. BURNIN_CYCLE_COUNT/Burnin_CycleStatus fail) nên body không có
        # dòng "(Fail) ... TestItem:" cho từng test -> lấy JSON làm chuẩn, section để trống.
        sections = ['(Không xác định)'] * len(failed)

    rows = [[sec, t['test_name'], grp(t['test_name']), t.get('test_value', ''),
             t.get('units', ''), t.get('error_code', ''), t.get('start_time', ''),
             t.get('finish_time', ''), t.get('lower_limit', ''), t.get('upper_limit', '')]
            for sec, t in zip(sections, failed)]

    m = DATE_RE.search(zipname)
    date = m.group(1) if m else re.sub(r'[^0-9]', '', data.get('start_time', ''))[:8]

    return {
        'zipname': zipname, 'zip': os.path.basename(zpath), 'serial': data.get('serial', serial),
        'date': date, 'logbase': logbase, 'hdr': hdr, 'data': data, 'tests': tests,
        'rows': rows, 'pp': pp, 'aligned': aligned,
    }


# ---------------------------------------------------------------- per-DUT xlsx
def build_workbook(info, outpath):
    d_json, hdr, logbase, rows, tests = info['data'], info['hdr'], info['logbase'], info['rows'], info['tests']
    failed_n = len(rows)

    by_code = collections.OrderedDict()
    for r in rows:
        by_code.setdefault(r[5], []).append(r)
    code_items = {}
    for c, rs in by_code.items():
        names = sorted(set(r[1] for r in rs))
        code_items[c] = ', '.join(names) if len(names) <= 8 else ', '.join(names[:4]) + f'… (+{len(names)-4} test items khác)'

    wb = Workbook()
    wb.calculation.fullCalcOnLoad = True

    # ---- sheet: Chi tiết lỗi ----
    ws2 = wb.create_sheet('Chi tiết lỗi')
    heads2 = ['STT', 'Test Section', 'Test Item', 'Nhóm lỗi', 'Test Value', 'Units', 'Error Code', 'Start Time', 'Finish Time', 'Lower Limit', 'Upper Limit']
    ws2.append(heads2)
    for c in range(1, len(heads2) + 1):
        cell = ws2.cell(row=1, column=c); cell.font = hdr_f; cell.fill = hdr_fill; cell.alignment = center; cell.border = border
    for i, r in enumerate(rows, 1):
        ws2.append([i] + r)
    n = failed_n + 1
    for row in ws2.iter_rows(min_row=2, max_row=n, max_col=11):
        for cell in row:
            cell.font = val_f; cell.border = border
    for c, w in enumerate([6, 34, 26, 34, 11, 8, 14, 20, 20, 11, 11], 1):
        ws2.column_dimensions[get_column_letter(c)].width = w
    ws2.freeze_panes = 'A2'
    ws2.auto_filter.ref = f'A1:K{max(n, 2)}'
    for row in ws2.iter_rows(min_row=2, max_row=n, min_col=7, max_col=7):
        for cell in row: cell.font = red_f
    ws2.sheet_view.showGridLines = False

    DET = "'Chi tiết lỗi'"
    nlast = max(n, 2)
    rng = lambda col: f"{DET}!${col}$2:${col}${nlast}"

    # ---- sheet: Thống kê nhóm ----
    ws3 = wb.create_sheet('Thống kê nhóm')
    ws3['A1'] = 'THỐNG KÊ THEO NHÓM LỖI'; ws3['A1'].font = title_f
    heads3 = ['Nhóm lỗi', 'Error Code', 'Số lỗi', 'Test items bị ảnh hưởng']
    ws3.append([]); ws3.append(heads3)
    for c in range(1, 5):
        cell = ws3.cell(row=3, column=c); cell.font = hdr_f; cell.fill = hdr_fill; cell.alignment = center; cell.border = border
    grp_order = collections.OrderedDict()
    for r in rows:
        e = grp_order.setdefault(r[2], {'codes': set(), 'items': set()})
        e['codes'].add(r[5]); e['items'].add(r[1])
    r_i = 4
    for g, gi in grp_order.items():
        ws3.cell(row=r_i, column=1, value=g)
        ws3.cell(row=r_i, column=2, value=', '.join(sorted(gi['codes'])))
        ws3.cell(row=r_i, column=3, value=f'=COUNTIF({rng("D")},A{r_i})')
        names = sorted(gi['items'])
        ws3.cell(row=r_i, column=4, value=', '.join(names[:3]) + (f'… (+{len(names)-3} items)' if len(names) > 3 else ''))
        r_i += 1
    last3 = r_i - 1
    ws3.cell(row=r_i, column=1, value='TỔNG CỘNG').font = lbl_f
    tc = ws3.cell(row=r_i, column=3, value=f'=SUM(C4:C{last3})'); tc.font = lbl_f; tc.number_format = '#,##0'
    for row in ws3.iter_rows(min_row=4, max_row=r_i, max_col=4):
        for cell in row:
            if cell.font == DEF_FONT: cell.font = val_f
            cell.border = border
            if cell.column == 3: cell.alignment = center; cell.number_format = '#,##0'
            if cell.column == 4: cell.alignment = wrap
    for c, w in enumerate([40, 22, 10, 60], 1):
        ws3.column_dimensions[get_column_letter(c)].width = w
    ws3.sheet_view.showGridLines = False

    # ---- sheet: Tóm tắt ----
    ws1 = wb.active; ws1.title = 'Tóm tắt'; ws1.sheet_view.showGridLines = False
    ws1['A1'] = 'BÁO CÁO THỐNG KÊ LỖI BURN-IN'; ws1['A1'].font = title_f
    ws1['A2'] = f'Log: {logbase}'; ws1['A2'].font = note_f
    info_rows = [
        ('Serial number', d_json.get('serial', '')),
        ('Station', d_json.get('station_name', '')),
        ('Station type', d_json.get('station_type', '')),
        ('Test program version', hdr.get('Test Program Version', '')),
        ('Software version', d_json.get('test_software_version', '')),
        ('Device / Slot', hdr.get('Device ID', '')),
        ('Start time', d_json.get('start_time', '')),
        ('Finish time', d_json.get('finish_time', '')),
        ('Total testing time', hdr.get('Total Testing Time', '')),
        ('Final result', hdr.get('Final Result', '')),
        ('First error code', d_json.get('error_code', '')),
        ('Error details', d_json.get('error_details', '')),
    ]
    r = 4
    ws1.cell(row=r, column=1, value='THÔNG TIN LOG').font = sec_f; r += 1
    for k, v in info_rows:
        ws1.cell(row=r, column=1, value=k).font = lbl_f
        c = ws1.cell(row=r, column=2, value=v)
        c.font = red_f if k in ('Final result', 'First error code') else val_f
        c.alignment = left; r += 1
    r += 1
    ws1.cell(row=r, column=1, value='TỔNG HỢP KẾT QUẢ TEST').font = sec_f; r += 1
    stat_start = r
    stats = [
        ('Tổng số kết quả test', len(tests), '#,##0', 'Nguồn: khối JSON trong log'),
        ('Số lượng PASS', f'=B{stat_start}-B{stat_start+2}', '#,##0', ''),
        ('Số lượng FAIL', f'=COUNTA({rng("A")})', '#,##0', ''),
        ('Tỷ lệ lỗi', f'=IF(B{stat_start}=0,0,B{stat_start+2}/B{stat_start})', '0.00%', ''),
    ]
    for i, (k, v, fmt, note) in enumerate(stats):
        rr = stat_start + i
        ws1.cell(row=rr, column=1, value=k).font = lbl_f
        c = ws1.cell(row=rr, column=2, value=v); c.font = val_f; c.number_format = fmt; c.alignment = center
        if note: ws1.cell(row=rr, column=3, value=note).font = note_f
    r = stat_start + len(stats) + 1
    ws1.cell(row=r, column=1, value='LỖI THEO ERROR CODE').font = sec_f; r += 1
    for c, h in enumerate(['Error Code', 'Số lỗi', 'Test items bị ảnh hưởng'], 1):
        cell = ws1.cell(row=r, column=c, value=h); cell.font = hdr_f; cell.fill = hdr_fill; cell.alignment = center; cell.border = border
    r += 1
    code_first = r
    for code in sorted(by_code):
        ws1.cell(row=r, column=1, value=code)
        ws1.cell(row=r, column=2, value=f'=COUNTIF({rng("G")},A{r})')
        ws1.cell(row=r, column=3, value=code_items[code])
        for c in range(1, 4):
            cell = ws1.cell(row=r, column=c); cell.border = border
            if c == 1: cell.font = red_f
            elif c == 2: cell.font = val_f; cell.alignment = center; cell.number_format = '#,##0'
            else: cell.font = val_f; cell.alignment = wrap
        r += 1
    code_last = r - 1
    ws1.cell(row=r, column=1, value='TỔNG CỘNG').font = lbl_f
    if code_last >= code_first:
        tc = ws1.cell(row=r, column=2, value=f'=SUM(B{code_first}:B{code_last})')
    else:
        tc = ws1.cell(row=r, column=2, value=0)
    tc.font = lbl_f; tc.alignment = center; tc.number_format = '#,##0'
    for c in range(1, 4): ws1.cell(row=r, column=c).border = border
    r += 2
    ws1.cell(row=r, column=1, value='LỖI THEO TEST SECTION').font = sec_f; r += 1
    for c, h in enumerate(['Test Section', 'Số lỗi'], 1):
        cell = ws1.cell(row=r, column=c, value=h); cell.font = hdr_f; cell.fill = hdr_fill; cell.alignment = center; cell.border = border
    r += 1
    sec_counts = collections.Counter(x[0] for x in rows)
    for s, cnt in sec_counts.most_common():
        ws1.cell(row=r, column=1, value=s).font = val_f; ws1.cell(row=r, column=1).border = border
        c = ws1.cell(row=r, column=2, value=f'=COUNTIF({rng("B")},A{r})')
        c.font = val_f; c.alignment = center; c.number_format = '#,##0'; c.border = border
        r += 1
    for c, w in enumerate([26, 26, 90], 1):
        ws1.column_dimensions[get_column_letter(c)].width = w

    wb.save(outpath)
    return outpath


def summarize(info):
    rows = info['rows']
    d = info['data']
    hdr = info['hdr']
    by_code = collections.Counter(r[5] for r in rows)
    by_grp = collections.Counter(r[2] for r in rows)
    by_sec = collections.Counter(r[0] for r in rows)
    code_items, grp_items, code_grp = {}, {}, {}
    for r in rows:
        code_items.setdefault(r[5], set()).add(r[1])
        grp_items.setdefault(r[2], set()).add(r[1])
        code_grp.setdefault(r[5], set()).add(r[2])
    main_grp = by_grp.most_common(1)[0][0] if by_grp else ''
    combos = collections.Counter((r[5], r[2], r[0]) for r in rows)
    return {
        'serial': info['serial'], 'zip': info['zip'], 'date': info['date'],
        'station': d.get('station_name', ''), 'station_type': d.get('station_type', ''),
        'slot': hdr.get('Device ID', ''), 'test_time': hdr.get('Test Time', ''),
        'start_time': d.get('start_time', ''), 'finish_time': d.get('finish_time', ''),
        'total_time': hdr.get('Total Testing Time', ''),
        'n_tests': len(info['tests']), 'n_fail': len(rows),
        'error_code': d.get('error_code', ''), 'error_details': d.get('error_details', ''),
        'by_code': dict(by_code), 'by_grp': dict(by_grp), 'by_sec': dict(by_sec),
        'code_items': {k: sorted(v) for k, v in code_items.items()},
        'grp_items': {k: sorted(v) for k, v in grp_items.items()},
        'code_grp': {k: sorted(v) for k, v in code_grp.items()},
        'combos': [[c, g, sec, n] for (c, g, sec), n in combos.items()],
        'main_grp': main_grp, 'pp': info['pp'], 'aligned': info.get('aligned', True),
        'out': '', 'wrote': False,
    }


def process_zip(job):
    """Chạy trong worker: parse 1 zip (+ ghi file báo cáo nếu chưa có)."""
    zpath, outdir, force = job
    t0 = time.time()
    try:
        info = parse_zip(zpath)
        outpath = os.path.join(outdir, f"ThongKeLoi_{info['serial']}_{info['date']}.xlsx")
        wrote = False
        if force or not os.path.exists(outpath):
            build_workbook(info, outpath)
            wrote = True
        s = summarize(info)
        s['out'] = outpath
        s['wrote'] = wrote
        s['secs'] = round(time.time() - t0, 1)
        return s
    except Exception:
        return {'serial': os.path.basename(zpath).split('_')[0], 'zip': os.path.basename(zpath),
                'error': traceback.format_exc(), 'out': '', 'wrote': False, 'secs': round(time.time() - t0, 1)}


# ------------------------------------------------------------ combined summary
def build_summary(summaries, outpath, date_label):
    ss = sorted(summaries, key=lambda x: x['serial'])
    wb = Workbook()
    wb.calculation.fullCalcOnLoad = True

    # ---- sheet 1: Tổng hợp DUT ----
    ws = wb.active; ws.title = 'Tổng hợp DUT'; ws.sheet_view.showGridLines = False
    ws['A1'] = f'TỔNG HỢP LỖI BURN-IN – {len(ss)} DUT'; ws['A1'].font = title_f
    ws['A2'] = (f'Ngày: {date_label} | Nguồn: {len(ss)} file log .zip | '
                f'Chi tiết từng DUT: xem các file ThongKeLoi_<serial>_*.xlsx')
    ws['A2'].font = note_f
    heads = ['STT', 'Serial', 'Station', 'Slot', 'Test Time', 'Start time', 'Finish time',
             'Total Testing Time (s)', 'Tổng số test', 'Số PASS', 'Số FAIL', 'Tỷ lệ lỗi',
             'Error Code (first)', 'Error details', 'Nhóm lỗi chính', 'Ghi chú']
    HROW = 4
    for c, h in enumerate(heads, 1):
        cell = ws.cell(row=HROW, column=c, value=h)
        cell.font = hdr_f; cell.fill = hdr_fill; cell.alignment = center; cell.border = border
    r = HROW + 1
    first = r
    for i, s in enumerate(ss, 1):
        note = '' if s.get('aligned', True) else 'Log dừng sớm (không có dòng (Fail) TestItem trong log) – Test Section = (Không xác định)'
        vals = [i, s['serial'], s['station'], s['slot'], s['test_time'], s['start_time'], s['finish_time'],
                s['total_time'], s['n_tests'], s['n_tests'] - s['n_fail'], s['n_fail'],
                f'=IF(I{r}=0,0,K{r}/I{r})', s['error_code'], s['error_details'], s['main_grp'], note]
        for c, v in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    last = r - 1
    ws.cell(row=r, column=1, value='TỔNG CỘNG').font = lbl_f
    for col, L in ((9, 'I'), (10, 'J'), (11, 'K')):
        ws.cell(row=r, column=col, value=f'=SUM({L}{first}:{L}{last})')
    ws.cell(row=r, column=12, value=f'=IF(I{r}=0,0,K{r}/I{r})')
    for c in range(1, len(heads) + 1):
        cell = ws.cell(row=r, column=c); cell.font = lbl_f; cell.border = border
    ws.cell(row=r, column=12).number_format = '0.00%'
    for row in ws.iter_rows(min_row=first, max_row=r, max_col=len(heads)):
        for cell in row:
            if cell.row < r:
                cell.font = val_f; cell.border = border
            if cell.column == 12:
                cell.number_format = '0.00%'; cell.alignment = center
            elif cell.column in (9, 10, 11):
                cell.alignment = center; cell.number_format = '#,##0'
            elif cell.column == 14:
                cell.alignment = wrap
            elif cell.column == 16:
                cell.alignment = wrap
                if cell.row < r: cell.font = note_f
    for c, w in enumerate([6, 20, 15, 14, 19, 19, 19, 11, 12, 10, 10, 10, 15, 42, 34, 44], 1):
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.freeze_panes = f'C{HROW + 1}'
    ws.auto_filter.ref = f'A{HROW}:{get_column_letter(len(heads))}{last}'

    # ---- sheet 2: Lỗi theo DUT (long format, nguồn cho các bảng SUMIF) ----
    wl = wb.create_sheet('Lỗi theo DUT'); wl.sheet_view.showGridLines = False
    wl['A1'] = 'CHI TIẾT SỐ LỖI THEO TỪNG DUT'; wl['A1'].font = title_f
    wl['A2'] = 'Mỗi dòng = 1 DUT × Error Code × Nhóm lỗi × Test Section (nguồn cho các bảng tổng hợp)'
    wl['A2'].font = note_f
    hl = ['Serial', 'Station', 'Error Code', 'Nhóm lỗi', 'Test Section', 'Số lỗi']
    for c, h in enumerate(hl, 1):
        cell = wl.cell(row=3, column=c, value=h); cell.font = hdr_f; cell.fill = hdr_fill; cell.alignment = center; cell.border = border
    rr = 4
    for s in ss:
        for (code, g, sec, cnt) in sorted(s.get('combos', []), key=lambda x: (-x[3], x[0], x[1], x[2])):
            wl.cell(row=rr, column=1, value=s['serial'])
            wl.cell(row=rr, column=2, value=s['station'])
            wl.cell(row=rr, column=3, value=code)
            wl.cell(row=rr, column=4, value=g)
            wl.cell(row=rr, column=5, value=sec)
            wl.cell(row=rr, column=6, value=cnt)
            rr += 1
    lastl = rr - 1
    for row in wl.iter_rows(min_row=4, max_row=lastl, max_col=6):
        for cell in row:
            cell.font = val_f; cell.border = border
            if cell.column == 6: cell.alignment = center; cell.number_format = '#,##0'
    for c, w in enumerate([20, 15, 15, 44, 44, 10], 1):
        wl.column_dimensions[get_column_letter(c)].width = w
    wl.freeze_panes = 'A4'
    wl.auto_filter.ref = f'A3:F{max(lastl, 4)}'
    LNG = "'Lỗi theo DUT'"
    lr = lambda col: f"{LNG}!${col}$4:${col}${lastl}"

    # ---- gom số liệu cho các bảng tổng hợp ----
    tot_code, dut_code = collections.Counter(), collections.Counter()
    tot_grp, dut_grp = collections.Counter(), collections.Counter()
    tot_sec, dut_sec = collections.Counter(), collections.Counter()
    code_grp = collections.defaultdict(set); code_items = collections.defaultdict(set)
    grp_code = collections.defaultdict(set); grp_items = collections.defaultdict(set)
    for s in ss:
        tot_code.update(s['by_code']); dut_code.update(s['by_code'].keys())
        tot_grp.update(s['by_grp']); dut_grp.update(s['by_grp'].keys())
        tot_sec.update(s['by_sec']); dut_sec.update(s['by_sec'].keys())
        for c, gs in s['code_grp'].items():
            code_grp[c].update(gs)
            for g in gs: grp_code[g].add(c)
        for c, its in s['code_items'].items(): code_items[c].update(its)
        for g, its in s['grp_items'].items(): grp_items[g].update(its)

    def item_str(names):
        names = sorted(names)
        return ', '.join(names) if len(names) <= 8 else ', '.join(names[:4]) + f'… (+{len(names)-4} test items khác)'

    def style_pivot(w, last_row, ncol):
        for row in w.iter_rows(min_row=4, max_row=last_row, max_col=ncol):
            for cell in row:
                if cell.font == DEF_FONT: cell.font = val_f
                cell.border = border
                if cell.column in (3, 4) and ncol == 5 or (cell.column in (2, 3) and ncol == 3):
                    cell.alignment = center; cell.number_format = '#,##0'
                elif cell.column == ncol:
                    cell.alignment = wrap
        for c in range(1, ncol + 1):
            w.cell(row=last_row, column=c).font = lbl_f

    # ---- sheet 3: Theo mã lỗi ----
    w2 = wb.create_sheet('Theo mã lỗi'); w2.sheet_view.showGridLines = False
    w2['A1'] = 'TỔNG HỢP THEO ERROR CODE'; w2['A1'].font = title_f
    hs = ['Error Code', 'Nhóm lỗi', 'Tổng số lỗi', 'Số DUT bị ảnh hưởng', 'Test items bị ảnh hưởng']
    w2.append([]); w2.append(hs)
    for c in range(1, 6):
        cell = w2.cell(row=3, column=c); cell.font = hdr_f; cell.fill = hdr_fill; cell.alignment = center; cell.border = border
    rr = 4
    for code in sorted(tot_code, key=lambda x: (-tot_code[x], x)):
        w2.cell(row=rr, column=1, value=code)
        w2.cell(row=rr, column=2, value=', '.join(sorted(code_grp.get(code, []))))
        w2.cell(row=rr, column=3, value=f'=SUMIF({lr("C")},A{rr},{lr("F")})')
        w2.cell(row=rr, column=4, value=dut_code[code])
        w2.cell(row=rr, column=5, value=item_str(code_items.get(code, [])))
        rr += 1
    lastp = rr - 1
    w2.cell(row=rr, column=1, value='TỔNG CỘNG')
    w2.cell(row=rr, column=3, value=f'=SUM(C4:C{max(lastp, 4)})')
    style_pivot(w2, rr, 5)
    for c, w in enumerate([16, 46, 12, 14, 70], 1):
        w2.column_dimensions[get_column_letter(c)].width = w
    w2.freeze_panes = 'A4'

    # ---- sheet 4: Theo nhóm lỗi ----
    w3 = wb.create_sheet('Theo nhóm lỗi'); w3.sheet_view.showGridLines = False
    w3['A1'] = 'TỔNG HỢP THEO NHÓM LỖI'; w3['A1'].font = title_f
    hs = ['Nhóm lỗi', 'Error Code', 'Tổng số lỗi', 'Số DUT bị ảnh hưởng', 'Test items bị ảnh hưởng']
    w3.append([]); w3.append(hs)
    for c in range(1, 6):
        cell = w3.cell(row=3, column=c); cell.font = hdr_f; cell.fill = hdr_fill; cell.alignment = center; cell.border = border
    rr = 4
    for g in sorted(tot_grp, key=lambda x: (-tot_grp[x], x)):
        w3.cell(row=rr, column=1, value=g)
        w3.cell(row=rr, column=2, value=', '.join(sorted(grp_code.get(g, []))))
        w3.cell(row=rr, column=3, value=f'=SUMIF({lr("D")},A{rr},{lr("F")})')
        w3.cell(row=rr, column=4, value=dut_grp[g])
        w3.cell(row=rr, column=5, value=item_str(grp_items.get(g, [])))
        rr += 1
    lastp = rr - 1
    w3.cell(row=rr, column=1, value='TỔNG CỘNG')
    w3.cell(row=rr, column=3, value=f'=SUM(C4:C{max(lastp, 4)})')
    style_pivot(w3, rr, 5)
    for c, w in enumerate([44, 40, 12, 14, 70], 1):
        w3.column_dimensions[get_column_letter(c)].width = w
    w3.freeze_panes = 'A4'

    # ---- sheet 5: Theo Test Section ----
    w4 = wb.create_sheet('Theo section'); w4.sheet_view.showGridLines = False
    w4['A1'] = 'TỔNG HỢP THEO TEST SECTION'; w4['A1'].font = title_f
    hs = ['Test Section', 'Tổng số lỗi', 'Số DUT bị ảnh hưởng']
    w4.append([]); w4.append(hs)
    for c in range(1, 4):
        cell = w4.cell(row=3, column=c); cell.font = hdr_f; cell.fill = hdr_fill; cell.alignment = center; cell.border = border
    rr = 4
    for sec in sorted(tot_sec, key=lambda x: (-tot_sec[x], x)):
        w4.cell(row=rr, column=1, value=sec)
        w4.cell(row=rr, column=2, value=f'=SUMIF({lr("E")},A{rr},{lr("F")})')
        w4.cell(row=rr, column=3, value=dut_sec[sec])
        rr += 1
    lastp = rr - 1
    w4.cell(row=rr, column=1, value='TỔNG CỘNG')
    w4.cell(row=rr, column=2, value=f'=SUM(B4:B{max(lastp, 4)})')
    style_pivot(w4, rr, 3)
    for c, w in enumerate([44, 12, 14], 1):
        w4.column_dimensions[get_column_letter(c)].width = w
    w4.freeze_panes = 'A4'

    wb.save(outpath)
    return outpath


# ----------------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser(description='Batch burn-in error report generator')
    ap.add_argument('--force', action='store_true', help='rebuild existing ThongKeLoi_*.xlsx')
    ap.add_argument('--limit', type=int, default=0, help='only process first N zips')
    ap.add_argument('--workers', type=int, default=min(4, os.cpu_count() or 1))
    ap.add_argument('--only', nargs='*', default=None, help='serial numbers or full zip names')
    ap.add_argument('--outdir', default=ROOT)
    ap.add_argument('--no-summary', action='store_true')
    a = ap.parse_args()

    allz = sorted(f for f in os.listdir(ROOT) if f.lower().endswith('.zip'))
    if a.only:
        want = set(a.only)
        zips = [f for f in allz if f in want or f.split('_')[0] in want]
        missing = want - {f for f in zips} - {f.split('_')[0] for f in zips}
        if missing:
            print('NOT FOUND:', sorted(missing)); return 2
    else:
        zips = allz
    if a.limit:
        zips = zips[:a.limit]
    print(f'{len(zips)} zip(s) to process, workers={a.workers}', flush=True)

    jobs = [(os.path.join(ROOT, z), a.outdir, a.force) for z in zips]
    results, errors = [], []
    t0 = time.time()
    with ProcessPoolExecutor(max_workers=a.workers) as ex:
        futs = {ex.submit(process_zip, j): j for j in jobs}
        for k, fu in enumerate(as_completed(futs), 1):
            s = fu.result()
            if 'error' in s:
                errors.append(s)
                print(f'[{k}/{len(jobs)}] ERROR {s["zip"]}: {s["error"].splitlines()[-1]}', flush=True)
            else:
                results.append(s)
                flag = '' if s.get('aligned', True) else ' [WARN: no body (Fail) TestItem lines, section=Không xác định]'
                print(f'[{k}/{len(jobs)}] {s["serial"]} fail={s["n_fail"]} wrote={s["wrote"]} ({s["secs"]}s){flag}', flush=True)

    print(f'done in {round(time.time()-t0,1)}s: ok={len(results)} errors={len(errors)}', flush=True)
    for e in errors:
        print('--- ERROR', e['zip'])
        print(e['error'])

    if results and not a.no_summary:
        dates = collections.Counter(s['date'] for s in results)
        dl = dates.most_common(1)[0][0]
        sp = os.path.join(a.outdir, f'TongHop_AllDUT_{dl}.xlsx')
        build_summary(results, sp, dl)
        print('SUMMARY:', sp, flush=True)
    return 1 if errors else 0


if __name__ == '__main__':
    sys.exit(main())
