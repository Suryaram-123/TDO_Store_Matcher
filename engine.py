from __future__ import annotations
from collections import defaultdict
import csv as csv_mod
from dataclasses import dataclass
from pathlib import Path
import re, unicodedata
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Border, PatternFill, Font, Alignment, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.views import Selection

TDLINX_FILL = 'FFFF0000'
DUPE_FILL = 'FFFFA500'
HEADER = 'FF123B7A'
WHITE = 'FFFFFFFF'
BLACK = 'FF111827'
BORDER_GRAY = 'FFD1D5DB'

TDLINX_MATCH = 'TDLINX_MATCH'
DUPLICATE_MATCH = 'DUPLICATE_MATCH'


@dataclass
class Result:
    output_path: str
    reference_sheet: str | None
    analysis_sheet: str
    tdlinx_rows: int
    duplicate_rows: int
    pair_groups: int
    row_count_before: int
    row_count_after: int


def raw(v):
    if v is None:
        return ''
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def norm(v):
    s = unicodedata.normalize('NFKD', raw(v)).encode('ascii', 'ignore').decode().upper()
    s = re.sub(r'[^A-Z0-9]+', ' ', s)
    return ' '.join(s.split())


def norm_street(v):
    repl = {
        'STREET': 'ST', 'ROAD': 'RD', 'AVENUE': 'AVE', 'BOULEVARD': 'BLVD',
        'DRIVE': 'DR', 'HIGHWAY': 'HWY', 'ROUTE': 'RTE', 'NORTH': 'N',
        'SOUTH': 'S', 'EAST': 'E', 'WEST': 'W', 'SUITE': 'STE',
    }
    return ' '.join(repl.get(t, t) for t in norm(v).split())


def base_addr(v):
    s = norm_street(v)
    unit_markers = {
        'STE', 'APT', 'UNIT', 'BLDG', 'BUILDING', 'FL', 'FLOOR', 'RM', 'ROOM', 'NO', 'BOX'
    }
    tokens = s.split()
    for idx, tok in enumerate(tokens):
        if tok in unit_markers:
            tokens = tokens[:idx]
            break
    if len(tokens) >= 3 and tokens[-1].isdigit():
        tokens = tokens[:-1]
    return ' '.join(tokens)


def addr_parts(v):
    s = norm_street(v)
    m = re.match(r'^(\d+)\s+(.+)$', s)
    return (int(m.group(1)), m.group(2)) if m else (None, s)


def hmap(ws):
    d = {}
    for c in range(1, ws.max_column + 1):
        v = ws.cell(1, c).value
        if v is not None and str(v).strip().casefold() not in d:
            d[str(v).strip().casefold()] = c
    return d


def find_col(h, *names):
    for n in names:
        if n.casefold() in h:
            return h[n.casefold()]
    return None


def load_table_sheet(file_path: Path, default_title: str) -> tuple[Workbook, object]:
    p = Path(file_path)
    if p.suffix.lower() == '.csv':
        wb = Workbook()
        ws = wb.active
        ws.title = default_title
        with p.open('r', encoding='utf-8-sig', newline='') as f:
            for r_idx, row in enumerate(csv_mod.reader(f), 1):
                for c_idx, val in enumerate(row, 1):
                    ws.cell(r_idx, c_idx, val)
        return wb, ws
    wb = load_workbook(p, data_only=False)
    return wb, wb.worksheets[0]


def find_reference_sheet(wb):
    for ws in wb.worksheets:
        h = hmap(ws)
        if find_col(h, 'TDLINX_CODE', 'TDLinx Store Code') and find_col(h, 'USER_ID') and find_col(h, 'PROFILE_NAME'):
            return ws
    return wb.worksheets[0]


def find_analysis_sheet(wb):
    for ws in wb.worksheets:
        h = hmap(ws)
        if find_col(h, 'TDLinx Store Code', 'TDLINX_CODE') and find_col(h, 'Store Name') and find_col(h, 'Street Address'):
            return ws
    if len(wb.worksheets) == 1:
        return wb.worksheets[0]
    raise ValueError(
        'Could not identify analysis sheet in Browser Duplicate workbook. '
        'Required columns: TDLinx Store Code, Store Name, Street Address.'
    )


def copy_sheet_values(src_ws, dst_ws):
    for r in range(1, src_ws.max_row + 1):
        for c in range(1, src_ws.max_column + 1):
            dst_ws.cell(r, c, src_ws.cell(r, c).value)


def apply_borders(ws):
    thin = Side(style='thin', color=BORDER_GRAY)
    cell_border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for r in range(1, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            ws.cell(r, c).border = cell_border


def format_sheet_view(ws, widths: dict[int, int] | None = None, show_grid: bool = False):
    ws.freeze_panes = 'A2'
    ws.sheet_view.topLeftCell = 'A1'
    ws.sheet_view.selection = [Selection(activeCell='A1', sqref='A1')]
    ws.sheet_view.showGridLines = show_grid
    for r in range(1, ws.max_row + 1):
        ws.row_dimensions[r].hidden = False
    for c in range(1, ws.max_column + 1):
        col_letter = get_column_letter(c)
        ws.column_dimensions[col_letter].hidden = False
        if widths and c in widths:
            ws.column_dimensions[col_letter].width = widths[c]


def process_workbook(matches_file, browser_file, output_file):
    matches_wb, _ = load_table_sheet(Path(matches_file), 'Matches To Review')
    src_ref = find_reference_sheet(matches_wb)
    hr = hmap(src_ref)
    rt = find_col(hr, 'TDLINX_CODE', 'TDLinx Store Code')
    ru = find_col(hr, 'USER_ID')
    rp = find_col(hr, 'PROFILE_NAME')
    missing_ref = [
        name for name, col in [
            ('TDLINX_CODE', rt),
            ('USER_ID', ru),
            ('PROFILE_NAME', rp),
        ] if not col
    ]
    if missing_ref:
        raise ValueError('Matches To Review workbook missing columns: ' + ', '.join(missing_ref))

    browser_wb, _ = load_table_sheet(Path(browser_file), 'Dupe Browser')
    src_browser = find_analysis_sheet(browser_wb)
    hc_check = hmap(src_browser)
    if not (
        find_col(hc_check, 'TDLinx Store Code', 'TDLINX_CODE')
        and find_col(hc_check, 'Store Name')
        and find_col(hc_check, 'Street Address')
    ):
        raise ValueError(
            'Browser Duplicate workbook missing required columns: '
            'TDLinx Store Code, Store Name, Street Address.'
        )

    out_wb = Workbook()
    ref_ws = out_wb.active
    ref_ws.title = 'Matches To Review'
    copy_sheet_values(src_ref, ref_ws)

    csv_ws = out_wb.create_sheet('Dupe Browser')
    copy_sheet_values(src_browser, csv_ws)

    hc = hmap(csv_ws)
    tdc = find_col(hc, 'TDLinx Store Code', 'TDLINX_CODE')
    namec = find_col(hc, 'Store Name')
    addrc = find_col(hc, 'Street Address')
    numc = find_col(hc, 'Store Number')
    placec = find_col(hc, 'Place Name')
    cityc = find_col(hc, 'City')
    statec = find_col(hc, 'State')
    zipc = find_col(hc, 'Postal Code', 'ZIP')
    modc = find_col(hc, 'Modified Date', 'DATE_MODIFIED')
    statusc = find_col(hc, 'Store Status', 'STORE_STATUS', 'Status')
    before = csv_ws.max_row - 1

    owners = defaultdict(list)
    for r in range(2, ref_ws.max_row + 1):
        td = norm(ref_ws.cell(r, rt).value)
        if td:
            owners[td].append((raw(ref_ws.cell(r, ru).value), raw(ref_ws.cell(r, rp).value)))

    for title in ['MATCH_TYPE', 'MATCH_RULE', 'PARENT_TDLINX']:
        hc = hmap(csv_ws)
        c = hc.get(title.casefold())
        if c:
            csv_ws.delete_cols(c)

    base = csv_ws.max_column
    helpers = {'MATCH_TYPE': base + 1, 'MATCH_RULE': base + 2, 'PARENT_TDLINX': base + 3}
    for k, c in helpers.items():
        csv_ws.cell(1, c, k)

    tdlinx_fill = PatternFill('solid', fgColor=TDLINX_FILL)
    dupe_fill = PatternFill('solid', fgColor=DUPE_FILL)
    headfill = PatternFill('solid', fgColor=HEADER)
    white = Font(color=WHITE)
    black = Font(color=BLACK)

    for row in csv_ws.iter_rows(min_row=2):
        for cell in row:
            cell.fill = PatternFill(fill_type=None)
            cell.font = black

    data = {}
    tdlinx_rows = []
    excluded_dup_rows = set()

    for r in range(2, csv_ws.max_row + 1):
        status_val = norm(csv_ws.cell(r, statusc).value) if statusc else ''
        if status_val == 'DUP':
            excluded_dup_rows.add(r)

        v = {
            'td': norm(csv_ws.cell(r, tdc).value),
            'name': norm(csv_ws.cell(r, namec).value),
            'addr': norm_street(csv_ws.cell(r, addrc).value),
            'base_addr': base_addr(csv_ws.cell(r, addrc).value),
            'num': norm(csv_ws.cell(r, numc).value) if numc else '',
            'place': norm(csv_ws.cell(r, placec).value) if placec else '',
            'city': norm(csv_ws.cell(r, cityc).value) if cityc else '',
            'state': norm(csv_ws.cell(r, statec).value) if statec else '',
            'zip': norm(csv_ws.cell(r, zipc).value) if zipc else '',
        }
        v['house'], v['street'] = addr_parts(csv_ws.cell(r, addrc).value)
        data[r] = v

        if r not in excluded_dup_rows and v['td'] and v['td'] in owners:
            tdlinx_rows.append(r)
            csv_ws.cell(r, helpers['MATCH_TYPE'], TDLINX_MATCH)
            csv_ws.cell(r, helpers['MATCH_RULE'], TDLINX_MATCH)
            for cell in csv_ws[r]:
                cell.fill = tdlinx_fill
                cell.font = white

    parents = tdlinx_rows
    parent_set = set(tdlinx_rows)

    idx_num_name = defaultdict(set)
    idx_addr_zip = defaultdict(set)
    idx_identity = defaultdict(set)
    idx_city_street = defaultdict(set)
    idx_name_base_addr = defaultdict(set)
    for r, v in data.items():
        if r in excluded_dup_rows:
            continue
        if v['num'] and v['name']:
            idx_num_name[(v['num'], v['name'])].add(r)
        if v['addr'] and v['zip']:
            idx_addr_zip[(v['addr'], v['zip'])].add(r)
        if all(v[k] for k in ('name', 'addr', 'city', 'state')):
            idx_identity[(v['name'], v['addr'], v['city'], v['state'])].add(r)
        if v['city'] and v['street']:
            idx_city_street[(v['city'], v['street'])].add(r)
        if v['name'] and v['base_addr']:
            idx_name_base_addr[(v['name'], v['base_addr'])].add(r)

    pair_records = []
    dupe_matches = defaultdict(lambda: {'rules': set(), 'parents': set()})
    for pr in parents:
        p = data[pr]
        candidates = set()
        if p['num'] and p['name']:
            candidates |= idx_num_name[(p['num'], p['name'])]
        if p['addr'] and p['zip']:
            candidates |= idx_addr_zip[(p['addr'], p['zip'])]
        if all(p[k] for k in ('name', 'addr', 'city', 'state')):
            candidates |= idx_identity[(p['name'], p['addr'], p['city'], p['state'])]
        if p['city'] and p['street']:
            candidates |= idx_city_street[(p['city'], p['street'])]
        if p['name'] and p['base_addr']:
            candidates |= idx_name_base_addr[(p['name'], p['base_addr'])]

        for r in sorted(candidates):
            if r == pr or r in parent_set or r in excluded_dup_rows:
                continue
            d = data[r]
            rules = []
            if p['num'] and p['name'] and p['num'] == d['num'] and p['name'] == d['name']:
                rules.append('R1_STORE_NUMBER_AND_NAME')
            if p['addr'] and p['zip'] and p['addr'] == d['addr'] and p['zip'] == d['zip']:
                rules.append('R2_ADDRESS_AND_POSTAL')
            if all(p[k] and p[k] == d[k] for k in ('name', 'addr', 'city', 'state')):
                rules.append('R3_STORE_IDENTITY')
            if p['td'] and d['td'] and p['td'] != d['td'] and all(p[k] and p[k] == d[k] for k in ('name', 'addr', 'zip')):
                rules.append('R4_DIFFERENT_TDLINX_SAME_STORE')
            if p['name'] and d['name'] and p['name'] != d['name'] and p['addr'] and p['zip'] and p['addr'] == d['addr'] and p['zip'] == d['zip']:
                rules.append('R5_DIFFERENT_NAME_SAME_LOCATION')
            variant = bool(p['name'] and d['name'] and p['name'] != d['name'] and (p['name'] in d['name'] or d['name'] in p['name']))
            if (
                variant
                and p['city'] and p['city'] == d['city']
                and p['street'] and p['street'] == d['street']
                and p['house'] is not None and d['house'] is not None
                and abs(p['house'] - d['house']) <= 2
            ):
                rules.append('R6_NAME_VARIANT_NEARBY_ADDRESS')

            same_state = (not p['state'] or not d['state'] or p['state'] == d['state'])
            same_city_if_both = (not p['city'] or not d['city'] or p['city'] == d['city'])
            same_zip_if_both = (not p['zip'] or not d['zip'] or p['zip'] == d['zip'])
            if (
                p['name'] and p['name'] == d['name']
                and p['base_addr'] and p['base_addr'] == d['base_addr']
                and same_state and same_city_if_both and same_zip_if_both
            ):
                rules.append('R7_SAME_STORE_BASE_ADDRESS')

            if rules:
                rules = sorted(set(rules))
                pair_records.append((pr, r, rules))
                dupe_matches[r]['rules'].update(rules)
                dupe_matches[r]['parents'].add(p['td'] or f'ROW_{pr}')

    for r, info in dupe_matches.items():
        csv_ws.cell(r, helpers['MATCH_TYPE'], DUPLICATE_MATCH)
        csv_ws.cell(r, helpers['MATCH_RULE'], ','.join(sorted(info['rules'])))
        csv_ws.cell(r, helpers['PARENT_TDLINX'], ','.join(sorted(info['parents'])))
        for cell in csv_ws[r]:
            cell.fill = dupe_fill
            cell.font = black

    sum_ws = out_wb.create_sheet('Summary')
    heads = [
        'PAIR_ID', 'TYPE', 'USER_ID', 'PROFILE_NAME', 'PARENT_TDLINX',
        'RECORD_TDLINX', 'STORE_NAME', 'STORE_NUMBER', 'STREET_ADDRESS',
        'PLACE_NAME', 'CITY', 'STATE', 'POSTAL_CODE', 'MODIFIED_DATE',
        'MATCH_RULE', 'CSV_ROW',
    ]
    for c, h in enumerate(heads, 1):
        cell = sum_ws.cell(1, c, h)
        cell.fill = headfill
        cell.font = Font(color=WHITE, bold=True)
        cell.alignment = Alignment(horizontal='center', wrap_text=True)

    grouped = defaultdict(list)
    for pr, r, rules in pair_records:
        grouped[pr].append((r, rules))

    outrow = 2
    pair_id = 0
    for pr in parents:
        matches = grouped.get(pr, [])
        if not matches:
            continue
        pair_id += 1
        p = data[pr]
        owner_rows = owners.get(p['td'], [('', '')])
        for user, profile in owner_rows:
            def value(row, col):
                return raw(csv_ws.cell(row, col).value) if col else ''

            parent = [
                pair_id, TDLINX_MATCH, user, profile, p['td'] or f'ROW_{pr}',
                value(pr, tdc), value(pr, namec), value(pr, numc),
                value(pr, addrc), value(pr, placec), value(pr, cityc),
                value(pr, statec), value(pr, zipc),
                csv_ws.cell(pr, modc).value if modc else '',
                TDLINX_MATCH, pr,
            ]
            for c, v in enumerate(parent, 1):
                sum_ws.cell(outrow, c, v).fill = tdlinx_fill
                sum_ws.cell(outrow, c).font = white
            outrow += 1

            seen = set()
            for r, rules in matches:
                if r in seen:
                    continue
                seen.add(r)
                vals = [
                    pair_id, DUPLICATE_MATCH, user, profile, p['td'] or f'ROW_{pr}',
                    value(r, tdc), value(r, namec), value(r, numc),
                    value(r, addrc), value(r, placec), value(r, cityc),
                    value(r, statec), value(r, zipc),
                    csv_ws.cell(r, modc).value if modc else '',
                    ','.join(rules), r,
                ]
                for c, v in enumerate(vals, 1):
                    sum_ws.cell(outrow, c, v).fill = dupe_fill
                    sum_ws.cell(outrow, c).font = black
                outrow += 1

    for c in range(1, ref_ws.max_column + 1):
        cell = ref_ws.cell(1, c)
        cell.fill = headfill
        cell.font = Font(color=WHITE, bold=True)
        cell.alignment = Alignment(horizontal='center', wrap_text=True)
    ref_ws.auto_filter.ref = f'A1:{get_column_letter(ref_ws.max_column)}{ref_ws.max_row}'
    apply_borders(ref_ws)
    format_sheet_view(ref_ws, {c: 18 for c in range(1, ref_ws.max_column + 1)}, show_grid=False)

    for c in range(1, csv_ws.max_column + 1):
        cell = csv_ws.cell(1, c)
        cell.fill = headfill
        cell.font = Font(color=WHITE, bold=True)
        cell.alignment = Alignment(horizontal='center', wrap_text=True)
    csv_ws.auto_filter.ref = f'A1:{get_column_letter(csv_ws.max_column)}{csv_ws.max_row}'
    apply_borders(csv_ws)
    format_sheet_view(
        csv_ws,
        {c: (38 if c in helpers.values() else 16) for c in range(1, csv_ws.max_column + 1)},
        show_grid=True,
    )

    sum_ws.auto_filter.ref = f'A1:P{sum_ws.max_row}'
    apply_borders(sum_ws)
    sum_widths = {
        c: w for c, w in enumerate([10, 18, 18, 22, 21, 18, 30, 16, 32, 22, 20, 18, 14, 20, 42, 10], 1)
    }
    format_sheet_view(sum_ws, sum_widths, show_grid=False)

    out_wb.active = out_wb.sheetnames.index('Dupe Browser')
    out_path = Path(output_file)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_wb.save(str(out_path))

    return Result(
        output_path=str(out_path),
        reference_sheet=ref_ws.title,
        analysis_sheet=csv_ws.title,
        tdlinx_rows=len(tdlinx_rows),
        duplicate_rows=len(dupe_matches),
        pair_groups=pair_id,
        row_count_before=before,
        row_count_after=csv_ws.max_row - 1,
    )