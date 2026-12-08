from __future__ import annotations

from collections import defaultdict
import csv as csv_mod
from dataclasses import dataclass
from functools import lru_cache
from pathlib import Path
import re
import unicodedata

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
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

PLACEHOLDER_STORE_NUMS = frozenset({
    '', '0', '00', '000', '0000', 'NA', 'N A', 'NONE', 'NULL', 'TBD', 'UNKNOWN', 'UNK'
})

GENERIC_NAME_TOKENS = frozenset({
    'THE', 'AND', 'OF', 'AT', 'IN', 'STORE', 'SHOP', 'SHOPS', 'MARKET',
    'MARKETS', 'FOOD', 'FOODS', 'BAR', 'GRILL', 'CAFE', 'COFFEE', 'EXPRESS',
    'MART', 'CENTER', 'CENTRE', 'PLAZA', 'MALL', 'INC', 'LLC', 'CO', 'COMPANY',
    'LIQUOR', 'LIQUORS', 'WINE', 'WINES', 'BEER', 'GAS', 'STATION', 'FUEL',
    'DELI', 'BAKERY', 'PIZZA', 'RESTAURANT', 'HOUSE', 'CLUB', 'LOUNGE', 'DINER'
})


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

    @property
    def red_rows(self) -> int:
        return self.tdlinx_rows

    @property
    def orange_rows(self) -> int:
        return self.duplicate_rows


def raw(v):
    if v is None:
        return ''
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


@lru_cache(maxsize=200_000)
def norm_str(s: str) -> str:
    if not s:
        return ''
    ascii_s = unicodedata.normalize('NFKD', s).encode('ascii', 'ignore').decode()
    cleaned = re.sub(r'[^A-Z0-9]+', ' ', ascii_s.upper())
    return ' '.join(cleaned.split())


def norm(v) -> str:
    return norm_str(raw(v))


@lru_cache(maxsize=200_000)
def clean_store_num_str(s: str) -> str:
    normed = norm_str(s)
    if not normed or normed in PLACEHOLDER_STORE_NUMS:
        return ''
    return normed


@lru_cache(maxsize=200_000)
def sorted_tokens_str(s: str) -> str:
    normed = norm_str(s)
    if not normed:
        return ''
    toks = [t for t in normed.split() if len(t) >= 2 or t.isdigit()]
    if not toks:
        return ''
    return ' '.join(sorted(set(toks)))


@lru_cache(maxsize=200_000)
def name_token_set(s: str) -> frozenset[str]:
    normed = norm_str(s)
    if not normed:
        return frozenset()
    return frozenset(
        t for t in normed.split()
        if len(t) >= 2 and t not in {'THE', 'AND', 'OF', 'AT', 'IN', 'STORE'}
    )


STREET_REPL = {
    'STREET': 'ST',
    'ROAD': 'RD',
    'AVENUE': 'AVE',
    'BOULEVARD': 'BLVD',
    'DRIVE': 'DR',
    'HIGHWAY': 'HWY',
    'ROUTE': 'RTE',
    'NORTH': 'N',
    'SOUTH': 'S',
    'EAST': 'E',
    'WEST': 'W',
    'SUITE': 'STE',
}


@lru_cache(maxsize=200_000)
def norm_street_str(s: str) -> str:
    base = norm_str(s)
    if not base:
        return ''
    return ' '.join(STREET_REPL.get(tok, tok) for tok in base.split())


def norm_street(v) -> str:
    return norm_street_str(raw(v))


UNIT_MARKERS = frozenset({
    'STE', 'APT', 'UNIT', 'BLDG', 'BUILDING', 'FL', 'FLOOR', 'RM', 'ROOM', 'NO', 'BOX'
})


@lru_cache(maxsize=200_000)
def is_po_box_str(s: str) -> bool:
    normed = norm_street_str(s)
    if not normed:
        return False
    return bool(re.search(r'\b(?:PO\s*BOX|P\s*O\s*BOX|POST\s*OFFICE\s*BOX)\b', normed))


@lru_cache(maxsize=200_000)
def zip5_str(s: str) -> str:
    normed = norm_str(s)
    if not normed:
        return ''
    m = re.match(r'^(\d{5})', normed)
    return m.group(1) if m else normed


@lru_cache(maxsize=200_000)
def base_addr_str(s: str) -> str:
    normed = norm_street_str(s)
    if not normed:
        return ''
    if is_po_box_str(normed):
        return ''
    tokens = normed.split()
    for idx, tok in enumerate(tokens):
        if tok in UNIT_MARKERS:
            tokens = tokens[:idx]
            break
    if len(tokens) >= 3 and tokens[-1].isdigit():
        tokens = tokens[:-1]
    return ' '.join(tokens)


def base_addr(v) -> str:
    return base_addr_str(raw(v))


@lru_cache(maxsize=200_000)
def addr_parts_str(s: str) -> tuple[int | None, str]:
    normed = norm_street_str(s)
    if not normed:
        return (None, '')
    m = re.match(r'^(\d+)\s+(.+)$', normed)
    return (int(m.group(1)), m.group(2)) if m else (None, normed)


def addr_parts(v) -> tuple[int | None, str]:
    return addr_parts_str(raw(v))


def _name_similarity(a: str, b: str) -> float:
    if not a or not b:
        return 0.0
    if a == b:
        return 1.0
    ta = set(a.split())
    tb = set(b.split())
    jacc = (len(ta & tb) / len(ta | tb)) if (ta and tb) else 0.0

    def bigrams(s: str) -> set[str]:
        s_clean = s.replace(' ', '')
        if len(s_clean) < 2:
            return {s_clean} if s_clean else set()
        return {s_clean[i:i+2] for i in range(len(s_clean) - 1)}

    ba, bb = bigrams(a), bigrams(b)
    dice = (2.0 * len(ba & bb) / (len(ba) + len(bb))) if (ba and bb) else 0.0
    return max(jacc, dice)


def hmap_from_row(header_row: tuple | list) -> dict[str, int]:
    d: dict[str, int] = {}
    for idx, v in enumerate(header_row, 1):
        if v is not None:
            key = str(v).strip().casefold()
            if key and key not in d:
                d[key] = idx
    return d


def hmap(ws) -> dict[str, int]:
    first_row = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), ())
    return hmap_from_row(first_row)


def find_col(h: dict[str, int], *names: str) -> int | None:
    for n in names:
        col = h.get(n.casefold())
        if col:
            return col
    return None


def load_table_rows(file_path: Path, default_title: str) -> tuple[str, list[list]]:
    p = Path(file_path)
    if p.suffix.lower() == '.csv':
        with p.open('r', encoding='utf-8-sig', newline='') as f:
            rows = list(csv_mod.reader(f))
        return default_title, rows

    wb = load_workbook(p, data_only=False, read_only=True)
    try:
        chosen_ws = None
        for ws in wb.worksheets:
            hdr = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), ())
            h = hmap_from_row(hdr)
            if find_col(h, 'TDLINX_CODE', 'TDLinx Store Code') and find_col(h, 'USER_ID') and find_col(h, 'PROFILE_NAME'):
                chosen_ws = ws
                break
        if chosen_ws is None:
            for ws in wb.worksheets:
                hdr = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), ())
                h = hmap_from_row(hdr)
                if find_col(h, 'TDLinx Store Code', 'TDLINX_CODE') and find_col(h, 'Store Name') and find_col(h, 'Street Address'):
                    chosen_ws = ws
                    break
        if chosen_ws is None:
            if len(wb.worksheets) == 1:
                chosen_ws = wb.worksheets[0]
            else:
                raise ValueError(
                    'Could not identify required sheet in workbook. '
                    'Expected reference columns (TDLINX_CODE, USER_ID, PROFILE_NAME) '
                    'or analysis columns (TDLinx Store Code, Store Name, Street Address).'
                )
        rows = [list(r) for r in chosen_ws.iter_rows(values_only=True)]
        return chosen_ws.title, rows
    finally:
        wb.close()


def write_rows_to_sheet(ws, rows: list[list]):
    for r_idx, row in enumerate(rows, 1):
        for c_idx, val in enumerate(row, 1):
            ws.cell(r_idx, c_idx, val)


def apply_borders(ws, max_col: int | None = None):
    thin = Side(style='thin', color=BORDER_GRAY)
    cell_border = Border(left=thin, right=thin, top=thin, bottom=thin)
    end_col = max_col or ws.max_column
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=end_col):
        for cell in row:
            cell.border = cell_border


def format_sheet_view(
    ws,
    widths: dict[int, int] | None = None,
    show_grid: bool = False,
    max_col: int | None = None,
):
    end_col = max_col or ws.max_column
    ws.freeze_panes = 'A2'
    ws.sheet_view.topLeftCell = 'A1'
    ws.sheet_view.selection = [Selection(activeCell='A1', sqref='A1')]
    ws.sheet_view.showGridLines = show_grid
    for c in range(1, end_col + 1):
        col_letter = get_column_letter(c)
        ws.column_dimensions[col_letter].hidden = False
        if widths and c in widths:
            ws.column_dimensions[col_letter].width = widths[c]


def _run_core(ref_title: str | None, ref_rows: list[list], browser_rows: list[list], output_file):
    hc_check = hmap_from_row(browser_rows[0]) if browser_rows else {}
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
    if ref_rows:
        ref_ws = out_wb.active
        ref_ws.title = 'Matches To Review'
        write_rows_to_sheet(ref_ws, ref_rows)
        csv_ws = out_wb.create_sheet('Dupe Browser')
    else:
        ref_ws = None
        csv_ws = out_wb.active
        csv_ws.title = 'Dupe Browser'

    browser_header = list(browser_rows[0]) if browser_rows else []
    helper_names = {'MATCH_TYPE', 'MATCH_RULE', 'PARENT_TDLINX', 'PARENT_RED_TDLINX'}
    keep_indices = [
        idx for idx, col_name in enumerate(browser_header)
        if col_name is None or str(col_name).strip().upper() not in helper_names
    ]
    cleaned_browser_rows = [
        [row[i] if i < len(row) else None for i in keep_indices]
        for row in browser_rows
    ]
    write_rows_to_sheet(csv_ws, cleaned_browser_rows)

    hc = hmap_from_row(cleaned_browser_rows[0]) if cleaned_browser_rows else {}
    tdc = find_col(hc, 'TDLinx Store Code', 'TDLINX_CODE')
    namec = find_col(hc, 'Store Name')
    addrc = find_col(hc, 'Street Address')
    numc = find_col(hc, 'Store Number')
    placec = find_col(hc, 'Place Name')
    cityc = find_col(hc, 'City')
    statec = find_col(hc, 'State')
    zipc = find_col(hc, 'Postal Code', 'ZIP')
    tradetypec = find_col(hc, 'Trade Type Desc', 'TRADE_TYPE', 'Trade Type')
    tradecchc = find_col(hc, 'Trade Channel Desc', 'TRADE_CHANNEL', 'Trade Channel')
    subchc = find_col(hc, 'Sub Channel Desc', 'SUB_CHANNEL', 'Sub Channel')
    modc = find_col(hc, 'Modified Date', 'DATE_MODIFIED')
    statusc = find_col(hc, 'Store Status', 'STORE_STATUS', 'Status')

    total_browser_rows = len(cleaned_browser_rows)
    before = max(0, total_browser_rows - 1)

    owners: dict[str, list[tuple[str, str]]] = defaultdict(list)
    if ref_rows:
        hr = hmap_from_row(ref_rows[0])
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

        seen_owners: dict[str, set[tuple[str, str]]] = defaultdict(set)
        for row in ref_rows[1:]:
            td_val = norm(row[rt - 1] if rt and rt - 1 < len(row) else None)
            if td_val:
                u_val = raw(row[ru - 1] if ru and ru - 1 < len(row) else None)
                p_val = raw(row[rp - 1] if rp and rp - 1 < len(row) else None)
                op_pair = (u_val, p_val)
                if op_pair not in seen_owners[td_val]:
                    seen_owners[td_val].add(op_pair)
                    owners[td_val].append(op_pair)

    base_col = len(cleaned_browser_rows[0]) if cleaned_browser_rows else 0
    helpers = {
        'MATCH_TYPE': base_col + 1,
        'MATCH_RULE': base_col + 2,
        'PARENT_TDLINX': base_col + 3,
    }
    for k, c in helpers.items():
        csv_ws.cell(1, c, k)

    tdlinx_fill = PatternFill('solid', fgColor=TDLINX_FILL)
    dupe_fill = PatternFill('solid', fgColor=DUPE_FILL)
    headfill = PatternFill('solid', fgColor=HEADER)
    white_font = Font(color=WHITE)
    black_font = Font(color=BLACK)
    head_font = Font(color=WHITE, bold=True)
    head_align = Alignment(horizontal='center', wrap_text=True)

    data: dict[int, dict] = {}
    tdlinx_rows: list[int] = []
    excluded_dup_rows: set[int] = set()

    for r_idx, row in enumerate(cleaned_browser_rows[1:], 2):
        def cell_raw(col_idx: int | None) -> str:
            if not col_idx or col_idx - 1 >= len(row):
                return ''
            return raw(row[col_idx - 1])

        status_raw = cell_raw(statusc)
        if norm_str(status_raw) == 'DUP':
            excluded_dup_rows.add(r_idx)

        addr_raw = cell_raw(addrc)
        name_raw = cell_raw(namec)
        house_num, street_rest = addr_parts_str(addr_raw)
        norm_name = norm_str(name_raw)
        compact_name = norm_name.replace(' ', '')
        v = {
            'td': norm_str(cell_raw(tdc)),
            'name': norm_name,
            'compact_name': compact_name if len(compact_name) >= 3 else '',
            'sorted_name': sorted_tokens_str(name_raw),
            'name_tokens': name_token_set(name_raw),
            'addr': norm_street_str(addr_raw),
            'base_addr': base_addr_str(addr_raw),
            'num': clean_store_num_str(cell_raw(numc)),
            'place': norm_str(cell_raw(placec)),
            'city': norm_str(cell_raw(cityc)),
            'state': norm_str(cell_raw(statec)),
            'zip': zip5_str(cell_raw(zipc)),
            'zip3': zip5_str(cell_raw(zipc))[:3] if len(zip5_str(cell_raw(zipc))) >= 3 else '',
            'po_box': is_po_box_str(addr_raw),
            'house': house_num,
            'street': street_rest,
        }
        data[r_idx] = v

        if ref_rows and r_idx not in excluded_dup_rows and v['td'] and v['td'] in owners:
            tdlinx_rows.append(r_idx)
            csv_ws.cell(r_idx, helpers['MATCH_TYPE'], TDLINX_MATCH)
            csv_ws.cell(r_idx, helpers['MATCH_RULE'], TDLINX_MATCH)
            for c in range(1, helpers['PARENT_TDLINX'] + 1):
                cell = csv_ws.cell(r_idx, c)
                cell.fill = tdlinx_fill
                cell.font = white_font

    parents = tdlinx_rows if ref_rows else [r for r in range(2, len(cleaned_browser_rows) + 1) if r not in excluded_dup_rows]
    parent_set = set(tdlinx_rows)

    idx_num_name: dict[tuple[str, str], list[int]] = defaultdict(list)
    idx_addr_zip: dict[tuple[str, str], list[int]] = defaultdict(list)
    idx_identity: dict[tuple[str, str, str, str], list[int]] = defaultdict(list)
    idx_city_street_house: dict[tuple[str, str, int], list[int]] = defaultdict(list)
    idx_name_base_addr: dict[tuple[str, str], list[int]] = defaultdict(list)
    idx_base_addr_zip: dict[tuple[str, str], list[int]] = defaultdict(list)
    idx_name_city_state_zip: dict[tuple[str, str, str, str], list[int]] = defaultdict(list)
    idx_compact_city_state_zip: dict[tuple[str, str, str, str], list[int]] = defaultdict(list)
    idx_num_zip: dict[tuple[str, str], list[int]] = defaultdict(list)
    idx_num_city_state: dict[tuple[str, str, str], list[int]] = defaultdict(list)
    idx_sorted_name_zip: dict[tuple[str, str], list[int]] = defaultdict(list)
    idx_sorted_name_addr: dict[tuple[str, str], list[int]] = defaultdict(list)
    idx_name_state_house: dict[tuple[str, str, int], list[int]] = defaultdict(list)
    idx_name_zip: dict[tuple[str, str], list[int]] = defaultdict(list)
    idx_zip: dict[str, list[int]] = defaultdict(list)
    idx_name_zip3: dict[tuple[str, str], list[int]] = defaultdict(list)
    idx_place_state_name: dict[tuple[str, str, str], list[int]] = defaultdict(list)
    idx_compact_state_house: dict[tuple[str, str, int], list[int]] = defaultdict(list)
    idx_base_addr_only: dict[str, list[int]] = defaultdict(list)
    idx_name_state: dict[tuple[str, str], list[int]] = defaultdict(list)

    for r_idx, v in data.items():
        if r_idx in excluded_dup_rows:
            continue
        if v['num'] and v['name']:
            idx_num_name[(v['num'], v['name'])].append(r_idx)
        if v['addr'] and v['zip']:
            idx_addr_zip[(v['addr'], v['zip'])].append(r_idx)
        if v['name'] and v['addr'] and v['city'] and v['state']:
            idx_identity[(v['name'], v['addr'], v['city'], v['state'])].append(r_idx)
        if v['city'] and v['street'] and v['house'] is not None:
            idx_city_street_house[(v['city'], v['street'], v['house'])].append(r_idx)
        if v['name'] and v['base_addr']:
            idx_name_base_addr[(v['name'], v['base_addr'])].append(r_idx)
        if v['base_addr'] and v['zip']:
            idx_base_addr_zip[(v['base_addr'], v['zip'])].append(r_idx)
        if v['name'] and v['city'] and v['state'] and v['zip']:
            idx_name_city_state_zip[(v['name'], v['city'], v['state'], v['zip'])].append(r_idx)
        if v['compact_name'] and v['city'] and v['state'] and v['zip']:
            idx_compact_city_state_zip[(v['compact_name'], v['city'], v['state'], v['zip'])].append(r_idx)
        if v['num'] and v['zip']:
            idx_num_zip[(v['num'], v['zip'])].append(r_idx)
        if v['num'] and v['city'] and v['state']:
            idx_num_city_state[(v['num'], v['city'], v['state'])].append(r_idx)
        if v['sorted_name'] and v['zip']:
            idx_sorted_name_zip[(v['sorted_name'], v['zip'])].append(r_idx)
        if v['sorted_name'] and v['addr']:
            idx_sorted_name_addr[(v['sorted_name'], v['addr'])].append(r_idx)
        if v['name'] and v['state'] and v['house'] is not None:
            idx_name_state_house[(v['name'], v['state'], v['house'])].append(r_idx)
        if v['name'] and v['zip']:
            idx_name_zip[(v['name'], v['zip'])].append(r_idx)
        if v['zip'] and (v['name_tokens'] or v['compact_name']):
            idx_zip[v['zip']].append(r_idx)
        if v['name'] and v['zip3']:
            idx_name_zip3[(v['name'], v['zip3'])].append(r_idx)
        if v['place'] and v['state'] and v['name']:
            idx_place_state_name[(v['place'], v['state'], v['name'])].append(r_idx)
        if v['compact_name'] and v['state'] and v['house'] is not None:
            idx_compact_state_house[(v['compact_name'], v['state'], v['house'])].append(r_idx)
        if v['base_addr']:
            idx_base_addr_only[v['base_addr']].append(r_idx)
        if v['name'] and v['state']:
            idx_name_state[(v['name'], v['state'])].append(r_idx)

    pair_records: list[tuple[int, int, list[str]]] = []
    dupe_matches: dict[int, dict[str, set]] = defaultdict(lambda: {'rules': set(), 'parents': set()})

    for pr in parents:
        p = data[pr]
        candidates: set[int] = set()
        if p['num'] and p['name']:
            candidates.update(idx_num_name.get((p['num'], p['name']), ()))
        if p['addr'] and p['zip']:
            candidates.update(idx_addr_zip.get((p['addr'], p['zip']), ()))
        if p['name'] and p['addr'] and p['city'] and p['state']:
            candidates.update(idx_identity.get((p['name'], p['addr'], p['city'], p['state']), ()))
        if p['city'] and p['street'] and p['house'] is not None:
            for h_delta in (-2, -1, 0, 1, 2):
                candidates.update(
                    idx_city_street_house.get((p['city'], p['street'], p['house'] + h_delta), ())
                )
        if p['name'] and p['base_addr']:
            candidates.update(idx_name_base_addr.get((p['name'], p['base_addr']), ()))
        if p['base_addr'] and p['zip']:
            candidates.update(idx_base_addr_zip.get((p['base_addr'], p['zip']), ()))
        if p['name'] and p['city'] and p['state'] and p['zip']:
            candidates.update(
                idx_name_city_state_zip.get((p['name'], p['city'], p['state'], p['zip']), ())
            )
        if p['compact_name'] and p['city'] and p['state'] and p['zip']:
            candidates.update(
                idx_compact_city_state_zip.get((p['compact_name'], p['city'], p['state'], p['zip']), ())
            )
        if p['num'] and p['zip']:
            candidates.update(idx_num_zip.get((p['num'], p['zip']), ()))
        if p['num'] and p['city'] and p['state']:
            candidates.update(idx_num_city_state.get((p['num'], p['city'], p['state']), ()))
        if p['sorted_name'] and p['zip']:
            candidates.update(idx_sorted_name_zip.get((p['sorted_name'], p['zip']), ()))
        if p['sorted_name'] and p['addr']:
            candidates.update(idx_sorted_name_addr.get((p['sorted_name'], p['addr']), ()))
        if p['name'] and p['state'] and p['house'] is not None:
            for h_delta in (-2, -1, 0, 1, 2):
                candidates.update(
                    idx_name_state_house.get((p['name'], p['state'], p['house'] + h_delta), ())
                )
        if p['name'] and p['zip']:
            candidates.update(idx_name_zip.get((p['name'], p['zip']), ()))
        if p['zip'] and (p['name_tokens'] or p['compact_name']):
            candidates.update(idx_zip.get(p['zip'], ()))
        if p['name'] and p['zip3']:
            candidates.update(idx_name_zip3.get((p['name'], p['zip3']), ()))
        if p['place'] and p['state'] and p['name']:
            candidates.update(idx_place_state_name.get((p['place'], p['state'], p['name']), ()))
        if p['compact_name'] and p['state'] and p['house'] is not None:
            for h_delta in (-2, -1, 0, 1, 2):
                candidates.update(
                    idx_compact_state_house.get((p['compact_name'], p['state'], p['house'] + h_delta), ())
                )
        if p['base_addr']:
            candidates.update(idx_base_addr_only.get(p['base_addr'], ()))
        if p['name'] and p['state']:
            candidates.update(idx_name_state.get((p['name'], p['state']), ()))

        for r_idx in sorted(candidates):
            if r_idx == pr or (ref_rows and r_idx in parent_set) or r_idx in excluded_dup_rows:
                continue
            if not ref_rows and r_idx < pr:
                continue
            d = data[r_idx]
            rules: list[str] = []

            if p['num'] and p['name'] and p['num'] == d['num'] and p['name'] == d['name']:
                rules.append('R1_STORE_NUMBER_AND_NAME')
            if (
                p['addr'] and p['zip'] and p['addr'] == d['addr'] and p['zip'] == d['zip']
                and not (p['po_box'] and d['po_box'])
            ):
                rules.append('R2_ADDRESS_AND_POSTAL')
            if p['name'] and p['addr'] and p['city'] and p['state'] and all(
                p[k] == d[k] for k in ('name', 'addr', 'city', 'state')
            ):
                rules.append('R3_STORE_IDENTITY')
            if p['td'] and d['td'] and p['td'] != d['td'] and p['name'] and p['addr'] and p['zip'] and all(
                p[k] == d[k] for k in ('name', 'addr', 'zip')
            ):
                rules.append('R4_DIFFERENT_TDLINX_SAME_STORE')

            shared_tokens = p['name_tokens'] & d['name_tokens']
            compact_overlap = bool(
                p['compact_name'] and d['compact_name']
                and (p['compact_name'] in d['compact_name'] or d['compact_name'] in p['compact_name'])
            )
            name_overlap_ok = bool(shared_tokens or compact_overlap)

            if (
                p['name'] and d['name'] and p['name'] != d['name']
                and p['addr'] and p['zip'] and p['addr'] == d['addr'] and p['zip'] == d['zip']
            ):
                if not name_overlap_ok and not (p['num'] and p['num'] == d['num']):
                    rules.append('R5_MULTI_TENANT_SAME_LOCATION')
                else:
                    rules.append('R5_DIFFERENT_NAME_SAME_LOCATION')

            variant = bool(
                (
                    p['name'] and d['name'] and p['name'] != d['name']
                    and (p['name'] in d['name'] or d['name'] in p['name'])
                )
                or (
                    p['compact_name'] and d['compact_name'] and p['compact_name'] != d['compact_name']
                    and (p['compact_name'] in d['compact_name'] or d['compact_name'] in p['compact_name'])
                )
            )
            if (
                variant
                and p['city'] and p['city'] == d['city']
                and p['street'] and p['street'] == d['street']
                and p['house'] is not None and d['house'] is not None
                and abs(p['house'] - d['house']) <= 2
            ):
                rules.append('R6_NAME_VARIANT_NEARBY_ADDRESS')

            same_state = not p['state'] or not d['state'] or p['state'] == d['state']
            same_city_if_both = not p['city'] or not d['city'] or p['city'] == d['city']
            same_zip_if_both = not p['zip'] or not d['zip'] or p['zip'] == d['zip']
            if (
                p['name'] and p['name'] == d['name']
                and p['base_addr'] and p['base_addr'] == d['base_addr']
                and same_state and same_city_if_both and same_zip_if_both
            ):
                rules.append('R7_SAME_STORE_BASE_ADDRESS')

            same_csz = bool(p['city'] and p['state'] and p['zip'] and all(
                p[k] == d[k] for k in ('city', 'state', 'zip')
            ))
            same_name_space_ok = bool(
                (p['name'] and p['name'] == d['name'])
                or (p['compact_name'] and p['compact_name'] == d['compact_name'])
            )
            if same_csz and same_name_space_ok:
                rules.append('R8_NAME_CITY_STATE_ZIP')

            partial_addr_diff = bool(
                p['addr'] and d['addr'] and p['addr'] != d['addr']
                and (
                    (
                        p['street'] and p['street'] == d['street']
                        and p['house'] is not None and d['house'] is not None
                        and abs(p['house'] - d['house']) <= 5
                    )
                    or (
                        p['house'] is not None and p['house'] == d['house']
                        and p['street'] and d['street']
                        and (p['street'].startswith(d['street']) or d['street'].startswith(p['street']))
                    )
                    or (
                        (p['house'] is None or d['house'] is None)
                        and (
                            (p['street'] and p['street'] == d['street'])
                            or (p['base_addr'] and p['base_addr'] == d['base_addr'])
                        )
                    )
                )
            )
            if same_csz and same_name_space_ok and partial_addr_diff:
                rules.append('R9_SAME_NAME_PARTIAL_ADDR_CITY_STATE_ZIP')

            same_num_loc = bool(
                p['num'] and p['num'] == d['num'] and (
                    (p['zip'] and p['zip'] == d['zip'])
                    or (p['city'] and p['state'] and p['city'] == d['city'] and p['state'] == d['state'])
                )
            )
            if same_num_loc:
                rules.append('R10_STORE_NUM_LOCATION')

            if (
                name_overlap_ok
                and p['city'] and p['state'] and p['city'] == d['city'] and p['state'] == d['state']
                and p['street'] and p['street'] == d['street']
                and p['house'] is not None and d['house'] is not None
                and abs(p['house'] - d['house']) <= 1
            ):
                rules.append('R11_STREET_HOUSE_NAME_OVERLAP')

            if (
                p['sorted_name'] and p['sorted_name'] == d['sorted_name']
                and (
                    (p['zip'] and p['zip'] == d['zip'])
                    or (p['addr'] and p['addr'] == d['addr'])
                )
            ):
                rules.append('R12_SORTED_NAME_ADDR_OR_ZIP')

            if (
                name_overlap_ok
                and p['base_addr'] and p['base_addr'] == d['base_addr']
                and p['zip'] and p['zip'] == d['zip']
            ):
                rules.append('R13_BASE_ADDR_ZIP_NAME_OVERLAP')

            street_match_or_prefix = bool(
                p['street'] and d['street'] and (
                    p['street'] == d['street']
                    or p['street'].startswith(d['street'])
                    or d['street'].startswith(p['street'])
                )
            )
            if (
                p['name'] and p['name'] == d['name']
                and p['state'] and p['state'] == d['state']
                and p['house'] is not None and d['house'] is not None
                and abs(p['house'] - d['house']) <= 2
                and street_match_or_prefix
                and not (p['po_box'] and d['po_box'])
            ):
                rules.append('R14_SAME_NAME_STATE_STREET')

            if p['name'] and p['zip'] and p['name'] == d['name'] and p['zip'] == d['zip']:
                rules.append('R15_STORE_NAME_AND_POSTAL')

            distinctive_shared = (p['name_tokens'] - GENERIC_NAME_TOKENS) & (d['name_tokens'] - GENERIC_NAME_TOKENS)
            substr_match = bool(
                (p['name'] and d['name'] and len(p['name']) >= 5 and p['name'] in d['name'])
                or (p['name'] and d['name'] and len(d['name']) >= 5 and d['name'] in p['name'])
            )
            partial_name_match = bool(
                p['name'] and d['name'] and p['name'] != d['name']
                and (
                    bool(distinctive_shared)
                    or compact_overlap
                    or substr_match
                )
            )
            if partial_name_match and p['zip'] and p['zip'] == d['zip']:
                rules.append('R16_PARTIAL_NAME_AND_POSTAL')

            partial_zip_match = bool(
                p['zip'] and d['zip'] and p['zip'] != d['zip']
                and (
                    (p['zip3'] and p['zip3'] == d['zip3'])
                    or (
                        len(p['zip']) == len(d['zip']) == 5
                        and sum(a != b for a, b in zip(p['zip'], d['zip'])) == 1
                    )
                )
            )
            if p['name'] and p['name'] == d['name'] and partial_zip_match:
                rules.append('R17_STORE_NAME_AND_PARTIAL_POSTAL')

            if (
                partial_name_match
                and partial_zip_match
                and (
                    (p['state'] and d['state'] and p['state'] == d['state'])
                    or (
                        p['house'] is not None and d['house'] is not None
                        and abs(p['house'] - d['house']) <= 2
                        and street_match_or_prefix
                    )
                )
            ):
                rules.append('R18_PARTIAL_NAME_AND_PARTIAL_POSTAL_SAME_STREET')

            if (
                p['num'] and d['num'] and p['num'] == d['num']
                and partial_zip_match
                and same_state
            ):
                rules.append('R19_STORE_NUM_AND_PARTIAL_POSTAL')

            if (
                p['name'] and d['name'] and p['name'] == d['name']
                and p['place'] and d['place'] and p['place'] == d['place']
                and p['state'] and d['state'] and p['state'] == d['state']
            ):
                rules.append('R20_STORE_NAME_AND_PLACE_NAME')

            if (
                p['compact_name'] and d['compact_name'] and p['compact_name'] == d['compact_name']
                and p['state'] and d['state'] and p['state'] == d['state']
                and p['house'] is not None and d['house'] is not None
                and abs(p['house'] - d['house']) <= 2
                and street_match_or_prefix
                and not (p['po_box'] and d['po_box'])
            ):
                rules.append('R21_COMPACT_NAME_AND_PARTIAL_ADDR_STATE')

            if (
                p['name'] and d['name'] and p['name'] != d['name']
                and p['base_addr'] and d['base_addr'] and p['base_addr'] == d['base_addr']
                and p['zip'] and d['zip'] and p['zip'] == d['zip']
                and not (p['po_box'] and d['po_box'])
                and _name_similarity(p['name'], d['name']) >= 0.72
            ):
                rules.append('R22_FUZZY_NAME_SAME_BASE_ADDR_ZIP')

            if p['name'] and p['state'] and p['name'] == d['name'] and p['state'] == d['state']:
                rules.append('R23_STORE_NAME_AND_STATE')

            if partial_name_match and p['state'] and d['state'] and p['state'] == d['state']:
                rules.append('R24_PARTIAL_NAME_AND_STATE')

            # R25: Same/compact/partial store name + same state + street/house signal (even across different city/ZIP)
            same_or_partial_name = bool(
                (p['name'] and d['name'] and p['name'] == d['name'])
                or (p['compact_name'] and d['compact_name'] and p['compact_name'] == d['compact_name'])
                or partial_name_match
            )
            addr_signal_same_state = bool(
                p['state'] and d['state'] and p['state'] == d['state']
                and not (p['po_box'] and d['po_box'])
                and (
                    (p['base_addr'] and d['base_addr'] and p['base_addr'] == d['base_addr'])
                    or (
                        p['house'] is not None and d['house'] is not None
                        and abs(p['house'] - d['house']) <= 2
                        and street_match_or_prefix
                    )
                )
            )
            if same_or_partial_name and addr_signal_same_state:
                rules.append('R25_SAME_STATE_NAME_AND_STREET_SIGNAL')

            if rules:
                dedup_rules = sorted(set(rules))
                pair_records.append((pr, r_idx, dedup_rules))
                dupe_matches[r_idx]['rules'].update(dedup_rules)
                dupe_matches[r_idx]['parents'].add(p['td'] or f'ROW_{pr}')

    for r_idx, info in dupe_matches.items():
        csv_ws.cell(r_idx, helpers['MATCH_TYPE'], DUPLICATE_MATCH)
        csv_ws.cell(r_idx, helpers['MATCH_RULE'], ','.join(sorted(info['rules'])))
        csv_ws.cell(r_idx, helpers['PARENT_TDLINX'], ','.join(sorted(info['parents'])))
        for c in range(1, helpers['PARENT_TDLINX'] + 1):
            cell = csv_ws.cell(r_idx, c)
            cell.fill = dupe_fill
            cell.font = black_font

    sum_ws = out_wb.create_sheet('Summary')
    heads = [
        'PAIR_ID', 'TYPE', 'USER_ID', 'PROFILE_NAME', 'PARENT_TDLINX',
        'RECORD_TDLINX', 'STORE_NAME', 'STORE_NUMBER', 'STREET_ADDRESS',
        'PLACE_NAME', 'CITY', 'STATE', 'POSTAL_CODE',
        'TRADE_TYPE', 'TRADE_CHANNEL', 'SUB_CHANNEL',
        'MODIFIED_DATE', 'MATCH_RULE', 'CSV_ROW',
    ]
    for c, h in enumerate(heads, 1):
        cell = sum_ws.cell(1, c, h)
        cell.fill = headfill
        cell.font = head_font
        cell.alignment = head_align

    grouped: dict[int, list[tuple[int, list[str]]]] = defaultdict(list)
    for pr, r_idx, rules in pair_records:
        grouped[pr].append((r_idx, rules))

    def get_row_val(row_idx: int, col_idx: int | None) -> str:
        if not col_idx or row_idx - 1 >= len(cleaned_browser_rows):
            return ''
        row = cleaned_browser_rows[row_idx - 1]
        return raw(row[col_idx - 1] if col_idx - 1 < len(row) else None)

    def get_raw_mod_val(row_idx: int):
        if not modc or row_idx - 1 >= len(cleaned_browser_rows):
            return ''
        row = cleaned_browser_rows[row_idx - 1]
        return row[modc - 1] if modc - 1 < len(row) else ''

    outrow = 2
    pair_id = 0
    for pr in parents:
        matches = grouped.get(pr)
        if not matches:
            continue
        pair_id += 1
        p = data[pr]
        owner_rows = owners.get(p['td'], [('', '')]) if ref_rows else [('', '')]
        parent_td_label = p['td'] or f'ROW_{pr}'

        for user, profile in owner_rows:
            parent_vals = [
                pair_id, TDLINX_MATCH if ref_rows else 'PARENT', user, profile, parent_td_label,
                get_row_val(pr, tdc), get_row_val(pr, namec), get_row_val(pr, numc),
                get_row_val(pr, addrc), get_row_val(pr, placec), get_row_val(pr, cityc),
                get_row_val(pr, statec), get_row_val(pr, zipc),
                get_row_val(pr, tradetypec), get_row_val(pr, tradecchc), get_row_val(pr, subchc),
                get_raw_mod_val(pr),
                TDLINX_MATCH if ref_rows else 'PARENT_RECORD', pr,
            ]
            for c, v in enumerate(parent_vals, 1):
                cell = sum_ws.cell(outrow, c, v)
                cell.fill = tdlinx_fill if ref_rows else headfill
                cell.font = white_font
            outrow += 1

            seen: set[int] = set()
            for r_idx, rules in matches:
                if r_idx in seen:
                    continue
                seen.add(r_idx)
                dupe_vals = [
                    pair_id, DUPLICATE_MATCH, user, profile, parent_td_label,
                    get_row_val(r_idx, tdc), get_row_val(r_idx, namec), get_row_val(r_idx, numc),
                    get_row_val(r_idx, addrc), get_row_val(r_idx, placec), get_row_val(r_idx, cityc),
                    get_row_val(r_idx, statec), get_row_val(r_idx, zipc),
                    get_row_val(r_idx, tradetypec), get_row_val(r_idx, tradecchc), get_row_val(r_idx, subchc),
                    get_raw_mod_val(r_idx),
                    ','.join(rules), r_idx,
                ]
                for c, v in enumerate(dupe_vals, 1):
                    cell = sum_ws.cell(outrow, c, v)
                    cell.fill = dupe_fill
                    cell.font = black_font
                outrow += 1

    if ref_ws is not None:
        ref_max_col = len(ref_rows[0]) if ref_rows else 1
        for c in range(1, ref_max_col + 1):
            cell = ref_ws.cell(1, c)
            cell.fill = headfill
            cell.font = head_font
            cell.alignment = head_align
        ref_ws.auto_filter.ref = f'A1:{get_column_letter(ref_max_col)}{ref_ws.max_row}'
        apply_borders(ref_ws, max_col=ref_max_col)
        format_sheet_view(
            ref_ws,
            {c: 18 for c in range(1, ref_max_col + 1)},
            show_grid=False,
            max_col=ref_max_col,
        )

    csv_max_col = helpers['PARENT_TDLINX']
    for c in range(1, csv_max_col + 1):
        cell = csv_ws.cell(1, c)
        cell.fill = headfill
        cell.font = head_font
        cell.alignment = head_align
    csv_ws.auto_filter.ref = f'A1:{get_column_letter(csv_max_col)}{csv_ws.max_row}'
    apply_borders(csv_ws, max_col=csv_max_col)
    format_sheet_view(
        csv_ws,
        {c: (38 if c in helpers.values() else 16) for c in range(1, csv_max_col + 1)},
        show_grid=True,
        max_col=csv_max_col,
    )

    sum_ws.auto_filter.ref = f'A1:S{sum_ws.max_row}'
    apply_borders(sum_ws, max_col=19)
    sum_widths = {
        c: w for c, w in enumerate(
            [10, 18, 18, 22, 21, 18, 30, 16, 32, 22, 20, 18, 14, 24, 28, 28, 20, 42, 10], 1
        )
    }
    format_sheet_view(sum_ws, sum_widths, show_grid=False, max_col=19)

    out_wb.active = out_wb.sheetnames.index('Dupe Browser')
    out_path = Path(output_file)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_wb.save(str(out_path))

    return Result(
        output_path=str(out_path),
        reference_sheet=ref_title,
        analysis_sheet='Dupe Browser',
        tdlinx_rows=len(tdlinx_rows),
        duplicate_rows=len(dupe_matches),
        pair_groups=pair_id,
        row_count_before=before,
        row_count_after=csv_ws.max_row - 1,
    )


def process_workbook(matches_or_input_file, browser_or_output_file, output_file=None):
    if output_file is None:
        inp_path = Path(matches_or_input_file)
        out_path = Path(browser_or_output_file)
        wb = load_workbook(inp_path, data_only=False, read_only=True)
        try:
            ref_ws = None
            ana_ws = None
            for ws in wb.worksheets:
                hdr = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), ())
                h = hmap_from_row(hdr)
                if find_col(h, 'TDLINX_CODE', 'TDLinx Store Code') and find_col(h, 'USER_ID') and find_col(h, 'PROFILE_NAME'):
                    ref_ws = ws
                if find_col(h, 'TDLINX_CODE', 'TDLINX_CODE') and find_col(h, 'Store Name') and find_col(h, 'Street Address'):
                    ana_ws = ws
            if ana_ws is None and len(wb.worksheets) == 1:
                ana_ws = wb.worksheets[0]
            if ana_ws is None:
                raise ValueError('Could not identify analysis sheet. Required: TDLinx Store Code, Store Name, Street Address.')
            ref_title = ref_ws.title if ref_ws else None
            ref_rows = [list(r) for r in ref_ws.iter_rows(values_only=True)] if ref_ws else []
            browser_rows = [list(r) for r in ana_ws.iter_rows(values_only=True)]
        finally:
            wb.close()
        return _run_core(ref_title, ref_rows, browser_rows, out_path)

    ref_title, ref_rows = load_table_rows(Path(matches_or_input_file), 'Matches To Review')
    _, browser_rows = load_table_rows(Path(browser_or_output_file), 'Dupe Browser')
    return _run_core(ref_title, ref_rows, browser_rows, Path(output_file))