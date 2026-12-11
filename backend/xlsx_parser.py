#!/usr/bin/env python3
"""
XLSX to HTML Table Converter
Ported from xlsx2html/excel2html.rb to Python + openpyxl.
Handles merged cells, styles, colors, and generates clean HTML tables.
"""

import html
import json
import logging
import re
import zipfile
from datetime import date, datetime

import openpyxl
from openpyxl.utils import get_column_letter, column_index_from_string

logger = logging.getLogger(__name__)

# Safety limits against zip / dimension / merge bombs
MAX_ZIP_ENTRIES = 2000
MAX_ZIP_UNCOMPRESSED_BYTES = 50 * 1024 * 1024   # 50 MB
MAX_ZIP_MEMBER_BYTES = 20 * 1024 * 1024         # 20 MB
MAX_SHEET_ROWS = 10_000
MAX_SHEET_COLS = 200
MAX_SHEET_CELLS = 200_000
MAX_MERGE_AREA = 10_000
MAX_TOTAL_MERGED_CELLS = 50_000
MAX_HEADER_SPAN_ROWS = 10


# Color mapping for markers (ported from excel2html.rb)
MARKERS = {
    'F79646': 'marker-orange', 'E46C0A': 'marker-orange', 'FFC000': 'marker-orange',
    'E6B9B8': 'marker-orange', 'D99694': 'marker-orange', 'FF9900': 'marker-orange',
    '996633': 'marker-brown', '984807': 'marker-brown', '948A54': 'marker-brown',
    'CC9900': 'marker-orange', 'CC6600': 'marker-orange',
    '4A452A': 'marker-terra-cota', 'FFFF00': 'marker-yellow',
    '0000FF': 'marker-blue', '0070C0': 'marker-blue', '00B0F0': 'marker-blue',
    '4BACC6': 'marker-blue', '558ED5': 'marker-blue', 'B7DEE8': 'marker-blue',
    '93CDDD': 'marker-blue',
    '31859C': 'marker-dark-blue', '4F81BD': 'marker-dark-blue',
    '1F497D': 'marker-dark-blue', '376092': 'marker-dark-blue',
    '002060': 'marker-dark-blue', '10253F': 'marker-dark-blue',
    '17375E': 'marker-dark-blue', '215968': 'marker-dark-blue',
    '254061': 'marker-dark-blue',
    '008080': 'marker-green', '006600': 'marker-green', '009900': 'marker-green',
    '00B050': 'marker-green', '92D050': 'marker-green', '9BBB59': 'marker-green',
    '77933C': 'marker-green', '4F6228': 'marker-green',
    '6600FF': 'marker-purple', '7030A0': 'marker-purple', '8064A2': 'marker-purple',
    'B3A2C7': 'marker-purple', 'CCC1DA': 'marker-purple', '604A7B': 'marker-purple',
    '9900FF': 'marker-purple', '9933FF': 'marker-purple',
    'FF66CC': 'marker-pink', 'FF00FF': 'marker-pink',
    'C00000': 'marker-red', 'FF0000': 'marker-red', 'C0504D': 'marker-red',
    '953735': 'marker-brique', '632523': 'marker-brique',
    '808080': 'marker-grey', 'A6A6A6': 'marker-grey', 'BFBFBF': 'marker-grey',
    'D9D9D9': 'marker-grey',
}

# Reverse mapping: hex color without # prefix → marker class
COLOR_TO_MARKER = {k.upper(): v for k, v in MARKERS.items()}


_HEX_COLOR_RE = re.compile(r'^[0-9A-Fa-f]{6}(?:[0-9A-Fa-f]{2})?$')


def _validate_xlsx_zip(file_path):
    """Reject zip bombs / malformed archives before openpyxl decompresses XML."""
    try:
        with zipfile.ZipFile(file_path, 'r') as zf:
            infos = zf.infolist()
            if len(infos) > MAX_ZIP_ENTRIES:
                raise ValueError("Excel 檔案結構異常（項目數過多）")
            total = 0
            for info in infos:
                if info.file_size > MAX_ZIP_MEMBER_BYTES:
                    raise ValueError("Excel 內部資料過大，超出安全上限")
                total += info.file_size
                if total > MAX_ZIP_UNCOMPRESSED_BYTES:
                    raise ValueError("Excel 解壓縮後容量過大，超出安全上限")
    except zipfile.BadZipFile as e:
        raise ValueError("無效的 XLSX 壓縮格式") from e


def _validate_sheet_bounds(ws):
    """Guard against dimension bombs and huge merge ranges before iterating."""
    max_r = ws.max_row or 0
    max_c = ws.max_column or 0
    if max_r > MAX_SHEET_ROWS or max_c > MAX_SHEET_COLS or (max_r * max_c) > MAX_SHEET_CELLS:
        raise ValueError(
            f"工作表規模過大（{max_r} 列 × {max_c} 欄），超出上限（{MAX_SHEET_ROWS} 列 / {MAX_SHEET_COLS} 欄 / {MAX_SHEET_CELLS} 格）"
        )
    total_merged = 0
    for m in ws.merged_cells.ranges:
        area = (m.max_row - m.min_row + 1) * (m.max_col - m.min_col + 1)
        if area > MAX_MERGE_AREA:
            raise ValueError("工作表包含過大的合併儲存格範圍")
        total_merged += area
        if total_merged > MAX_TOTAL_MERGED_CELLS:
            raise ValueError("工作表合併儲存格總數超出安全上限")


def _format_cell_value(value):
    """Format an openpyxl cell value cleanly for display/JSON."""
    if value is None:
        return ''
    if isinstance(value, datetime):
        if value.hour == 0 and value.minute == 0 and value.second == 0 and value.microsecond == 0:
            return value.strftime('%Y-%m-%d')
        return value.strftime('%Y-%m-%d %H:%M:%S')
    if isinstance(value, date):
        return value.isoformat()
    return str(value)


def _sanitize_color(raw):
    """Return a 6-char uppercase hex string, or None if invalid."""
    if not raw:
        return None
    s = str(raw).strip()
    if not _HEX_COLOR_RE.match(s):
        return None
    if len(s) == 8:
        return s[2:].upper()
    return s.upper()


def hex_to_rgb(hex_color):
    """Convert openpyxl Color object or hex string to RGB hex string."""
    if hex_color is None:
        return None

    if isinstance(hex_color, str):
        return _sanitize_color(hex_color)

    if hasattr(hex_color, 'rgb') and hex_color.rgb:
        return _sanitize_color(hex_color.rgb)

    return None


def get_fill_color(cell):
    """Get cell background color as hex string (without #)."""
    fill = cell.fill
    if not fill or fill.fill_type in (None, 'none'):
        return None
    color = fill.fgColor
    if color and getattr(color, 'type', 'rgb') == 'rgb' and color.rgb:
        raw = str(color.rgb).strip()
        if raw != '00000000' and not (len(raw) == 8 and raw.startswith('00')):
            return _sanitize_color(raw)
    return None


def get_font_color(cell):
    """Get cell font color as hex string."""
    if cell.font and cell.font.color:
        color = cell.font.color
        if getattr(color, 'type', 'rgb') == 'rgb' and color.rgb:
            raw = str(color.rgb).strip()
            if raw != '00000000' and not (len(raw) == 8 and raw.startswith('00')):
                return _sanitize_color(raw)
    return None


def get_marker_class(rgb_hex):
    """Get marker CSS class for a given RGB hex color."""
    if rgb_hex is None:
        return None
    return COLOR_TO_MARKER.get(rgb_hex.upper())


def is_black(color_hex):
    """Check if a color is effectively black."""
    if color_hex is None:
        return True
    return color_hex.upper() in ('000000', 'FF000000', '0D0D0D')


def build_merged_cells_map(ws):
    """Build a map of merged cells: (row, col) → (rowspan, colspan, is_top_left)."""
    merged = {}
    total_merged = 0
    for merge_range in ws.merged_cells.ranges:
        min_row, min_col = merge_range.min_row, merge_range.min_col
        max_row, max_col = merge_range.max_row, merge_range.max_col
        rowspan = max_row - min_row + 1
        colspan = max_col - min_col + 1
        area = rowspan * colspan
        if area > MAX_MERGE_AREA or (total_merged + area) > MAX_TOTAL_MERGED_CELLS:
            raise ValueError("工作表合併儲存格總數超出安全上限")
        total_merged += area

        for r in range(min_row, max_row + 1):
            for c in range(min_col, max_col + 1):
                if r == min_row and c == min_col:
                    merged[(r, c)] = {
                        'rowspan': rowspan,
                        'colspan': colspan,
                        'is_top_left': True
                    }
                else:
                    merged[(r, c)] = {'skip': True}

    return merged


def cell_to_html(cell, merged_map):
    """Convert a single cell to HTML."""
    row, col = cell.row, cell.column

    # Check if this cell is in a merged range (not top-left)
    if (row, col) in merged_map:
        info = merged_map[(row, col)]
        if info.get('skip'):
            return None
        # Top-left of merged range
        span_attrs = ''
        if info['rowspan'] > 1:
            span_attrs += f" rowspan=\"{info['rowspan']}\""
        if info['colspan'] > 1:
            span_attrs += f" colspan=\"{info['colspan']}\""
    else:
        span_attrs = ''

    # Build style attributes
    style_parts = []

    # Background color
    bg_color = get_fill_color(cell)
    if bg_color and bg_color != 'FFFFFF':
        style_parts.append(f"background-color: #{bg_color};")

    # Font styles
    font = cell.font
    is_bold = font and font.bold
    is_italic = font and font.italic
    is_underline = font and font.underline
    is_strikethrough = font and font.strike

    # Font color
    font_color = get_font_color(cell)
    marker_class = get_marker_class(font_color) if font_color and not is_black(font_color) else None

    # Cell value
    value_str = _format_cell_value(cell.value)

    # Build HTML
    style_attr = f" style=\"{' '.join(style_parts)}\"" if style_parts else ''

    html_out = f"<td{span_attrs}{style_attr}>"

    # Wrap with font styles
    if marker_class:
        html_out += f"<mark class=\"{marker_class}\">"

    if is_bold:
        html_out += '<b>'
    if is_italic:
        html_out += '<i>'
    if is_underline:
        html_out += '<u>'
    if is_strikethrough:
        html_out += '<s>'

    # Escape HTML in value
    escaped = html.escape(value_str, quote=True)
    html_out += escaped

    if is_strikethrough:
        html_out += '</s>'
    if is_underline:
        html_out += '</u>'
    if is_italic:
        html_out += '</i>'
    if is_bold:
        html_out += '</b>'

    if marker_class:
        html_out += '</mark>'

    html_out += '</td>\n'
    return html_out


def worksheet_to_html(ws, header_rows=0):
    """Convert an openpyxl worksheet to an HTML table string.

    Args:
        ws: openpyxl worksheet
        header_rows: number of header rows to wrap in <thead>

    Returns:
        HTML string with <table> containing the worksheet data
    """
    _validate_sheet_bounds(ws)
    merged_map = build_merged_cells_map(ws)

    html_out = '<table>\n'

    rows_html = []
    for row_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ws.max_column), start=1):
        row_cells = []
        has_skipped_merge = False

        for cell in row:
            if (cell.row, cell.column) in merged_map and merged_map[(cell.row, cell.column)].get('skip'):
                has_skipped_merge = True
                continue
            cell_html = cell_to_html(cell, merged_map)
            if cell_html:
                row_cells.append(cell_html)

        if row_cells or has_skipped_merge:
            row_html = '<tr>\n' + ''.join(row_cells) + '</tr>\n'
            rows_html.append((row_idx, row_html))

    if header_rows > 0:
        html_out += '<thead>\n'
        for r_idx, row_html in rows_html:
            if r_idx <= header_rows:
                html_out += row_html
        html_out += '</thead>\n<tbody>\n'
        for r_idx, row_html in rows_html:
            if r_idx > header_rows:
                html_out += row_html
        html_out += '</tbody>\n'
    else:
        for _, row_html in rows_html:
            html_out += row_html

    html_out += '</table>'
    return html_out


def worksheet_to_json(ws):
    """Convert worksheet to a JSON-serializable structure for the budget editor."""
    _validate_sheet_bounds(ws)
    merged_map = build_merged_cells_map(ws)

    result = []
    for row_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ws.max_column), start=1):
        row_cells = []
        for cell in row:
            if (cell.row, cell.column) in merged_map and merged_map[(cell.row, cell.column)].get('skip'):
                row_cells.append({'_skip': True, 'value': ''})
                continue

            value = cell.value
            cell_data = {
                'row': cell.row,
                'col': cell.column,
                'value': _format_cell_value(value),
                'type': type(value).__name__ if value is not None else 'NoneType'
            }

            # Add style info
            bg = get_fill_color(cell)
            if bg:
                cell_data['bg'] = bg

            font_color = get_font_color(cell)
            if font_color and not is_black(font_color):
                cell_data['color'] = font_color

            font = cell.font
            if font:
                if font.bold:
                    cell_data['bold'] = True
                if font.italic:
                    cell_data['italic'] = True

            # Add merged cell info
            if (cell.row, cell.column) in merged_map:
                info = merged_map[(cell.row, cell.column)]
                if info.get('rowspan', 1) > 1:
                    cell_data['rowspan'] = info['rowspan']
                if info.get('colspan', 1) > 1:
                    cell_data['colspan'] = info['colspan']

            row_cells.append(cell_data)

        result.append(row_cells)

    return result


# ── Header detection / table shaping (fixed columns, variable rows) ─────────
HEADER_MIN_CELLS = 3      # first row with this many non-empty cells starts the header
HEADER_SCAN_ROWS = 30
MAX_SUM_CELLS = 500       # SUM ranges larger than this are not translated

_REF_RE = re.compile(r"(?<![A-Z0-9_$.])\$?([A-Z]{1,3})\$?(\d+)(?![A-Z0-9_])")
_SINGLE_REF_RE = re.compile(r"^\$?([A-Z]{1,3})\$?(\d+)$")
_SUM_CALL_RE = re.compile(r"(?<![A-Z0-9_])SUM\(([^()]+)\)")
_FORMULA_TOKEN_RE = re.compile(
    r"([A-Z]{1,3}[1-9]\d*|\d+(?:\.\d+)?(?:E[+-]?\d+)?|\.\d+(?:E[+-]?\d+)?|[+\-*/()])"
)


def _merge_maps(ws):
    """(r,c) of every non-top-left merged cell → its top-left (r,c); and tallest merge per start row."""
    origin, tallest = {}, {}
    total_merged = 0
    for m in ws.merged_cells.ranges:
        area = (m.max_row - m.min_row + 1) * (m.max_col - m.min_col + 1)
        if area > MAX_MERGE_AREA or (total_merged + area) > MAX_TOTAL_MERGED_CELLS:
            raise ValueError("工作表合併儲存格總數超出安全上限")
        total_merged += area
        for r in range(m.min_row, m.max_row + 1):
            for c in range(m.min_col, m.max_col + 1):
                if (r, c) != (m.min_row, m.min_col):
                    origin[(r, c)] = (m.min_row, m.min_col)
        tallest[m.min_row] = max(tallest.get(m.min_row, 1), m.max_row - m.min_row + 1)
    return origin, tallest


def detect_header_rows(ws, start_row=None):
    """Return (first, last) 1-based header rows.

    first = start_row, or the first row (within HEADER_SCAN_ROWS) with >= threshold
    non-empty cells (or multi-column merged group headers) — skips title / unit rows above.
    last  = extends across multi-level vertical merges starting inside the header block.
    """
    _validate_sheet_bounds(ws)
    origin, tallest = _merge_maps(ws)
    max_r = ws.max_row or 1
    max_c = ws.max_column or 1
    min_cells = min(HEADER_MIN_CELLS, max(1, max_c))

    if start_row is None:
        start_row = 1
        for r in range(1, min(max_r, HEADER_SCAN_ROWS) + 1):
            non_empty = 0
            covered_cols = 0
            for c in range(1, max_c + 1):
                if (r, c) in origin:
                    continue
                val = ws.cell(r, c).value
                if val is not None and str(val).strip() != '':
                    non_empty += 1
                    covered_cols += 1
            # Also count columns covered by horizontal merges on row r when >=2 distinct headers exist
            if non_empty >= 2 and non_empty < min_cells:
                h_cols = 0
                for m in ws.merged_cells.ranges:
                    if m.min_row == r:
                        val = ws.cell(m.min_row, m.min_col).value
                        if val is not None and str(val).strip() != '':
                            h_cols += (m.max_col - m.min_col)
                covered_cols += h_cols
            if non_empty >= min_cells or (non_empty >= 2 and covered_cols >= min_cells):
                start_row = r
                break

    start_row = max(1, min(start_row, max_r))
    # Iteratively extend last across multi-level vertical merges inside the header (capped)
    last_row = start_row
    max_allowed_last = min(max_r, start_row + MAX_HEADER_SPAN_ROWS - 1)
    changed = True
    while changed:
        changed = False
        for m in ws.merged_cells.ranges:
            if start_row <= m.min_row <= last_row and m.max_row > last_row:
                # Ignore huge vertical merges spanning into data rows
                if m.max_row <= max_allowed_last:
                    last_row = m.max_row
                    changed = True
    return start_row, min(last_row, max_r)


def _valid_excel_col(letters: str) -> bool:
    try:
        idx = column_index_from_string(letters)
        return 1 <= idx <= 16384
    except ValueError:
        return False


def _validate_translated_formula(body: str) -> bool:
    """Strictly verify translated formula contains only cell refs, numbers, +-*/, balanced ()."""
    if not body or '§' in body:
        return False
    pos = 0
    tokens = []
    while pos < len(body):
        m = _FORMULA_TOKEN_RE.match(body, pos)
        if not m:
            return False
        tok = m.group(1)
        pos = m.end()
        if tok[0].isalpha():
            col_part = re.match(r"^[A-Z]{1,3}", tok).group(0)
            if not _valid_excel_col(col_part):
                return False
            tokens.append(('val', tok))
        elif tok[0].isdigit() or tok[0] == '.':
            tokens.append(('val', tok))
        elif tok == '(':
            tokens.append(('lp', tok))
        elif tok == ')':
            tokens.append(('rp', tok))
        else:
            tokens.append(('op', tok))

    # Validate balanced parentheses & basic syntax (no empty (), no consecutive values, no trailing op)
    depth = 0
    prev = None
    for kind, tok in tokens:
        if kind == 'lp':
            if prev in ('val', 'rp'):
                return False
            depth += 1
        elif kind == 'rp':
            if depth <= 0 or prev in (None, 'lp', 'op'):
                return False
            depth -= 1
        elif kind == 'val':
            if prev in ('val', 'rp'):
                return False
        elif kind == 'op':
            if prev in (None, 'lp', 'op'):
                if tok not in ('+', '-'):
                    return False
        prev = kind
    return depth == 0 and prev in ('val', 'rp')


def translate_formula(formula, row_offset):
    """Translate a simple Excel formula into the editor's formula syntax, or None.

    Supports + - * / ( ), numbers, cell refs and SUM(range / list). Excel row n maps to
    data row n - row_offset (data row 0 is the single combined header row).
    """
    if not isinstance(formula, str) or not formula.startswith('='):
        return None
    body = formula[1:].upper().replace(' ', '')
    if not body or '!' in body or '[' in body:
        return None

    def expand_sum(m):
        parts = m.group(1).split(',')
        terms = []
        for part in parts:
            if not part:
                return '§'
            if ':' in part:
                bounds = part.split(':')
                if len(bounds) != 2:
                    return '§'
                a, b = _SINGLE_REF_RE.fullmatch(bounds[0]), _SINGLE_REF_RE.fullmatch(bounds[1])
                if not (a and b):
                    return '§'
                if not (_valid_excel_col(a.group(1)) and _valid_excel_col(b.group(1))):
                    return '§'
                c1, c2 = column_index_from_string(a.group(1)), column_index_from_string(b.group(1))
                r1, r2 = int(a.group(2)), int(b.group(2))
                c1, c2 = min(c1, c2), max(c1, c2)
                r1, r2 = min(r1, r2), max(r1, r2)
                if (r2 - r1 + 1) * (c2 - c1 + 1) > MAX_SUM_CELLS:
                    return '§'
                for r in range(r1, r2 + 1):
                    for c in range(c1, c2 + 1):
                        terms.append(f"{get_column_letter(c)}{r}")
            else:
                single = _SINGLE_REF_RE.fullmatch(part)
                if not single or not _valid_excel_col(single.group(1)):
                    return '§'
                terms.append(f"{single.group(1)}{single.group(2)}")
        if not terms or len(terms) > MAX_SUM_CELLS:
            return '§'
        return '(' + '+'.join(terms) + ')'

    # Expand SUM(...) calls (loop handles nested simple SUMs if any)
    for _ in range(5):
        new_body = _SUM_CALL_RE.sub(expand_sum, body)
        if new_body == body:
            break
        body = new_body

    def shift(m):
        col = m.group(1)
        if not _valid_excel_col(col):
            return '§'
        r = int(m.group(2)) - row_offset
        return f"{col}{r}" if r >= 1 else '§'

    body = _REF_RE.sub(shift, body)
    if not _validate_translated_formula(body):
        return None
    return '=' + body


def worksheet_to_table(ws, header_rows, formula_ws=None):
    """Shape a sheet as [combined header row] + data rows, plus caption lines.

    Rows above the header become caption text. Multi-row headers collapse into one row
    ("可用預算數／本年度預算數"). Data rows are renumbered from 2 so export/merges stay
    consistent. Formula cells get `_formula` (translatable) or `_locked` (not).
    """
    _validate_sheet_bounds(ws)
    first, last = header_rows
    rows = worksheet_to_json(ws)
    origin, _ = _merge_maps(ws)
    max_col = ws.max_column or 1

    def label(r, c):
        r0, c0 = origin.get((r, c), (r, c))
        val = ws.cell(r0, c0).value
        return _format_cell_value(val).replace('\n', ' ').strip() if val is not None else ''

    header = []
    for c in range(1, max_col + 1):
        parts = []
        for r in range(first, last + 1):
            t = label(r, c)
            if t and (not parts or parts[-1] != t):
                parts.append(t)
        header.append({'row': 1, 'col': c, 'value': '／'.join(parts), 'type': 'str', 'bold': True})

    caption = []
    for r in range(1, first):
        vals = []
        for c in range(1, max_col + 1):
            if (r, c) in origin:
                continue
            val = ws.cell(r, c).value
            if val is not None:
                s = _format_cell_value(val).strip()
                if s:
                    vals.append(s)
        line = ' '.join(vals)
        if line:
            caption.append(line)

    data = rows[last:]
    total_data_rows = len(data)
    for idx, row in enumerate(data):
        i = idx + 2
        excel_r = last + idx + 1
        for col_idx, cell in enumerate(row):
            excel_c = col_idx + 1
            if cell.get('_skip'):
                # Merges originating inside/above the collapsed header cannot survive in data
                orig = origin.get((excel_r, excel_c))
                if orig and orig[0] <= last:
                    row[col_idx] = {'row': i, 'col': excel_c, 'value': '', 'type': 'NoneType'}
                    cell = row[col_idx]
                else:
                    continue
            cell['row'] = i
            if cell.get('rowspan', 1) > 1:
                cell['rowspan'] = min(cell['rowspan'], total_data_rows - idx)
                if cell['rowspan'] <= 1:
                    cell.pop('rowspan', None)
            f = formula_ws.cell(excel_r, cell['col']).value if formula_ws is not None else None
            if isinstance(f, str) and f.startswith('='):
                t = translate_formula(f, last)
                if t:
                    cell['_formula'] = t
                else:
                    cell['_locked'] = True
            elif f is not None and (hasattr(f, 'text') or type(f).__name__ in ('ArrayFormula', 'DataTableFormula')):
                ftext = getattr(f, 'text', None)
                t = translate_formula(ftext, last) if isinstance(ftext, str) and ftext.startswith('=') else None
                if t:
                    cell['_formula'] = t
                else:
                    cell['_locked'] = True
    return [header] + data, caption


def first_visible_sheet_index(wb):
    for i, ws in enumerate(wb.worksheets):
        if ws.sheet_state == 'visible':
            return i
    return 0


def extract_form_data(ws):
    """Extract form structure from worksheet.

    Assumes typical form layout:
    - Column A: labels/field names
    - Column B: values (or empty for user input)
    - Rows with only label in Column A = section headers

    Returns:
        dict with form structure for rendering
    """
    _validate_sheet_bounds(ws)
    merged_map = build_merged_cells_map(ws)

    sections = []
    current_section = {"label": "", "fields": []}

    for row_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=min(ws.max_column or 2, 10)), start=1):
        cells = []
        for cell in row[:10]:  # Limit to first 10 columns
            if (cell.row, cell.column) in merged_map and merged_map[(cell.row, cell.column)].get('skip'):
                continue
            cells.append(cell)

        if len(cells) < 1:
            continue

        # Find first non-empty cell as label, next cell as value
        first_non_empty = next((idx for idx, c in enumerate(cells) if c.value is not None and str(c.value).strip() != ''), None)
        if first_non_empty is None:
            continue
        label_cell = cells[first_non_empty]
        value_cell = cells[first_non_empty + 1] if first_non_empty + 1 < len(cells) else None

        label = _format_cell_value(label_cell.value).strip()
        value = _format_cell_value(value_cell.value).strip() if value_cell and value_cell.value is not None else ''

        if not label and not value:
            continue

        # Determine if this is a section header:
        # Must have no value AND either merged horizontally, bold, filled, or no adjacent input cell.
        m_info = merged_map.get((label_cell.row, label_cell.column), {})
        is_merged_banner = m_info.get('colspan', 1) > 1
        is_styled_header = bool((label_cell.font and label_cell.font.bold) or get_fill_color(label_cell))
        is_section = (
            not value and label and (
                value_cell is None or
                is_merged_banner or
                (is_styled_header and not label.endswith(('：', ':')))
            )
        )

        if is_section:
            if current_section['fields']:
                sections.append(current_section)
            current_section = {"label": label.rstrip('：:'), "fields": []}
        else:
            field_label = label.rstrip('：:')
            input_type = "text"
            if value:
                try:
                    float(value.replace(',', ''))
                    input_type = "number"
                except ValueError:
                    input_type = "text"

            if any(kw in field_label for kw in ['金額', '數量', '預算', '決算', '費用', '收入', '支出', '總計', '合計']):
                input_type = "number"

            current_section['fields'].append({
                "label": field_label,
                "value": value,
                "type": input_type,
                "row": row_idx
            })

    # Add last section
    if current_section['fields']:
        sections.append(current_section)

    return {
        "title": ws.title or "表單",
        "sections": sections,
        "total_fields": sum(len(s['fields']) for s in sections)
    }


def process_xlsx(file_path, sheet_index=None, mode='table', header_row=None):
    """Process an XLSX file and return data.

    Args:
        file_path: path to the XLSX file
        sheet_index: which sheet to process (0-based); None = first visible sheet
        mode: 'table' for table view, 'form' for form view
        header_row: 1-based first header row; None = auto-detect; 0 = legacy
            (whole sheet, row 1 as header, no caption/formula handling)

    Returns:
        dict with 'html', 'json', 'metadata' (table) or 'form', 'metadata' (form)
    """
    wb = wbf = None
    try:
        _validate_xlsx_zip(file_path)
        wb = openpyxl.load_workbook(file_path, data_only=True)
        if not wb.worksheets:
            raise ValueError("Excel 檔案未包含任何工作表")

        sheet_names = wb.sheetnames
        if sheet_index is None or not (0 <= sheet_index < len(wb.worksheets)):
            sheet_index = first_visible_sheet_index(wb)
        ws = wb.worksheets[sheet_index]
        _validate_sheet_bounds(ws)

        if mode == 'form':
            form_data = extract_form_data(ws)
            metadata = {
                'sheet_name': ws.title,
                'sheet_index': sheet_index,
                'sheet_names': sheet_names,
                'sheet_visible': [w.sheet_state == 'visible' for w in wb.worksheets],
                'mode': 'form',
                **{k: v for k, v in form_data.items() if k != 'sections'}
            }
            return {
                'form': form_data,
                'metadata': metadata
            }
        else:
            html = worksheet_to_html(ws)
            metadata = {
                'sheet_name': ws.title,
                'sheet_index': sheet_index,
                'sheet_names': sheet_names,
                'sheet_visible': [w.sheet_state == 'visible' for w in wb.worksheets],
                'col_count': ws.max_column or 0,
                'merged_cells_count': len(ws.merged_cells.ranges),
                'mode': 'table'
            }
            if header_row == 0:
                json_data = worksheet_to_json(ws)
                metadata.update(row_count=ws.max_row or 0, header_rows=None, caption=[])
            else:
                wbf = openpyxl.load_workbook(file_path)   # second load to read formulas
                header_rows = detect_header_rows(ws, header_row)
                json_data, caption = worksheet_to_table(ws, header_rows, wbf.worksheets[sheet_index])
                metadata.update(row_count=len(json_data) - 1, header_rows=list(header_rows), caption=caption)

            return {
                'html': html,
                'json': json_data,
                'metadata': metadata
            }
    finally:
        for book in (wb, wbf):
            try:
                if book:
                    book.close()
            except Exception:
                pass


if __name__ == '__main__':
    import sys
    if len(sys.argv) > 1:
        mode = 'form' if '--form' in sys.argv else 'table'
        result = process_xlsx(sys.argv[1], mode=mode)
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        print("Usage: python xlsx_parser.py <file.xlsx> [--form]")