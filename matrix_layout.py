"""Fill the four-sheet reference layout without replacing its Excel styles."""
from copy import copy
from itertools import groupby
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.cell import MergedCell
from openpyxl.utils import get_column_letter as letter
from openpyxl.utils.cell import range_boundaries

TEMPLATE = Path(__file__).resolve().parent / 'template' / 'weekly_template.xlsx'
# Formatting blocks in the blank reference, in work-center order (no product data).
BLOCKS = (22, 17, 23, 41, 6, 6, 6, 1, 4, 5, 7, 61)


def order(key):
    center, code, name = key
    return center, (0, int(code)) if code.isdecimal() else (1, code), code, name


def resize(ws, sizes, stride):
    if tuple(sizes) == BLOCKS:
        return  # Keep even individual manual adjustments intact.
    # Record row formats, heights and vertical merges before resizing the body.
    end = ws.max_row
    styles = {r: [c._style for c in ws[r]] for r in range(3, end + 1)}
    dims = {r: copy(d) for r, d in ws.row_dimensions.items() if r >= 3}
    merges = {}
    for span in list(ws.merged_cells.ranges):
        if span.min_row >= 3:
            merges.setdefault(span.min_row, []).append(span.min_col)
            ws.unmerge_cells(str(span))
    ws.delete_rows(3, end - 2)
    for r in dims:
        del ws.row_dimensions[r]
    starts = [3 + stride * sum(BLOCKS[:i]) for i in range(len(BLOCKS))]
    out = 3
    for i, size in enumerate(sizes):
        block = i if i < len(BLOCKS) else i % 2
        for j in range(size):
            src = starts[block] + stride * min(j, BLOCKS[block] - 1)
            for delta in range(stride):
                r = out + delta
                if src + delta in dims:
                    d = copy(dims[src + delta]); d.index = r
                    ws.row_dimensions[r] = d
                for col, style in enumerate(styles[src + delta], 1):
                    ws.cell(r, col)._style = style
            for col in merges.get(src, ()):
                ws.merge_cells(start_row=out, end_row=out + 1, start_column=col, end_column=col)
            out += stride
    if ws.auto_filter.ref:
        a, b, c, d = range_boundaries(ws.auto_filter.ref)
        ws.auto_filter.ref = f'{letter(a)}{b}:{letter(c)}{out - 1 if d > 2 else d}'


def fill_rates(ws, keys, sums, year):
    from openpyxl.formula.translate import Translator
    end = ws.max_column
    if ws.sheet_view.pane:
        ws.sheet_view.pane.topLeftCell = 'E3'
        for selection in ws.sheet_view.selection:
            if selection.pane == 'bottomRight':
                selection.activeCell = selection.sqref = 'E3'
    pattern = [[(c.value,c._style) for c in ws[r][:end]] for r in (3,4,5)]
    row_dims = [copy(ws.row_dimensions[r]) for r in (3,4,5)]
    ws['A1'] = ws['A1'].value.format(year=year)
    for i,key in enumerate(keys):
        top = 3+3*i
        if i:
            for col in 'ABC':ws.merge_cells(f'{col}{top}:{col}{top+2}')
            ws.merge_cells(f'D{top+1}:D{top+2}')
        for d,cells in enumerate(pattern):
            dim = copy(row_dims[d]); dim.index = top+d; ws.row_dimensions[top+d] = dim
            for j,(value,style) in enumerate(cells,1):
                c=ws.cell(top+d,j);c._style=style
                if isinstance(c,MergedCell):continue
                if isinstance(value,str) and value.startswith('='):
                    value=Translator(value,origin=f'{letter(j)}{3+d}').translate_formula(c.coordinate)
                elif j<=3 and d==0:value=(key[1],key[2],key[0])[j-1]
                elif 5<=j<end and d<2:value=sums.get((key,j-4),(0,0))[d]
                c.value=value
    if ws.auto_filter.ref=='A2:D4' and keys:ws.auto_filter.ref=f'A2:D{2+3*len(keys)}'


def write_matrix(dest, year, products, weekly, monthly, progress=lambda *_: None):
    if dest.resolve() == TEMPLATE.resolve():
        raise ValueError('مسیر خروجی نباید همان قالب باشد')
    book = load_workbook(TEMPLATE)
    keys = sorted(products, key=order)
    sizes = [sum(1 for _ in g) for _, g in groupby(keys, lambda k: k[0])]
    for idx, ws in enumerate(s for s in book if s.title != 'راهنما'):
        progress(36 + 5*idx, f'Building report sheet {idx+1}/6')
        if idx >= 4:
            fill_rates(ws, keys, weekly if idx == 4 else monthly, year)
            continue
        weekly_view = idx < 2
        both = idx % 2
        first, periods = 4 + both, 53 if weekly_view else 12
        sums = weekly if weekly_view else monthly
        resize(ws, sizes, 1 + both)
        ws['A1'] = ws['A1'].value.format(year=year)
        # Show the start of the report rather than the sample's saved scroll offset.
        if ws.sheet_view.pane:
            ws.sheet_view.pane.topLeftCell = f'{letter(first)}3'
            selection = ws.sheet_view.selection[-1]
            selection.activeCell = selection.sqref = f'{letter(first)}3'
        row = 3
        for key in keys:
            center, code, name = key
            for metric in range(1 + both):
                values = [code, name, center] + ([('سالم', 'ضایعات')[metric]] if both else [])
                values.extend(sums.get((key, p), (0, 0))[metric] for p in range(1, periods + 1))
                values.append(f'=SUM({letter(first)}{row}:{letter(first+periods-1)}{row})')
                for col, value in enumerate(values, 1):
                    cell = ws.cell(row, col)
                    if not isinstance(cell, MergedCell):
                        cell.value = value
                row += 1
    from matrix_pivots import emit
    emit(book, keys, (weekly, monthly), year, dest, progress=progress)
