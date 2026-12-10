"""ساخت ماتریس هفتگی تولید از فایل اکسل؛ فایل ورودی تغییر نمی‌کند."""
import argparse
from collections import defaultdict
from datetime import date, datetime, timedelta
from decimal import Decimal
from pathlib import Path
import os
import re
import sys
from time import perf_counter

import jdatetime as jd
from openpyxl import load_workbook
from matrix_layout import write_matrix

FIELDS = ['کد کالا', 'نام کالا', 'تاریخ شروع', 'سالم', 'ضایعات', 'مرکز کاری']


def show_logo():
    font = {
        'W': '10001 10001 10101 10101 01010', 'E': '11111 10000 11110 10000 11111',
        'K': '10001 10010 11100 10010 10001', 'L': '10000 10000 10000 10000 11111',
        'Y': '10001 01010 00100 00100 00100', 'M': '10001 11011 10101 10001 10001',
        'A': '01110 10001 11111 10001 10001', 'T': '11111 00100 00100 00100 00100',
        'R': '11110 10001 11110 10010 10001', 'I': '11111 00100 00100 00100 11111',
        'X': '10001 01010 00100 01010 10001',
    }
    color = sys.stdout.isatty() and 'NO_COLOR' not in os.environ
    if color and os.name == 'nt':
        import ctypes
        import msvcrt
        from ctypes import wintypes
        console = ctypes.windll.kernel32
        handle = wintypes.HANDLE(msvcrt.get_osfhandle(sys.stdout.fileno()))
        mode = wintypes.DWORD()
        color = console.GetConsoleMode(handle, ctypes.byref(mode)) and console.SetConsoleMode(handle, mode.value | 4)
    for word, tint in [('WEEKLY', '1;96'), ('MATRIX', '1;93')]:
        for line in zip(*(font[ch].split() for ch in word)):
            art = '  '.join(line).replace('1', '#').replace('0', ' ')
            print(f'\033[{tint}m{art}\033[0m' if color else art)
        print()
    signature = 'SIAVASH DARIAN'.center(40)
    print(f'\033[1;92m{signature}\033[0m' if color else signature, flush=True)


class ProgressBar:
    def __init__(self):
        self.last = None
        self.live = sys.stdout.isatty()

    def __call__(self, percent, stage):
        if self.last == (percent, stage):
            return
        self.last = percent, stage
        filled = percent // 4
        line = f"[{'='*filled}{'.'*(25-filled)}] {percent:3d}%  {stage}"
        print(('\r'+line.ljust(65)) if self.live else line,
              end='' if self.live and percent < 100 else '\n', flush=True)


def text(v):
    return '' if v is None else str(v).strip()


def parse_date(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    y, m, d = map(int, re.split(r'[/\-]', text(v)))
    return jd.date(y, m, d).togregorian() if y < 1700 else date(y, m, d)


def qty(v):
    n = Decimal(text(v).replace(',', '').replace('٬', '') or '0')
    if not n.is_finite() or n != int(n):
        raise ValueError('تعداد باید عدد صحیح باشد')
    return int(n)


def build(src, dest, year, progress=lambda *_: None):
    progress(0, 'Opening input')
    if src.resolve() == dest.resolve():
        raise ValueError('مسیر خروجی نباید همان مسیر ورودی باشد')
    start = jd.date(year, 1, 1).togregorian()
    stop = jd.date(year + 1, 1, 1).togregorian()
    saturday = start - timedelta(days=(start.weekday() - 5) % 7)
    read = missing = used = 0
    products = set()
    weekly = defaultdict(lambda: [0, 0])
    monthly = defaultdict(lambda: [0, 0])
    book = load_workbook(src, read_only=True, data_only=True)
    try:
        for sheet in book:
            rows = sheet.values
            header = list(map(text, next(rows, ())))
            if all(f in header for f in FIELDS):
                break
        else:
            raise ValueError('برگی با شش ستون موردنیاز پیدا نشد')
        indices = [header.index(f) for f in FIELDS]
        for num, row in enumerate(rows, 2):
            code, name, raw, good, waste, center = (row[i] if i < len(row) else None for i in indices)
            if num == 2 or num % 256 == 0:
                step = min(28, 28*num//sheet.max_row) if sheet.max_row else 0
                progress(2+step, 'Reading production data')
            read += 1
            if not text(raw):
                missing += 1
                continue
            try:
                day = parse_date(raw)
                key = (text(center), text(code), text(name))
                products.add(key)
                if start <= day < stop:
                    # در سال کبیسه‌ای که از جمعه شروع شود، روز پایانی در ستون ۵۳ می‌آید.
                    week = min(53, 1 + (day - saturday).days // 7)
                    month = jd.date.fromgregorian(date=day).month
                    good_count, waste_count = qty(good), qty(waste)
                    for pair in (weekly[key, week], monthly[key, month]):
                        pair[0] += good_count
                        pair[1] += waste_count
                    used += 1
            except (ValueError, ArithmeticError) as e:
                raise ValueError(f'{sheet.title}، ردیف {num}: {e}') from e
    finally:
        book.close()

    progress(32, 'Loading report template')
    write_matrix(dest, year, products, weekly, monthly, progress)
    progress(100, 'Report saved')
    return read, used, missing, len(products), len({k[0] for k in products})


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('input', type=Path, nargs='?', default=Path('Matris.xlsx'))
    parser.add_argument('--year', type=int, default=jd.date.today().year)
    parser.add_argument('--output', type=Path)
    args = parser.parse_args()
    show_logo()
    path = args.output or args.input.with_name(f'weekly_monthly_{args.year}.xlsm')
    started = perf_counter()
    try:
        scanned, used, missing, product_rows, centers = build(args.input, path, args.year, ProgressBar())
    except (OSError, ValueError) as exc:
        parser.exit(1, f'\nReport not generated: {exc}\n')
    print(f'\nSUCCESS | Weekly report saved\n'
          f'Elapsed time           : {perf_counter() - started:,.2f} seconds\n'
          f'Input rows scanned     : {scanned:,}\n'
          f'Rows used for {args.year:<8} : {used:,}\n'
          f'Rows outside year      : {scanned - used - missing:,}\n'
          f'Rows without date      : {missing:,}\n'
          f'Work centers in report : {centers:,}\n'
          f'Product/center pairs   : {product_rows:,}\n'
          f'Output file            : {path.resolve()}')
