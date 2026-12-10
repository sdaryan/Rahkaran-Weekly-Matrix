"""Create fictional input without replacing a user's existing workbook."""
from pathlib import Path
from openpyxl import Workbook

if __name__ == '__main__':
    path = Path(__file__).with_name('demo.xlsx')
    book = Workbook()
    for row in [('کد کالا','نام کالا','تاریخ شروع','سالم','ضایعات','مرکز کاری'),
                ('001','محصول الف','1405/01/01',100,5,'مرکز الف'),
                ('001','محصول الف','1405/02/08',50,1,'مرکز الف'),
                ('002','محصول ب','1405/01/04',50,4,'مرکز ب')]:
        book.active.append(row)
    with path.open('xb') as output:
        book.save(output)
    print(path)
