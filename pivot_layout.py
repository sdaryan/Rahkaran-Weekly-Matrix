"""Transfer the uploaded pivot presentation, remapping workbook-local style IDs."""
import re
from copy import copy
from pathlib import Path
from zipfile import ZipFile
from openpyxl import load_workbook
from openpyxl.cell import MergedCell

TEMPLATE = Path(__file__).resolve().parent/'template'/'Production_Pivot_Template.xlsx'


def apply(book, ws, n, year, totals, lists, extra):
    # Only the layout is read here. Slicer XML is taken from the original ZIP.
    import warnings
    with warnings.catch_warnings():
        warnings.filterwarnings('ignore', message=r'^Slicer List extension is not supported and will be removed$', category=UserWarning, module=r'^openpyxl\.worksheet\._reader$')
        original = load_workbook(TEMPLATE)
    src = original[ws.title]
    for name in ('sheet_format','views','page_margins','page_setup','print_options','sheet_properties'):
        setattr(ws,name,copy(getattr(src,name)))
    def style(a,b):
        for name in ('font','alignment','number_format','border','fill','protection'):
            setattr(b,name,copy(getattr(a,name)))
    for attr in ('column_dimensions','row_dimensions'):
        for k,d in getattr(src,attr).items():
            dim=copy(d);dim.parent=ws;dim._style=None;getattr(ws,attr)[k]=dim
            if d.has_style:style(d,dim)
    for rg in src.merged_cells.ranges:ws.merge_cells(str(rg))
    for row in src.iter_rows():
        for c in row:
            dest=ws[c.coordinate];style(c,dest)
            if not isinstance(dest,MergedCell):dest.value=c.value
    ws['A1']=src['A1'].value.replace('قالب',str(year))
    for i,label in enumerate(lists[0],1):
        ws.cell(i+4,1,label)
        for j,val in enumerate(totals[i],2):ws.cell(i+4,j,val)
    for j in range(2):ws.cell(src.max_row,j+2,sum(v[j] for v in totals.values()))
    for row in range(5,src.max_row+1):
        good, waste = (ws.cell(row,j).value for j in (2,3))
        ws.cell(row,4,good+waste)
        ws.cell(row,5,waste/good if good else 0).number_format='0.00%'
    with ZipFile(TEMPLATE) as z:
        for p in [f'xl/drawings/drawing{n}.xml',f'xl/slicers/slicer{n}.xml']:
            extra[p]=z.read(p)
        p=f'xl/pivotTables/pivotTable{n}.xml';xml=z.read(p).decode()
        # Physical records have five columns. Calculated fields live only in the cache definition.
        cp=f'xl/pivotCache/pivotCacheDefinition{n}.xml'
        formulas=re.findall(r'<cacheField\b[^>]*databaseField="0"[^>]*/>',z.read(cp).decode())
        if len(formulas)!=2:raise ValueError('دو فیلد محاسباتی در قالب پیوت پیدا نشد')
        extra[cp]=extra[cp].replace('<cacheFields count="5">','<cacheFields count="7">').replace('</cacheFields>',''.join(formulas)+'</cacheFields>')
    xml=re.sub(r'cacheId="\d+"',f'cacheId="{n}"',xml,count=1)
    def dxf(m):
        idx=book._differential_styles.add(copy(original._differential_styles[int(m[1])]))
        return f'dxfId="{idx}"'
    xml=re.sub(r'dxfId="(\d+)"',dxf,xml)
    sizes=iter(map(len,lists[1:]))
    def items(m):
        size=next(sizes); entries=''.join(f'<item x="{i}"/>' for i in range(size))
        return f'<pivotField showAll="0"><items count="{size+1}">{entries}<item t="default"/></items></pivotField>'
    xml,k=re.subn(r'<pivotField showAll="0"><items.*?</items></pivotField>',items,xml)
    if k!=2:raise ValueError('ساختار فیلدهای قالب پیوت تغییر کرده است')
    extra[p]=xml
