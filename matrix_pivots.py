"""Native Excel PivotTables and Office 2010 slicers. Only the final ZIP pass
adds Office extensions, which openpyxl otherwise drops on save."""
from collections import defaultdict
from pathlib import Path
from tempfile import TemporaryDirectory
from xml.etree import ElementTree as ET
from xml.sax.saxutils import quoteattr
from zipfile import ZIP_DEFLATED, ZipFile
from copy import copy

M = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
P = 'http://schemas.openxmlformats.org/package/2006/relationships'
CT = 'http://schemas.openxmlformats.org/package/2006/content-types'
X = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
SR = 'http://schemas.microsoft.com/office/2007/relationships/'
EXT_CACHE = '{725AE2AE-9491-48be-B2B4-4EB974FC3084}'
EXT_BOOK = '{BBE1A952-AA13-448e-AADC-164F8A28A991}'
EXT_SHEET = '{A8765BA9-456A-4dab-B4F3-ACF838C121DE}'

PRODUCT_HIDE_NO_DATA = (
    f'<extLst><x:ext xmlns:x="{M}" uri="{{470722E0-AACD-4C17-9CDC-17EF765DBC7E}}">'
    '<x15:slicerCacheHideItemsWithNoData xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"/>'
    '</x:ext></extLst>'
)

def ext(uri, body):
    return f'<extLst><ext uri="{uri}" xmlns:x14="{X}">{body}</ext></extLst>'

def rel(i, typ, target):
    return f'<Relationship Id="{i}" Type="{typ}" Target="{target}"/>'

def rels(body):
    return f'<Relationships xmlns="{P}">{body}</Relationships>'

def string_field(name, values):
    items = ''.join('<s v=' + quoteattr(v) + '/>' for v in values)
    return f'<cacheField name={quoteattr(name)}><sharedItems count="{len(values)}">{items}</sharedItems></cacheField>'

def drawing(names):
    shapes = []
    for idx, name in enumerate(names, 1):
        c = 4 if idx == 1 else 9
        def mark(tag, col, row):
            return f'<xdr:{tag}><xdr:col>{col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:{tag}>'
        shapes.append(f'''<xdr:twoCellAnchor editAs="oneCell">{mark('from',c,2)}{mark('to',c+(5 if idx==1 else 3),20)}
<mc:AlternateContent><mc:Choice Requires="a14"><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="{idx}" name="{name}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/drawing/2010/slicer"><sle:slicer name="{name}"/></a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice><mc:Fallback><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="{idx}" name="{name}"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp></mc:Fallback></mc:AlternateContent><xdr:clientData/></xdr:twoCellAnchor>''')
    return '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" xmlns:sle="http://schemas.microsoft.com/office/drawing/2010/slicer">'+''.join(shapes)+'</xdr:wsDr>'

def cache_rate_formulas(data, ws):
    """Store initial numeric results without replacing live workbook formulas."""
    import re
    from openpyxl.utils import get_column_letter
    values = {}
    end = ws.max_column
    for top in range(3, ws.max_row+1, 3):
        totals = [0, 0]
        for j in range(5, end+1):
            col = get_column_letter(j)
            if j == end:
                good, waste = totals
                for d in (0,1): values[f'{col}{top+d}'] = totals[d]
            else:
                good, waste = (ws.cell(top+d,j).value or 0 for d in (0,1))
                totals[0] += good; totals[1] += waste
            values[f'{col}{top+2}'] = waste/good if good else 0
    def fill(m):
        address=m[2].decode()
        return m[1]+str(values[address]).encode()+b'</v>'
    return re.sub(rb'(<c r="([A-Z]+[0-9]+)"[^>]*><f>[^<]*</f><v>)</v>',fill,data)


def emit(book, keys, series, year, dest, template_mode=False, progress=lambda *_: None):
    extra, types, bookrels, caches, slicerids, defined = {}, [], [], [], [], []
    def part(path, kind, data, office=False):
        prefix = 'application/vnd.ms-excel.' if office else 'application/vnd.openxmlformats-officedocument.spreadsheetml.'
        types.append(f'<Override PartName="/{path}" ContentType="{prefix}{kind}+xml"/>'); extra[path] = data
    dashboards = [book.create_sheet('پیوت '+title) for title in ('هفتگی','ماهانه')]
    for n,(ws,sums) in enumerate(zip(dashboards,series),1):
        progress(66 + 8*(n-1), f'Building pivot table {n}/2')
        weekly = n == 1; count = 53 if weekly else 12
        ref = book.worksheets[n-1] if template_mode else book[('هفتگی' if weekly else 'ماهانه')+' - سالم']
        first = 5 if template_mode else 4
        labels = [ref.cell(2,c).value for c in range(first,first+count)]
        source = book.create_sheet('PivotSource'+str(n)); source.sheet_state='hidden'
        fields = ['هفته' if weekly else 'ماه','محصول','مرکز کاری','سالم','ضایعات']; source.append(fields)
        product = lambda k: k[1]+' | '+k[2]
        lists = [labels, sorted({product(k) for k in keys}), sorted({k[0] for k in keys})]
        indexes = [{v:i for i,v in enumerate(vs)} for vs in lists]; records=[]; totals=defaultdict(lambda:[0,0])
        for key in keys:
            prod, center = product(key), key[0]
            for p,label in enumerate(labels,1):
                good,waste=sums.get((key,p),(0,0)); source.append((label,prod,center,good,waste))
                records.append(f'<r><x v="{p-1}"/><x v="{indexes[1][prod]}"/><x v="{indexes[2][center]}"/><n v="{good}"/><n v="{waste}"/></r>')
                totals[p][0]+=good; totals[p][1]+=waste
        if template_mode:
            ws.sheet_view.rightToLeft=True; ws['A1']=ws.title; ws.append([]);ws.append(fields[:1]+['جمع سالم','جمع ضایعات'])
            for p,label in enumerate(labels,1):ws.append([label]+totals[p])
            ws.append(['جمع کل']+[sum(a[i] for a in totals.values()) for i in (0,1)])
        measures=['جمع سالم','جمع ضایعات']
        sid=book.index(ws)+1; name=f'ProductionPivot{n}'; end=count+4
        fieldsxml=''.join(string_field(k,v) for k,v in zip(fields,lists))+''.join(f'<cacheField name="{f}"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="1"/></cacheField>' for f in fields[3:])
        source_ref = f'ref="A1:E{source.max_row}" sheet="{source.title}"'
        if template_mode:
            from openpyxl.worksheet.table import Table, TableStyleInfo
            table = Table(displayName=f'ProductionData{n}',ref=f'A1:E{source.max_row}')
            table.tableStyleInfo=TableStyleInfo(name='TableStyleMedium2',showRowStripes=True)
            source.add_table(table); source.sheet_state='visible'; source.sheet_view.rightToLeft=True
            source.freeze_panes='A2'
            for c in 'ABCDE': source.column_dimensions[c].width=32 if c=='B' else 18
            source_ref = f'name="{table.displayName}" sheet="{source.title}"'
        cache=f'<pivotCacheDefinition xmlns="{M}" xmlns:r="{R}" r:id="rId1" recordCount="{len(records)}" createdVersion="4" refreshedVersion="4" minRefreshableVersion="3"><cacheSource type="worksheet"><worksheetSource {source_ref}/></cacheSource><cacheFields count="5">{fieldsxml}</cacheFields>'+ext(EXT_CACHE,f'<x14:pivotCacheDefinition pivotCacheId="{n}"/>')+'</pivotCacheDefinition>'
        pc=f'xl/pivotCache/pivotCacheDefinition{n}.xml'; pt=f'xl/pivotTables/pivotTable{n}.xml'; sr=f'xl/worksheets/sheet{sid}.xml'
        part(pc,'pivotCacheDefinition',cache);part(f'xl/pivotCache/pivotCacheRecords{n}.xml','pivotCacheRecords',f'<pivotCacheRecords xmlns="{M}" count="{len(records)}">'+''.join(records)+'</pivotCacheRecords>')
        extra[f'xl/pivotCache/_rels/pivotCacheDefinition{n}.xml.rels']=rels(rel('rId1',R+'/pivotCacheRecords',f'pivotCacheRecords{n}.xml'))
        items=''.join(f'<item x="{j}"/>' for j in range(count)); rows=''.join(f'<i><x v="{j}"/></i>' for j in range(count)); measuresxml=''.join(f'<dataField name="{m}" fld="{j}" subtotal="sum" numFmtId="3"/>' for j,m in enumerate(measures,3))
        part(pt,'pivotTable',f'''<pivotTableDefinition xmlns="{M}" name="{name}" cacheId="{n}" dataCaption="مقادیر" grandTotalCaption="جمع کل" createdVersion="4" updatedVersion="4" minRefreshableVersion="3" useAutoFormatting="1"><location ref="A3:C{end}" firstHeaderRow="0" firstDataRow="1" firstDataCol="1"/><pivotFields count="5"><pivotField axis="axisRow" showAll="1" defaultSubtotal="0"><items count="{count}">{items}</items></pivotField><pivotField showAll="0"/><pivotField showAll="0"/><pivotField dataField="1" showAll="0"/><pivotField dataField="1" showAll="0"/></pivotFields><rowFields count="1"><field x="0"/></rowFields><rowItems count="{count+1}">{rows}<i t="grand"><x/></i></rowItems><colFields count="1"><field x="-2"/></colFields><colItems count="2"><i><x/></i><i i="1"><x/></i></colItems><dataFields count="2">{measuresxml}</dataFields><pivotTableStyleInfo name="PivotStyleMedium9" showRowHeaders="1" showColHeaders="1"/></pivotTableDefinition>''')
        extra[f'xl/pivotTables/_rels/pivotTable{n}.xml.rels']=rels(rel('rId1',R+'/pivotCacheDefinition',f'../pivotCache/pivotCacheDefinition{n}.xml'))
        bookrels.append(rel(f'pc{n}',R+'/pivotCacheDefinition',pc[3:]));caches.append(f'<pivotCache cacheId="{n}" r:id="pc{n}"/>')
        sheetslicers=[]; names=[]
        for j in (1,2):
            i=(n-1)*2+j; sname=f'Picker{i}'; cname=f'Slicer_{sname}'; names.append(sname)
            sheetslicers.append(f'<slicer name="{sname}" cache="{cname}" caption="{fields[j]}" rowHeight="210000" columnCount="1"/>')
            values=lists[j]; selected=''.join(f'<i x="{k}" s="1"/>' for k in range(len(values)))
            path=f'xl/slicerCaches/slicerCache{i}.xml';part(path,'slicerCache',f'<slicerCacheDefinition xmlns="{X}" name="{cname}" sourceName="{fields[j]}"><pivotTables><pivotTable tabId="{sid}" name="{name}"/></pivotTables><data><tabular pivotCacheId="{n}" showMissing="0"><items count="{len(values)}">{selected}</items></tabular></data>{PRODUCT_HIDE_NO_DATA if j == 1 else ""}</slicerCacheDefinition>',True)
            bookrels.append(rel(f'sc{i}',SR+'slicerCache',path[3:]));slicerids.append(f'<x14:slicerCache r:id="sc{i}"/>');defined.append(f'<definedName name="{cname}">#N/A</definedName>')
        part(f'xl/slicers/slicer{n}.xml','slicer',f'<slicers xmlns="{X}">'+''.join(sheetslicers)+'</slicers>',True)
        dp=f'xl/drawings/drawing{n}.xml';extra[dp]=drawing(names);types.append(f'<Override PartName="/{dp}" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>')
        if not template_mode:
            from pivot_layout import apply
            apply(book,ws,n,year,totals,lists,extra)
        extra[f'xl/worksheets/_rels/sheet{sid}.xml.rels']=rels(rel('pt',R+'/pivotTable',f'../pivotTables/pivotTable{n}.xml')+rel('dr',R+'/drawing',f'../drawings/drawing{n}.xml')+rel('sl',SR+'slicer',f'../slicers/slicer{n}.xml'))
    # The four template tabs have already been rendered. Attach extensions only
    # after saving: loading/saving the finished workbook with openpyxl loses slicers.
    if not template_mode:
        from openpyxl.worksheet.hyperlink import Hyperlink
        menu = book['راهنما']
        for ws in dashboards:
            row = menu.max_row + 1
            c = menu.cell(row,1,ws.title); c._style = menu.cell(row-1,1)._style
            c.hyperlink = Hyperlink(ref=c.coordinate,location=f"'{ws.title}'!A1",display=ws.title)
            period = 'هفتگی' if ws.title == 'پیوت هفتگی' else 'ماهانه'
            desc = menu.cell(row, 2, f'آمار {period} را بر اساس محصول و مرکز کاری فیلتر کنید.')
            desc._style = menu.cell(row-1,2)._style
            menu.row_dimensions[row].height = menu.row_dimensions[row-1].height
    macros = not template_mode and Path(dest).suffix.lower() == '.xlsm'
    if macros:
        assets = Path(__file__).resolve().parent / 'export'
        if len(book.worksheets) != 11:
            raise ValueError('ساختار شیت‌ها با پروژهٔ ماکرو مطابقت ندارد')
        all_products = 'همهٔ محصولات'
        book['PivotSource1']['G1'] = all_products
        book['PivotSource1']['G2'] = 'محصول انتخاب‌شده'
        from openpyxl import load_workbook
        from copy import copy
        model = load_workbook(assets / 'Export_Format.xlsx')
        cfg = book['PivotSource1']
        for i, page in enumerate(model.worksheets, 1):
            cfg.cell(2+i, 7, 'گزارش ' + ('هفتگی' if i == 1 else 'ماهانه'))
            for row in page.iter_rows(min_row=1,max_row=4,min_col=1,max_col=5):
                for col, cell in enumerate(row, 1):
                    target = cfg.cell(row[0].row + 6*(i-1), 10+col)
                    for attr in ('font','fill','alignment','border','number_format'):
                        setattr(target,attr,copy(getattr(cell,attr)))
                    width = next((d.width for d in page.column_dimensions.values()
                                  if d.min <= col <= d.max), page.sheet_format.defaultColWidth)
                    if width is not None:
                        cfg.column_dimensions[target.column_letter].width = width
        model.close()
        for i, ws in enumerate(dashboards, 1):
            ws['B3'] = all_products
            partname = f'xl/pivotTables/pivotTable{i}.xml'
            extra[partname] = extra[partname].replace('dataCaption="مقادیر"', f'dataCaption="{all_products}"')
        book.code_name = 'ThisWorkbook'
        for i, sheet in enumerate(book.worksheets, 1):
            sheet.sheet_properties.codeName = f'Sheet{i}'
        extra['xl/vbaProject.bin'] = (assets/'vbaProject.bin').read_bytes()
        bookrels.append(rel('vbaExport','http://schemas.microsoft.com/office/2006/relationships/vbaProject','vbaProject.bin'))
        types.append('<Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/>')
        button = (assets/'button.xml').read_bytes()
        for i in (1,2):
            partname = f'xl/drawings/drawing{i}.xml'
            extra[partname] = extra[partname].replace(b'</xdr:wsDr>',button+b'</xdr:wsDr>')
    rates = {f'xl/worksheets/sheet{book.index(ws)+1}.xml':ws for ws in book if not template_mode and ws.title.endswith(' - درصد ضایعات')}
    with TemporaryDirectory(dir=Path(dest).parent) as tmp:
        progress(84, 'Writing workbook')
        base=Path(tmp)/'base.xlsx'; out=Path(tmp)/'result.xlsx';book.save(base)
        with ZipFile(base) as zin, ZipFile(out,'w',ZIP_DEFLATED) as zout:
            files = zin.namelist()
            for i,file in enumerate(files):
                progress(91+7*i//len(files), 'Packaging workbook')
                data=zin.read(file)
                def insert(end,body):return data.replace(end.encode(),(body+end).encode())
                if file in rates:
                    data=cache_rate_formulas(data,rates[file])
                elif file=='[Content_Types].xml':
                    data=insert('</Types>',''.join(types))
                    if macros:
                        data=data.replace(b'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',b'application/vnd.ms-excel.sheet.macroEnabled.main+xml')
                elif file=='xl/_rels/workbook.xml.rels':data=insert('</Relationships>',''.join(bookrels))
                elif file=='xl/workbook.xml':
                    data=data.replace(b'<definedNames/>',b'<definedNames></definedNames>'); data=insert('</definedNames>',''.join(defined)); data=insert('</workbook>',f'<pivotCaches xmlns:r="{R}">'+''.join(caches)+'</pivotCaches>'+ext(EXT_BOOK,f'<x14:slicerCaches xmlns:r="{R}">'+''.join(slicerids)+'</x14:slicerCaches>'))
                elif file in {f'xl/worksheets/sheet{book.index(s)+1}.xml' for s in dashboards}:
                    data=insert('</worksheet>',f'<drawing xmlns:r="{R}" r:id="dr"/>'+ext(EXT_SHEET,f'<x14:slicerList xmlns:r="{R}"><x14:slicer r:id="sl"/></x14:slicerList>'))
                zout.writestr(file,data)
            for file,data in extra.items():zout.writestr(file,data)
        progress(99, 'Finalizing output')
        out.replace(dest)
