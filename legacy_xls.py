"""Read-only BIFF8 print-layout import.

The original compound file is never executed, opened by Office or served back
from the application. We build a new XLSX from bounded, plain cells and style
records, then run it through the ordinary template validator.
"""
from datetime import datetime
from io import BytesIO, StringIO
from importlib.util import find_spec
from struct import unpack_from
import math
import zipfile

SIGNATURE=b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1'
DEPENDENCIES='Для загрузки XLS установите: python -m pip install -r requirements-xls.txt'
ALLOWED_STREAMS={'Workbook','Book','\x01CompObj','\x01Ole','\x05SummaryInformation','\x05DocumentSummaryInformation'}
# Formula, shared/array/table formula and the older Formula identifiers.
FORMULAS={0x0006,0x0206,0x0406,0x04bc,0x0221,0x0236,0x0036}
# Object, drawing-associated text, image, comment, external name, hyperlink,
# conditional formatting, data validation and pivot-table source records.
UNSUPPORTED={0x005d,0x01b6,0x007f,0x001c,0x0023,0x01b8,0x01b0,0x01b1,0x01b2,0x01be,0x00b0,0x00d5}

def available():
    return find_spec('xlrd') is not None and find_spec('openpyxl') is not None

def require(condition,message):
    if not condition:raise ValueError(message)

def inspect_stream(raw, compdoc):
    cd=compdoc.CompDoc(raw,logfile=StringIO())
    require(all(x.etype in (0,5) or x.etype==2 and x.name in ALLOWED_STREAMS for x in cd.dirlist),
            'XLS содержит макросы, вложения или неподдерживаемые потоки.')
    stream=cd.get_named_stream('Workbook') or cd.get_named_stream('Book')
    require(stream and len(stream)<=700000,'Не найден допустимый поток книги XLS.')
    # Read record boundaries, not byte patterns in cached strings. xlrd itself
    # exposes only cached cell results for formula records.
    pos=0;substream=None;seen=[];orientation='portrait';setup=None;row_breaks=[];sheet_offset=None
    margins={};fit=False
    while pos<len(stream):
        if substream is None and len(seen)==2 and not any(stream[pos:]):break
        require(pos+4<=len(stream),'Повреждён заголовок записи XLS.')
        code,size=unpack_from('<HH',stream,pos)
        require(pos+4+size<=len(stream),'Повреждена запись XLS.')
        payload=stream[pos+4:pos+4+size]
        offset=pos
        pos+=4+size
        if code==0x0809:
            require(substream is None and size>=4,'Неверная структура XLS.')
            version,substream=unpack_from('<HH',payload)
            require(version==0x0600,'Поддерживается Excel 97–2003 (BIFF8).')
            seen.append(substream)
            require(seen in ([5],[5,16]),'XLS должен содержать один обычный лист.')
            if substream==16:require(offset==sheet_offset,'Неверный указатель листа XLS.')
        elif code==0x000a:
            require(substream is not None and not size,'Неверное окончание листа XLS.')
            substream=None
        else:
            require(substream is not None,'Неверная структура XLS.')
            # LibreOffice writes a literal boolean cell as a FORMULA with a
            # two-byte PtgBool token. Accept only that exact constant and verify
            # the cached value; no calculation or reference is interpreted.
            literal_bool=(code==0x0006 and size==24 and payload[20:23]==b'\x02\x00\x1d'
                          and payload[23] in (0,1) and payload[6:14]==bytes((1,0,payload[23],0,0,0,255,255)))
            require(code not in FORMULAS or literal_bool,'В XLS найдена формула Excel. Замените её полем из словаря или постоянным значением.')
            require(code!=0x002f,'Зашифрованные XLS не поддерживаются.')
            require(code not in UNSUPPORTED,'XLS содержит объект, внешнюю ссылку или неподдерживаемую разметку.')
            if code==0x0085:
                require(substream==5 and sheet_offset is None and size>=8 and payload[4:6]==b'\x00\x00','XLS должен содержать один видимый обычный лист.')
                sheet_offset=unpack_from('<I',payload)[0]
            if code==0x01ae:
                require(size==4 and payload[2:4]==b'\x01\x04','Внешние книги и надстройки XLS не поддерживаются.')
            if substream==16:
                if code==0x00a1:
                    require(size>=34,'Неверные настройки печати XLS.')
                    paper,scale,_,width,height,flags=unpack_from('<6H',payload)
                    orientation='portrait' if flags&(2|4|64) else 'landscape'
                    setup=(paper,scale,width,height,flags)
                    margins.update(zip(('header','footer'),unpack_from('<2d',payload,16)))
                if code in (0x26,0x27,0x28,0x29):
                    require(size==8,'Неверное поле печати XLS.')
                    margins[('left','right','top','bottom')[code-0x26]]=unpack_from('<d',payload)[0]
                if code==0x0081 and size>=2:
                    fit=bool(unpack_from('<H',payload)[0]&0x100)
                if code==0x001b:
                    require(size>=2,'Неверный разрыв страницы XLS.')
                    count=unpack_from('<H',payload)[0]
                    require(size==2+count*6,'Неверные разрывы страниц XLS.')
                    row_breaks.extend(unpack_from('<H',payload,2+6*i)[0] for i in range(count))
    require(seen==[5,16] and substream is None,'Не завершена книга XLS.')
    return orientation,setup,margins,fit,row_breaks

def normalize(raw,max_rows=400,max_cols=64):
    if not available():raise ValueError(DEPENDENCIES)
    import xlrd
    from xlrd import compdoc
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.pagebreak import Break
    require(raw.startswith(SIGNATURE),'Не распознан файл Excel 97–2003.')
    orientation,setup,margins,fit,row_breaks=inspect_stream(raw,compdoc)
    source=xlrd.open_workbook(file_contents=raw,formatting_info=True,ragged_rows=True,logfile=StringIO())
    require(source.biff_version==80 and source.nsheets==1,'Поддерживается один лист Excel 97–2003.')
    sh=source.sheet_by_index(0)
    require(not sh.visibility and 0<sh.nrows<=max_rows and 0<sh.ncols<=max_cols,
            'XLS: один видимый лист, до 400 строк и 64 столбцов.')
    require(not any(x.hidden for i,x in sh.rowinfo_map.items() if i<sh.nrows)
            and not any(x.hidden for i,x in sh.colinfo_map.items() if i<sh.ncols),'Скрытые строки и столбцы XLS не поддерживаются.')
    require(all(0<=r1<r2<=max_rows and 0<=c1<c2<=max_cols for r1,r2,c1,c2 in sh.merged_cells),
            'Объединение выходит за границы допустимого макета XLS.')
    require(not any(sh.rich_text_runlist_map.values()),'XLS содержит смешанное оформление внутри ячейки. Используйте один шрифт на ячейку.')
    result=Workbook();dest=result.active;dest.title=sh.name
    result.properties.creator='ESKA'
    result.properties.created=result.properties.modified=datetime(2000,1,1)
    def color(index):
        v=source.colour_map.get(index)
        return 'FF'+''.join(f'{x:02X}' for x in v) if v else None
    border_styles=(None,'thin','medium','dashed','dotted','thick','double','hair','mediumDashed',
                   'dashDot','mediumDashDot','dashDotDot','mediumDashDotDot','slantDashDot')
    patterns=(None,'solid','mediumGray','darkGray','lightGray','darkHorizontal','darkVertical','darkDown','darkUp','darkGrid',
              'darkTrellis','lightHorizontal','lightVertical','lightDown','lightUp','lightGrid','lightTrellis','gray125','gray0625')
    styles={}
    def style(idx):
        if idx in styles:return styles[idx]
        xf=source.xf_list[idx];f=source.font_list[xf.font_index]
        font=Font(name=f.name,size=f.height/20,bold=bool(f.bold or f.weight>=700),italic=bool(f.italic),
                  strike=bool(f.struck_out),color=color(f.colour_index),
                  underline={1:'single',2:'double',33:'singleAccounting',34:'doubleAccounting'}.get(f.underline_type),
                  vertAlign={1:'superscript',2:'subscript'}.get(f.escapement))
        bg=xf.background
        fill=PatternFill(patternType=patterns[bg.fill_pattern],fgColor=color(bg.pattern_colour_index) or 'FF000000',
                         bgColor=color(bg.background_colour_index) or 'FFFFFFFF')
        b=xf.border
        def side(key):
            index=getattr(b,key+'_line_style')
            return Side(style=border_styles[index],color=color(getattr(b,key+'_colour_index')))
        border=Border(left=side('left'),right=side('right'),top=side('top'),bottom=side('bottom'),
                      diagonal=side('diag'),diagonalUp=bool(b.diag_up),diagonalDown=bool(b.diag_down))
        a=xf.alignment
        alignment=Alignment(horizontal=('general','left','center','right','fill','justify','centerContinuous','distributed')[a.hor_align],
                            vertical=('top','center','bottom','justify','distributed')[a.vert_align],
                            textRotation=a.rotation,wrapText=bool(a.text_wrapped),shrinkToFit=bool(a.shrink_to_fit),
                            indent=a.indent_level,readingOrder=a.text_direction)
        styles[idx]=(font,fill,border,alignment,source.format_map[xf.format_key].format_str)
        return styles[idx]
    for i in range(sh.ncols):
        col=sh.colinfo_map.get(i)
        width=col.width/256 if col else sh.standardwidth/256 if sh.standardwidth else sh.defcolwidth or 12
        dest.column_dimensions[get_column_letter(i+1)].width=min(130,max(1,width))
    for r in range(sh.nrows):
        ri=sh.rowinfo_map.get(r)
        height=ri.height/20 if ri and ri.height else (sh.default_row_height or 400)/20
        dest.row_dimensions[r+1].height=min(408,max(1,height))
        for col,old in enumerate(sh.row(r)):
            if old.ctype==xlrd.XL_CELL_EMPTY:continue
            require(old.ctype!=xlrd.XL_CELL_ERROR,'В XLS есть ошибочное значение ячейки.')
            cell=dest.cell(r+1,col+1)
            if old.ctype==xlrd.XL_CELL_TEXT:
                require(len(old.value)<=6000,'Уменьшите длинный текст ячейки XLS.')
                cell.value=old.value;cell.data_type='s'
            elif old.ctype==xlrd.XL_CELL_DATE:
                # Preserve the original serial (including time-only fractions).
                # Translate actual dates from the alternate 1904 calendar.
                require(math.isfinite(old.value),'Некорректная дата в XLS.')
                cell.value=old.value+(1462 if source.datemode and old.value>=1 else 0)
            elif old.ctype==xlrd.XL_CELL_NUMBER:
                require(math.isfinite(old.value),'Некорректное число в XLS.')
                cell.value=old.value
            elif old.ctype==xlrd.XL_CELL_BOOLEAN:
                cell.value=bool(old.value)
            elif old.ctype!=xlrd.XL_CELL_BLANK:
                raise ValueError('Неподдерживаемый тип ячейки XLS.')
            cell.font,cell.fill,cell.border,cell.alignment,cell.number_format=style(old.xf_index)
    for r1,r2,c1,c2 in sh.merged_cells:
        dest.merge_cells(start_row=r1+1,start_column=c1+1,end_row=r2,end_column=c2)
    dest.page_setup.orientation=orientation
    # We retain the source print settings in the normalized editable file.
    # ESKA's actual filled export uses its own A4 fit-to-width policy.
    if setup:
        paper,scale,width,height,flags=setup
        if not flags&4:
            if 1<=paper<=118:dest.page_setup.paperSize=paper
            if 10<=scale<=400:dest.page_setup.scale=scale
        dest.page_setup.fitToWidth=width;dest.page_setup.fitToHeight=height
        dest.sheet_properties.pageSetUpPr.fitToPage=fit
    for key,v in margins.items():
        require(math.isfinite(v) and 0<=v<49,'Некорректное поле печати XLS.')
        setattr(dest.page_margins,key,v)
    for cut in row_breaks:
        if 0<cut<sh.nrows:dest.row_breaks.append(Break(id=cut))
    # xlrd resolves local built-in print names; don't transfer arbitrary named
    # formulas. LibreOffice can emit a duplicate _xlnm version of a print name.
    print_names={}
    for name in source.name_obj_list:
        key=name.name.removeprefix('_xlnm.')
        require(key in ('Print_Area','Print_Titles') and not (name.macro or name.func or name.vbasic or name.any_external)
                and name.result and name.result.value,'XLS содержит неподдерживаемое именованное выражение.')
        refs=tuple(tuple(ref.coords) for ref in name.result.value)
        require(not any(ref[0:2]!=(0,1) for ref in refs),'Внешние ссылки в области печати XLS.')
        if key in print_names:require(print_names[key]==refs,'Несогласованная область печати XLS.')
        print_names[key]=refs
    if 'Print_Area' in print_names:
        refs=print_names['Print_Area']
        require(len(refs)==1,'Поддерживается одна область печати XLS.')
        _,_,r1,r2,c1,c2=refs[0]
        require(0<=r1<r2<=max_rows and 0<=c1<c2<=max_cols,'Область печати XLS вне допустимого макета.')
        dest.print_area=f'{get_column_letter(c1+1)}{r1+1}:{get_column_letter(c2)}{r2}'
    for _,_,r1,r2,c1,c2 in print_names.get('Print_Titles',()):
        require(c1==0 and c2==256 and 0<=r1<r2<=max_rows,'Поддерживаются только повторяемые строки заголовка XLS.')
        require(not dest.print_title_rows,'Поддерживается один повторяемый диапазон строк XLS.')
        dest.print_title_rows=f'{r1+1}:{r2}'
    buf=BytesIO();result.save(buf)
    # openpyxl sets modified to now and ZIP members have current timestamps.
    # Normalize both so uploading the same XLS twice is a true no-op.
    out=BytesIO()
    with zipfile.ZipFile(buf) as src,zipfile.ZipFile(out,'w',zipfile.ZIP_DEFLATED) as dst:
        for path in sorted(src.namelist()):
            data=src.read(path)
            if path=='docProps/core.xml':
                # No use by the template engine; preserve valid standard core
                # metadata via the original strings rather than namespace rewrite.
                import re
                data=re.sub(rb'(<dcterms:(?:created|modified)[^>]*>)[^<]*(</dcterms:(?:created|modified)>)',rb'\g<1>2000-01-01T00:00:00Z\g<2>',data)
            info=zipfile.ZipInfo(path,(2000,1,1,0,0,0));info.compress_type=zipfile.ZIP_DEFLATED
            dst.writestr(info,data)
    require(len(out.getvalue())<=700000,'Нормализованный XLSX превышает 700 КБ.')
    return out.getvalue()
