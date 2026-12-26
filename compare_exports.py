"""Offline diagnostic for two filled, synthetic spreadsheets. No cell values in output."""
import argparse
from collections import Counter, defaultdict
import datetime
from pathlib import Path
from xml.etree import ElementTree as ET
import print_styles

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula


def cell_ref(row,col):
    return get_column_letter(col)+str(row)


def typed(value):
    if isinstance(value,bool):return ('boolean',value)
    if isinstance(value,(int,float)):return ('number',value)
    if isinstance(value,(datetime.datetime,datetime.date,datetime.time)):return ('date',value)
    return ('text',value)


def typed_cell(cell):
    value=cell.value
    if cell.data_type=='f':
        if isinstance(value,ArrayFormula):
            return ('f','array',value.ref,value.text)
        if isinstance(value,DataTableFormula):
            return ('f','dataTable',tuple(dict(value).items()))
        return ('f',value)
    if cell.data_type=='e':
        return ('e',value)
    return typed(value)


def formula_results(path,book,features):
    formula_cells=defaultdict(set)
    for (index,feature,ref),value in features.items():
        if feature=='value' and value[0]=='f':
            formula_cells[index].add(ref)
    if not formula_cells:
        return
    cached=load_workbook(path,data_only=True,read_only=True,keep_links=False)
    try:
        for index,sheet in enumerate(book,1):
            refs=formula_cells.get(index)
            if not refs:
                continue
            for row in cached[sheet.title].iter_rows(max_row=sheet.max_row,max_col=sheet.max_column):
                for cell in row:
                    ref=getattr(cell,'coordinate',None)
                    if ref in refs and cell.value is not None:
                        yield (index,'formula_result',ref),typed_cell(cell)
    finally:
        cached.close()


def image_features(sheet):
    """Compare raster pictures loaded by openpyxl, not their metadata or contents in the report."""
    from hashlib import sha256
    from io import BytesIO
    for i,img in enumerate(sheet._images,1):
        from PIL import Image
        anchor=img.anchor
        def fields(obj,names):
            return tuple(getattr(obj,name,None) for name in names) if obj is not None else ()
        mark=lambda obj:fields(obj,('row','col','rowOff','colOff'))
        geometry=(type(anchor).__name__,mark(getattr(anchor,'_from',None)),mark(getattr(anchor,'to',None)),
                  fields(getattr(anchor,'pos',None),('x','y')),fields(getattr(anchor,'ext',None),('cx','cy')),
                  getattr(anchor,'editAs',None))
        with Image.open(BytesIO(img._data())) as im:
            if im.width*im.height>16000000:raise ValueError('Уменьшите изображения.')
            pixels=im.convert('RGBA')
            detail=(pixels.size,sha256(pixels.tobytes()).digest())
        ref='image-'+str(i)
        yield ('image_geometry',ref),geometry
        yield ('image_pixels',ref),detail


def cell_style(cell,shade):
    f=cell.font
    fill=cell.fill
    if hasattr(fill,'patternType') and fill.patternType is None:
        detail=(None,)
    elif hasattr(fill,'patternType'):
        detail=(fill.patternType,shade(fill.fgColor),shade(fill.bgColor) if fill.patternType!='solid' else None)
    else:
        detail=(fill.type,fill.degree,fill.left,fill.right,fill.top,fill.bottom,
                tuple((stop.position,shade(stop.color)) for stop in fill.stop))
    sides=[getattr(cell.border,k,None) for k in ('left','top','right','bottom','diagonal','start','end')]
    return {
        'font_color':shade(f.color,'#000000'),
        'font_decoration':(f.u,bool(f.strike),f.vertAlign),
        'fill':detail,
        'format':cell.number_format,
        'wrap':bool(cell.alignment.wrap_text),
        'alignment':tuple(getattr(cell.alignment,k) for k in ('horizontal','vertical','indent','textRotation','shrinkToFit')),
        'border':tuple(getattr(side,'style',None) for side in sides)+(bool(cell.border.diagonalUp),bool(cell.border.diagonalDown)),
        'border_color':tuple(shade(side.color,'#000000') if side is not None and side.style else None for side in sides),
    }


def xlsx(book):
    root=ET.fromstring(book.loaded_theme) if book.loaded_theme else None
    theme,theme_fonts=print_styles.theme_info(root)
    palette=tuple(print_styles.rgb(x) for x in book._colors) if book._colors else print_styles.PALETTE
    def shade(value,default=None):
        return print_styles.color(value.to_tree() if value is not None else None,palette,theme,default)
    for index,sheet in enumerate(book,1):
        for (feature,ref),value in image_features(sheet):yield (index,feature,ref),value
        for size in sheet.column_dimensions.values():
            size.reindex()
            for col in range(size.min,size.max+1):
                yield (index,'column',get_column_letter(col)),(size.width,bool(size.hidden))
        for row,size in sheet.row_dimensions.items():
            yield (index,'row',str(row)),(size.height,bool(size.hidden))
        for key in ('baseColWidth','defaultColWidth','defaultRowHeight','zeroHeight'):
            yield (index,'sheet_format.'+key,''),getattr(sheet.sheet_format,key)
        for area in sheet.merged_cells.ranges:
            yield (index,'merge',cell_ref(area.min_row,area.min_col)),(area.max_row,area.max_col)
        for key in ('print_title_rows','print_title_cols','print_area'):
            yield (index,key,''),str(getattr(sheet,key))
        for key in ('orientation','paperSize','scale','fitToHeight','fitToWidth'):
            yield (index,key,''),getattr(sheet.page_setup,key)
        yield (index,'fitToPage',''),sheet.sheet_properties.pageSetUpPr.fitToPage if sheet.sheet_properties.pageSetUpPr else None
        for key in ('left','right','top','bottom','header','footer'):
            yield (index,'margin.'+key,''),getattr(sheet.page_margins,key)
        for key in ('horizontalCentered','verticalCentered','headings','gridLines'):
            yield (index,'print_options.'+key,''),bool(getattr(sheet.print_options,key))
        for key in ('oddHeader','oddFooter','evenHeader','evenFooter','firstHeader','firstFooter'):
            yield (index,'page_text.'+key,''),str(getattr(sheet,key))
        for key in ('differentOddEven','differentFirst','scaleWithDoc','alignWithMargins'):
            default=key in ('scaleWithDoc','alignWithMargins')
            value=getattr(sheet.HeaderFooter,key)
            yield (index,'page_text.'+key,''),default if value is None else value
        for key in ('row_breaks','col_breaks'):
            yield (index,key,''),tuple((b.id,b.min,b.max) for b in getattr(sheet,key).brk)
        if sheet.max_row*sheet.max_column>2000000:raise ValueError('Уменьшите диапазон таблицы.')
        for cell in sheet._cells.values():
            addr=cell.coordinate
            if cell.value is None:
                if cell.has_style:
                    style=cell_style(cell,shade)
                    if style['fill']!=(None,) or any(style['border'][:-2]):
                        yield (index,'blank_layout',addr),tuple(style[k] for k in ('fill','border','border_color'))
                continue
            yield (index,'value',addr),typed_cell(cell)
            f=cell.font
            yield (index,'font',addr),(theme_fonts.get(f.scheme,f.name),f.sz,bool(f.b),bool(f.i))
            for key,detail in cell_style(cell,shade).items():
                yield (index,key,addr),detail


def xls(book):
    import xlrd
    for index,sheet in enumerate(book.sheets(),1):
        for col,size in sheet.colinfo_map.items():
            yield (index,'column',get_column_letter(col+1)),(size.width/256,bool(size.hidden))
        for row,size in sheet.rowinfo_map.items():
            yield (index,'row',str(row+1)),(size.height/20,bool(size.hidden))
        for r1,r2,c1,c2 in sheet.merged_cells:
            yield (index,'merge',cell_ref(r1+1,c1+1)),(r2,c2)
        for row in range(sheet.nrows):
            for col,cell in enumerate(sheet.row(row)):
                if cell.ctype in (xlrd.XL_CELL_EMPTY,xlrd.XL_CELL_BLANK):continue
                addr=cell_ref(row+1,col+1)
                v=cell.value
                if cell.ctype==xlrd.XL_CELL_DATE:v=xlrd.xldate_as_datetime(v,book.datemode)
                if cell.ctype==xlrd.XL_CELL_BOOLEAN:v=bool(v)
                value=('e',xlrd.error_text_from_code.get(v,v)) if cell.ctype==xlrd.XL_CELL_ERROR else typed(v)
                yield (index,'value',addr),value
                xf=book.xf_list[cell.xf_index]
                f=book.font_list[xf.font_index]
                yield (index,'font',addr),(f.name,f.height/20,bool(f.bold or f.weight>=700),bool(f.italic))
                yield (index,'format',addr),book.format_map[xf.format_key].format_str
                yield (index,'wrap',addr),bool(xf.alignment.text_wrapped)


def read(path):
    if path.suffix.lower()=='.xls':
        import xlrd
        book=xlrd.open_workbook(str(path),formatting_info=True,ragged_rows=True)
        return book.sheet_names(),dict(xls(book))
    from importlib.util import find_spec
    from zipfile import ZipFile
    import warnings
    with ZipFile(path) as z:
        if any(name.startswith('xl/media/') for name in z.namelist()) and find_spec('PIL') is None:
            raise ValueError('Для сравнения изображений нужен Pillow.')
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter('always')
        book=load_workbook(path,keep_links=False)
    if any('drawing' in str(w.message).lower() or 'image' in str(w.message).lower() for w in caught):
        raise ValueError('В книге есть неподдерживаемые изображения или рисунки.')
    features=dict(xlsx(book))
    features.update(formula_results(path,book,features))
    return book.sheetnames,features


def compare(left,right,legacy=False):
    """Report changed coordinates, never the contents or paths."""
    names_a,a=left
    names_b,b=right
    if names_a!=names_b:yield (0,'sheets','')
    common={'column','row','merge','value','font','format','wrap'}
    missing=object()
    for key in sorted(a.keys()|b.keys()):
        index,feature,ref=key
        if legacy and feature not in common:continue
        left_value=a.get(key,missing)
        right_value=b.get(key,missing)
        if legacy and feature=='value':
            result_key=(index,'formula_result',ref)
            left_value=a.get(result_key,left_value)
            right_value=b.get(result_key,right_value)
        if left_value!=right_value:yield key


def main():
    parser=argparse.ArgumentParser(description='Сравнение двух таблиц XLS/XLSX или двух PDF на вымышленных данных.')
    parser.add_argument('reference',type=Path)
    parser.add_argument('actual',type=Path)
    args=parser.parse_args()
    extensions={p.suffix.lower() for p in (args.reference,args.actual)}
    if extensions=={'.pdf'}:
        from compare_pdf import compare as compare_pages, DPI
        try:
            changes=list(compare_pages(args.reference,args.actual))
        except Exception:
            parser.error('Проверьте PDF, ограничения на размер и установку PyMuPDF и Pillow.')
        print(f'PDF: растровая сверка при {DPI} DPI. Координаты в пикселях от левого верхнего угла.')
        for page,feature,coords in changes[:50]:
            label=f'Страница {page}' if page else 'Документ'
            print(label,feature,*coords)
        print('Расхождений по проверенным свойствам',len(changes),dict(Counter(kind for _,kind,_ in changes)))
        return int(bool(changes))
    if not extensions<={'.xls','.xlsx'}:
        parser.error('Выберите два файла PDF или два файла XLS/XLSX.')
    legacy=any(p.suffix.lower()=='.xls' for p in (args.reference,args.actual))
    try:
        changes=list(compare(read(args.reference),read(args.actual),legacy))
    except Exception:
        parser.error('Проверьте доступность и формат таблиц, установку openpyxl, xlrd для XLS и Pillow для растровых изображений.')
    if legacy:print('XLS: только листы, размеры, объединения, значения, основные свойства шрифтов, числовые форматы и переносы.')
    for sheet,feature,addr in changes[:50]:
        print('Лист',sheet,feature,addr)
    print('Расхождений по проверенным свойствам',len(changes),dict(Counter(k[1] for k in changes)))
    return int(bool(changes))


if __name__=='__main__':raise SystemExit(main())
