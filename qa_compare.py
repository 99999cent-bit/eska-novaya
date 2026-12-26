"""Check the offline comparison tool with two artificial books and optional XLS."""
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Border, Font, PatternFill, Side
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula
from openpyxl.worksheet.pagebreak import Break

from compare_exports import read, compare


def test_formulas(folder):
    from xml.etree import ElementTree as ET
    from zipfile import ZipFile

    original=folder/'formula-original.xlsx'
    book=Workbook()
    sheet=book.active
    sheet['A1']='=1+1'
    sheet['A2']='=1=2'
    sheet['A3']='="SYNTHETIC-PRIVATE"'
    sheet['A4']='=1/0'
    sheet['B1']=ArrayFormula('B1:B2','=A1:A2*2')
    sheet['C1']=DataTableFormula('C1:C2',r1='D1')
    book.save(original)
    assert not list(compare(read(original),read(original)))
    ns='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
    sheet_path='xl/worksheets/sheet1.xml'

    def cached(name,results):
        destination=folder/(name+'.xlsx')
        with ZipFile(original) as source,ZipFile(destination,'w') as target:
            for entry in source.namelist():
                data=source.read(entry)
                if entry==sheet_path:
                    root=ET.fromstring(data)
                    for cell in root.iter(ns+'c'):
                        value=results.get(cell.attrib['r'])
                        if value:
                            cell.attrib['t'],cell.find(ns+'v').text=value
                    data=ET.tostring(root)
                target.writestr(entry,data)
        return destination

    values={'A1':('n','2'),'A2':('b','0'),'A3':('str','SYNTHETIC-PRIVATE'),'A4':('e','#DIV/0!')}
    filled=cached('formula-saved',values)
    changed=cached('formula-changed',values|{'A1':('n','0'),'A2':('n','0'),'A3':('str','DIFFERENT-PRIVATE'),
                                             'A4':('str','#DIV/0!')})
    expected=[(1,'formula_result',f'A{i}') for i in range(1,5)]
    assert list(compare(read(original),read(filled)))==expected
    assert list(compare(read(filled),read(changed)))==expected
    assert not list(compare(read(filled),read(filled)))
    assert read(filled)[1][1,'formula_result','A2']==('boolean',False)
    book.active['B1']=ArrayFormula('B1:B3','=A1:A3*2')
    book.active['C1']=DataTableFormula('C1:C2',r1='D2')
    altered=folder/'formula-metadata.xlsx'
    book.save(altered)
    assert list(compare(read(original),read(altered)))==[(1,'value','B1'),(1,'value','C1')]
    result=subprocess.run([sys.executable,str(Path(__file__).with_name('compare_exports.py')),
                           str(filled),str(changed)],capture_output=True,text=True,check=False)
    assert result.returncode==1 and 'formula_result A3' in result.stdout
    assert all(value not in result.stdout+result.stderr for value in ('PRIVATE','#DIV/0!',str(folder)))
    print('PASS: cached numbers, booleans, text, errors and missing results, array/data-table metadata and redacted report.')


def test_pdf(folder):
    import fitz
    from compare_pdf import compare as compare_pages

    def pdf(name, *, label='SYNTHETIC-PRIVATE-TEXT', shift=0, color=(0, 0, 0),
            pages=2, rotation=0, title='SYNTHETIC-PRIVATE-TITLE', password=False, width=595):
        path=folder/(name+'.pdf')
        with fitz.open() as doc:
            for number in range(pages):
                page=doc.new_page(width=width,height=842)
                page.insert_text((50+shift,70),f'{label} {number+1}')
                page.draw_rect((60,100,100,125),color=color,fill=color)
                page.set_rotation(rotation if number==0 else 0)
            doc.set_metadata({'title':title})
            options={'encryption':fitz.PDF_ENCRYPT_AES_256,'user_pw':'test','owner_pw':'owner'}
            doc.save(path,**(options if password else {}))
        return path

    base=pdf('synthetic-reference')
    assert not list(compare_pages(base,pdf('same-pages',title='Changed document metadata')))
    diff=list(compare_pages(base,pdf('text-changed',label='NEW-PRIVATE-TEXT')))
    assert (1,'text',()) in diff and any(x[:2]==(1,'raster_pixels') for x in diff)
    diff=list(compare_pages(base,pdf('moved',shift=5)))
    assert (1,'text_geometry',()) in diff and (1,'text',()) not in diff
    diff=list(compare_pages(base,pdf('pixel-only',color=(1,0,0))))
    assert {x[1] for x in diff}=={'raster_pixels'}
    assert all(110<=x[2][0]<130 and 190<=x[2][1]<210 for x in diff)
    diff=list(compare_pages(base,pdf('lost-page',pages=1,rotation=90)))
    assert (0,'page_count',(2,1)) in diff and (2,'missing_page',()) in diff
    assert (1,'page_geometry',()) in diff and (1,'raster_size',()) in diff
    assert (3,'extra_page',()) in list(compare_pages(base,pdf('more-pages',pages=3)))
    reversed_pdf=folder/'reversed.pdf'
    with fitz.open(base) as doc:
        doc.select([1,0])
        doc.save(reversed_pdf)
    reordered=list(compare_pages(base,reversed_pdf))
    assert {page for page,kind,_ in reordered if kind=='text'}=={1,2}
    assert not any(kind in ('page_count','page_geometry') for _,kind,_ in reordered)
    tool=Path(__file__).with_name('compare_exports.py')
    def cli(right,code):
        result=subprocess.run([sys.executable,str(tool),str(base),str(right)],capture_output=True,text=True)
        assert result.returncode==code,result.stderr
        log=result.stdout+result.stderr
        assert 'PRIVATE' not in log and str(folder) not in log and base.name not in log
        return result.stdout
    assert '0' in cli(base,0)
    assert 'raster_pixels' in cli(pdf('changed-art',color=(0,0,1)),1)
    cli(pdf('password-test',password=True),2)
    cli(pdf('wide-page',width=5000),2)
    cli(folder/'unknown.pdf',2)
    cli(folder/'first.xlsx',2)
    print('PASS: two PDF pages, pagination, rotation, text offsets, pixel bounds, metadata and private content omitted.')


def test_print_exports(folder):
    """Compare actual filled order exports rendered by the local print path."""
    import fitz
    import server
    from order_print import order_workbook
    from print_packet import available, pdf
    from compare_pdf import compare as compare_pages
    goods=dict(product=1,name='Synthetic product',sku='DEMO',unit='шт',
               qty=1250,price=4000,discount=0,total=5000)
    order=dict(id=1,num=1,kind='order',items=[goods]*60,total=300000,
               organization='Synthetic organization',date='2026-12-26T10:00',
               address='Synthetic address',warehouse='Demo',vat_mode='without')
    source=folder/'order-original.xlsx'
    source.write_bytes(order_workbook(order,'Synthetic customer',server.workbook))
    changed=folder/'order-modified.xlsx'
    book=load_workbook(source)
    sheet=book.active
    address='B'+str(sheet.max_row+2)
    sheet[address].border=Border(bottom=Side(style='thin'))
    sheet.oddFooter.right.text='Synthetic pagination &P'
    book.save(changed)
    assert set(compare(read(source),read(changed)))=={
        (1,'blank_layout',address),(1,'page_text.oddFooter',''),
    }
    print('PASS: layout differences in the exported 60-line order workbook with the original values intact.')
    if not available():
        return
    def export(name, data):
        path=folder/(name+'.pdf')
        raw=order_workbook(data,'Synthetic customer',server.workbook)
        path.write_bytes(pdf(server,[('order',1,raw)]))
        return path
    long=export('complete',order)
    with fitz.open(long) as doc:
        assert len(doc)>1 and sum(p.get_text().count('Synthetic product') for p in doc)==60
    assert not list(compare_pages(long,export('identical',order)))
    short=export('shortened',dict(order,items=[goods],total=5000))
    changes=list(compare_pages(long,short))
    assert {kind for _,kind,_ in changes}>={'page_count','missing_page','raster_pixels'}
    print('PASS: real order XLSX → PDF print conversion, 1 vs 60 rows, stable repeat and page loss.')


def test(folder):
    a=folder/'first.xlsx'
    b=folder/'second.xlsx'
    book=Workbook()
    sheet=book.active
    sheet.title='Синтетика'
    sheet['B2']='Тестовая строка'
    sheet['C3']=3.125
    sheet.merge_cells('B2:D2')
    sheet.row_dimensions[2].height=30
    sheet.column_dimensions['C'].width=24
    sheet.print_title_rows='2:2'
    sheet.page_setup.orientation='landscape'
    book.save(a)
    sheet['B2'].font=Font(name='Arial',bold=True)
    sheet.unmerge_cells('B2:D2')
    sheet.merge_cells('B2:C2')
    sheet.row_dimensions[2].height=40
    sheet.column_dimensions['C'].hidden=True
    sheet.print_title_rows='1:2'
    sheet['C3']='3.125'
    sheet['C3'].number_format='0.00'
    sheet.row_breaks.append(Break(id=2))
    sheet.page_setup.orientation='portrait'
    book.save(b)
    def cli(left,right,code):
        res=subprocess.run([sys.executable,str(Path(__file__).with_name('compare_exports.py')),str(left),str(right)],
                           capture_output=True,text=True)
        assert res.returncode==code,res.stderr
        assert 'Тестовая строка' not in res.stdout and 'Синтетика' not in res.stdout and '3.125' not in res.stdout
        return res.stdout
    cli(a,a,0)
    changes=cli(a,b,1)
    for key in ('row 2','column C','print_title_rows','merge B2','value C3','format C3','font B2','row_breaks','orientation'):
        assert key in changes,key
    print('PASS: values, numeric types, geometry, formatting, orientation and breaks. No sheet names or values printed.')
    layout_a=folder/'layout-a.xlsx'
    layout_b=folder/'layout-b.xlsx'
    blank=Workbook()
    form=blank.active
    form.merge_cells('A1:B2')
    form['A1'].border=Border(right=Side(style='thin',color='FF0000'))
    form['B3'].fill=PatternFill('solid',fgColor='FFFF99')
    form.oddFooter.center.text='PRIVATE-FOOTER &P'
    blank.save(layout_a)
    form['A1'].border=Border(right=Side(style='thin',color='0000FF'))
    form['B3'].fill=PatternFill('solid',fgColor='CCEEFF')
    form['D4'].number_format='0.00'
    form.evenFooter.center.text='PRIVATE-EVEN'
    form.HeaderFooter.differentOddEven=True
    form.oddFooter.center.size=14
    form.sheet_format.defaultRowHeight=19
    form.print_options.horizontalCentered=True
    form.print_options.gridLines=True
    blank.save(layout_b)
    diff=set(compare(read(layout_a),read(layout_b)))
    assert diff=={
        (1,'blank_layout','A1'),(1,'blank_layout','B1'),(1,'blank_layout','B2'),(1,'blank_layout','B3'),
        (1,'sheet_format.defaultRowHeight',''),(1,'print_options.horizontalCentered',''),
        (1,'print_options.gridLines',''),(1,'page_text.oddFooter',''),(1,'page_text.evenFooter',''),
        (1,'page_text.differentOddEven',''),
    },diff
    assert 'PRIVATE' not in cli(layout_a,layout_b,1)
    assert not list(compare(read(layout_a),read(layout_b),legacy=True))
    print('PASS: empty borders and fills, merged edges, default row height, print options, private footer text omitted.')
    from PIL import Image as PILImage,PngImagePlugin
    from openpyxl.drawing.image import Image
    def picture(file,color,anchor,metadata=''):
        image=PILImage.new('RGB',(16,16),color)
        opts=PngImagePlugin.PngInfo();opts.add_text('test',metadata)
        pic=folder/(file.stem+'.png');image.save(pic,pnginfo=opts)
        w=Workbook();w.active.add_image(Image(pic),anchor);w.save(file)
    first,second,third,fourth=[folder/('picture-'+str(i)+'.xlsx') for i in range(4)]
    picture(first,'red','A1','Demo private metadata')
    picture(second,'red','A1','Different metadata')
    picture(third,'blue','A1')
    picture(fourth,'red','B2')
    assert list(compare(read(first),read(second)))==[]
    assert list(compare(read(first),read(third)))==[(1,'image_pixels','image-1')]
    assert list(compare(read(first),read(fourth)))==[(1,'image_geometry','image-1')]
    changes=cli(first,third,1)
    assert 'image_pixels image-1' in changes and 'Demo private metadata' not in changes
    print('PASS: raster drawing anchor and pixel comparison, source metadata excluded.')
    if shutil.which('soffice'):
        import xlrd
        subprocess.run(['soffice','-env:UserInstallation='+(folder/'profile').as_uri(),'--headless',
                        '--convert-to','xls','--outdir',str(folder),str(a)],check=True,timeout=120)
        old=a.with_suffix('.xls')
        cli(old,old,0)
        left=read(old)
        delta=list(compare(left,read(a),legacy=True))
        assert not any(key in ('value','merge') for _,key,_ in delta),delta[:10]
        assert (1,'value','C3') in list(compare(left,read(b),legacy=True))
        formulas=folder/'recalculate.xlsx'
        workbook=Workbook()
        workbook.active['A1']='=1+1'
        workbook.active['A2']='=1/0'
        workbook.save(formulas)
        recalc=folder/'recalc';recalc.mkdir()
        for fmt,target in (('xlsx',recalc),('xls',folder)):
            subprocess.run(['soffice','-env:UserInstallation='+(folder/'profile').as_uri(),'--headless',
                            '--convert-to',fmt,'--outdir',str(target),str(formulas)],check=True,timeout=120)
        xlsx=read(recalc/formulas.name)
        xls=read(formulas.with_suffix('.xls'))
        assert xlsx[1][1,'formula_result','A1']==('number',2)
        assert xlsx[1][1,'formula_result','A2']==('e','#DIV/0!')
        assert not any(key=='value' for _,key,_ in compare(xlsx,xls,legacy=True))
        print('PASS: XLS via LibreOffice, xlrd and mixed-format value and merge comparisons.')


if __name__=='__main__':
    with tempfile.TemporaryDirectory() as tmp:
        folder=Path(tmp)
        test_formulas(folder)
        test(folder)
        test_pdf(folder)
        test_print_exports(folder)
