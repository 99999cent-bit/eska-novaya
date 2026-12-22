"""Check the offline comparison tool with two artificial books and optional XLS."""
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile

from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.worksheet.pagebreak import Break

from compare_exports import read, compare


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
        print('PASS: XLS via LibreOffice, xlrd and mixed-format value and merge comparisons.')


if __name__=='__main__':
    with tempfile.TemporaryDirectory() as tmp:test(Path(tmp))
