import os,sys,io,subprocess,tempfile,base64,json
from pathlib import Path
from urllib.request import urlopen,Request
from urllib.error import HTTPError
from openpyxl import load_workbook
from openpyxl.styles import Font
from playwright.sync_api import sync_playwright,expect
ROOT=Path(__file__).parent.resolve()
def test(td):
    proc=subprocess.Popen([sys.executable,str(ROOT/'server.py'),'--port','0','--no-browser','--db',str(td/'tmp.sqlite')],stdout=subprocess.PIPE,text=True)
    try:
        url=proc.stdout.readline().strip().split()[1]
        def api(path,obj=None):
            with urlopen(Request(url+'api/'+path,data=json.dumps(obj).encode() if obj else None,headers={'Content-Type':'application/json'})) as f:
                return json.load(f) if 'json' in f.headers.get('Content-Type','') else f.read()
        api('catalog',dict(name='=Товар',sku='001'))
        api('catalog',dict(name='Вторая позиция'))
        api('clients',dict(name='ООО Пример'))
        api('docs',dict(kind='order',client=1,items=[dict(product=1,qty='2.5',price='8.24'),dict(product=2,qty=3,price=10)],vat_mode='without'))
        sample=api('layout-example')
        path=td/'my.xlsx'
        book=load_workbook(io.BytesIO(sample));sheet=book.active
        for invalid in ('=1+1','{{Опечатка}}','{{Количество}}'):
            sheet['A1']=invalid
            book.save(path)
            try:
                api('layouts',dict(kind='order',title='Ошибка',file=base64.b64encode(path.read_bytes()).decode()))
            except HTTPError as ex:assert ex.code==400
            else:raise AssertionError(invalid)
        sheet['A1']='Поставка № {{Номер}}'
        sheet['A1'].font=Font(name='Arial',bold=True,color='1155CC',size=17)
        sheet.column_dimensions['B'].width=22
        book.save(path)
        with sync_playwright() as pw:
            br=pw.chromium.launch(executable_path=os.environ.get('CHROMIUM') or None,args=['--no-sandbox'])
            p=br.new_page(locale='ru-RU');p.set_default_timeout(5000)
            p.goto(url)
            def click(t):p.get_by_role('button',name=t,exact=True).click()
            click('Моя компания');click('Печатные формы')
            p.locator('#layout-form input[name=title]').fill('Мой бланк')
            p.locator('input[type=file]').set_input_files(path)
            click('Загрузить шаблон')
            expect(p.locator('#main tbody')).to_contain_text('Мой бланк')
            click('Продажи');click('00001');p.locator('summary').filter(has_text='Печать').click()
            with p.expect_download() as grab:p.get_by_role('link',name='Мой бланк · Excel').click()
            grab.value.save_as(td/'filled.xlsx')
            result=load_workbook(td/'filled.xlsx').active
            assert result['A1'].value=='Поставка № 00001' and result['A1'].font.sz==17
            assert result.column_dimensions['B'].width==22
            assert result['B7'].value=='=Товар' and result['B7'].data_type=='s'
            assert result['B8'].value=='Вторая позиция' and result['G7'].value==2.5
            assert result['J7'].value==20.6 and result['J8'].value==30 and result['J9'].value==50.6
            assert 'B8:E8' in list(map(str,result.merged_cells.ranges))
            assert '{{' not in str(list(result.values))
            click('Моя компания');click('Печатные формы');click('Скрыть')
            expect(p.locator('#main tbody')).to_contain_text('Показать')
            try:api('docs/1/layout-1')
            except HTTPError as ex:assert ex.code==400
            else:raise AssertionError('disabled template')
            click('Показать');expect(p.locator('#main tbody')).to_contain_text('Скрыть')
            assert api('layouts/1')==path.read_bytes()
            br.close()
            print('PASS: edited template, multiple lines, merged cells, styles, numeric values, safe text, hide/restore and validation.')
    finally:
        proc.terminate();proc.wait()
if __name__=='__main__':
    if len(sys.argv)>1:test(Path(sys.argv[1]).resolve())
    else:
        with tempfile.TemporaryDirectory() as td:test(Path(td))
