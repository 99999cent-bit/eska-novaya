"""Custom list forms on synthetic sales. No document or blank from another system."""
from base64 import b64encode
from io import BytesIO
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
from urllib.error import HTTPError
from urllib.request import Request, urlopen

from compare_exports import compare, xlsx
from openpyxl import load_workbook
from openpyxl.styles import Font
from playwright.sync_api import sync_playwright, expect


def book(data):
    return load_workbook(BytesIO(data))


def encoded(w):
    output=BytesIO()
    w.save(output)
    return b64encode(output.getvalue()).decode()


def test(folder):
    cmd=[sys.executable,str(Path(__file__).with_name('server.py')),'--no-browser','--port','0',
         '--db',str(folder/'sales.sqlite')]
    proc=subprocess.Popen(cmd,text=True,stdout=subprocess.PIPE)
    try:
        url=proc.stdout.readline().split()[1]
        def api(path,obj=None):
            data=json.dumps(obj).encode() if obj is not None else None
            req=Request(url+'api/'+path,data=data,headers={'Content-Type':'application/json'})
            with urlopen(req,timeout=10) as res:
                return json.load(res) if 'json' in res.headers['Content-Type'] else res.read()

        def bad(path,obj):
            try:api(path,obj)
            except HTTPError as exc:assert exc.code==400,json.load(exc)
            else:raise AssertionError(path)

        def ref(d):return {'id':d['id'],'rev':d['rev']}
        def save(kind,w):return dict(kind=kind,title='Ведомость',file=encoded(w))
        api('settings',dict(warehouse='Тест',organization='Поставка',allow_negative=True))
        client=api('clients',dict(name='Учебный клиент'))['id']
        prod=api('catalog',dict(name='Шнур',unit='м'))['id']
        def doc(kind,i=1,**kw):
            return api('docs',dict(kind=kind,posted=True,client=client,items=[dict(product=prod,qty='1.125',price='8')],
                date=f'2026-12-01T10:{i-1:02}',comment=('Адрес\n'+'длинное название '*10 if i==31 else '=текст'),project='Демо',vat_mode='without',**kw))

        orders=[doc('order',i,reserve=True) for i in range(1,61)]
        inv=doc('invoice',parent=orders[0]['id'])
        ship=doc('shipment',parent=inv['id'])
        ret=doc('return',parent=ship['id'])
        bad('layouts',save('list-order',book(api('layout-example/order'))))
        bad('layouts',save('order',book(api('layout-example/list-order'))))
        for kind,d in [('order',orders[0]),('invoice',inv),('shipment',ship),('return',ret)]:
            form='list-'+kind
            basis=book(api('layout-example/'+form))
            ident=api('layouts',save(form,basis))['id']
            for count in ((1,2,60) if kind=='order' else (1,)):
                args=dict(kind=kind,rows=[ref(x) for x in orders[:count]] if kind=='order' else [ref(d)])
                standard=book(api('journal-xlsx',args if kind in ('order','return') else dict(args,viewRev=0)))
                req=dict(args,layout=ident,layoutRev=1)
                filled=book(api('journal-xlsx',req))
                def snapshot(w):
                    # Separate API calls may straddle a minute boundary.
                    stamp='B2' if kind=='return' else 'A2'
                    cell=w.active[stamp]
                    assert cell.value.endswith('Документов '+str(count))
                    cell.value='Отчёт создан · Документов '+str(count)
                    return w.sheetnames,dict(xlsx(w))
                delta=list(compare(snapshot(standard),snapshot(filled)))
                assert not delta,(kind,count,delta[:10])
                assert '{{' not in str(list(filled.active.values))
                filled.active['D4']='Изменение'
                filled.active.column_dimensions['D'].width=88
                filled.active.page_setup.orientation='portrait'
                changed=list(compare(snapshot(standard),snapshot(filled)))
                assert (1,'value','D4') in changed and (1,'column','D') in changed and (1,'orientation','') in changed
            if kind=='order':order_layout=ident
            else:bad('journal-xlsx',dict(req,layout=order_layout))
            bad('journal-xlsx',dict(req,layoutRev=2))
            bad('journal-xlsx',dict(req,rows=[ref(d),ref(d)]))
            bad('journal-xlsx',dict(req,rows=[dict(ref(d),rev=99)]))
            bad('journal-xlsx',dict(req,viewRev=0))
        w=book(api('layout-example/list-order'))
        for invalid in ('{{Товар}}','{{Строка.Номер}}','=1+1'):
            w.active['A1']=invalid
            bad('layouts',save('list-order',w))
        w.active['A1']='{{Журнал}}'
        w.active.delete_rows(4)
        bad('layouts',save('list-order',w))
        w=book(api('layout-example/list-invoice'))
        w.active['H4']='{{Строка.Зарезервировано}}'
        bad('layouts',save('list-invoice',w))
        assert len(api('data')['layoutInfo']['templates'])==4
        print('PASS: all four bases match standard values, widths and headers. Wrong kinds, fields, versions and duplicates refused.')

        with sync_playwright() as pw:
            br=pw.chromium.launch(executable_path=os.environ.get('CHROMIUM') or None,args=['--no-sandbox'])
            p=br.new_page(viewport={'width':390,'height':844},locale='ru-RU')
            p.set_default_timeout(6500)
            errors=[]
            p.on('pageerror',lambda ex:errors.append(str(ex)))
            def click(name):p.get_by_role('button',name=name,exact=True).click()
            def menu():p.get_by_text('Печать ▾',exact=True).click()
            p.goto(url)
            p.get_by_label('Выбрать 00060',exact=True).check()
            click('Далее')
            p.get_by_label('Выбрать 00001',exact=True).check()
            menu()
            click('Настроить...')
            expect(p.locator('#layout-form select')).to_have_value('list-order')
            expect(p.locator('details.info')).to_contain_text('{{Строка.Зарезервировано}}')
            with p.expect_download() as grab:p.locator('#layout-basis').click()
            w=load_workbook(grab.value.path().open('rb'))
            sheet=w.active
            sheet['A1']='Сверка · {{Журнал}}'
            sheet['A1'].font=Font(bold=True,size=17)
            sheet['N3']='Резерв'
            sheet['N4']='{{Строка.Зарезервировано}}'
            sheet['N5']='{{Итого.Зарезервировано}}'
            sheet['O4']='{{Строка.№}}'
            sheet['P4']='{{Строка.Проект}}'
            sheet['A6']='Проверено {{Документов}}'
            sheet.merge_cells('A6:D7')
            sheet.sheet_properties.pageSetUpPr.fitToPage=True
            file=folder/'list.xlsx'
            w.save(file)
            p.locator('#layout-form input[name=title]').fill('Сверка')
            p.locator('#layout-form input[type=file]').set_input_files(file)
            click('Загрузить шаблон')
            expect(p.locator('#main tbody')).to_contain_text('Сверка')
            def order():
                return [t['id'] for t in api('data')['layoutInfo']['templates'] if t['kind']=='list-order']
            original=order()
            handles=p.locator('[data-layout-pos]')
            click('Ниже · Сверка')
            expect(handles.first).to_contain_text('Ведомость')
            assert order()==original[::-1]
            bad('layouts',dict(action='reorder',kind='list-order',before=original,after=original))
            bad('layouts',dict(action='reorder',kind='list-order',before=order(),after=[original[0]]*2))
            assert order()==original[::-1]
            p.set_viewport_size({'width':1280,'height':900})
            handles.first.drag_to(handles.last)
            expect(handles.first).to_contain_text('Сверка')
            assert order()==original
            click('Ниже · Сверка')
            expect(handles.first).to_contain_text('Ведомость')
            p.set_viewport_size({'width':390,'height':844})
            click('Вернуться к списку')
            expect(p.locator('.pager')).to_contain_text('Страница 2 из 2')
            expect(p.locator('.batch')).to_contain_text('Выбрано 2 из 60')
            menu()
            expect(p.locator('details[open] [data-act="journal-custom"]')).to_have_text(['Ведомость · Excel','Сверка · Excel'])
            with p.expect_download() as grab:click('Сверка · Excel')
            selected=book(grab.value.path().read_bytes()).active
            assert selected['A1'].font.sz==17 and selected['A1'].value=='Сверка · Заказы покупателей'
            assert [selected[f'A{i}'].value for i in (4,5)]==['00060','00001']
            assert selected['F6'].value==18 and selected['H6'].value==9 and selected['J6'].value==9
            assert selected['N6'].value==1.125 and selected['O5'].value==2 and selected['P4'].value=='Демо'
            assert selected['L4'].data_type=='s' and selected['L4'].value=='=текст'
            assert 'A7:D8' in selected.merged_cells and selected['A7'].value=='Проверено 2'
            click('Снять выделение')
            p.evaluate("window.print=()=>document.body.dataset.printed='yes'")
            menu()
            click('Сверка · Печать')
            expect(p.locator('body')).to_have_attribute('data-printed','yes')
            expect(p.locator('#paper .wide-page thead')).to_contain_text('Резерв')
            expect(p.locator('#paper .wide-page')).to_contain_text('Проверено 60')
            expect(p.locator('#paper [rowspan="2"]')).to_have_attribute('colspan','4')
            if shutil.which('pdftotext'):
                pdf=folder/'browser.pdf'
                p.pdf(path=str(pdf),prefer_css_page_size=True)
                pages=subprocess.check_output(['pdftotext',pdf,'-'],text=True).split(chr(12))
                pages=[x for x in pages if x.strip()]
                assert len(pages)>1 and sum('Сверка' in x for x in pages)==1
                assert all('Резерв' in x for x in pages if 'Учебный' in x)
                assert all(sum(x.count(f'{i:05}') for x in pages)==1 for i in range(1,61))
            p.locator('#quick-search').fill('00002')
            p.locator('#quick-search').press('Enter')
            menu()
            with p.expect_download() as grab:click('Сверка · Excel')
            filtered=book(grab.value.path().read_bytes()).active
            assert filtered['A4'].value=='00002' and filtered['F5'].value==9 and filtered['A6'].value=='Проверено 1'
            menu()
            click('Настроить...')
            click('Вернуться к списку')
            expect(p.locator('#quick-search')).to_have_value('00002')
            assert not errors,errors
            br.close()
        print('PASS: mobile upload, selection across pages, filter, totals, formulas as text, repeated browser headings and 60 rows.')

        layout=next(t for t in api('data')['layoutInfo']['templates'] if t['title']=='Сверка')
        args=dict(kind='order',rows=[ref(d) for d in orders],layout=layout['id'],layoutRev=1)
        w.active['A1']='Новая версия'
        api('layouts',dict(ref(layout),action='replace',file=encoded(w)))
        bad('journal-xlsx',args)
        assert book(api('journal-xlsx',dict(args,layoutRev=2))).active['A1'].value=='Новая версия'
        api('layouts',dict(id=layout['id'],action='restore',rev=2,version=1))
        proc.terminate()
        proc.wait()
        proc=subprocess.Popen(cmd,text=True,stdout=subprocess.PIPE)
        url=proc.stdout.readline().split()[1]
        assert order()==original[::-1]
        result=book(api('journal-xlsx',dict(args,layoutRev=3))).active
        assert result['A1'].value.startswith('Сверка') and result['F64'].value==540
        assert result['N64'].value==66.375 and 'A65:D66' in result.merged_cells
        api('layouts',dict(id=layout['id'],rev=3))
        bad('journal-print',dict(args,layoutRev=4))
        print('PASS: version replacement, restore, restart, hidden layout and totals for 60 orders.')
    finally:
        proc.terminate()
        proc.wait()


if __name__=='__main__':
    with tempfile.TemporaryDirectory() as tmp:test(Path(tmp))
