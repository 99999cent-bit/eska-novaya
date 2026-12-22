"""Use temporary synthetic records. Optional XLS inputs are read only, outside Git."""
import base64
import io
import json
import os
import shutil
from pathlib import Path
import subprocess
import sys
import tempfile
from urllib.error import HTTPError
from urllib.request import Request,urlopen

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from playwright.sync_api import sync_playwright,expect

ROOT=Path(__file__).resolve().parent

def xlrd_sheet(blank):
    import xlrd
    return xlrd.open_workbook(blank,formatting_info=True).sheet_by_index(0)

def compare_blank(blank,filled,kind):
    src=xlrd_sheet(blank)
    start=7 if kind=='shipment' else 6
    width=9 if kind=='shipment' else 8
    for i in range(width):
        assert filled.column_dimensions[get_column_letter(i+1)].width==src.colinfo_map[i].width/256
        assert (filled.cell(start,i+1).value or '')==src.cell_value(start-1,i)
    # Remove the two template-only loop directives. Data rows are generated separately.
    def translate(r):
        return r+1-int(r>=start+2)-int(r>=start+4)
    expected={(c+1,translate(r),d,translate(s-1)) for r,s,c,d in src.merged_cells
              if r not in (start+1,start+3)}
    assert expected=={r.bounds for r in filled.merged_cells.ranges}
    for i in (start-1,start,start+2,start+5):
        assert filled.row_dimensions[translate(i)].height==src.rowinfo_map[i].height/20
    print('MATCH',kind,width,'widths, labels,',len(expected),'merges and four row heights')

def test(folder,refs):
    proc=subprocess.Popen([sys.executable,str(ROOT/'server.py'),'--no-browser','--port','0',
                           '--db',str(folder/'test.sqlite')],stdout=subprocess.PIPE,text=True)
    try:
        url=proc.stdout.readline().split()[1]
        def api(path,obj=None):
            req=Request(url+'api/'+path,data=json.dumps(obj).encode() if obj is not None else None,
                        headers={'Content-Type':'application/json'})
            with urlopen(req,timeout=10) as res:
                return json.load(res) if 'json' in res.headers['Content-Type'] else res.read()
        def bad(path,obj=None):
            try:api(path,obj)
            except HTTPError as ex:assert ex.code==400,json.load(ex)
            else:raise AssertionError(path)
        def sheet(data):return load_workbook(io.BytesIO(data)).active
        def encoded(data):return base64.b64encode(data).decode()
        def doc(kind,items,**kw):
            return api('docs',dict(kind=kind,client=client,items=items,posted=kw.pop('posted',True),**kw))
        api('settings',dict(organization='Демо поставщик',warehouse='Учебный склад',allow_negative=True))
        client=api('clients',dict(name='Демо покупатель',inn='0000000000'))['id']
        prod=api('catalog',dict(name='=Кабель',sku='DEMO',unit='м',barcode='001234500'))['id']
        line=dict(product=prod,qty='2.5',price='100',discount='10',vat_rate='20')
        templates={}
        for kind in api('data')['titles']:
            raw=api('layout-example/'+kind)
            templates[kind]=raw
            assert '{{Номер}}' in str(list(sheet(raw).values))
            api('layouts',dict(kind=kind,title='Проверка',file=encoded(raw)))
        assert len(templates)==13
        bad('layout-example/invalid')
        bad('layouts',dict(kind='payment',title='Ошибка',file=encoded(templates['order'])))
        simple=dict(product=prod,qty=1,price='10')
        sale=doc('order',[simple])
        inv=doc('invoice',[simple],parent=sale['id'])
        if len(refs)==7:
            for path,d,header in [(refs[5],sale,13),(refs[6],inv,19)]:
                src=xlrd_sheet(path)
                target=sheet(api(f"docs/{d['id']}/{d['kind']}-xlsx"))
                idx=next(cell.row for cell in target['B'] if cell.value=='Наименование товара')
                for col in range(10):
                    assert src.colinfo_map[col].width/256==target.column_dimensions[get_column_letter(col+1)].width
                    assert src.cell_value(header-1,col)==(target.cell(idx,col+1).value or '')
            print('MATCH: 10 widths and item headers in orders and invoices')
        purchase=doc('purchase',[simple])
        bill=doc('supplier_invoice',[simple],parent=purchase['id'])
        accept=doc('accept',[simple],parent=bill['id'])
        extra=[sale,inv,purchase,bill,accept,doc('supplier_return',[simple],parent=accept['id']),
               doc('payment',[],amount=5,parent=inv['id'],purpose='Оплата заказа'),
               doc('outgoing',[],amount=5,parent=bill['id'],purpose='Оплата поставки'),
               doc('transfer',[simple],target='Склад 2'),doc('receipt',[simple]),doc('writeoff',[simple])]
        shipment=doc('shipment',[line],vat_mode='added',shipping={'released_by':'Демо кладовщик'})
        api('clients',dict(id=client,name='Другое название'))
        returned=doc('return',[dict(line,qty='1.25')],parent=shipment['id'])
        by_kind={t['kind']:t for t in api('data')['layoutInfo']['templates']}
        second=doc('order',[dict(simple,qty=3)],comment='=текст',posted=False)
        def ref(d):return dict(id=d['id'],rev=d['rev'])
        journal=dict(kind='order',rows=[ref(second),ref(sale)])
        j=sheet(api('journal-xlsx',journal))
        assert j['A4'].value=='00002' and j['L4'].data_type=='s' and j['L4'].value=='=текст'
        assert j['A5'].value=='00001' and j['F6'].value==40 and j['H6'].value==10 and j['I6'].value==5
        assert j.page_setup.orientation=='landscape' and j.print_title_rows=='$3:$3'
        for rows in ([],[ref(sale),ref(sale)],[ref(returned)],[dict(id=sale['id'],rev=17)]):
            bad('journal-xlsx',dict(kind='order',rows=rows))
        r=sheet(api('journal-xlsx',dict(kind='return',rows=[ref(returned)])))
        assert r['B4'].value=='00001' and r['E5'].value==135
        if len(refs)>=4:
            for path,target,header in [(refs[2],j,15),(refs[3],r,19)]:
                src=xlrd_sheet(path)
                for col in range(target.max_column):
                    assert src.colinfo_map[col].width/256==target.column_dimensions[get_column_letter(col+1)].width
                    assert src.cell_value(header-1,col)==(target.cell(3,col+1).value or '')
            print('MATCH: column order, labels and widths of order and return journals')
        for d in extra+[shipment,returned]:
            t=by_kind[d['kind']]
            filled=sheet(api(f"docs/{d['id']}/layout-{t['id']}"))
            assert '{{' not in str(list(filled.values))
            if d.get('purpose'):assert d['purpose'] in str(list(filled.values))
            if d.get('target'):assert d['target'] in str(list(filled.values))
        def path(d):return f"docs/{d['id']}/movement-xlsx"
        bad(path(inv))
        draft=doc('shipment',[simple],posted=False)
        bad(path(draft))
        for invalid in [draft,returned,inv]:
            bad(f"docs/{invalid['id']}/picking-xlsx")
        bad(path(doc('shipment',[simple],status='cancel')))
        bad(path(doc('return',[dict(line,qty=1)],parent=shipment['id'],posted=False)))
        for i,d in enumerate((shipment,returned)):
            k=d['kind']
            raw=api(path(d))
            w=sheet(raw)
            n=9-i
            start=2-i
            assert w.cell(n,start).value==1
            assert w.cell(n,start+1).data_type=='s' and w.cell(n,start+1).value.startswith('=Кабель')
            assert w.cell(n,start+5).value==100 and w.cell(n,start+6).value==[2.5,1.25][i]
            assert w.cell(n,start+7).value==w.cell(n+1,start+7).value==[270,135][i]
            assert w.print_title_rows==['$7:$8','$6:$7'][i]
            assert 'Демо покупатель' in str(list(w.values)) and 'Другое название' not in str(list(w.values))
            assert w.page_setup.orientation=='portrait' and str(w.page_setup.paperSize)=='9'
            assert list(w.values)==list(sheet(api(f"docs/{d['id']}/layout-{by_kind[k]['id']}")).values)
            if refs:compare_blank(refs[i],w,k)
            (folder/(k+'.xlsx')).write_bytes(raw)
        two=doc('shipment',[simple,simple],vat_mode='without')
        double=sheet(api(path(two)))
        assert double['B10'].value==2 and double['I11'].value==20
        assert 'B14:I15' in double.merged_cells
        many=doc('shipment',[simple]*60,vat_mode='without')
        raw=api(path(many))
        long=sheet(raw)
        assert long['B68'].value==60 and long['I69'].value==600
        assert 'B72:I73' in long.merged_cells and '$I$75' in long.print_area
        (folder/'long.xlsx').write_bytes(raw)
        pick=doc('shipment',[simple,dict(simple,slot='А / 10',qty=2),dict(simple,slot='А / 2',qty='1.125')],project='Тест')
        data=api(f"docs/{pick['id']}/picking-xlsx")
        (folder/'pick.xlsx').write_bytes(data)
        w=sheet(data)
        assert [w[f'B{i}'].value or '' for i in range(14,17)]==['А / 2','А / 10','']
        assert [w[f'E{i}'].value for i in range(14,17)]==[1.125,2,1]
        assert w['C9'].value=='Тест' and w['C14'].data_type=='s' and w['D14'].value=='001234500'
        assert w['E19'].value==4.125 and w.print_title_rows=='$13:$13'
        assert api(f"docs/{pick['id']}")['items'][0]['slot']==''
        if len(refs)>=5:
            src=xlrd_sheet(refs[4])
            for col in range(6):
                assert src.colinfo_map[col].width/256==w.column_dimensions[get_column_letter(col+1)].width
                assert src.cell_value(12,col)==(w.cell(13,col+1).value or '')
            for i in range(13):
                assert src.rowinfo_map[i].height/20==w.row_dimensions[i+1].height
            assert {(c+1,r+1,d,s) for r,s,c,d in src.merged_cells}=={x.bounds for x in w.merged_cells.ranges}
            print('MATCH: picking list widths, labels, 13 heights and 7 merges')
        api('layouts',dict(kind='shipment',title='Сборка',file=encoded(api('layout-example/picking'))))
        pick_id=next(x['id'] for x in api('data')['layoutInfo']['templates'] if x['title']=='Сборка')
        assert sheet(api(f"docs/{pick['id']}/layout-{pick_id}"))['B14'].value=='А / 2'
        template=by_kind['return']
        ident=template['id']
        version=f'layouts/{ident}'
        book=load_workbook(io.BytesIO(templates['return']))
        book.active['A1']='Проверка № {{Номер}}'
        alt=folder/'alternate.xlsx'
        book.save(alt)
        book.active.merge_cells('F8:F9')
        invalid=io.BytesIO()
        book.save(invalid)
        bad('layouts',dict(id=ident,rev=1,action='replace',file=encoded(invalid.getvalue())))
        assert api(version)==templates['return']
        with sync_playwright() as pw:
            br=pw.chromium.launch(executable_path=os.environ.get('CHROMIUM') or None,args=['--no-sandbox'])
            p=br.new_page(viewport={'width':390,'height':844},locale='ru-RU')
            p.set_default_timeout(6000)
            p.goto(url)
            def click(name):p.get_by_role('button',name=name,exact=True).click()
            p.get_by_label('Выбрать 00002',exact=True).check()
            p.locator('summary').filter(has_text='Печать').click()
            with p.expect_download() as grab:click('Список заказов · Excel')
            selected=sheet(grab.value.path().read_bytes())
            assert selected['A4'].value=='00002' and selected['F5'].value==30 and selected.max_row==5
            click('Снять выделение')
            p.locator('#quick-search').fill('00001')
            p.locator('#quick-search').press('Enter')
            p.locator('summary').filter(has_text='Печать').click()
            def check_print(button):
                p.evaluate("""() => {
                    document.body.removeAttribute('data-printed');
                    window.print=()=>document.body.dataset.printed='yes';
                }""")
                click(button)
                expect(p.locator('body')).to_have_attribute('data-printed','yes')
            check_print('Распечатать список')
            expect(p.locator('#paper thead')).to_contain_text('Заказы покупателей')
            expect(p.locator('#paper tbody')).not_to_contain_text('00002')
            expect(p.locator('#paper tbody')).to_contain_text('00001')
            click('Возвраты покупателей')
            click('00001')
            def menu():p.locator('summary').filter(has_text='Печать').click()
            menu()
            with p.expect_download() as grab:p.get_by_role('link',name='Возврат покупателя · Excel').click()
            assert sheet(grab.value.path().read_bytes())['H9'].value==135
            click('Настроить...')
            expect(p.locator('#layout-form select')).to_have_value('return')
            expect(p.locator('#layout-basis')).to_have_attribute('href','/api/layout-example/return')
            p.get_by_text('Версии',exact=True).click()
            p.locator('.replace-layout input').set_input_files(alt)
            click('Загрузить новую версию')
            expect(p.locator('#main tbody')).to_contain_text('Версия 2')
            assert api(version+'/1')==templates['return'] and api(version)==alt.read_bytes()
            bad('layouts',dict(id=ident,rev=1,action='restore',version=1))
            bad('layouts',dict(id=ident,rev=2,action='replace',file=encoded(b'wrong')))
            assert api(version)==alt.read_bytes()
            p.get_by_text('Версии',exact=True).click()
            click('Восстановить')
            expect(p.locator('#main tbody')).to_contain_text('Версия 3')
            assert api(version)==templates['return'] and api(version+'/2')==alt.read_bytes()
            click('Вернуться к документу')
            menu()
            check_print('Печатная форма')
            expect(p.locator('#paper')).to_contain_text('Возврат от покупателя')
            expect(p.locator('#paper')).to_contain_text('135,00')
            click('Закрыть')
            click('Отгрузки')
            click(f"{pick['num']:05}")
            p.locator('summary').filter(has_text='сборочного листа').click()
            expect(p.get_by_label('Ячейка позиции 2')).to_have_value('А / 10')
            menu()
            with p.expect_download() as grab:p.get_by_role('link',name='Сборочный лист · Excel').click()
            assert sheet(grab.value.path().read_bytes())['E19'].value==4.125
            check_print('Печатать сборочный лист')
            expect(p.locator('#paper')).to_contain_text('001234500')
            expect(p.locator('#paper')).to_contain_text('4,125')
            br.close()
        proc.terminate()
        proc.wait()
        proc=subprocess.Popen(proc.args,stdout=subprocess.PIPE,text=True)
        url=proc.stdout.readline().split()[1]
        assert api(version)==templates['return'] and api(version+'/2')==alt.read_bytes()
        assert next(x for x in api('data')['layoutInfo']['templates'] if x['id']==ident)['version']==3
        assert sheet(api(f"docs/{pick['id']}/picking-xlsx"))['E19'].value==4.125
        print('PASS: 13 layouts, shipment/return, snapshots, VAT, 1/2/60 rows, revisions, restore, mobile Chromium.')
        if all(shutil.which(exe) for exe in ('soffice','pdfinfo','pdftotext')):
            files=[folder/(name+'.xlsx') for name in ('shipment','return','long','pick')]
            subprocess.run(['soffice','-env:UserInstallation='+(folder/'lo').as_uri(),'--headless',
                            '--convert-to','pdf','--outdir',str(folder),*map(str,files)],check=True,timeout=100)
            for path in files:
                pdf=str(path.with_suffix('.pdf'))
                meta=subprocess.check_output(['pdfinfo',pdf],text=True)
                pages=int(next(line.split(':')[1] for line in meta.splitlines() if line.startswith('Pages:')))
                assert 'A4' in meta and (pages>1 if path.stem=='long' else pages==1),meta
                body=subprocess.check_output(['pdftotext','-layout',pdf,'-'],text=True)
                assert body.count('Наименование')==pages and '###' not in body,body[:950]
                if path.stem=='pick':
                    assert '001234500' in body and 'Общее количество' in body and 'А / 10' in body,body[:950]
                else:assert 'Отпустил' in body and 'Получил' in body and 'Кабель' in body,body[:950]
            print('PASS: A4 PDF, short forms and repeating two-row table headers on long form.')
    finally:
        proc.terminate()
        proc.wait()

if __name__=='__main__':
    if len(sys.argv)-1 not in (0,2,4,5,7):raise SystemExit('Expected 0, 2, 4, 5 or 7 blank forms.')
    with tempfile.TemporaryDirectory() as tmp:
        test(Path(tmp),sys.argv[1:])
