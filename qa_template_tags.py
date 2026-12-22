"""Integration and mobile-browser checks for allowlisted template formulas and own fields."""
import base64, io, json, os, subprocess, sys, tempfile
from pathlib import Path
from urllib.request import urlopen, Request
from urllib.error import HTTPError
from datetime import datetime
from openpyxl import Workbook, load_workbook
from playwright.sync_api import sync_playwright, expect
from workflow import print_grid
ROOT=Path(__file__).parent.resolve()

def test(td):
    def start():
        process=subprocess.Popen([sys.executable,str(ROOT/'server.py'),'--port','0','--no-browser','--db',str(td/'db.sqlite')],stdout=subprocess.PIPE,text=True)
        return process,process.stdout.readline().strip().split()[1]
    process,url=start()
    def api(path,obj=None):
        with urlopen(Request(url+'api/'+path,data=json.dumps(obj).encode() if obj is not None else None,headers={'Content-Type':'application/json'})) as f:
            return json.load(f) if 'json' in f.headers.get('Content-Type','') else f.read()
    def bad(path,obj):
        try:api(path,obj)
        except HTTPError as ex:
            assert ex.code==400,(path,ex.code)
        else:raise AssertionError(path)
    def packed(wb,title,kind='order'):
        buf=io.BytesIO();wb.save(buf)
        return dict(kind=kind,title=title,file=base64.b64encode(buf.getvalue()).decode())
    def place(sheet,coord,text,date=False):
        sheet[coord]=text
        if date:sheet[coord].number_format='yyyy-mm-dd hh:mm'
    try:
        api('settings',dict(organization='ООО Синтетика',warehouse='Тестовый склад',requisites={'inn':'1234567890','invoice_vat_status':'without'}))
        api('catalog',dict(name='=Тест',sku='00047',price='12.34',unit='шт'))
        api('catalog',dict(name='Изделие 2',sku='00048',price='20',unit='кг'))
        api('clients',dict(name='Тестовый клиент',address='Тестовая улица',inn='0987654321'))
        initial=dict(kind='order',client=1,organization='ООО Синтетика',warehouse='Тестовый склад',date='2026-03-05T12:30',due='2026-03-20',
                     status='confirmed',address='Тестовая улица',comment='Тестовый комментарий',vat_mode='included',posted=True,
                     items=[dict(product=1,qty='2.5',price='12.34',discount='10',vat_rate='20'),dict(product=2,qty=3,price=20,discount=0,vat_rate='20')])
        old=api('docs',initial)
        defs={}
        for name,typ,default in [('Срок гарантии','string','12 месяцев'),('Срок поставки','date','2026-04-04'),
                                 ('Вес партии','decimal','1,25'),('Количество коробок','integer','2'),
                                 ('Согласовано','boolean','no'),('Инструкция','text','Строка 1\nСтрока 2')]:
            defs[name]=str(api('template-tags',dict(kind='order',name=name,type=typ,default_value=default))['id'])
        bad('template-tags',dict(kind='order',name='срок гарантии',type='string'))
        bad('template-tags',dict(kind='order',name='Иные "поля"',type='string'))
        bad('template-tags',dict(kind='invoice',name='Дата',type='date',default_value='2026-02-31'))
        bad('template-tags',dict(kind='order',name='Неверный тип',type='integer',default_value='1.5'))
        bad('template-tags',dict(kind='list-order',name='Не документ',type='string'))
        bad('docs',dict(initial,custom_values={'999999':'x'}))
        bad('docs',dict(initial,custom_values={defs['Вес партии']:'NaN'}))
        bad('docs',dict(initial,custom_values={defs['Количество коробок']:'2.25'}))
        assert not api('docs/'+str(old['id'])).get('custom_values')
        new=api('docs',dict(initial,custom_values={defs['Срок гарантии']:'=НЕ ФОРМУЛА',defs['Вес партии']:'-3,125',defs['Согласовано']:'yes'}))
        assert new['custom_values'][defs['Срок поставки']]=='2026-04-04'
        assert new['custom_values'][defs['Вес партии']]=='-3.125'
        assert new['custom_values'][defs['Количество коробок']]=='2'
        # Check a formula for each advertised field on the actual order, not
        # merely that the dictionary appears in the browser.
        tags=api('data')['layoutInfo']['tags']
        order=tags['order']
        assert len(order['fixed'])>=30 and len(order['line'])>=12
        assert 'formatter.findAttribute(o, "Срок гарантии").valueString' in order['custom'][0]['formula']
        assert not tags['invoice']['custom']
        wb=Workbook();sh=wb.active
        for i,tag in enumerate(order['fixed'],1):place(sh,'A'+str(i),tag['tag'],'getExcelDate' in tag['tag'])
        count=len(order['fixed'])
        for i,f in enumerate(order['custom'],count+1):
            place(sh,'A'+str(i),f['formula'],f['type']=='date');place(sh,'B'+str(i),f['tag'],f['type']=='date')
        row=count+len(defs)+1
        place(sh,'A'+str(row),'<jx:forEach items="${o.positions}" var="position">')
        for col,tag in enumerate(order['line'],2):sh.cell(row,col,tag['tag'])
        sh.cell(row,len(order['line'])+2,'</jx:forEach>')
        place(sh,'A'+str(row+1),'Сумма: ${o.sum.sum / 100} / {{Номер}}')
        bad('layouts',packed(wb,'Чужие поля','invoice'))
        rec=api('layouts',packed(wb,'Формулы и поля')); lid=rec['id']
        filled_bytes=api(f'docs/{new["id"]}/layout-{lid}')
        book=load_workbook(io.BytesIO(filled_bytes));sh=book.active
        grid=print_grid(filled_bytes,custom=True)
        grid_text=[cell[2] for page in grid['pages'] for _,cells in page for cell in cells]
        assert '05.03.2026 12:30' in grid_text and '04.04.2026 00:00' in grid_text
        fixed={f['tag']:sh.cell(i,1).value for i,f in enumerate(order['fixed'],1)}
        assert fixed['${o.name}']=='00002'
        assert fixed['${formatter.getExcelDate(o.moment)}']==datetime(2026,3,5,12,30)
        assert fixed['${o.state.name}']=='Подтверждён'
        assert fixed['${o.targetAgentRequisite.agent.name}']=='ООО Синтетика'
        assert fixed['${o.sourceAgentRequisite.agent.name}']=='Тестовый клиент'
        assert fixed['${o.sum.sum / 100}']==87.77
        assert fixed['${formatter.calcVat(o.getPositions())}']==14.63
        assert fixed['${formatter.allSum(o)/100}']==90.85 and fixed['${formatter.allDiscount(o)/100}']==3.08
        for i,f in enumerate(order['custom'],count+1):
            a,b=sh.cell(i,1),sh.cell(i,2)
            assert a.value==b.value,(f,a.value,b.value)
        assert sh.cell(count+1,1).value=='=НЕ ФОРМУЛА' and sh.cell(count+1,1).data_type=='s'
        assert sh.cell(count+2,1).value==datetime(2026,4,4)
        assert sh.cell(count+3,1).value==-3.125
        assert sh.cell(count+4,1).value==2
        assert sh.cell(count+5,1).value=='Да'
        assert sh.cell(count+6,1).value=='Строка 1\nСтрока 2'
        ix={f['tag']:i for i,f in enumerate(order['line'],2)}
        assert sh.cell(row,ix['${position.good.name}']).value=='=Тест'
        assert sh.cell(row,ix['${position.good.name}']).data_type=='s'
        assert sh.cell(row,ix['${position.quantity}']).value==2.5
        assert sh.cell(row,ix['${position.price.sumInCurrency / 100}']).value==11.106
        assert sh.cell(row,ix['${position.good.productCode}']).value=='00047'
        assert sh.cell(row+1,ix['${position.good.name}']).value=='Изделие 2'
        assert sh['A'+str(row+2)].value=='Сумма: 87.77 / 00002'
        assert not any('${' in str(v) or '{{' in str(v) or '<jx:' in str(v) for r in sh.values for v in r)
        previous=load_workbook(io.BytesIO(api(f'docs/{old["id"]}/layout-{lid}'))).active
        assert previous.cell(count+1,1).value in ('',None)
        for tag in ['${java.lang.Runtime.getRuntime()}','${formatter.findAttribute(o, "Неизвестно").valueString}',
                    '${formatter.findAttribute(o, "Вес партии").longValue}','${o.name','<jx:if test="${o.name}">','{{Доп.Неизвестно}}']:
            invalid=Workbook();invalid.active['A1']='${o.name}';invalid.active['A2']=tag
            bad('layouts',packed(invalid,'Ошибка'))
        invalid=Workbook();invalid.active['A1']='<jx:forEach items="${o.positions}" var="position">';invalid.active['B1']='${position.quantity}'
        bad('layouts',packed(invalid,'Непарный цикл'))
        surrounding=Workbook();cells=surrounding.active
        cells['A1']='<jx:forEach items="${o.positions}" var="position">'
        cells['A2']='${position.quantity}';cells['A3']='</jx:forEach>'
        cells['A4']='${o.sum.sum / 100}'
        surround_id=api('layouts',packed(surrounding,'Маркеры в отдельных строках'))['id']
        surrounding_out=load_workbook(io.BytesIO(api(f'docs/{new["id"]}/layout-{surround_id}'))).active
        assert surrounding_out['A2'].value==2.5 and surrounding_out['A3'].value==3
        assert surrounding_out['A4'].value in ('',None) and surrounding_out['A5'].value==87.77
        cells['A1']='<jx:forEach items="${o.positions}" var="position">лишний текст'
        bad('layouts',packed(surrounding,'Некорректная строка маркера'))
        # Standard original example using the documented variable syntax.
        for kind in tags:
            raw=api('layout-example-ms/'+kind)
            rec=api('layouts',dict(kind=kind,title='Основа с формулами',file=base64.b64encode(raw).decode()))
            if kind=='order':
                result=load_workbook(io.BytesIO(api(f'docs/{new["id"]}/layout-{rec["id"]}'))).active
                assert result['B5'].value=='=Тест' and result['B6'].value=='Изделие 2'
        # Every document kind gets its own dictionary; verify actual filled
        # workbooks, including the reversed invoice/shipment party convention.
        def doc(kind,n=1,parent=None,**kw):
            return api('docs',dict(kind=kind,client=1,posted=True,parent=parent and parent['id'],
                organization='ООО Синтетика',warehouse='Тестовый склад',vat_mode='without',
                items=[dict(product=1,qty=n,price='12.34')],**kw))
        receipt=api('docs',dict(kind='receipt',warehouse='Тестовый склад',organization='ООО Синтетика',posted=True,items=[dict(product=i,qty=30,price=10) for i in (1,2)]))
        transfer=doc('transfer',1,target='Второй склад')
        writeoff=doc('writeoff',1)
        purchase=doc('purchase',10)
        supplier_invoice=doc('supplier_invoice',10,purchase)
        accept=doc('accept',6,supplier_invoice)
        supplier_return=doc('supplier_return',1,accept)
        outgoing=doc('outgoing',parent=accept,amount=10)
        invoiced=api('docs',dict(initial,kind='invoice',parent=new['id']))
        shipment=api('docs',dict(initial,kind='shipment',parent=invoiced['id']))
        returned=api('docs',dict(initial,kind='return',parent=shipment['id']))
        payment=doc('payment',parent=invoiced,amount=10)
        samples={d['kind']:d for d in (receipt,transfer,writeoff,purchase,supplier_invoice,accept,supplier_return,outgoing,invoiced,shipment,returned,payment)}
        assert set(tags)==set(samples)|{'order'}
        for kind,d in samples.items():
            formulas=tags[kind];w=Workbook();s=w.active
            for i,f in enumerate(formulas['fixed'],1):place(s,'A'+str(i),f['tag'],'getExcelDate' in f['tag'])
            row1=len(formulas['fixed'])+1
            for j,f in enumerate(formulas['line'],1):s.cell(row1,j,f['tag'])
            t=api('layouts',packed(w,'Все формулы',kind))['id']
            result=load_workbook(io.BytesIO(api(f'docs/{d["id"]}/layout-{t}'))).active
            values={f['tag']:result.cell(i,1).value for i,f in enumerate(formulas['fixed'],1)}
            assert values['${o.sum.sum / 100}']==d['total']/100 and values['${o.name}']=='00001'
            if kind in ('invoice','shipment'):
                assert values['${o.sourceAgentRequisite.agent.name}']=='ООО Синтетика'
                assert values['${o.targetAgentRequisite.agent.name}']=='Тестовый клиент'
            if kind=='transfer':
                assert values['${o.targetStore.name}']=='Второй склад'
            assert not any('${' in str(v) or '{{' in str(v) for r in result.values for v in r)
        # Test via an actual card and the tag management UI.
        with sync_playwright() as pw:
            br=pw.chromium.launch(executable_path=os.environ.get('CHROMIUM') or None,args=['--no-sandbox'])
            p=br.new_page(locale='ru-RU',viewport={'width':430,'height':920},is_mobile=True,has_touch=True)
            p.set_default_timeout(6000);p.goto(url)
            def click(t):p.get_by_role('button',name=t,exact=True).click()
            click('Моя компания');click('Печатные формы')
            p.locator('#custom-tag-form input[name=name]').fill('Пункт выдачи')
            p.locator('#custom-tag-form select[name=type]').select_option('string')
            p.get_by_role('textbox',name='По умолчанию',exact=True).fill('Пункт 7')
            click('Создать тег')
            expect(p.get_by_text('{{Доп.Пункт выдачи}}',exact=True)).to_be_visible()
            click('Продажи');click('00002')
            field=p.get_by_role('textbox',name='Срок гарантии',exact=True)
            expect(field).to_have_value('=НЕ ФОРМУЛА')
            expect(p.get_by_role('textbox',name='Пункт выдачи',exact=True)).to_have_value('')
            field.fill('24 месяца')
            p.get_by_role('combobox',name='Согласовано',exact=True).select_option('no')
            click('Сохранить')
            expect(field).to_have_value('24 месяца')
            saved=api('docs/'+str(new['id']))
            assert saved['custom_values'][defs['Срок гарантии']]=='24 месяца' and saved['custom_values'][defs['Согласовано']]=='no'
            assert len(saved['custom_values'])==7
            p.reload();click('00002');expect(field).to_have_value('24 месяца')
            click('Закрыть');click('+ Заказ покупателя')
            expect(p.get_by_role('textbox',name='Пункт выдачи',exact=True)).to_have_value('Пункт 7')
            br.close()
        # Verify persistence across server restart, including old and new templates.
        process.terminate();process.wait();process,url=start()
        saved=api('docs/'+str(new['id']))
        assert saved['custom_values'][defs['Срок гарантии']]=='24 месяца'
        actual=load_workbook(io.BytesIO(api(f'docs/{new["id"]}/layout-{lid}'))).active
        assert actual.cell(count+1,1).value=='24 месяца' and actual.cell(count+5,1).value=='Нет'
        print('PASS: formula dictionary, all advertised variables for every document kind, typed custom fields, scope, defaults, old document, rejection, safe text, loops, all example uploads, mobile UI and restart.')
    finally:
        process.terminate();process.wait()
if __name__=='__main__':
    with tempfile.TemporaryDirectory() as td:test(Path(td))
