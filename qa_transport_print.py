"""Transport preparation data, actual XLSX/PDF, tags, UI, local persistence.
All sample persons, addresses, registration numbers and records are invented.
"""
from base64 import b64encode
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from urllib.request import Request,urlopen
from urllib.error import HTTPError
import json,os,shutil,subprocess,sys
import fitz
from openpyxl import Workbook, load_workbook
from playwright.sync_api import sync_playwright,expect
import transport_print as transport

ROOT=Path(__file__).resolve().parent
def sheet(raw):return load_workbook(BytesIO(raw)).active
def flat(w):return [v for row in w.values for v in row if v is not None]
def run(folder):
    def start():
        proc=subprocess.Popen([sys.executable,str(ROOT/'server.py'),'--no-browser','--port','0',
                               '--db',str(folder/'test.sqlite')],stdout=subprocess.PIPE,text=True)
        return proc,proc.stdout.readline().split()[1]
    proc,url=start()
    try:
        def api(path,obj=None):
            data=json.dumps(obj).encode() if obj is not None else None
            req=Request(url+'api/'+path,data=data,headers={'Content-Type':'application/json'})
            with urlopen(req,timeout=255) as res:
                return json.load(res) if 'json' in res.headers['Content-Type'] else res.read()
        def bad(path,obj=None):
            try:api(path,obj)
            except HTTPError as ex:assert ex.code==400,json.load(ex)
            else:raise AssertionError(path)
        buyer=api('clients',dict(name='Демо покупатель',legal_address='Учебный адрес'))['id']
        consignee=api('clients',dict(name='Демо получатель',legal_address='Учебный адрес получателя'))['id']
        api('settings',dict(organization='Демо продавец',warehouse='Демо склад',allow_negative=True,
                            requisites=dict(inn='0000000000',legal_address='Учебный адрес продавца')))
        products=[api('catalog',dict(name='ГРУЗ-ДЕМО-%03d'%i,sku='S%03d'%i,unit='м' if i%2 else 'шт'))['id'] for i in range(60)]
        sensitive=api('catalog',dict(name='=ГРУЗ-ДЕМО',unit='шт'))['id']
        initial=[dict(product=p,qty='1.25',price='123.45',discount='7.5',package='Ящик',
                      packages='2',gross_mass='3.125',net_mass='2.5') for p in products]
        data=dict(carrier='Демо перевозчик, ИНН 0000000000',driver='Демо водитель',vehicle='Учебный автомобиль',
                  carrier_name='Демо перевозчик',vehicle_number='ДЕМО 001',cargo_name='Партия ДЕМО',
                  shipper_instructions='=ДЕМО указания',
                  trailer='Демо прицеп',driver_license='УЧЕБНОЕ',travel_sheet='ДЕМО-ПЛ',carriage_type='Демо перевозка',
                  request_no='ДЕМО-ЗАЯВКА',request_date='2026-12-01',
                  load_address='Пункт погрузки, учебный адрес\nВъезд ДЕМО',unload_address='Пункт разгрузки, учебный адрес',
                  planned_load='2026-12-02T09:30',planned_unload='2026-12-03T10:00',
                  actual_load='2026-12-02T10:15',actual_unload='2026-12-03T10:30',
                  accepted_by='Демо принял к перевозке',cargo_docs='ДЕМО-сертификат',
                  cargo_state='Состояние ДЕМО',conditions='=ДЕМО безопасный текст',
                  load_notes='Замечание ДЕМО',unload_notes='Без замечаний ДЕМО',
                  freight='345,67',payment_terms='Демо условия расчёта')
        shipping=dict(carrier_no='ТН-ДЕМО',carrier_date='2026-12-01',attachments='Демо приложение')
        def create(kind='shipment',**kw):
            return api('docs',dict(kind=kind,client=buyer,consignee=consignee,posted=True,vat_mode='without',
                items=initial[:1],shipping=shipping,transport=data,address='Плановый адрес доставки')|kw)
        invoice=create('invoice',items=initial[:2])
        ship=create(parent=invoice['id'],items=initial[:2])
        one=create(items=[dict(product=sensitive,qty='1',price='9',packages='0',gross_mass='0',net_mass='0')],
                   transport=dict(freight='0'))
        large=create(items=initial,transport=data|dict(conditions='Длинный комментарий ДЕМО. '*15))
        partial=create(items=[initial[0],dict(initial[1],gross_mass='',packages='')],transport={})
        draft=create(posted=False)
        canceled=create(status='cancel')
        doc=lambda d:api('docs/'+str(d['id']))
        def route(d,suffix,rev=None):return f"docs/{d['id']}/{suffix}?rev={d['rev'] if rev is None else rev}"
        assert ship['transport']['freight']=='345.67' and not doc(ship)['transport_review']
        assert doc(partial)['transport_review']
        assert 'МестИтого' in api('data')['layoutInfo']['transport']
        # Reject malformed values without changes; omit entire object on older clients to keep stored data.
        def update(d,**kw):
            return dict(kind='shipment',id=d['id'],rev=d['rev'],client=buyer,posted=True,vat_mode='without',
                        items=initial[:2],shipping=shipping,transport=data,address='Плановый адрес доставки')|kw
        before=doc(ship)
        for val in ([], {'carrier':True},{'driver':'a'*201},{'driver':'x\x00y'},{'planned_load':'2026-12-01'},
                    {'request_date':'2026-2-01'},{'request_date':'2026-02-31'},{'actual_load':'2026-12-02T9:00'},
                    {'planned_load':'2026-12-05T09:00','planned_unload':'2026-12-04T09:00'},
                    {'actual_load':'2026-12-05T09:00','actual_unload':'2026-12-04T09:00'},
                    {'freight':'1e4'},{'freight':'-1'},{'freight':'1.234'},{'freight':'1000000000'}, {'freight':12}):
            bad('docs',update(ship,transport=val))
        assert doc(ship)==before
        changed=update(ship);changed.pop('transport')
        ship=api('docs',changed)
        assert ship['transport']==before['transport']
        # Snapshot still valid when master requisites change.
        api('clients',dict(id=consignee,name='Демо изменённый получатель'))
        api('settings',dict(organization='Демо продавец',warehouse='Демо склад',allow_negative=True,
                            requisites=dict(inn='0000000001',legal_address='Изменённый адрес')))
        def check(d):
            raw=api(route(d,'transport-draft-xlsx'))
            w=sheet(raw);rows=list(w.values); vals=flat(w)
            assert w.title=='Проект ТН' and w.page_setup.orientation=='portrait'
            assert w.print_title_rows and w.print_area
            assert transport.NOTICE in vals
            assert all(x.data_type!='f' for row in w for x in row)
            detail=[r for r in rows if isinstance(r[0],int)]
            assert len(detail)==len(d['items'])
            for i,(r,item) in enumerate(zip(detail,d['items']),1):
                assert r[0]==i and r[1].startswith(item['name']) and r[5]==item['qty']/1000
                for pos,key in ((7,'packages'),(8,'gross_mass'),(9,'net_mass')):
                    assert r[pos]==(None if item[key] is None else item[key]/1000),(r,key)
            result=next(r for r in rows if r[0]=='Итого по грузу')
            for pos,key in ((7,'packages'),(8,'gross_mass'),(9,'net_mass')):
                expected=transport.totals(d)[key]
                assert result[pos]==(float(expected) if expected is not None else None)
            grid=api(route(d,'print-transport-draft')); assert grid['styles'] and grid['landscape'] is False
            return raw,rows,vals
        raw,rows,vals=check(ship)
        assert 'Демо получатель, Учебный адрес получателя' in vals and 'ИНН 0000000000' in ' '.join(map(str,vals))
        assert '02.12.2026 10:15' in vals and '03.12.2026 10:00' in vals
        assert 'ТН-ДЕМО / 01.12.2026' in vals and 'Демо перевозчик, ИНН 0000000000' in vals
        assert all(data[key] in vals for key in ('carrier_name','vehicle_number','cargo_name','shipper_instructions'))
        assert next(r[3] for r in rows if isinstance(r[0],str) and r[0].startswith('Стоимость перевозки'))==345.67
        assert '=ДЕМО безопасный текст' in vals
        _,rows,vals=check(one)
        assert 0 in vals and '=ГРУЗ-ДЕМО' in vals
        _,rows,vals=check(partial)
        assert any('не по всем позициям' in str(v) for v in vals)
        large_raw,_,_=check(large)
        for d in (invoice,draft,canceled):
            for part in ('print-transport-draft','transport-draft-xlsx'):bad(route(d,part))
        bad(route(ship,'transport-draft-xlsx',ship['rev']-1))
        bad(f"docs/{ship['id']}/transport-draft-xlsx")
        # Custom layout uses shipment-only tags, actual numeric values, and no executable formulas.
        basis=api('layout-example/transport-draft')
        bsheet=sheet(basis)
        assert '{{Перевозчик}}' in flat(bsheet) and '{{МестИтого}}' in flat(bsheet)
        payload=dict(title='Мой проект ТН',file=b64encode(basis).decode())
        bad('layouts',dict(payload,kind='order'))
        layout=api('layouts',dict(payload,kind='shipment'))['id']
        for d in (ship,one,partial,large):
            ws=sheet(api(f"docs/{d['id']}/layout-{layout}"));vals=flat(ws)
            assert '{{' not in str(vals)
            assert transport.NOTICE in vals
            assert all(x.data_type!='f' for row in ws for x in row)
            assert len([r for r in ws.values if isinstance(r[0],int)])==len(d['items'])
            if d==ship:assert 345.67 in vals and 'Демо перевозчик, ИНН 0000000000' in vals
        formulas={
            'carrier.requisite.agent.name':data['carrier_name'],
            'transportFacility':data['vehicle'],
            'carNumber':data['vehicle_number'],
            'loadName':data['cargo_name'],
            'consignorIndication':data['shipper_instructions'],
            'consignee.requisite.agent.name':'Демо получатель',
            'goodPackQuantity':4,
        }
        wb=Workbook()
        tags=api('data')['layoutInfo']['tags']
        for i,key in enumerate(formulas,1):
            tag='${o.extension.'+key+'}'
            assert tag in {f['tag'] for f in tags['shipment']['fixed']}
            assert tag not in {f['tag'] for f in tags['order']['fixed']}
            wb.active.cell(i,1,tag)
        wb.active['B1']='${o.extension.consignorIndication} / ${o.extension.goodPackQuantity}'
        buf=BytesIO();wb.save(buf)
        payload=dict(title='Формулы перевозки',file=b64encode(buf.getvalue()).decode())
        bad('layouts',dict(payload,kind='order'))
        alias_id=api('layouts',dict(payload,kind='shipment'))['id']
        def custom(d):
            return sheet(api(f"docs/{d['id']}/layout-{alias_id}"))
        rendered=custom(ship)
        assert [x.value for x in rendered['A']]==list(formulas.values())
        assert rendered['A5'].data_type=='s' and rendered['B1'].value=='=ДЕМО указания / 4'
        assert custom(one)['A7'].value==0
        assert custom(partial)['A7'].value in ('',None)
        assert custom(partial)['A1'].value in ('',None)
        cfg=api(f"docs/{ship['id']}/packet")
        def choice(form,copies=1):
            item=next(f for doc in cfg['documents'] if doc['id']==ship['id'] for f in doc['forms'] if f['form']==form)
            return dict(id=ship['id'],form=form,copies=copies,version=item['version'])
        body=dict(source=ship['id'],rev=ship['rev'],rows=[choice('transport-draft'),choice('movement')])
        forms=api('packet-print',body);assert len(forms)==2 and forms[0]['grid']['styles']
        preset=api('packet-presets',dict(action='save',kind='shipment',id=None,rev=0,name='Проект перевозки',
            default=True,rules=[dict(target='source',kind='shipment',form='transport-draft',copies=1)]))
        assert api(f"docs/{ship['id']}/packet")['presets'][0]['selection']['rows']==[choice('transport-draft')]
        if cfg['pdf']:
            pdf=fitz.open(stream=api('packet-pdf',body),filetype='pdf')
            text=' '.join(p.get_text() for p in pdf)
            assert 'ПРОЕКТ ДЛЯ ПОДГОТОВКИ' in text and 'ГРУЗ-ДЕМО-000' in text and 'Расходная накладная' in text
        if shutil.which('soffice'):
            path=folder/'big.xlsx';path.write_bytes(large_raw)
            subprocess.run(['soffice','-env:UserInstallation='+(folder/'lo').as_uri(),'--headless',
                            '--convert-to','pdf','--outdir',str(folder),str(path)],check=True,capture_output=True,timeout=90)
            pdf=fitz.open(folder/'big.pdf')
            assert len(pdf)>2
            text=' '.join(p.get_text() for p in pdf)
            for i in range(60):assert text.count('ГРУЗ-ДЕМО-%03d'%i)==1,(i,text[:160])
            for page in pdf:
                assert abs(page.rect.width-595.28)<2 and abs(page.rect.height-841.89)<2
                assert 'ПРОЕКТ ДЛЯ ПОДГОТОВКИ' in page.get_text()
            assert 'ПРОЕКТ ДЛЯ ПОДГОТОВКИ' in text and 'Длинный комментарий ДЕМО.' in text
        # Narrow metadata-only update even after a payment/return, no stock or total change.
        payment=create('payment',parent=partial['id'],amount='10')
        orig=doc(partial); stock_before=api('data')['balances']
        payload=dict(id=partial['id'],rev=orig['rev'],transport=dict(carrier='Демо уточнённый перевозчик'))
        for invalid in (dict(rev=True),dict(rev=orig['rev']-1),dict(transport={'freight':'-1'}),
                        dict(id=invoice['id'],rev=invoice['rev']),dict(id=canceled['id'],rev=canceled['rev'])):
            bad('transport-data',payload|invalid)
        assert doc(partial)==orig
        revised=api('transport-data',payload|dict(items=[],total=0,posted=False,client=999))
        assert revised['rev']==orig['rev']+1 and revised['transport']['carrier']=='Демо уточнённый перевозчик'
        ignore={'rev','transport','transport_review','events'}
        assert {k:v for k,v in revised.items() if k not in ignore}=={k:v for k,v in orig.items() if k not in ignore}
        assert revised['events'][0]['action']=='Обновлены данные перевозки'
        assert api('data')['balances']==stock_before
        assert doc(payment)['total']==1000
        bad('transport-data',payload)
        assert api('transport-data',dict(payload,rev=revised['rev']))['rev']==revised['rev']
        print('PASS: saved transport data, rejection atomicity, source snapshots, 1/2/60 lines, unknown vs zero, original XLSX/PDF, typed shipment tags, presets and mixed packet.')
        with sync_playwright() as pw:
            br=pw.chromium.launch(executable_path=os.environ.get('CHROMIUM') or None,args=['--no-sandbox'])
            p=br.new_page(viewport={'width':390,'height':844},locale='ru-RU',accept_downloads=True)
            errors=[];p.on('pageerror',lambda err:errors.append(str(err)));p.on('dialog',lambda dialog:dialog.accept())
            p.goto(url);p.get_by_role('button',name='Отгрузки',exact=True).click()
            p.get_by_role('button',name=f'{ship["num"]:05}',exact=True).click()
            details=p.locator('#transport-details')
            details.locator('summary').first.click()
            expect(details.locator('[data-transport=carrier]')).to_have_value(data['carrier'])
            expect(details.locator('[data-transport=actual_load]')).to_have_value(data['actual_load'])
            details.locator('[data-transport=freight]').fill('456,78')
            details.locator('[data-transport=driver]').fill('Демо новый водитель')
            details.locator('[data-transport=vehicle_number]').fill('ДЕМО 002')
            def menu(name,link=False):
                if not p.locator('details[open] summary').filter(has_text='Печать').count():
                    p.locator('summary').filter(has_text='Печать').click()
                p.get_by_role('link' if link else 'button',name=name,exact=True).click()
            title=transport.TITLE
            menu(title+' · Печать')
            expect(p.get_by_text('Сначала сохрани изменения.',exact=True)).to_be_visible()
            p.get_by_role('button',name='Сохранить',exact=True).click()
            expect(p.locator("[data-transport=freight]")).to_have_value("456.78")
            current=doc(ship);assert current['transport']['driver']=='Демо новый водитель'
            assert current['transport']['freight']=='456.78'
            assert custom(current)['A3'].value=='ДЕМО 002'
            bad('packet-print',body)
            p.evaluate("window.print=()=>document.body.dataset.printed='yes'")
            menu(title+' · Печать')
            expect(p.locator("body")).to_have_attribute("data-printed","yes")
            expect(p.locator('#paper')).to_contain_text('Демо новый водитель')
            with fitz.open(stream=p.pdf(prefer_css_page_size=True),filetype='pdf') as pdf:
                text=' '.join(x.get_text() for x in pdf)
                assert 'ПРОЕКТ ДЛЯ ПОДГОТОВКИ' in text and 'Демо новый водитель' in text
                assert all('ПРОЕКТ ДЛЯ ПОДГОТОВКИ' in x.get_text() for x in pdf)
            with p.expect_download() as downloaded:menu(title+' · Excel',True)
            w=sheet(Path(downloaded.value.path()).read_bytes());assert 456.78 in flat(w)
            menu('Комплект…')
            expect(p.locator('#packet-preset')).to_have_value(str(preset['id']))
            expect(p.locator('#print-packet output')).to_contain_text('Экземпляров — 1')
            p.get_by_role('button',name='Отмена',exact=True).click()
            create('payment',parent=ship['id'],amount='10')
            p.reload();p.get_by_role('button',name='Отгрузки',exact=True).click()
            p.get_by_role('button',name=f'{ship["num"]:05}',exact=True).click()
            details.locator('summary').first.click()
            details.locator('[data-transport=actual_unload]').fill('2026-12-03T11:00')
            address=p.locator('[data-key=address]')
            prior=address.input_value()
            address.fill('Несохранённое изменение адреса')
            details.get_by_role('button',name='Сохранить только данные перевозки').click()
            expect(p.get_by_text('Изменены и другие поля отгрузки. Сначала сохраните или отмените эти изменения.',exact=True)).to_be_visible()
            assert doc(ship)['transport']['actual_unload']==data['actual_unload']
            address.fill(prior)
            details.get_by_role('button',name='Сохранить только данные перевозки').click()
            expect(p.get_by_text('Данные перевозки сохранены',exact=True)).to_be_visible()
            current=doc(ship)
            assert current['transport']['actual_unload']=='2026-12-03T11:00' and current['address']==prior
            menu('Настроить...')
            expect(p.get_by_role('link',name='Основа проекта ТН')).to_be_visible()
            expect(p.get_by_text('{{Перевозчик}}',exact=True)).to_be_visible()
            assert not errors,errors
            br.close()
        proc.terminate();proc.wait();proc,url=start()
        assert doc(ship)['transport']==current['transport']
        assert api(f"docs/{ship['id']}/packet")['presets'][0]['id']==preset['id']
        print('PASS: mobile metadata save, dirty guard, actual browser PDF/XLSX, preset, layout dictionary and restart.')
    finally:
        proc.terminate();proc.wait()
if __name__=='__main__':
    with TemporaryDirectory() as t:run(Path(t))
