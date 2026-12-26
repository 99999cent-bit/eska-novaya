"""Synthetic tests for wide editable forms and local sale print sets."""
import base64
import io
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
from urllib.error import HTTPError
from urllib.request import Request,urlopen
from zipfile import ZipFile

from openpyxl import load_workbook
from playwright.sync_api import sync_playwright,expect

ROOT=Path(__file__).resolve().parent

def book(raw):
    return load_workbook(io.BytesIO(raw))

def encode(w):
    buf=io.BytesIO()
    w.save(buf)
    return base64.b64encode(buf.getvalue()).decode()

def pages(path):
    data=subprocess.check_output(['pdftotext','-layout',str(path),'-'],text=True)
    return [' '.join(p.split()) for p in data.split('\f') if p.strip()]

def run(folder):
    proc=subprocess.Popen([sys.executable,str(ROOT/'server.py'),'--no-browser','--port','0',
                           '--db',str(folder/'packet.sqlite')],stdout=subprocess.PIPE,text=True)
    try:
        url=proc.stdout.readline().split()[1]
        def api(path,obj=None):
            data=json.dumps(obj).encode() if obj is not None else None
            req=Request(url+'api/'+path,data=data,headers={'Content-Type':'application/json'})
            with urlopen(req,timeout=255) as res:
                return json.load(res) if 'json' in res.headers['Content-Type'] else res.read()
        def bad(path,obj=None):
            try:api(path,obj)
            except HTTPError as exc:assert exc.code==400,json.load(exc)
            else:raise AssertionError(path)
        api('settings',dict(organization='Учебная организация',warehouse='Демо склад',allow_negative=True))
        buyer=api('clients',dict(name='Демо получатель'))['id']
        product=api('catalog',dict(name='Кабель демо',sku='001',unit='м'))['id']
        line=dict(product=product,qty='2.5',price='120',discount=10,vat_rate='20',
                  packages=2,per_package='1.25',gross_mass='3.125',net_mass='2.8')
        def create(kind,parent=None,**kw):
            return api('docs',dict(kind=kind,client=buyer,items=kw.pop('items',[line,line]),
                                   vat_mode='included',posted=kw.pop('posted',True),parent=parent,**kw))
        order=create('order')
        invoice=create('invoice',order['id'])
        ship=create('shipment',invoice['id'],shipping=dict(authority_no='ДЕМО-7',accepted_by='Демо склад'))
        ret=create('return',ship['id'],items=[line])
        unrelated=create('order')
        api('deals',dict(source=order['id'],source_rev=order['rev'],date='2026-12-01',days=4,unit='work'))
        def route(d,name='packet'):return f"docs/{d['id']}/{name}"
        bad(route(create('shipment',posted=False)))
        bad(route(create('shipment',status='cancel')))
        raw=api('layout-example/torg12')
        t=book(raw)
        assert t.active['BA33'].value=='{{Сумма}}' and t.active.print_title_rows=='$29:$32'
        def upload(t,**kw):
            return dict(kind='shipment',title='Моя накладная',file=encode(t),**kw)
        bad('layouts',dict(upload(t),kind='invoice'))
        for invalid in ['BM1','A401']:
            wrong=book(raw)
            wrong.active[invalid]='{{Номер}}'
            bad('layouts',upload(wrong))
        wrong=book(raw)
        wrong.active.merge_cells('AZ32:BB33')
        bad('layouts',upload(wrong))
        t.active['L27']='НАКЛАДНАЯ ДЕМО'
        layout=api('layouts',upload(t))['id']
        filled=book(api(route(ship,'layout-'+str(layout)))).active
        assert filled['D33'].value.startswith('Кабель демо') and filled['A34'].value==2
        assert filled['BB21'].value=='Д-00001' and filled['BB23'].value=='01.12.2026'
        assert filled['W33'].value=='006' and filled['AC33'].value==1.25
        assert filled['AN33'].value==90 and filled['BA33'].value==270 and filled['BA35'].value==540
        assert filled['AK45'].value=='ДЕМО-7' and filled['AX50'].value=='Демо склад'
        assert 'AP39:BC40' in filled.merged_cells and filled['AP39'].value==5.6
        assert filled.print_title_rows=='$29:$32' and '$BD$56' in filled.print_area
        assert '{{' not in str(list(filled.values))
        large=create('shipment',items=[line]*60)
        multi=book(api(route(large,'layout-'+str(layout)))).active
        assert multi['A92'].value==60 and multi['BA93'].value==16200
        assert multi.print_title_rows=='$29:$32' and 'AP97:BC98' in multi.merged_cells
        assert multi['AP97'].value==168 and multi['AP99'].value==187.5
        edge=book(api('layout-example'))
        edge.active.merge_cells('Z7:AB7')
        edge.active['Z7']='{{Артикул}}'
        edge.active['BL7']='{{Количество}}'
        edge.active.merge_cells('Y8:AA9')
        edge.active['Y8']='{{Номер}}'
        sid=api('layouts',dict(upload(edge),kind='order',title='Широкий'))['id']
        wide=book(api(route(order,'layout-'+str(sid)))).active
        assert wide['BL8'].value==2.5 and wide['Z8'].value=='001'
        assert 'Z8:AB8' in wide.merged_cells and 'Y9:AA10' in wide.merged_cells
        print('PASS: custom TORG-12, A–BL, shifted merges, title rows, quantities, VAT and contract.')
        state=api(route(order))
        expected={order['id'],invoice['id'],ship['id'],ret['id']}
        for source in (order,invoice,ship,ret):
            choices=api(route(source))['documents']
            assert choices[0]['id']==source['id'] and {x['id'] for x in choices}==expected
        def choice(d,form,copies=1):
            group=next(x for x in state['documents'] if x['id']==d['id'])
            item=next(f for f in group['forms'] if f['form']==form)
            return dict(id=d['id'],form=form,version=item['version'],copies=copies)
        def request(*rows):return dict(source=order['id'],rev=order['rev'],rows=rows)
        a=choice(order,'order',2)
        b=choice(invoice,'invoice')
        c=choice(ship,'layout-'+str(layout))
        for args in [[],[a,a],[dict(a,id=unrelated['id'])],[dict(a,version=[8])],[dict(b,form='waybill')],
                     [dict(a,copies=50),b],*[ [dict(a,copies=n)] for n in (False,0,-1,1.5,'1',51)]]:
            bad('packet-print',request(*args))
        bad('packet-pdf',dict(request(a),rev=99))
        forms=api('packet-print',request(a,b,c,choice(order,'contract'),choice(ret,'movement')))
        assert [x['copies'] for x in forms]==[2,1,1,1,1]
        assert 'НАКЛАДНАЯ ДЕМО' in str(forms[2]['grid']['pages'])
        assert 'ДЕМО-7' in str(forms[2]['grid']['pages'])
        cells=forms[2]['grid']['pages'][0][32][1]
        assert [7,3,'3,125',1] in cells and [6,4,'270,00',1] in cells,cells
        assert 'Возврат от покупателя' in str(forms[4]['grid']['rows'])
        data=api('packet-xlsx',request(c,a,b))
        with ZipFile(io.BytesIO(data)) as archive:
            assert archive.namelist()==[f'01-layout-{layout}-01.xlsx','02-order-01.xlsx','02-order-02.xlsx','03-invoice-01.xlsx']
            first,second,third,last=[archive.read(name) for name in archive.namelist()]
            assert second==third
            assert list(book(first).active.values)==list(filled.values)
            assert book(first).active.print_title_rows=='$29:$32'
            assert list(book(second).active.values)==list(book(api(route(order,'order-xlsx'))).active.values)
            assert list(book(last).active.values)==list(book(api(route(invoice,'invoice-xlsx'))).active.values)
        bad('packet-xlsx',request(dict(c,id=unrelated['id'])))
        bad('packet-xlsx',request(dict(a,copies=51)))
        wide=api('packet-print',request(choice(ship,'upd'),choice(ship,'landscape')))
        assert all(item['grid']['landscape'] for item in wide)
        api('layouts',dict(id=layout,rev=1))
        bad('packet-print',request(c))
        bad('packet-xlsx',request(c))
        api('layouts',dict(id=layout,rev=2))
        bad('packet-print',request(c))
        print('PASS: four entry points, link boundaries, duplicates, versions, limits, contracts, returns.')
        with sync_playwright() as pw:
            br=pw.chromium.launch(executable_path=os.environ.get('CHROMIUM') or None,args=['--no-sandbox'])
            p=br.new_page(viewport={'width':390,'height':844},locale='ru-RU')
            p.set_default_timeout(6000)
            p.goto(url)
            errors=[]
            p.on('pageerror',lambda err:errors.append(str(err)))
            def click(name):p.get_by_role('button',name=name,exact=True).click()
            click('00001')
            def menu():
                p.locator('summary').filter(has_text='Печать').click()
                click('Комплект…')
                expect(p.locator('#print-packet')).to_be_visible()
            menu()
            box=p.locator('#print-packet')
            expect(box.get_by_role('checkbox',checked=True)).to_have_count(1)
            box.get_by_role('checkbox',name='Заказ покупателя',exact=True).uncheck()
            expect(box.get_by_role('button',name='Распечатать',exact=True)).to_be_disabled()
            expect(box.get_by_role('button',name='Скачать Excel (ZIP)',exact=True)).to_be_disabled()
            click('Отмена')
            expect(box).not_to_be_visible()
            if p.locator('details[open] summary').filter(has_text='Печать').count():
                click('Комплект…')
            else:menu()
            expect(box.get_by_role('checkbox',checked=True)).to_have_count(1)
            box.get_by_role('spinbutton').first.fill('2')
            box.get_by_role('checkbox',name='Счёт на оплату',exact=True).check()
            box.get_by_role('checkbox',name='Моя накладная',exact=True).check()
            expect(box.locator('output')).to_contain_text('Экземпляров — 4')
            if os.environ.get('QA_SCREEN'):p.screenshot(path=str(folder/'packet.png'))
            p.evaluate("window.print=()=>document.body.dataset.printed='yes'")
            click('Печать в браузере' if state['pdf'] else 'Распечатать')
            expect(p.locator('body')).to_have_attribute('data-printed','yes')
            expect(p.locator('#paper .packet-copy')).to_have_count(4)
            expect(p.locator('#paper .packet-copy').last).to_contain_text('НАКЛАДНАЯ ДЕМО')
            expect(p.locator('#paper .packet-copy').last).to_contain_text('3,125')
            p.pdf(path=str(folder/'browser.pdf'),prefer_css_page_size=True)
            if shutil.which('pdftotext'):
                printed=pages(folder/'browser.pdf')
                assert len(printed)==4 and 'ЗАКАЗ' in printed[0] and 'ЗАКАЗ' in printed[1] and 'НАКЛАДНАЯ ДЕМО' in printed[3],list(map(len,printed))
            assert not errors,errors
            print('PASS: mobile dialog, cancel, counts, custom form, browser PDF and page order.')
            if p.locator('details[open] summary').filter(has_text='Печать').count():click('Комплект…')
            else:menu()
            box.get_by_role('checkbox',name='Моя накладная',exact=True).check()
            with p.expect_download() as downloaded:click('Скачать Excel (ZIP)')
            assert downloaded.value.suggested_filename=='Комплект-00001.zip'
            with ZipFile(downloaded.value.path()) as archive:
                assert archive.namelist()==['01-order-01.xlsx',f'02-layout-{layout}-01.xlsx']
            expect(box).not_to_be_visible()
            print('PASS: ordered XLSX archive, standalone export equivalence, copies, stale validation and mobile download.')
            if state['pdf']:
                if p.locator('details[open] summary').filter(has_text='Печать').count():click('Комплект…')
                else:menu()
                box.get_by_role('spinbutton').first.fill('2')
                box.get_by_role('checkbox',name='Моя накладная',exact=True).check()
                with p.expect_download(timeout=255000) as download:click('Распечатать')
                saved=download.value.path()
                assert saved.read_bytes().startswith(b'%PDF-')
                if shutil.which('pdftotext'):
                    printed=pages(saved)
                    assert len(printed)==3 and printed[0]==printed[1] and 'ЗАКАЗ' in printed[0]
                    assert 'НАКЛАДНАЯ ДЕМО' in printed[2] and 'ДЕМО-7' in printed[2]
                print('PASS: single downloaded PDF with two copies and a custom shipment.')
            for label,first in [('Счета покупателям','Счёт на оплату'),('Отгрузки','ТОРГ-12 · книжная A4'),
                                ('Возвраты покупателей','Возврат покупателя')]:
                click('Закрыть')
                click(label)
                click('00001')
                menu()
                expect(box.get_by_role('checkbox',name=first,exact=True)).to_be_checked()
                expect(box.locator('h3')).to_have_count(4)
                click('Отмена')
            assert not errors,errors
            br.close()
    finally:
        proc.terminate()
        proc.wait()

if __name__=='__main__':
    with tempfile.TemporaryDirectory() as tmp:run(Path(tmp))
