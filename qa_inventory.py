"""Inventory test: counted stock versus book stock, atomic reconciliation and reversal."""
from pathlib import Path
from io import BytesIO
import json
import os
import subprocess
import sys
import tempfile
from urllib.request import Request,urlopen
from urllib.error import HTTPError

from openpyxl import load_workbook
from playwright.sync_api import sync_playwright,expect


def test(folder):
    db=folder/'counts.sqlite'
    command=[sys.executable,str(Path(__file__).with_name('server.py')),'--no-browser','--port','0','--db',str(db)]
    proc=subprocess.Popen(command,stdout=subprocess.PIPE,text=True)
    try:
        url=proc.stdout.readline().split()[1]
        def api(path,obj=None):
            data=json.dumps(obj).encode() if obj is not None else None
            with urlopen(Request(url+'api/'+path,data=data,headers={'Content-Type':'application/json'}),timeout=10) as res:
                return json.load(res) if 'json' in res.headers.get('Content-Type','') else res.read()
        def bad(path,obj):
            try:api(path,obj)
            except HTTPError as exc:assert exc.code==400,json.load(exc)
            else:raise AssertionError(path)
        api('settings',dict(warehouse='Основной',organization='Учебная организация',allow_negative=False,protect_reserve=True))
        a=api('catalog',dict(name='Шнур',sku='001',price=50,barcode='CODE-001'))['id']
        b=api('catalog',dict(name='Втулка',sku='002',price=20,barcode='CODE-002'))['id']
        z=api('catalog',dict(name='Новый товар',sku='003',price=9,barcode='CODE-003'))['id']
        d=api('catalog',dict(name='Дубликат кода',sku='004',barcode='CODE-003'))['id']
        client=api('clients',dict(name='Демо покупатель'))['id']
        def movement(kind,rows,wh='Основной',**kw):
            return api('docs',dict(kind=kind,warehouse=wh,posted=True,items=[dict(product=k,qty=q,price=10) for k,q in rows],**kw))
        movement('receipt',[(a,'10.125'),(b,4)])
        movement('receipt',[(a,5)],wh='Резервный')
        def bal(wh='Основной'):
            return {x['id']:x['on_hand'] for x in api('data')['balances'][wh]}
        initial=bal()
        snap=api('inventory-snapshot',dict(warehouse='Основной'))
        expected={x['product']:x['expected'] for x in snap['rows']}
        assert expected==initial
        assert api('inventory-snapshot',dict(warehouse='Резервный'))['rows']
        def row(k,v,old=None):return dict(product=k,expected=expected[k] if old is None else old,actual=v)
        payload=dict(warehouse='Основной',comment='Подсчёт',rows=[row(a,'7.125'),row(b,'6'),row(z,'0')])
        for rows in ([row(a,-1)],[row(a,'0.0001')],[row(a,1),row(a,2)],[row(a,1,9999)]):
            bad('inventory',dict(payload,rows=rows))
        bad('inventory-snapshot',dict(warehouse='нет такого'))
        inv=api('inventory',payload)
        assert bal()==initial and inv['state']=='draft'
        assert inv['rows'][0]['price']==5000
        def ref(x):return dict(id=x['id'],rev=x['rev'])
        bad('inventory-apply',dict(ref(inv),rev=99))
        book=load_workbook(BytesIO(api(f"inventory/{inv['id']}/xlsx"))).active
        assert [book[f'{col}7'].value for col in 'EFG']==[10.125,7.125,-3]
        assert [book[f'{col}8'].value for col in 'EFG']==[4,6,2]
        assert book['C7'].value=='001' and book['H7'].value==50
        assert book.page_setup.orientation=='landscape' and book.print_title_rows=='$6:$6'
        # Protect a reservation. The receipt of surplus must roll back with the rejected shortage.
        order=movement('order',[(a,9)],client=client,reserve=True)
        before=api('data')
        bad('inventory-apply',ref(inv))
        after=api('data')
        assert after==before and bal()==initial
        # Release reservation through the existing order workflow.
        api('orders',dict(rows=[ref(order)],status='cancel'))
        inv=api('inventory-apply',ref(inv))
        assert inv['state']=='applied' and len(inv['movements'])==2
        assert bal()[a]==7125 and bal()[b]==6000 and bal('Резервный')[a]==5000
        for link in inv['movements']:
            stored=api('docs/'+str(link['id']))
            assert stored['inventoryOrigin']['inventory']==inv['id']
            bad('docs',dict(kind=stored['kind'],id=stored['id'],rev=stored['rev'],posted=False))
        bad('inventory-apply',ref(inv))
        bad('inventory',dict(payload,**ref(inv)))
        inv=api('inventory-reverse',ref(inv))
        assert inv['state']=='reversed' and len(inv['movements'])==4 and bal()==initial
        bad('inventory-reverse',ref(inv))
        # Stale count cannot be applied, refresh clears changed positions and requires recount.
        stale=api('inventory',payload)
        movement('receipt',[(a,1)])
        bad('inventory-apply',ref(stale))
        newrows=[row(a,'7.125',11125),row(b,6),row(z,0)]
        bad('inventory',dict(payload,**ref(stale),recount=True,rows=newrows))
        newrows[0]['actual']=''
        stale=api('inventory',dict(payload,**ref(stale),recount=True,rows=newrows))
        assert stale['rows'][0]['actual'] is None
        bad('inventory-apply',ref(stale))
        newrows[0]['actual']='10.125'
        stale=api('inventory',dict(payload,**ref(stale),rows=newrows))
        stale=api('inventory-apply',ref(stale))
        assert bal()[a]==10125 and bal()[b]==6000
        # Reversal of this correction consumes surplus B. Make stock insufficient, test rollback.
        movement('writeoff',[(b,5)])
        before=api('data')
        bad('inventory-reverse',ref(stale))
        assert api('data')==before
        movement('receipt',[(b,5)])
        stale=api('inventory-reverse',ref(stale))
        assert stale['state']=='reversed'
        assert bal()[a]==11125 and bal()[b]==4000
        print('PASS: fractional/zero counts, independent warehouses, snapshot, reservation rollback, stale check, reversal and movement locks.')
        with sync_playwright() as pw:
            br=pw.chromium.launch(executable_path=os.environ.get('CHROMIUM') or None,args=['--no-sandbox'])
            p=br.new_page(viewport={'width':390,'height':844},locale='ru-RU')
            p.set_default_timeout(7000)
            p.on('dialog',lambda dialog:dialog.accept())
            errors=[]
            p.on('pageerror',lambda ex:errors.append(str(ex)))
            p.goto(url)
            def click(name):p.get_by_role('button',name=name,exact=True).click()
            click('Склад');click('Остатки')
            p.locator('#stock-store').select_option('Резервный')
            click('Инвентаризация склада')
            expect(p.locator('#inv-warehouse')).to_have_value('Резервный')
            click('Дополнить из остатков')
            expect(p.locator('.inventory-table tbody tr')).to_have_count(1)
            click('Закрыть')
            click('Склад');click('Инвентаризации');click('+ Инвентаризация')
            p.locator('#inv-warehouse').select_option('Основной')
            expect(p.locator('#inv-warehouse')).to_have_value('Основной')
            click('Дополнить из остатков')
            expect(p.locator('.inventory-table tbody tr')).to_have_count(2)
            p.get_by_label('Поиск в позициях инвентаризации').fill('001')
            expect(p.locator('.inventory-table tbody tr:visible')).to_have_count(1)
            p.get_by_label('Поиск в позициях инвентаризации').fill('')
            expect(p.locator('.inventory-table tbody tr:visible')).to_have_count(2)
            p.get_by_label('Факт Шнур',exact=True).fill('10')
            p.get_by_label('Факт Втулка',exact=True).fill('7')
            p.get_by_label('Штрихкод для подсчёта').fill('CODE-001')
            click('+1 по штрихкоду')
            expect(p.get_by_label('Факт Шнур',exact=True)).to_have_value('11')
            p.get_by_label('Штрихкод для подсчёта').fill('CODE-003')
            click('+1 по штрихкоду')
            expect(p.locator('.error')).to_contain_text('нескольким товарам')
            p.get_by_label('Товар для инвентаризации').select_option(str(z))
            click('Добавить')
            p.get_by_label('Факт Новый товар',exact=True).fill('0')
            click('Сохранить')
            expect(p.get_by_role('button',name='Провести расхождения')).to_be_enabled()
            p.get_by_text('Печать ▾',exact=True).click()
            with p.expect_download() as grab:p.get_by_role('link',name='Ведомость · Excel').click()
            filled=load_workbook(BytesIO(grab.value.path().read_bytes())).active
            assert filled['F7'].value==7 and filled['F8'].value==11 and filled['F9'].value==0,list(filled.values)
            p.evaluate("window.print=()=>document.body.dataset.printed='yes'")
            if not p.locator('details[open] summary').filter(has_text='Печать').count():p.get_by_text('Печать ▾',exact=True).click()
            click('Печатная ведомость')
            expect(p.locator('body')).to_have_attribute('data-printed','yes')
            expect(p.locator('#paper thead')).to_contain_text('Факт')
            click('Провести расхождения')
            expect(p.locator('.hline .tag')).to_have_text('Проведена')
            assert bal()[a]==11000 and bal()[b]==7000
            p.get_by_role('button',name='Оприходование №',exact=False).click()
            expect(p.locator('h1')).to_contain_text('Оприходование')
            expect(p.locator('.info')).to_contain_text('инвентаризацией')
            expect(p.get_by_role('button',name='Сохранить',exact=True)).to_have_count(0)
            click('Вернуться к инвентаризации')
            click('Сторнировать движения')
            expect(p.locator('.hline .tag')).to_have_text('Сторнирована')
            assert bal()[a]==11125 and bal()[b]==4000
            assert not errors,errors
            br.close()
        proc.terminate();proc.wait()
        proc=subprocess.Popen(command,stdout=subprocess.PIPE,text=True)
        url=proc.stdout.readline().split()[1]
        assert all(x['state']=='reversed' for x in api('data')['inventory'])
        assert bal()[a]==11125 and bal()[b]==4000
        print('PASS: mobile create, scan, saved worksheet, print grid, apply, linked movement read-only, reversal, restart.')
        products=[api('catalog',dict(name='Демо позиция '+str(i).zfill(3),sku='INV-'+str(i).zfill(3)))['id'] for i in range(60)]
        many=api('inventory',dict(warehouse='Резервный',comment='Длинная ведомость',
            rows=[dict(product=i,expected=0,actual=0) for i in products]))
        long=load_workbook(BytesIO(api(f"inventory/{many['id']}/xlsx"))).active
        assert long['C7'].value=='INV-000' and long['C66'].value=='INV-059'
        assert long['F66'].value==0 and long['G66'].value==0
        with sync_playwright() as pw:
            br=pw.chromium.launch(executable_path=os.environ.get('CHROMIUM') or None,args=['--no-sandbox'])
            p=br.new_page(viewport={'width':1280,'height':900})
            p.goto(url)
            for name in ('Склад','Инвентаризации',str(many['id']).zfill(5)):
                p.get_by_role('button',name=name,exact=True).click()
            p.evaluate("window.print=()=>document.body.dataset.printed='yes'")
            p.get_by_text('Печать ▾',exact=True).click()
            p.get_by_role('button',name='Печатная ведомость',exact=True).click()
            expect(p.locator('body')).to_have_attribute('data-printed','yes')
            expect(p.locator('#paper .journal-layout tbody tr')).to_have_count(65)
            try:
                import fitz
            except ImportError:fitz=None
            if fitz:
                path=folder/'inventory.pdf'
                p.pdf(path=str(path),prefer_css_page_size=True)
                with fitz.open(path) as pdf:
                    assert len(pdf)>1
                    text=" ".join(page.get_text() for page in pdf)
                    assert all(text.count('INV-'+str(i).zfill(3))==1 for i in range(60))
                    assert all(page.rect.width>page.rect.height and 'Разница' in page.get_text() for page in pdf)
            br.close()
        print('PASS: 60 positions, numeric zero values, XLSX and repeated titles in landscape PDF.')
    finally:
        proc.terminate();proc.wait()

if __name__=='__main__':
    with tempfile.TemporaryDirectory() as tmp:test(Path(tmp))
