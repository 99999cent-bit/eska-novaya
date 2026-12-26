"""Revision-bound shipment packing check on synthetic goods and counts."""
import json
import os
from base64 import b64encode
from io import BytesIO
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
from urllib.error import HTTPError
from urllib.request import Request, urlopen

from openpyxl import Workbook, load_workbook
from playwright.sync_api import expect, sync_playwright


def check(url):
    def api(path, body=None):
        data=None if body is None else json.dumps(body).encode()
        with urlopen(Request(url+'api/'+path,data,{'Content-Type':'application/json'}),timeout=30) as res:
            return json.load(res) if 'json' in res.headers['Content-Type'] else res.read()
    def bad(path, body=None):
        try:
            api(path,body)
        except HTTPError as ex:
            assert ex.code==400
        else:
            raise AssertionError('Malformed or stale check accepted')

    api('settings',dict(allow_negative=True,organization='Демо поставщик',warehouse='Демо склад'))
    client=api('clients',dict(name='Демо клиент'))['id']
    def item(name,code,quantity,kind='product'):
        product=api('catalog',dict(name=name,barcode=code,item_type=kind))['id']
        return dict(product=product,qty=quantity,price='10')
    first=item('Учебный товар','001234','1.25')
    left=item('Учебный дубль А','00999','1')
    right=item('Учебный дубль Б','00999','2')
    service=item('Демо услуга','00888','1','service')
    payload=dict(kind='shipment',client=client,posted=False,items=[first,dict(first,qty='1'),left,right,service])
    shipment=api('docs',payload)
    path=f"docs/{shipment['id']}"
    route=path+'/packing-check'
    before=api(path)
    options=api(route)
    assert [r['expected'] for r in options['rows']]==[2250,1000,2000]
    assert options['rows'][0]['barcodes']==['001234'] and not options['checked_at']
    counts={str(x['product']):x['expected'] for x in options['rows']}
    body=dict(id=shipment['id'],rev=shipment['rev'],counts=counts)
    bad('packing-check',dict(body,counts=counts|{str(left['product']):1100}))
    bad('packing-check',dict(body,counts=counts|{str(service['product']):1000}))
    bad('packing-check',dict(body,counts=counts|{str(left['product']):True}))
    assert api(path)==before
    canceled=api('docs',dict(payload,status='cancel'))
    only_services=api('docs',dict(payload,items=[service]))
    for d in (canceled,only_services):
        bad(f"docs/{d['id']}/packing-check")

    with sync_playwright() as pw:
        browser=pw.chromium.launch(executable_path=os.getenv('CHROMIUM') or None,args=['--no-sandbox'])
        page=browser.new_page(viewport={'width':390,'height':844})
        page.goto(url)
        def click(name):page.get_by_role('button',name=name,exact=True).click()
        click('Отгрузки');click('00001');click('Проверить комплектацию')
        box=page.locator('#packing-check')
        scan=box.get_by_label('Штрихкод',exact=True)
        for code,message in [('00888','не найден'),('00999','нескольких'),('001234','Учтено')]:
            scan.fill(code);scan.press('Enter')
            expect(box.get_by_role('status')).to_contain_text(message)
        actual=box.get_by_label('Факт · Учебный товар',exact=True)
        expect(actual).to_have_value('1')
        actual.fill('2,251')
        expect(box.locator(f"[data-packing-diff='{first['product']}']")).to_have_text('+0,001')
        submit=box.get_by_role('button',name='Сохранить проверку')
        expect(submit).to_be_disabled()
        click('Отмена')
        assert not api(route)['checked_at']
        click('Проверить комплектацию')
        actual.fill('2,250')
        box.get_by_label('Факт · Учебный дубль А').fill('1')
        box.get_by_label('Факт · Учебный дубль Б').fill('2')
        expect(submit).to_be_enabled()
        submit.click()
        expect(page.locator('#toast')).to_have_text('Комплектация проверена')
        expect(page.get_by_text('Комплектация проверена',exact=True).first).to_be_visible()
        browser.close()

    saved=api(path)
    assert saved['packing_checked_at'] and saved['rev']==shipment['rev']
    assert {k:v for k,v in saved.items() if k not in ('packing_checked_at','events')}=={
        k:v for k,v in before.items() if k not in ('packing_checked_at','events')}
    assert len(saved['events'])==len(before['events'])+1
    assert api('packing-check',body)['events']==saved['events']
    updated=api('docs',dict(payload,id=shipment['id'],rev=shipment['rev'],comment='Демо изменение'))
    assert updated['rev']>shipment['rev'] and not api(route)['checked_at']
    bad('packing-check',body)
    check_order(api, bad, url, payload, first, left, service)
    print('PASS: saved shipment snapshot, combined goods, services excluded, scanner focus, partial and extra counts, revision invalidation and no stock movement.')


def check_order(api,bad,url,payload,first,other,service):
    base=dict(payload,kind='order',items=[dict(first,qty='1'),service])
    order=api('docs',base)
    unchecked=api('docs',dict(base,items=[other]))
    route=f"docs/{order['id']}"
    before=api(route)
    invoice=api('docs',dict(base,kind='invoice',parent=order['id']))
    bad(f"docs/{invoice['id']}/packing-check")
    with sync_playwright() as pw:
        browser=pw.chromium.launch(executable_path=os.getenv('CHROMIUM') or None,args=['--no-sandbox'])
        page=browser.new_page(viewport={'width':390,'height':844})
        page.goto(url)
        def click(name):page.get_by_role('button',name=name,exact=True).click()
        click('00001');click('Проверить комплектацию')
        scan=page.locator('#packing-barcode')
        scan.fill('001234');scan.press('Enter')
        click('Сохранить проверку')
        expect(page.locator('#toast')).to_have_text('Комплектация проверена')
        click('Закрыть');click('Фильтр')
        form=page.locator('#filters')
        form.locator('[name=packing_checked_at]').select_option('1')
        form.locator('button.primary').click()
        expect(page.locator('#doc-table tbody tr')).to_have_count(1)
        expect(page.get_by_role('button',name='00001',exact=True)).to_be_visible()
        browser.close()

    saved=api(route)
    assert saved['rev']==order['rev'] and saved['packing_checked_at']
    assert saved['items']==before['items'] and saved['status']==before['status']
    assert saved['posted']==before['posted'] and saved['reserved_qty']==before['reserved_qty']
    config=api('data')['journalViews']['order']
    cols=config['columns']
    next(x for x in cols if x['key']=='packing_checked_at')['shown']=True
    view=api('journal-view',dict(kind='order',rev=config['rev'],columns=cols,size=25,pin=''))
    rows=[dict(id=d['id'],rev=d['rev']) for d in (order,unchecked)]
    raw=api('journal-xlsx',dict(kind='order',viewRev=view['rev'],rows=rows))
    values=list(load_workbook(BytesIO(raw)).active.values)
    column=values[2].index('Комплектация проверена')
    assert [row[column] for row in values[3:5]]==['Да','Нет']
    book=Workbook();book.active.append(['{{Строка.№}}','{{Строка.КомплектацияПроверена}}'])
    buffer=BytesIO();book.save(buffer)
    layout=api('layouts',dict(kind='list-order',title='Демо проверка',file=b64encode(buffer.getvalue()).decode()))['id']
    raw=api('journal-xlsx',dict(kind='order',layout=layout,layoutRev=1,rows=rows))
    assert list(load_workbook(BytesIO(raw)).active.values)==[(1,'Да'),(2,'Нет')]
    api('docs',dict(base,id=order['id'],rev=order['rev'],comment='Демо правка'))
    assert not api(route)['packing_checked_at']
    assert not next(d for d in api('data')['docs'] if d['id']==order['id'])['packing_checked_at']
    print('PASS: order check, independent invoice, filtered journal, spreadsheet column/tag and revision reset.')


if __name__=='__main__':
    with TemporaryDirectory() as folder,subprocess.Popen(
        [sys.executable,str(Path(__file__).with_name('server.py')),'--no-browser','--port','0','--db',str(Path(folder)/'test.sqlite')],
        stdout=subprocess.PIPE,text=True,
    ) as proc:
        try:
            check(proc.stdout.readline().split()[1])
        finally:
            proc.terminate()
