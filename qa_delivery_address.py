"""Saved sales addresses, published XLSX expressions and browser filtering."""
from base64 import b64encode
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from urllib.error import HTTPError
from urllib.request import Request, urlopen
import json
import os
import subprocess
import sys

from openpyxl import Workbook, load_workbook
from playwright.sync_api import expect, sync_playwright


def check(url):
    def api(path, body=None):
        data=None if body is None else json.dumps(body).encode()
        with urlopen(Request(url+'api/'+path,data,{'Content-Type':'application/json'}),timeout=30) as res:
            return json.load(res) if 'json' in res.headers['Content-Type'] else res.read()

    api('settings',dict(organization='Учебная организация',warehouse='Учебный склад',allow_negative=True))
    client=api('clients',dict(name='Учебный покупатель',address='Адрес справочника'))['id']
    product=api('catalog',dict(name='Учебный товар'))['id']
    base=dict(kind='order',client=client,posted=True,items=[dict(product=product,qty='2',price='12')])
    legacy=api('docs',base|dict(address='Старый учебный адрес',address_note='Ворота'))
    parts=dict(country='Страна ДЕМО',region='Область ДЕМО',postal_code='001234',city='Город ДЕМО',
               street='Улица ДЕМО',house='1/2',apartment='005',additional='=НЕ ФОРМУЛА')
    order=api('docs',base|dict(address='',address_note='Ключ у условного поста',delivery_address=parts))
    full='001234, Страна ДЕМО, Область ДЕМО, Город ДЕМО, Улица ДЕМО, 1/2, 005, =НЕ ФОРМУЛА'
    assert order['address']==full and order['address_text']==''
    assert order['delivery_address']==parts
    before=api(f"docs/{order['id']}")
    for invalid in ([], {'street':True}, {'street':'a'*101}, {'city':'Демо\x00город'}):
        try:
            api('docs',base|dict(id=order['id'],rev=order['rev'],delivery_address=invalid))
        except HTTPError as ex:
            assert ex.code==400
        else:
            raise AssertionError('Invalid address accepted')
    assert api(f"docs/{order['id']}")==before
    order=api('docs',base|dict(id=order['id'],rev=order['rev'],address=full))
    assert order['delivery_address']==parts and order['address_text']==''
    invoice=api('docs',base|dict(kind='invoice',parent=order['id']))
    ship=api('docs',base|dict(kind='shipment',parent=invoice['id'],address='Отдельная строка для печати'))
    assert invoice['address']==full and ship['delivery_address']==parts
    assert ship['address_note']==order['address_note']
    assert ship['address']=='Отдельная строка для печати'
    calc=load_workbook(BytesIO(api(f"docs/{order['id']}/order-xlsx"))).active
    assert full in [v for row in calc.values for v in row]

    exprs=('country.name','region.name','postalCode','city','street','house','apartment','addInfo','comment')
    tags=['${o.address.'+part+'}' for part in exprs]+['${o.addressFull}']
    dictionary=api('data')['layoutInfo']['tags']
    for kind,doc,address in (('order',order,full),('shipment',ship,ship['address'])):
        assert set(tags)<={row['tag'] for row in dictionary[kind]['fixed']}
        book=Workbook();book.active.append(tags)
        buf=BytesIO();book.save(buf)
        layout=api('layouts',dict(kind=kind,title='Учебная адресная форма',file=b64encode(buf.getvalue()).decode()))['id']
        raw=api(f"docs/{doc['id']}/layout-{layout}")
        row=load_workbook(BytesIO(raw)).active[1]
        assert [x.value for x in row]==list(parts.values())+[order['address_note'],address]
        assert row[7].data_type=='s'
        if kind=='order':
            raw=api(f"docs/{legacy['id']}/layout-{layout}")
            values=next(load_workbook(BytesIO(raw)).active.values)
            assert all(v in ('',None) for v in values[:8]) and values[8:]==('Ворота','Старый учебный адрес')

    with sync_playwright() as pw:
        browser=pw.chromium.launch(executable_path=os.getenv('CHROMIUM') or None,args=['--no-sandbox'])
        page=browser.new_page(viewport={'width':390,'height':844})
        page.goto(url)
        def click(name):page.get_by_role('button',name=name,exact=True).click()
        click('Фильтр')
        form=page.locator('#filters')
        form.locator('[name=address_note]').fill('УСЛОВНОГО')
        form.locator('[name=address]').fill('улица демо')
        form.locator('button.primary').click()
        expect(page.locator('#doc-table tbody tr')).to_have_count(1)
        click(f"{order['num']:05}")
        city=page.locator('[data-delivery-address=city]')
        expect(city).to_have_value(parts['city'])
        assert page.locator('[data-key=address]').input_value()==''
        city.fill('Другой учебный город')
        click('Сохранить')
        expect(page.locator('#toast')).to_contain_text('Документ сохранён')
        saved=api(f"docs/{order['id']}")
        assert 'Другой учебный город' in saved['address']
        assert api(f"docs/{ship['id']}")['delivery_address']==parts
        browser.close()
    print('PASS: detailed and legacy addresses, validation, snapshots, XLSX formulas, address override, mobile editor and filters.')


if __name__=='__main__':
    with TemporaryDirectory() as folder,subprocess.Popen(
        [sys.executable,str(Path(__file__).with_name('server.py')),'--no-browser','--port','0','--db',str(Path(folder)/'test.sqlite')],
        stdout=subprocess.PIPE,text=True,
    ) as proc:
        try:
            check(proc.stdout.readline().split()[1])
        finally:
            proc.terminate()
