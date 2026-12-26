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
        check_address_book(api,page,click,base,ship)
        browser.close()
    print('PASS: detailed and legacy addresses, validation, snapshots, XLSX formulas, address override, mobile editor and filters.')


def check_address_book(api,page,click,base,shipment):
    client=base['client']
    other=api('clients',dict(name='Другой учебный покупатель',address='Другой адрес справочника'))['id']
    click('CRM')
    page.get_by_role('row').filter(has_text='Учебный покупатель').filter(
        has_not_text='Другой учебный покупатель').get_by_role('button',name='Адреса',exact=True).click()
    dialog=page.locator('#address-book')
    rows=dialog.locator('[data-book-row]')
    for i,name in enumerate(('Точка выдачи','Учебный склад')):
        click('Добавить адрес')
        row=rows.nth(i)
        row.locator('[data-book-key=name]').fill(name)
        row.locator('[data-book-key=part-city]').fill('Город '+str(i))
        row.locator('[data-book-key=part-street]').fill('Учебная улица')
        row.locator('[data-book-key=address_note]').fill('Комментарий '+str(i))
    rows.first.locator('[name=default]').check()
    dialog.get_by_role('button',name='Сохранить',exact=True).click()
    expect(dialog).not_to_be_visible()
    book=api('data')['deliveryBooks'][str(client)]
    assert book['rev']==1 and [r['address'] for r in book['rows']]==[
        'Город 0, Учебная улица','Город 1, Учебная улица']
    default=api('docs',base)
    assert default['address']=='Город 0, Учебная улица' and default['address_note']=='Комментарий 0'
    assert api('docs',dict(base,client=other))['address']==''
    assert api('docs',dict(base,address='Разовый адрес'))['address']=='Разовый адрес'
    for payload in (dict(client=client,rev=0,rows=[]),
                    dict(client=client,rev=1,rows=[dict(name='Тест',address='Учебный',default=True)]*2)):
        try:
            api('address-book',payload)
        except HTTPError as ex:
            assert ex.code==400
        else:
            raise AssertionError('Invalid or stale address replacement accepted')
    assert api('data')['deliveryBooks'][str(client)]==book
    click('Продажи')
    click('+ Заказ покупателя')
    page.get_by_label('Контрагент',exact=True).select_option(str(client))
    city=page.locator('[data-delivery-address=city]')
    expect(city).to_have_value('Город 0')
    page.get_by_label('Адрес контрагента').select_option('1')
    expect(city).to_have_value('Город 1')
    expect(page.locator('[data-key=address_note]')).to_have_value('Комментарий 1')
    page.get_by_label('Контрагент',exact=True).select_option(str(other))
    expect(city).to_have_value('')
    expect(page.locator('[data-key=address]')).to_have_value('Другой адрес справочника')
    page.once('dialog',lambda msg:msg.accept())
    click('CRM')
    page.get_by_role('row').filter(has_text='Учебный покупатель').filter(
        has_not_text='Другой учебный покупатель').get_by_role('button',name='Адреса',exact=True).click()
    rows.first.get_by_role('button',name='Убрать из списка').click()
    dialog.get_by_role('button',name='Сохранить',exact=True).click()
    expect(dialog).not_to_be_visible()
    updated=api('data')['deliveryBooks'][str(client)]
    assert updated['rev']==2 and len(updated['rows'])==1 and not updated['rows'][0]['default']
    assert api(f"docs/{default['id']}")['address']==default['address']
    assert api(f"docs/{shipment['id']}")['address']==shipment['address']
    print('PASS: multiple named addresses, default, client scope, stale rejection, browser add/select/remove and saved snapshots.')


if __name__=='__main__':
    with TemporaryDirectory() as folder,subprocess.Popen(
        [sys.executable,str(Path(__file__).with_name('server.py')),'--no-browser','--port','0','--db',str(Path(folder)/'test.sqlite')],
        stdout=subprocess.PIPE,text=True,
    ) as proc:
        try:
            check(proc.stdout.readline().split()[1])
        finally:
            proc.terminate()
