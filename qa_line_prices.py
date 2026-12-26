"""Verify bulk pricing on synthetic orders and the existing save/print path."""
from io import BytesIO
import json
import os
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
from urllib.request import Request, urlopen

from openpyxl import load_workbook
from playwright.sync_api import expect, sync_playwright


def run(folder):
    with subprocess.Popen([sys.executable,str(Path(__file__).with_name('server.py')),
                           '--no-browser','--port','0','--db',str(folder/'test.sqlite')],
                          stdout=subprocess.PIPE,text=True) as proc:
        try:
            check(proc.stdout.readline().split()[1])
        finally:
            proc.terminate()


def check(url):
    def api(path,body=None):
        req=Request(url+'api/'+path,data=None if body is None else json.dumps(body).encode(),
                    headers={'Content-Type':'application/json'})
        with urlopen(req,timeout=30) as res:
            return json.load(res) if 'json' in res.headers['Content-Type'] else res.read()
    customer=api('clients',dict(name='Учебный покупатель'))['id']
    product=api('catalog',dict(name='Учебный товар',price='120'))['id']
    service=api('catalog',dict(name='Учебная услуга',price='250',item_type='service'))['id']
    item=dict(product=product,qty='2.5',price='100',vat_rate='20')
    labor=dict(product=service,qty='1',price='200',vat_rate='10')
    def doc(kind='order',**kw):
        return api('docs',dict(kind=kind,client=customer,posted=True,vat_mode='added',items=[item,labor])|kw)
    order=doc()
    locked=doc()
    doc('invoice',parent=locked['id'])
    def current():
        return api(f"docs/{order['id']}")

    with sync_playwright() as pw:
        browser=pw.chromium.launch(executable_path=os.getenv('CHROMIUM') or None,args=['--no-sandbox'])
        page=browser.new_page(viewport={'width':390,'height':844},accept_downloads=True)
        errors=[]
        page.on('pageerror',lambda error:errors.append(str(error)))
        page.goto(url)
        def click(name):page.get_by_role('button',name=name,exact=True).click()
        click(f'{order["num"]:05}')
        click('Расценить')
        box=page.locator('#line-prices')
        expect(box).to_contain_text('Цена в справочнике')
        box.locator('[name=row][value="1"]').uncheck()
        click('Применить к позициям')
        expect(page.get_by_role('spinbutton',name='Цена 1',exact=True)).to_have_value('120')
        expect(page.get_by_role('spinbutton',name='Цена 2',exact=True)).to_have_value('200')
        assert current()['total']==52000

        click('Расценить')
        box.locator('[name=mode]').select_option('fixed')
        box.locator('[name=value]').fill('121,55')
        box.locator('[name=row][value="0"]').uncheck()
        click('Применить к позициям')
        expect(page.get_by_role('spinbutton',name='Цена 2',exact=True)).to_have_value('121.55')

        click('Скидка')
        box.locator('[name=value]').fill('101')
        click('Применить к позициям')
        expect(box.locator('[role=alert]')).to_contain_text('от 0 до 100')
        box.locator('[name=value]').fill('12,5')
        box.get_by_label('Все позиции',exact=True).uncheck()
        click('Применить к позициям')
        expect(box.locator('[role=alert]')).to_contain_text('Выберите хотя бы одну')
        box.get_by_label('Все позиции',exact=True).check()
        click('Применить к позициям')
        for i in (1,2):
            expect(page.get_by_role('spinbutton',name=f'Скидка {i}',exact=True)).to_have_value('12.5')
        click('Скидка')
        box.locator('[name=value]').fill('100')
        click('Отмена')
        expect(page.get_by_role('spinbutton',name='Скидка 1',exact=True)).to_have_value('12.5')
        assert current()['total']==52000
        click('Сохранить')
        expect(page.locator('#toast')).to_contain_text('Документ сохранён')
        saved=current()
        assert [(x['price'],x['discount'],x['vat'],x['total']) for x in saved['items']]==[
            (12000,1250,5250,31500),(12155,1250,1064,11700)]
        assert saved['total']==43200
        assert {x['id']:x['price'] for x in api('data')['catalog']}=={product:12000,service:25000}
        page.locator('summary').filter(has_text='Печать').click()
        with page.expect_download() as grab:
            page.get_by_role('link',name='Заказ · Excel',exact=True).click()
        sheet=load_workbook(BytesIO(grab.value.path().read_bytes())).active
        assert [x[-1] for x in sheet.values if isinstance(x[0],int)]==[315,117]
        click('Закрыть')
        click(f'{locked["num"]:05}')
        expect(page.get_by_role('button',name='Скидка',exact=True)).to_have_count(0)
        expect(page.get_by_role('button',name='Расценить',exact=True)).to_have_count(0)
        assert not errors,errors
        browser.close()
    print('PASS: selected prices, local draft, percent/limits, fractional quantity, mixed VAT, persisted totals, XLSX and linked-order guard.')


if __name__=='__main__':
    with TemporaryDirectory() as tmp:
        run(Path(tmp))
