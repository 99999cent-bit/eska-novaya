"""Verify documented goods/service loops against synthetic sales."""
import base64
from io import BytesIO
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
from tempfile import TemporaryDirectory
from urllib.error import HTTPError
from urllib.request import Request, urlopen

import fitz
from openpyxl import load_workbook
from playwright.sync_api import expect, sync_playwright


def run(folder):
    root = Path(__file__).resolve().parent
    with subprocess.Popen([sys.executable, str(root/'server.py'), '--port', '0',
                           '--no-browser', '--db', str(folder/'test.sqlite')],
                          stdout=subprocess.PIPE, text=True) as proc:
        try:
            check(proc.stdout.readline().split()[1],folder)
        finally:
            proc.terminate()


def check(url,folder):
    def api(path, body=None):
        req = Request(url+'api/'+path, data=None if body is None else json.dumps(body).encode(),
                      headers={'Content-Type':'application/json'})
        with urlopen(req, timeout=250) as response:
            return json.load(response) if 'json' in response.headers['Content-Type'] else response.read()

    def bad(path, body=None, message=''):
        try:
            api(path, body)
        except HTTPError as ex:
            assert ex.code == 400
            assert message in json.load(ex)['error']
        else:
            raise AssertionError(path)

    def book(data):
        return load_workbook(BytesIO(data))

    def upload(raw, title, kind='shipment', **options):
        return api('layouts', dict(title=title, kind=kind, file=base64.b64encode(raw).decode(), **options))

    def changed(raw, apply):
        w = book(raw)
        apply(w.active)
        out = BytesIO()
        w.save(out)
        return out.getvalue()

    customer = api('clients', dict(name='Демо заказчик'))['id']
    product = api('catalog', dict(name='Демо деталь', sku='P-1'))['id']
    service = api('catalog', dict(name='=Демо настройка', item_type='service', sku='S-1'))['id']
    g = dict(product=product, qty='2', price='150', vat_rate='20')
    s = dict(product=service, qty='1.5', price='200', discount='10', vat_rate='10')

    def doc(items, **overrides):
        return api('docs', dict(kind='shipment', client=customer, items=items, posted=True,
                                vat_mode='added') | overrides)

    api('docs', dict(kind='receipt', items=[dict(g,qty='100')], posted=True))
    mixed, goods, services = (doc(a) for a in ([g,s],[g],[s]))
    large = doc([g,s]*30)
    generic = api('layout-example-ms/shipment')
    goods_raw = api('layout-example-filter/shipment/goods')
    service_raw = api('layout-example-filter/shipment/services')
    goods_id = upload(goods_raw,'Смета товаров')['id']
    service_id = upload(service_raw,'Смета услуг')['id']

    def layout_path(d, ident, print_grid=False, layout_rev=1):
        return f'docs/{d["id"]}/'+('print-' if print_grid else '')+f'layout-{ident}?rev={d["rev"]}&layoutRev={layout_rev}'

    for ident,name,subtotal in [(goods_id,'Демо деталь',360),(service_id,'=Демо настройка',297)]:
        sheet = book(api(layout_path(mixed,ident))).active
        assert sheet['B5'].value == name and sheet['B5'].data_type == 's'
        assert sheet['J6'].value == 657 and sheet['J8'].value == subtotal
        assert sheet.print_title_rows == '$4:$4' and str(sheet.page_setup.paperSize) == '9'
    assert sum(r[1]=='=Демо настройка' for r in book(api(layout_path(large,service_id))).active.values)==30
    bad(layout_path(goods,service_id),message='нет услуг')
    bad(layout_path(services,goods_id,True),message='нет товаров')
    bad(layout_path(doc([s],posted=False),service_id))
    bad(layout_path(doc([s],status='cancel'),service_id))
    bad('layout-example-filter/payment/services')
    bad('layout-example-filter/list-order/goods')
    bad('layouts', dict(title='Несколько циклов',kind='shipment',file=base64.b64encode(
        changed(service_raw, lambda w: setattr(w['A5'],'value',w['A5'].value+w['A5'].value))).decode()))
    bad('layouts', dict(title='Произвольный вызов',kind='shipment',file=base64.b64encode(
        changed(service_raw, lambda w: setattr(w['A5'],'value',w['A5'].value.replace('getServices','custom')))).decode()))
    bad('layouts', dict(title='Платёж',kind='payment',file=base64.b64encode(service_raw).decode()))
    bad('layouts', dict(title='Журнал',kind='list-order',file=base64.b64encode(service_raw).decode()))

    block = api('layout-example-block/shipment')
    def service_block(w):
        w['A5'] = w['A5'].value.replace('o.positions','formatter.getServices(o)')
        w['J10'] = '{{НДСОтобранных}}'
        w['J11'] = '{{БезНДСОтобранных}}'
        w['J12'] = '{{ПозицийОтобранных}}'
    block_id = upload(changed(block,service_block),'Блок услуг')['id']
    w = book(api(layout_path(large,block_id))).active
    assert len(w.merged_cells.ranges) >= 30 and w['A5'].value == 1 and w['A63'].value == 30
    assert (w['J68'].value,w['J69'].value,w['J70'].value)==(810,8100,30)
    all_id = upload(generic,'Все позиции')['id']
    assert book(api(layout_path(mixed,all_id))).active['J7'].value == 657

    assert upload(generic,'',id=service_id,rev=1,action='replace')['version']==2
    bad(layout_path(mixed,service_id))
    assert book(api(layout_path(goods,service_id,layout_rev=2))).active['B5'].value=='Демо деталь'
    restored=api('layouts',dict(id=service_id,rev=2,action='restore',version=1))
    assert restored['version']==3
    bad(layout_path(goods,service_id,layout_rev=3),message='нет услуг')
    assert next(t for t in api('data')['layoutInfo']['templates'] if t['id']==service_id)['scope']=='services'
    if api('data')['layoutInfo']['legacyXls'] and shutil.which('soffice'):
        source=folder/'scope.xlsx'
        source.write_bytes(service_raw)
        subprocess.run(['soffice','-env:UserInstallation='+(folder/'scope-profile').as_uri(),
                        '--headless','--convert-to','xls','--outdir',str(folder),str(source)],
                       check=True,capture_output=True,timeout=90)
        old_id=upload(source.with_suffix('.xls').read_bytes(),'Отбор в XLS')['id']
        assert book(api(layout_path(mixed,old_id))).active['B5'].value=='=Демо настройка'

    def packet(d):
        options = api(f"docs/{d['id']}/packet")
        return options, {f['form']:f for f in options['documents'][0]['forms']}
    options, forms = packet(mixed)
    key = f'layout-{service_id}'
    assert key not in packet(goods)[1]
    assert f'layout-{goods_id}' not in packet(services)[1]
    saved=api('packet-presets',dict(action='save',kind='shipment',rev=0,name='Услуги',
              default=False,rules=[dict(target='source',kind='shipment',form=key,copies=1)]))
    empty=next(p['selection'] for p in packet(goods)[0]['presets'] if p['id']==saved['id'])
    assert not empty['rows'] and len(empty['missing'])==1
    payload = dict(source=mixed['id'],rev=mixed['rev'],rows=[dict(id=mixed['id'],form=key,
                   version=forms[key]['version'],copies=1)])
    assert 'Демо настройка' in str(api('packet-print',payload)) and 'Демо деталь' not in str(api('packet-print',payload))
    if options['pdf']:
        with fitz.open(stream=api('packet-pdf',payload),filetype='pdf') as pdf:
            assert len(pdf)==1 and 'Демо настройка' in pdf[0].get_text()
            assert 'Демо деталь' not in pdf[0].get_text()

    with sync_playwright() as pw:
        browser=pw.chromium.launch(executable_path=os.getenv('CHROMIUM') or None,args=['--no-sandbox'])
        page=browser.new_page(viewport={'width':390,'height':844},accept_downloads=True)
        page.goto(url)
        def click(name):
            page.get_by_role('button',name=name,exact=True).click()
        def menu():
            if not page.locator('details[open] summary').filter(has_text='Печать').count():
                page.locator('summary').filter(has_text='Печать').click()
        click('Отгрузки')
        click(f'{goods["num"]:05}')
        menu()
        expect(page.get_by_role('link',name='Смета услуг · Excel')).to_have_count(0)
        click('Закрыть')
        click(f'{mixed["num"]:05}')
        menu()
        with page.expect_download() as grab:
            page.get_by_role('link',name='Смета услуг · Excel').click()
        assert book(grab.value.path().read_bytes()).active['B5'].value=='=Демо настройка'
        page.evaluate("window.print=()=>document.body.dataset.printed='yes'")
        menu()
        click('Смета услуг · Печать')
        expect(page.locator('body')).to_have_attribute('data-printed','yes')
        expect(page.locator('#paper')).to_contain_text('Демо настройка')
        expect(page.locator('#paper')).not_to_contain_text('Демо деталь')
        menu()
        click('Настроить...')
        with page.expect_download() as grab:
            page.get_by_role('link',name='Основа только для услуг').click()
        assert 'formatter.getServices' in book(grab.value.path().read_bytes()).active['A5'].value
        browser.close()
    print('PASS: goods/service loops, 60 mixed lines, scoped VAT and totals, history, stale revisions, Excel, packet PDF and mobile print.')


if __name__ == '__main__':
    with TemporaryDirectory() as tmp:
        run(Path(tmp))
