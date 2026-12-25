"""Synthetic end-to-end checks for service sales, stock and printed forms."""
import base64
from io import BytesIO
import json
import os
from pathlib import Path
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
    proc = subprocess.Popen(
        [sys.executable, str(root / 'server.py'), '--no-browser', '--port', '0',
         '--db', str(folder / 'services.sqlite')], stdout=subprocess.PIPE, text=True)
    try:
        url = proc.stdout.readline().split()[1]

        def api(path, body=None):
            req = Request(url + 'api/' + path,
                          data=None if body is None else json.dumps(body).encode(),
                          headers={'Content-Type': 'application/json'})
            with urlopen(req, timeout=240) as response:
                return json.load(response) if 'json' in response.headers['Content-Type'] else response.read()

        def bad(path, body=None):
            try:
                api(path, body)
            except HTTPError as exc:
                assert exc.code == 400, exc.read()
            else:
                raise AssertionError(path)

        def sheet(path):
            return load_workbook(BytesIO(api(path)), data_only=True).active

        def imported(text):
            file = base64.b64encode(text.encode()).decode()
            preview = api('import-preview', dict(kind='catalog', name='lesson.csv', file=file))
            return dict(token=preview['token'], name='lesson.csv', mapping=preview['mapping'],
                        match='sku', duplicates='reject', update_only=False)

        client = api('clients', dict(name='Демо заказчик'))['id']
        bad('catalog', dict(name='Учебная ошибка', item_type=['service']))
        goods = api('catalog', dict(name='Демо изделие', sku='P-1'))['id']
        with sync_playwright() as pw:
            browser = pw.chromium.launch(executable_path=os.getenv('CHROMIUM') or None, args=['--no-sandbox'])
            page = browser.new_page(viewport={'width': 390, 'height': 844}, accept_downloads=True)
            errors = []
            page.on('pageerror', lambda error: errors.append(str(error)))
            page.goto(url)
            page.get_by_role('button', name='Товары', exact=True).click()
            page.get_by_role('button', name='+ Услуга', exact=True).click()
            page.locator('#directory [name=name]').fill('Демо монтаж')
            page.locator('#directory [name=sku]').fill('S-1')
            page.locator('#directory').get_by_role('button', name='Сохранить', exact=True).click()
            expect(page.get_by_text('Демо монтаж', exact=False)).to_be_visible()
            saved = next(x for x in api('data')['catalog'] if x['sku'] == 'S-1')
            service = saved['id']
            assert saved['item_type'] == 'service' and saved['unit'] == 'усл.'
            assert all(saved[k] is None for k in ('on_hand', 'reserved', 'available'))

            bad('import-apply', imported('Наименование;Артикул;Тип позиции\nДемо монтаж;S-1;Товар\n'))
            assert api('import-apply', imported('Наименование;Артикул;Тип позиции\nДемо доставка;S-2;Услуга\n'))['created'] == 1
            export = list(sheet('export/catalog').values)
            columns = {name: index for index, name in enumerate(export[0])}
            row = next(row for row in export[1:] if row[columns['Артикул']] == 'S-2')
            assert row[columns['Тип позиции']] == 'Услуга' and row[columns['Единица измерения']] == 'усл.'
            api('settings', dict(organization='Опытная компания', warehouse='Учебный склад',
                                 allow_negative=False, protect_reserve=True, line_reserve=True))
            assert service not in {x['product'] for x in api(
                'inventory-snapshot', dict(warehouse='Учебный склад'))['rows']}

            prod = dict(product=goods, qty='2', price='150', discount='0', vat_rate='20')
            labor = dict(product=service, qty='1.5', price='200', discount='10', vat_rate='10')

            def doc(kind, items, **options):
                return dict(kind=kind, client=client, posted=True, items=items, vat_mode='added') | options

            bad('docs', doc('receipt', [labor]))
            api('docs', doc('receipt', [prod]))
            order = api('docs', doc('order', [prod, dict(labor, reserve_qty='1')], reserve=True))
            assert order['reserved_qty'] == 2000 and order['items'][1]['reserve_qty'] == 0
            invoice = api('docs', doc('invoice', [prod, labor], parent=order['id']))
            ship = api('docs', doc('shipment', [prod, labor], parent=invoice['id']))
            svc = api('docs', doc('shipment', [labor]))
            assert ship['total'] == 65700 and svc['total'] == 29700
            many = api('docs', doc('shipment', [labor] * 60))
            wide = sheet(f"docs/{many['id']}/service-act-xlsx?rev={many['rev']}")
            assert wide.page_setup.orientation == 'portrait' and wide.print_title_rows
            assert [r[0] for r in wide.values if isinstance(r[0], int)] == list(range(1, 61))
            assert next(r[-1] for r in wide.values if r[0] == 'Итого:') == 297 * 60
            saved_goods = next(x for x in api('data')['catalog'] if x['id'] == goods)
            assert (saved_goods['on_hand'], saved_goods['reserved']) == (0, 0)
            bad('docs', doc('shipment', [labor], parent=invoice['id']))
            cancel = api('docs', doc('shipment', [labor], status='cancel'))
            draft = api('docs', doc('shipment', [labor], posted=False))

            def path(d, form, rev=None):
                return f'docs/{d["id"]}/{form}?rev={d["rev"] if rev is None else rev}'

            for d in (cancel, draft):
                bad(path(d, 'service-act-xlsx'))
            bad(path(ship, 'service-act-xlsx', ship['rev'] + 1))
            bad(path(svc, 'goods-receipt-xlsx'))
            bad(path(svc, 'waybill-xlsx'))
            for form in ('service-act', 'goods-receipt', 'acceptance'):
                actual = sheet(path(ship, form + '-xlsx'))
                rows = list(actual.values)
                total = next(row[-1] for row in rows if row[0] == 'Итого:')
                assert total == {'service-act': 297, 'goods-receipt': 360, 'acceptance': 657}[form]
                names = ' '.join(str(row[1]) for row in rows)
                assert ('Демо монтаж' in names) == (form != 'goods-receipt')
                assert ('Демо изделие' in names) == (form != 'service-act')
            act = list(sheet(path(ship, 'service-act-xlsx')).values)
            assert next(r[-1] for r in act if r[0] == 'НДС в том числе:') == 27
            for form in ('waybill-xlsx', 'portrait-xlsx', 'movement-xlsx', 'picking-xlsx', 'transport-draft-xlsx'):
                assert 'Демо монтаж' not in str(list(sheet(path(ship, form)).values))

            options = api(f"docs/{svc['id']}/packet")
            choices = {x['form']:x for x in options['documents'][0]['forms']}
            assert 'service-act' in choices and 'waybill' not in choices and 'goods-receipt' not in choices
            packet = dict(source=svc['id'], rev=svc['rev'], rows=[
                dict(id=svc['id'], form='service-act', version=choices['service-act']['version'], copies=1)])
            assert 'Демо монтаж' in str(api('packet-print', packet)[0]['grid'])
            if options['pdf']:
                with fitz.open(stream=api('packet-pdf', packet), filetype='pdf') as pdf:
                    assert len(pdf) == 1 and 'Демо монтаж' in pdf[0].get_text()

            page.reload()
            page.get_by_role('button', name='Продажи', exact=True).click()
            page.get_by_role('button', name='Отгрузки', exact=True).click()
            page.get_by_role('button', name=f'{ship["num"]:05}', exact=True).click()
            page.locator('summary').filter(has_text='Печать').click()
            with page.expect_download() as grab:
                page.get_by_role('link', name='Акт оказанных услуг · Excel', exact=True).click()
            assert load_workbook(BytesIO(grab.value.path().read_bytes())).active.title == 'Акт оказанных услуг'
            page.evaluate("window.print=()=>document.body.dataset.printed='yes'")
            if not page.locator('details[open] summary').filter(has_text='Печать').count():
                page.locator('summary').filter(has_text='Печать').click()
            page.get_by_role('button', name='Акт оказанных услуг · Печать', exact=True).click()
            expect(page.locator('body')).to_have_attribute('data-printed', 'yes')
            expect(page.locator('#paper')).to_contain_text('Демо монтаж')
            expect(page.locator('#paper')).not_to_contain_text('Демо изделие')
            assert not errors, errors
            browser.close()
        print('PASS: services, immutable item type, warehouse and reserve exclusion, mixed forms, VAT, download, packet PDF and mobile browser.')
    finally:
        proc.terminate()
        proc.wait()


if __name__ == '__main__':
    with TemporaryDirectory() as tmp:
        run(Path(tmp))
