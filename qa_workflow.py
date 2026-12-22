"""Integration suite. Uses an isolated database, no network beyond loopback."""
import io,json,subprocess,sys,tempfile,os
from pathlib import Path
from urllib.request import urlopen,Request
from urllib.error import HTTPError
from openpyxl import load_workbook
from playwright.sync_api import sync_playwright,expect
ROOT=Path(__file__).resolve().parent

def run(td):
    proc=subprocess.Popen([sys.executable,str(ROOT/'server.py'),'--no-browser','--db',str(td/'sample.sqlite'),'--port','0'],stdout=subprocess.PIPE,text=True)
    try:
        base=proc.stdout.readline().strip().split()[1]
        def api(path,body=None):
            q=Request(base+'api/'+path,data=json.dumps(body).encode() if body is not None else None,headers={'Content-Type':'application/json'})
            with urlopen(q) as f:return json.load(f) if 'json' in f.headers.get('Content-Type','') else f.read()
        def bad(path,p):
            try:api(path,p)
            except HTTPError as e:
                assert e.code==400,json.load(e)
            else:raise AssertionError(path)
        cid=api('clients',dict(name='Покупатель',address='Чита'))['id']
        pid=api('catalog',dict(name='Товар',price=100))['id']
        def doc(kind,n=1,p=None,**kw):
            return dict(kind=kind,posted=True,client=cid,parent=p and p['id'],items=[dict(product=pid,qty=n,price=100)],**kw)
        buy=api('docs',doc('purchase',10))
        bill=api('docs',doc('supplier_invoice',7,buy))
        acc=api('docs',doc('accept',6,bill))
        bad('docs',doc('accept',2,bill))
        bad('docs',doc('accept',5,buy))
        api('docs',doc('supplier_return',1,acc))
        bad('docs',doc('supplier_return',6,acc))
        api('docs',doc('outgoing',p=acc,amount=250))
        bad('docs',doc('outgoing',p=bill,amount=451))
        bad('docs',doc('transfer',1,target='Основной склад'))
        api('docs',doc('transfer',2,target='Второй'))
        api('docs',doc('writeoff',1,warehouse='Второй'))
        bad('docs',doc('writeoff',2,warehouse='Второй'))
        state=api('data')
        assert state['balances']['Второй'][0]['on_hand']==1000 and state['catalog'][0]['on_hand']==3000
        assert next(d for d in state['docs'] if d['id']==buy['id'])['paid']==25000
        assert len(state['docs'])==7
        order=api('docs',doc('order',2,due='2026-12-24'))
        other=api('docs',doc('order',3))
        bad('orders',dict(rows=[order,dict(other,rev=800)],status='shipped'))
        assert api('docs/'+str(order['id']))['status']=='new'
        term=dict(source=order['id'],source_rev=order['rev'],date='2026-12-21',unit='calendar',days=12,terms='Оплата по счёту')
        bad('deals',dict(term,days=0))
        first=api('deals',term)
        assert first['number']=='Д-00001'
        bad('deals',term)
        bad('deals',dict(term,number=first['number'],source=other['id']))
        bad('docs',dict(doc('order',3),id=order['id'],rev=order['rev']))
        stored=api('deals',dict(term,number='Д-44',rev=1,id=first['id']))
        assert stored['rev']==2
        api('clients',dict(id=cid,name='Новое название'))
        f=api('docs/%s/contract-xlsx'%order['id'])
        sheet=load_workbook(io.BytesIO(f)).active
        text=' '.join(str(x.value) for row in sheet for x in row)
        assert 'Д-44' in text and 'Покупатель — Покупатель' in text and 'календарных' in text and 'Новое название' not in text
        assert sheet.page_setup.orientation=='portrait' and sheet.page_setup.paperSize==9
        (td/'contract.xlsx').write_bytes(f)
        inv=api('docs',doc('invoice',2,order))
        inv2=api('docs',doc('invoice',1,order))
        ship=api('docs',doc('shipment',1,inv))
        api('docs',doc('shipment',1,inv2))
        bad('docs',doc('shipment',1,inv))
        assert 'Д-44' in str(api('docs/%s/print-invoice'%inv['id'])['rows'])
        grid=api("docs/%s/print-invoice"%inv["id"])
        assert all(sum(x[1] for x in row)<=len(grid["widths"]) for row in grid["rows"])
        portrait=api('docs/%s/portrait-xlsx'%ship['id'])
        waybill=load_workbook(io.BytesIO(portrait)).active
        assert waybill.page_setup.orientation=='portrait'
        assert [waybill[k].value for k in ('H22','BB21','BB23')]==['Договор','Д-44','21.12.2026']
        (td/'portrait.xlsx').write_bytes(portrait)
        bad('orders',dict(rows=[order],status='cancel'))
        assert api('data')['catalog'][0]['on_hand']==1000
        print('PASS: purchases, two warehouses, transfers, payments, rollbacks, contract snapshot, invoice links, shipment cap, A4.')
        with sync_playwright() as pw:
            browser=pw.chromium.launch(executable_path=os.environ.get('CHROMIUM') or None,args=['--no-sandbox'])
            p=browser.new_page(viewport={'width':1366,'height':860},locale='ru-RU')
            p.set_default_timeout(4000)
            errors=[];p.on('pageerror',lambda e: errors.append(str(e)))
            p.goto(base)
            def click(t):p.get_by_role('button',name=t,exact=True).click()
            def menu(t):p.locator('summary').filter(has_text=t).first.click()
            click('Канбан');expect(p.locator('article')).to_have_count(2)
            p.locator('article').first.drag_to(p.locator('[data-stage=confirmed]'))
            expect(p.locator('[data-stage=confirmed] article')).to_have_count(1)
            click('Календарь');expect(p.locator('[data-day="2026-12-24"] article')).to_have_count(1)
            click('Список');click('Фильтр')
            p.locator('[name=contract]').fill('Д-44');p.locator('#filters button.primary').click()
            expect(p.locator('#main tbody tr')).to_have_count(1)
            click('Очистить');click('+ Заказ покупателя')
            p.locator('[data-key=client]').select_option('1')
            click('+ Позиция');p.get_by_label('Товар 1',exact=True).select_option('1')
            menu('Создать документ');click('Договор поставки')
            p.locator('[name=days]').fill('7');p.locator('#editbox button.primary').click()
            expect(p.locator('#editbox')).not_to_be_visible()
            expect(p.locator('[data-act=deal]').first).to_contain_text('Д-00002')
            p.locator('[data-detail=tasks]').click()
            p.locator('#task-form [name=title]').fill('Отправить макет')
            click('Добавить задачу');click('Выполнить')
            expect(p.locator('[data-act=task-state]')).to_have_text('Возобновить')
            p.locator('[data-detail=events]').click()
            expect(p.locator('.timeline')).to_contain_text('Выполнена')
            p.locator('[data-key=comment]').fill('Условие')
            menu('Создать документ');click('Счёт покупателю')
            expect(p.locator('[data-key=comment]')).to_have_value('Условие')
            click('Сохранить и распечатать')
            expect(p.locator('#paper')).to_contain_text('Д-00002')
            p.pdf(path=str(td/'browser.pdf'),prefer_css_page_size=True)
            click('CRM');click('Договоры')
            expect(p.locator('#main tbody tr')).to_have_count(2)
            click('Склад');click('Остатки');p.locator('#stock-store').select_option('Второй')
            expect(p.locator('#main tbody tr td').nth(3)).to_have_text('1')
            click('Деньги');click('Движение денежных средств');expect(p.locator('.info')).to_contain_text('250,00')
            click('Взаиморасчёты');click('Закупки');click('Приёмки')
            assert not errors,errors
            p.set_viewport_size(dict(width=390,height=844))
            p.goto((ROOT/'docs/index.html').as_uri())
            click('00001');menu('Печать');click('Печатать договор')
            expect(p.locator('#paper')).to_contain_text('Д-00001')
            assert not errors,errors
            browser.close()
            print('PASS: browser workflows, drag, filtering, auto-save, tasks, direct printing, mobile demo.')
    finally:
        proc.terminate();proc.wait()
if __name__=='__main__':
    if len(sys.argv)>1:run(Path(sys.argv[1]).resolve())
    else:
        with tempfile.TemporaryDirectory() as td:run(Path(td))
