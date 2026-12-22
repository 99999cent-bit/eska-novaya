"""Column settings, selection and exact row/column projection on synthetic data."""
from io import BytesIO
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
from urllib.error import HTTPError
from urllib.request import Request,urlopen

from openpyxl import load_workbook
from playwright.sync_api import sync_playwright,expect

ROOT=Path(__file__).resolve().parent

def test(folder):
    cmd=[sys.executable,str(ROOT/'server.py'),'--no-browser','--port','0','--db',str(folder/'columns.sqlite')]
    proc=subprocess.Popen(cmd,text=True,stdout=subprocess.PIPE)
    try:
        url=proc.stdout.readline().split()[1]
        def api(path,obj=None):
            data=json.dumps(obj).encode() if obj is not None else None
            req=Request(url+'api/'+path,data=data,headers={'Content-Type':'application/json'})
            with urlopen(req,timeout=10) as r:
                return json.load(r) if 'json' in r.headers['Content-Type'] else r.read()
        def bad(path,obj):
            try:api(path,obj)
            except HTTPError as exc:assert exc.code==400,json.load(exc)
            else:raise AssertionError(path)
        def view():return api('data')['journalViews']['order']
        def sheet(raw):return load_workbook(BytesIO(raw)).active
        api('settings',dict(warehouse='Тест',organization='Поставка',allow_negative=True))
        client=api('clients',dict(name='Учебный клиент'))['id']
        prod=api('catalog',dict(name='Кабель',unit='м'))['id']
        def doc(kind,i=1,**kw):
            return api('docs',dict(kind=kind,posted=True,client=client,items=[dict(product=prod,qty='1.125',price='8')],
                date=f'2026-12-{i:02}T11:00',comment='=текст',project='Демо',vat_mode='without',**kw))
        orders=[doc('order',i,reserve=True) for i in range(1,28)]
        inv=doc('invoice',parent=orders[0]['id'])
        ship=doc('shipment',parent=inv['id'])
        ret=doc('return',parent=ship['id'])
        for d in (inv,ship,ret):
            w=sheet(api('journal-xlsx',dict(kind=d['kind'],rows=[dict(id=d['id'],rev=d['rev'])],viewRev=0)))
            assert w['A4'].value=='00001' and w['C4'].value=='Учебный клиент' and w['E5'].value==9
        initial=view()
        original=dict(initial,kind='order')
        bad('journal-view',dict(original,size=17))
        bad('journal-view',dict(original,columns=original['columns'][:-1]))
        bad('journal-view',dict(original,columns=[dict(x,width=701) for x in original['columns']]))
        bad('journal-view',dict(original,columns=[dict(x,shown=False) for x in original['columns']]))
        assert view()==initial
        with sync_playwright() as pw:
            br=pw.chromium.launch(executable_path=os.environ.get('CHROMIUM') or None,args=['--no-sandbox'])
            p=br.new_page(viewport={'width':390,'height':844},locale='ru-RU')
            p.set_default_timeout(6000)
            errors=[]
            p.on('pageerror',lambda ex:errors.append(str(ex)))
            def click(name):p.get_by_role('button',name=name,exact=True).click()
            def download():
                if not p.locator('details[open] summary').filter(has_text='Печать').count():
                    p.get_by_text('Печать ▾',exact=True).click()
                with p.expect_download() as grab:click('Excel как в таблице')
                return sheet(grab.value.path().read_bytes())
            p.goto(url)
            table=p.locator('#doc-table')
            expect(table.locator('tbody tr')).to_have_count(27)
            click('Настроить колонки')
            box=p.locator('#columns')
            box.get_by_label('Организация',exact=True).uncheck()
            box.get_by_label('Проект',exact=True).check()
            box.get_by_label('Закрепить первую видимую колонку').check()
            box.locator('[name=size]').select_option('25')
            box.get_by_label('Ширина · Контрагент',exact=True).fill('222')
            click('Выше · Сумма')
            click('Выше · Сумма')
            click('Применить')
            expect(box).not_to_be_visible()
            expect(table.locator('tbody tr')).to_have_count(25)
            expect(table.locator('[data-column=organization]')).to_have_count(0)
            expect(table.locator('thead .pinned')).to_have_text('Номер')
            assert view()['rev']==1
            bad('journal-view',original)
            bad('journal-xlsx',dict(kind='order',viewRev=0,rows=[dict(id=orders[0]['id'],rev=1)]))
            w=download()
            assert [v.value for v in w[3]][:4]==['Номер','Дата и время','Сумма','Контрагент']
            assert 'Организация' not in [v.value for v in w[3]] and w.cell(3,w.max_column).value=='Проект'
            assert w['A4'].value=='00027' and w['A30'].value=='00001' and w['C31'].value==243
            assert w['H31'].value==29.25 and w['E31'].value==9 and w['G31'].value==9
            assert w['K4'].data_type=='s' and w['K4'].value=='=текст'
            assert abs(w.column_dimensions['D'].width-222/7)<.01
            p.get_by_label('Выбрать все',exact=True).check()
            expect(p.locator('.batch')).to_contain_text('Выбрано 27 из 27')
            click('Снять выделение')
            p.get_by_label('Выбрать 00027',exact=True).check()
            click('Далее')
            expect(table.locator('tbody tr')).to_have_count(2)
            p.get_by_label('Выбрать 00001',exact=True).check()
            w=download()
            assert [w[f'A{i}'].value for i in (4,5)]==['00027','00001'] and w['C6'].value==18
            click('Снять выделение')
            p.locator('#quick-search').fill('00002')
            p.locator('#quick-search').press('Enter')
            expect(table.locator('tbody tr')).to_have_count(1)
            assert download()['A4'].value=='00002'
            p.reload()
            expect(table.locator('tbody tr')).to_have_count(25)
            expect(table.locator('thead .pinned')).to_have_css('position','sticky')
            p.set_viewport_size({'width':1280,'height':900})
            grip=table.locator('[data-column=num] .column-grip')
            rect=grip.bounding_box()
            x,y=rect['x']+3,rect['y']+4
            with p.expect_response('**/api/journal-view'):
                p.mouse.move(x,y)
                p.mouse.down()
                p.mouse.move(x+42,y,steps=6)
                p.mouse.up()
            expect(table.locator('[data-column=num]')).to_have_css('width','147px')
            with p.expect_response('**/api/journal-view'):
                table.locator('[data-sort=customer]').drag_to(table.locator('[data-column=date]'))
            expect(table.locator('th').nth(2)).to_have_attribute('data-column','customer')
            assert view()['rev']==3
            click('Настроить колонки')
            click('Сбросить')
            click('Отмена')
            assert view()['rev']==3
            click('Счета покупателям')
            expect(table.locator('[data-column=organization]')).to_be_visible()
            for label in ('Счета покупателям','Отгрузки','Возвраты покупателей'):
                click(label)
                p.get_by_label('Выбрать 00001',exact=True).check()
                expect(p.locator('.batch')).to_contain_text('Выбрано 1 из 1')
                w=download()
                assert w['C4'].value=='Учебный клиент' and w['E5'].value==9
                p.evaluate("document.body.removeAttribute('data-printed'); window.print=()=>document.body.dataset.printed='yes'")
                p.get_by_text('Печать ▾',exact=True).click()
                click('Печать как в таблице')
                expect(p.locator('body')).to_have_attribute('data-printed','yes')
                expect(p.locator('#paper thead')).to_contain_text('Организация')
                expect(p.locator('#paper tbody')).to_contain_text('Учебный клиент')
                click('Снять выделение')
            click('Заказы покупателей')
            expect(table.locator('[data-column=organization]')).to_have_count(0)
            assert not errors,errors
            br.close()
        proc.terminate()
        proc.wait()
        proc=subprocess.Popen(cmd,text=True,stdout=subprocess.PIPE)
        url=proc.stdout.readline().split()[1]
        assert view()['size']==25 and view()['pin']=='num' and view()['columns'][1]['key']=='customer'
        assert view()['columns'][0]['width']==147
        print('PASS: 4 sales journals, mobile and desktop, 27 orders, page/filter/selection, resize, reorder, pin, restart, stale writes and Excel.')
    finally:
        proc.terminate()
        proc.wait()

if __name__=='__main__':
    with tempfile.TemporaryDirectory() as tmp:test(Path(tmp))
