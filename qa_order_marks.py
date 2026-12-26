"""Verify local order marks, revision checks, filtering and journal export."""
from io import BytesIO
from base64 import b64encode
import json
import os
from pathlib import Path
import sqlite3
import subprocess
import sys
from tempfile import TemporaryDirectory
from urllib.error import HTTPError
from urllib.request import Request, urlopen

from openpyxl import load_workbook
from playwright.sync_api import expect, sync_playwright


def run(folder):
    db=folder/'test.sqlite'
    with subprocess.Popen([sys.executable,str(Path(__file__).with_name('server.py')),
                           '--no-browser','--port','0','--db',str(db)],
                          stdout=subprocess.PIPE,text=True) as proc:
        try:
            check(proc.stdout.readline().split()[1],db)
        finally:
            proc.terminate()


def check(url,db):
    def api(path,body=None):
        req=Request(url+'api/'+path,data=None if body is None else json.dumps(body).encode(),
                    headers={'Content-Type':'application/json'})
        with urlopen(req,timeout=30) as res:
            return json.load(res) if 'json' in res.headers['Content-Type'] else res.read()
    def bad(path,body):
        try:api(path,body)
        except HTTPError as ex:assert ex.code==400
        else:raise AssertionError(path)
    def rows(*docs):
        return [dict(id=d['id'],rev=d['rev']) for d in docs]
    client=api('clients',dict(name='Учебный покупатель'))['id']
    product=api('catalog',dict(name='Учебный товар'))['id']
    def save(kind='order',**values):
        return api('docs',dict(kind=kind,client=client,posted=True,vat_mode='without',
                   items=[dict(product=product,qty='2',price='100')])|values)
    a,b,invoice=save(printed=True,sent=True),save(),save('invoice')
    assert (a['printed'],a['sent'])==(False,False)  # Normal saves cannot forge marks.
    def get(d):return api(f"docs/{d['id']}")
    def mark(selected,**marks):return api('order-marks',dict(rows=selected,marks=marks))
    assert api(f"docs/{a['id']}/order-xlsx").startswith(b'PK')
    assert api(f"docs/{a['id']}/print-order")['rows'] and get(a)==a
    for selected,marks in [(rows(a,invoice),dict(sent=True)),(rows(a,a),dict(sent=True)),
                           (rows(a),dict(printed=1)),(rows(a),dict(status=True)),
                           ([dict(id=a['id'],rev=True)],dict(sent=True)),(rows(a),{})]:
        bad('order-marks',dict(rows=selected,marks=marks))
        assert get(a)==a
    assert mark(rows(a),printed=True)=={'count':1}
    old=a;a=get(a)
    assert a['rev']==old['rev']+1 and a['printed'] is True and not a['sent']
    assert a['items']==old['items'] and a['total']==old['total']
    assert mark(rows(a),printed=True)=={'count':0} and get(a)==a
    bad('order-marks',dict(rows=rows(b,old),marks=dict(sent=True)))
    assert get(b)==b
    changed=save(id=a['id'],rev=a['rev'],comment='Исправление',printed=False)
    assert changed['printed'] is True and changed['sent'] is False
    a=changed
    assert any('Ручная отметка «Напечатано» установлена' in str(x) for x in a['events'])

    view=api('data')['journalViews']['order']
    historical=[x for x in view['columns'] if x['key'] not in ('printed','sent')]
    with sqlite3.connect(db) as c:
        c.execute('insert into journal_views values(?,?,?)',('order',3,json.dumps(
            dict(columns=historical,size=25,pin='num'))))
    view=api('data')['journalViews']['order']
    assert view['columns'][:-2]==historical and view['rev']==3 and view['size']==25
    assert all(not x['shown'] for x in view['columns'][-2:])
    config=dict(view,kind='order',columns=[dict(x,shown=True) if x['key'] in ('printed','sent') else x
                                          for x in view['columns']])
    configured=api('journal-view',config)
    report=api('journal-xlsx',dict(kind='order',viewRev=configured['rev'],rows=rows(a,b)))
    sheet=load_workbook(BytesIO(report)).active
    assert [cell.value for cell in sheet[3]][-2:]==['Напечатано','Отправлено']
    assert [cell.value for cell in sheet[4]][-2:]==['Да','Нет']
    assert [cell.value for cell in sheet[5]][-2:]==['Нет','Нет']
    raw=api('layout-example/list-order')
    custom=load_workbook(BytesIO(raw))
    custom.active['M4']='{{Строка.Напечатано}}'
    custom.active['L4']='{{Строка.Отправлено}}'
    buf=BytesIO();custom.save(buf)
    template=api('layouts',dict(kind='list-order',title='Учебные отметки',file=b64encode(buf.getvalue()).decode()))
    exported=api('journal-xlsx',dict(kind='order',layout=template['id'],layoutRev=1,rows=rows(a,b)))
    custom_sheet=load_workbook(BytesIO(exported)).active
    assert (custom_sheet['L4'].value,custom_sheet['M4'].value)==('Нет','Да')

    with sync_playwright() as pw:
        browser=pw.chromium.launch(executable_path=os.getenv('CHROMIUM') or None,args=['--no-sandbox'])
        page=browser.new_page(viewport={'width':390,'height':844})
        page.goto(url)
        def click(name):page.get_by_role('button',name=name,exact=True).click()
        click('Фильтр')
        page.locator('#filters [name=printed]').select_option('1')
        page.locator('#filters button[type=submit], #filters .primary').click()
        expect(page.locator('#doc-table tbody tr')).to_have_count(1)
        page.get_by_label('Выбрать 00001',exact=True).check()
        page.get_by_label('Ручная отметка',exact=True).select_option('sent:1')
        click('Применить отметку')
        expect(page.locator('#doc-table tbody tr td').last).to_have_text('Да')
        click('00001')
        page.get_by_text('Ручные отметки',exact=True).click()
        click('Напечатано: да')
        expect(page.locator('#toast')).to_contain_text('Отметка сохранена')
        order=get(a)
        assert order['sent'] is True and order['printed'] is False
        page.get_by_text('Ручные отметки',exact=True).click()
        page.locator('textarea[data-key=comment]').fill('Несохранённое изменение')
        click('Отправлено: да')
        expect(page.locator('#toast')).to_contain_text('Сначала сохрани')
        assert get(a)==order
        browser.close()
    print('PASS: manual order marks, atomic stale checks, legacy view, export, filter, batch action and document editing guard.')


if __name__=='__main__':
    with TemporaryDirectory() as tmp:
        run(Path(tmp))
