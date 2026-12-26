"""Reusable print-set presets: synthetic chains, real exports, mobile UI and restart."""
from base64 import b64encode
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from urllib.request import Request,urlopen
from urllib.error import HTTPError
import json,os,subprocess,sys

import fitz
from openpyxl import load_workbook
from playwright.sync_api import sync_playwright,expect

ROOT=Path(__file__).resolve().parent

def run(folder):
    def start():
        proc=subprocess.Popen([sys.executable,str(ROOT/'server.py'),'--no-browser','--port','0',
                               '--db',str(folder/'test.sqlite')],stdout=subprocess.PIPE,text=True)
        return proc,proc.stdout.readline().split()[1]
    proc,url=start()
    try:
        def api(path,obj=None):
            data=json.dumps(obj).encode() if obj is not None else None
            req=Request(url+'api/'+path,data=data,headers={'Content-Type':'application/json'})
            with urlopen(req,timeout=255) as res:
                return json.load(res) if 'json' in res.headers['Content-Type'] else res.read()
        def bad(path,obj=None):
            try:api(path,obj)
            except HTTPError as exc:assert exc.code==400,json.load(exc)
            else:raise AssertionError(path)
        api('settings',dict(organization='Учебная организация',warehouse='Демо склад',allow_negative=True))
        buyer=api('clients',dict(name='Демо получатель'))['id']
        product=api('catalog',dict(name='Демо деталь',sku='D-01',unit='шт'))['id']
        def create(kind,parent=None,qty='2',**kw):
            return api('docs',dict(kind=kind,client=buyer,parent=parent,posted=True,vat_mode='without',
                items=[dict(product=product,qty=qty,price='123')])|kw)
        order=create('order',qty='12')
        one=create('invoice',order['id'],qty='4')
        two=create('invoice',order['id'],qty='3')
        canceled=create('invoice',order['id'],status='cancel')
        ship=create('shipment',one['id'],qty='2')
        draft_ship=create('shipment',two['id'],posted=False)
        ret=create('return',ship['id'],qty='1')
        other=create('order',qty='10')
        outside=create('invoice',other['id'])
        api('deals',dict(source=order['id'],source_rev=order['rev'],date='2026-12-01',days=4,unit='work'))
        w=load_workbook(BytesIO(api('layout-example/shipment')))
        w.active['B2']='ШАБЛОН ДЕМО'
        buf=BytesIO();w.save(buf)
        layout=api('layouts',dict(kind='shipment',title='Моя форма',file=b64encode(buf.getvalue()).decode()))['id']
        form='layout-'+str(layout)
        rule=lambda t,k,f,n=1:dict(target=t,kind=k,form=f,copies=n)
        src=rule('source','order','order',2)
        invoices=rule('linked','invoice','invoice')
        shipped=rule('linked','shipment',form)
        returned=rule('linked','return','movement')
        rules=[shipped,src,invoices,returned]
        def save(name,rules,default=False,kind='order',**kw):
            return api('packet-presets',dict(action='save',kind=kind,id=None,rev=0,name=name,default=default,rules=rules)|kw)
        def edit(kind='order'):return api('packet-presets/'+kind)
        def packet(d):return api(f"docs/{d['id']}/packet")
        def select(d,preset):
            return next(p['selection'] for p in packet(d)['presets'] if p['id']==preset['id'])
        def request(d,selection):
            return dict(source=d['id'],rev=d['rev'],rows=selection['rows'])
        def form_row(d,f,n):return (d['id'],f,n)
        def triples(selection):return [(r['id'],r['form'],r['copies']) for r in selection['rows']]
        invalid_base=dict(action='save',kind='order',id=None,rev=0,name='Некорректный',default=False,rules=[src])
        for variant in (dict(kind='purchase'),dict(name=' '),dict(name='x'*81),dict(default=1),dict(rev=True),
                        dict(rules=[]),dict(rules=[src,src]),dict(rules=[dict(src,copies=True)]),
                        dict(rules=[dict(src,copies=51)]),dict(rules=[dict(src,copies=30),dict(invoices,copies=21)]),
                        dict(rules=[rule('source','invoice','invoice')]),dict(rules=[rule('linked','invoice','movement')]),
                        dict(rules=[rule('linked','shipment','layout-99999')]),dict(rules=[dict(src,target='bad')])):
            bad('packet-presets',invalid_base|variant)
        assert not edit()['presets']
        bad('packet-presets/purchase')
        choices=edit()['choices']
        assert any(c['key']=='linked:shipment:'+form and c['active'] for c in choices)
        assert any(c['key']=='linked:invoice:invoice-art' for c in choices)
        assert any(c['key']=='source:order:contract' for c in choices)
        first=save('Отгрузочный набор',rules,True)
        bad('packet-presets',invalid_base|dict(name='ОТГРУЗОЧНЫЙ НАБОР'))
        # A preset stores relative rules only, never IDs of the actual documents.
        assert first['rules']==rules and first['default']
        selected=select(order,first)
        expected=[form_row(ship,form,1),form_row(order,'order',2),form_row(one,'invoice',1),form_row(two,'invoice',1),form_row(ret,'movement',1)]
        assert triples(selected)==expected and selected['total']==6 and not selected['missing']
        assert all(r['id'] not in (canceled['id'],draft_ship['id'],outside['id']) for r in selected['rows'])
        # Current versions are used; no data from another chain can be printed.
        assert select(other,first)['total']==3 and len(select(other,first)['missing'])==2
        assert outside['id'] in [r['id'] for r in select(other,first)['rows']]
        assert ship['id'] not in [r['id'] for r in select(other,first)['rows']]
        bad('packet-print',request(other,selected))
        bad("packet-print",request(order,selected)|dict(rev=True))
        bad("packet-print",dict(source=order["id"],rev=order["rev"],rows=[dict(selected["rows"][0],version=[True,*selected["rows"][0]["version"][1:]])]))
        rendered=api('packet-print',request(order,selected))
        assert [x['form'] for x in rendered]==[x[1] for x in expected]
        assert [x['copies'] for x in rendered]==[x[2] for x in expected]
        if packet(order)['pdf']:
            with fitz.open(stream=api('packet-pdf',request(order,selected)),filetype='pdf') as pdf:
                assert len(pdf)==6,[p.get_text() for p in pdf]
                texts=[p.get_text() for p in pdf]
                assert 'ШАБЛОН ДЕМО' in texts[0] and 'ЗАКАЗ' in texts[1] and texts[1]==texts[2],texts
                assert 'СЧЁТ' in texts[3] and 'СЧЁТ' in texts[4] and 'Возврат' in texts[-1],texts
        second=save('Счета с большим тиражом',[dict(invoices,copies=30)],True)
        displaced=next(p for p in edit()['presets'] if p['id']==first['id'])
        assert displaced['rev']==first['rev']+1 and not displaced['default']
        bad('packet-presets',dict(action='save',kind='order',id=first['id'],rev=first['rev'],name=first['name'],default=True,rules=rules))
        first=save(first['name'],rules,True,id=first['id'],rev=displaced['rev'])
        second=next(p for p in edit()['presets'] if p['id']==second['id'])
        assert not second['default'] and second['rev']==2
        too_many=select(order,second);assert too_many['total']==60
        bad('packet-print',request(order,too_many))
        # Same-kind linked rules are disjoint from the source.
        invset=save('Счета цепочки',[rule('source','invoice','invoice'),invoices],True,kind='invoice')
        assert triples(select(one,invset))==[form_row(one,'invoice',1),form_row(two,'invoice',1)]
        assert triples(select(two,invset))==[form_row(two,'invoice',1),form_row(one,'invoice',1)]
        shipset=save('Отгрузочные',[rule('source','shipment','acceptance'),rule('linked','order','contract')],True,kind='shipment')
        assert triples(select(ship,shipset))==[form_row(ship,'acceptance',1),form_row(order,'contract',1)]
        retset=save('Возврат',[rule('source','return','movement')],True,kind='return')
        assert triples(select(ret,retset))==[form_row(ret,'movement',1)]
        assert all(p['kind']=='invoice' for p in edit('invoice')['presets'])
        bad('packet-presets',dict(action='delete',kind='invoice',id=first['id'],rev=first['rev']))
        # Hide/restore a layout: unavailable rules are not silently swapped.
        api('layouts',dict(id=layout,rev=1))
        hidden=select(order,first)
        assert hidden['total']==5 and len(hidden['missing'])==1 and 'скрыт' in hidden['missing'][0]['label']
        assert not any(c['active'] for c in edit()['choices'] if c['key']=='linked:shipment:'+form)
        bad('packet-presets',dict(action='save',kind='order',id=first['id'],rev=first['rev'],name=first['name'],default=True,rules=rules))
        bad('packet-print',request(order,selected))
        api('layouts',dict(id=layout,rev=2))
        restored=select(order,first)
        assert restored['rows'][0]['version']!=selected['rows'][0]['version'] and not restored['missing']
        # Missing forms on only some documents are represented individually.
        facsimile=save('Факсимиле',[rule('linked','invoice','invoice-art'),src])
        missing=select(order,facsimile)
        assert len(missing['missing'])==2 and missing['total']==2
        # Max count is scoped to the kind, not shared across types.
        for i in range(19):save('Возврат '+str(i),[rule('source','return','movement')],kind='return')
        bad('packet-presets',dict(action='save',kind='return',id=None,rev=0,name='Лишний',default=False,rules=retset['rules']))
        assert len(edit('return')['presets'])==20
        print('PASS: validation, default revisions, all four kinds, ordered relative rules, actual PDF, linked-only expansion, stale versions, hidden forms and limits.')
        with sync_playwright() as pw:
            br=pw.chromium.launch(executable_path=os.environ.get('CHROMIUM') or None,args=['--no-sandbox'])
            p=br.new_page(viewport={'width':390,'height':844},locale='ru-RU',accept_downloads=True)
            errors=[];p.on('pageerror',lambda err:errors.append(str(err)));p.on('dialog',lambda dialog:dialog.accept())
            p.goto(url);p.get_by_role('button',name=f'{order["num"]:05}',exact=True).click()
            def menu(name):
                if not p.locator('details[open] summary').filter(has_text='Печать').count():
                    p.locator('summary').filter(has_text='Печать').click()
                p.get_by_role('button',name=name,exact=True).click()
            menu('Настроить комплекты…')
            ed=p.locator('#packet-preset-editor')
            expect(ed).to_be_visible()
            ed.locator('[name=selected]').select_option('')
            ed.get_by_label('Название набора').fill('Набор из браузера')
            ed.get_by_role('checkbox',name='Использовать по умолчанию').check()
            ed.get_by_label('Экземпляры формы 1').fill('2')
            ed.get_by_role('button',name='Добавить форму').click()
            ed.get_by_label('Форма 2',exact=True).select_option('linked:invoice:invoice')
            ed.get_by_role('button',name='Добавить форму').click()
            ed.get_by_label('Форма 3',exact=True).select_option('linked:shipment:'+form)
            ed.get_by_role('button',name='Форма 3 выше').click()
            ed.get_by_role('button',name='Форма 2 выше').click()
            ed.get_by_role('button',name='Сохранить набор').click()
            expect(ed.locator('[role=alert]')).to_have_text('Набор сохранён')
            browser_set=next(p for p in edit()['presets'] if p['name']=='Набор из браузера')
            assert browser_set['default'] and browser_set['rules']==[shipped,src,invoices]
            ed.get_by_role('button',name='Закрыть',exact=True).click()
            expect(ed).not_to_be_visible()
            menu('Комплект…')
            box=p.locator('#print-packet')
            expect(box.locator('#packet-preset')).to_have_value(str(browser_set['id']))
            expect(box.locator('output')).to_contain_text('Экземпляров — 5')
            # Actual paper order follows the preset, not journal grouping.
            expect(box.locator('.packet-line').filter(has_text='Моя форма').locator('.packet-order')).to_have_text('1')
            expect(box.locator('.packet-line').filter(has_text='Заказ покупателя').locator('.packet-order')).to_have_text('2')
            p.evaluate("window.print=()=>document.body.dataset.printed='yes'")
            box.get_by_role('button',name='Печать в браузере' if packet(order)['pdf'] else 'Распечатать',exact=True).click()
            expect(box).not_to_be_visible()
            expect(p.locator('#paper .packet-copy')).to_have_count(5)
            with fitz.open(stream=p.pdf(prefer_css_page_size=True),filetype='pdf') as pdf:
                assert len(pdf)==5
                assert 'ШАБЛОН ДЕМО' in pdf[0].get_text() and 'ЗАКАЗ' in pdf[1].get_text() and 'СЧЁТ' in pdf[-1].get_text()
            menu('Комплект…')
            sel=box.locator('#packet-preset')
            sel.select_option(str(second['id']))
            expect(box.locator('output')).to_contain_text('Экземпляров — 60')
            expect(box.get_by_role('button',name='Распечатать')).to_be_disabled()
            sel.select_option(str(facsimile['id']))
            expect(box.locator('.packet-missing')).to_be_visible()
            expect(box.locator('.packet-missing li')).to_have_count(2)
            expect(box.get_by_role('button',name='Распечатать')).to_be_disabled()
            box.get_by_role('checkbox',name='Печатать только доступные формы').check()
            expect(box.get_by_role('button',name='Распечатать')).to_be_enabled()
            expect(box.get_by_role('button',name='Скачать Excel (ZIP)')).to_be_enabled()
            box.get_by_role('checkbox',name='Печатать только доступные формы').uncheck()
            expect(box.get_by_role('button',name='Скачать Excel (ZIP)')).to_be_disabled()
            sel.select_option('')
            expect(box.locator('.packet-missing')).not_to_be_visible()
            expect(box.get_by_role('checkbox',checked=True)).to_have_count(1)
            box.get_by_role('button',name='Отмена').click()
            # Manual changes/confirmation never modify a saved recipe.
            assert next(x for x in edit()['presets'] if x['id']==browser_set['id'])==browser_set
            menu('Настроить комплекты…')
            expect(ed.locator('[name=selected]')).to_have_value(str(browser_set['id']))
            ed.get_by_label('Название набора').fill('Изменённый набор')
            ed.get_by_role('button',name='Убрать форму 3').click()
            ed.get_by_role('button',name='Сохранить набор').click()
            expect(ed.locator('[role=alert]')).to_have_text('Набор сохранён')
            saved=next(x for x in edit()['presets'] if x['id']==browser_set['id'])
            assert saved['rev']==browser_set['rev']+1 and saved['rules']==[shipped,src]
            ed.get_by_role('button',name='Удалить набор').click()
            expect(ed.locator('[role=alert]')).to_have_text('Набор удалён')
            assert not any(x['id']==browser_set['id'] for x in edit()['presets'])
            ed.get_by_role('button',name='Закрыть',exact=True).click()
            assert not errors,errors
            br.close()
        proc.terminate();proc.wait();proc,url=start()
        assert triples(select(order,first))==expected
        assert len(edit('return')['presets'])==20
        assert not any(x['default'] for x in edit()['presets'])
        print('PASS: mobile create/order/default/apply/print/reselect/ack/limit/edit/delete, browser PDF, persistence and no changes to source documents.')
    finally:
        proc.terminate();proc.wait()

if __name__=='__main__':
    with TemporaryDirectory() as t:run(Path(t))
