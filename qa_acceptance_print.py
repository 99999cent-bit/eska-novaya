"""Synthetic XLSX, browser, and packet acceptance tests for shipment print forms."""
import base64
import io
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
from urllib.error import HTTPError
from urllib.request import Request,urlopen

import fitz
from openpyxl import load_workbook
from playwright.sync_api import sync_playwright,expect

ROOT=Path(__file__).resolve().parent
FORMS={'acceptance':'Акт приёма-передачи','goods-receipt':'Товарный чек'}

def sheet(data):return load_workbook(io.BytesIO(data)).active

def run(folder):
    proc=subprocess.Popen([sys.executable,str(ROOT/'server.py'),'--no-browser','--port','0',
                           '--db',str(folder/'test.sqlite')],stdout=subprocess.PIPE,text=True)
    try:
        url=proc.stdout.readline().split()[1]
        def api(path,obj=None):
            data=json.dumps(obj).encode() if obj is not None else None
            req=Request(url+'api/'+path,data=data,headers={'Content-Type':'application/json'})
            with urlopen(req,timeout=255) as res:
                return json.load(res) if 'json' in res.headers['Content-Type'] else res.read()
        def bad(path,obj=None):
            try:api(path,obj)
            except HTTPError as exc:assert exc.code==400,json.load(exc)
            else:raise AssertionError(path)
        buyer=api('clients',dict(name='Демо покупатель',legal_address='Учебный адрес'))['id']
        recipient=api('clients',dict(name='Демо получатель',legal_address='Другой учебный адрес'))['id']
        api('settings',dict(organization='Демо продавец',warehouse='Демо склад',allow_negative=True,
                            requisites=dict(director='Демо директор',inn='0000000000')))
        products=[api('catalog',dict(name='ДЕМО-%03d'%i,sku='S%03d'%i,unit='м'))['id'] for i in range(60)]
        sensitive=api('catalog',dict(name='=ДЕМО безопасный текст',sku='001',unit='шт'))['id']
        lines=[dict(product=p,qty='1.25',price='123.45',discount='7.5',vat_rate='20' if i%2 else '10')
               for i,p in enumerate(products)]
        other=dict(product=sensitive,qty='2',price='11',vat_rate='without')
        def create(kind='shipment',**kw):
            return api('docs',dict(kind=kind,client=buyer,consignee=recipient,posted=True,
                                   items=lines[:1],vat_mode='added')|kw)
        invoice=create('invoice',items=lines[:2])
        ship=create(parent=invoice['id'],items=lines[:2],shipping=dict(released_by='Демо передал',received_by='Демо принял'))
        def route(d,suffix,rev=None):return f"docs/{d['id']}/{suffix}?rev={d['rev'] if rev is None else rev}"
        def check(d,form):
            raw=api(route(d,form+'-xlsx'))
            w=sheet(raw); rows=list(w.values); flat=[v for r in rows for v in r if v is not None]
            assert w.title==FORMS[form] and w.page_setup.orientation=='portrait'
            assert w.print_title_rows and w.print_area and w.page_setup.fitToWidth==1
            assert 'Демо продавец, ИНН 0000000000' in flat
            assert any('Демо покупатель' in str(x) for x in flat)
            assert all(x.data_type!='f' for row in w for x in row)
            detail=[r for r in rows if isinstance(r[0],int)]
            assert len(detail)==len(d['items']),len(detail)
            for i,(r,item) in enumerate(zip(detail,d['items']),1):
                assert r[0]==i and r[1].startswith(item['name']) and r[5]==item['qty']/1000 and r[9]==item['total']/100,(r,item)
            assert next(r[9] for r in rows if r[0]=='Итого:')==d['total']/100
            grid=api(route(d,'print-'+form))
            assert grid['styles'] and grid['landscape'] is False
            if form=='goods-receipt':
                assert any('не подтверждение оплаты' in str(x) for x in flat)
                assert not any('Оплачено' in str(x) for x in flat)
            else:assert 'Дата фактической приёмки: __________________' in flat
            return raw,rows,flat
        for form in FORMS:
            raw,rows,flat=check(ship,form)
            assert 'Демо получатель, Другой учебный адрес' in flat
            assert any('Счёт покупателю №' in str(x) for x in flat)
            assert next(r[9] for r in rows if r[0]=='НДС в том числе:')==sum(x['vat'] for x in ship['items'])/100
            assert next(r[9] for r in rows if r[0]=='Сумма без НДС:')==sum(x['net'] for x in ship['items'])/100
        one=create(items=[other],vat_mode='without')
        unknown=create(vat_mode='')
        large=create(items=lines,vat_mode='included')
        draft=create(posted=False)
        canceled=create(status='cancel')
        for form in FORMS:
            _,_,flat=check(one,form)
            assert 'Без НДС' in flat and any(str(x).startswith('=ДЕМО') for x in flat)
            _,_,flat=check(unknown,form)
            assert any('Режим НДС не указан' in str(x) for x in flat)
            raw,_,_=check(large,form)
            (folder/(form+'.xlsx')).write_bytes(raw)
            for d in (draft,canceled,invoice):
                for part in ('print-'+form,form+'-xlsx'):bad(route(d,part))
            bad(route(ship,form+'-xlsx',ship['rev']+1))
            bad(route(ship,'print-'+form,ship['rev']+1))
            bad(f"docs/{ship['id']}/{form}-xlsx")
        for form,title in FORMS.items():
            raw=api('layout-example/'+form)
            basis=sheet(raw)
            assert basis.title==title and '{{Товар}}' in str(list(basis.values))
            wb=basis.parent
            basis['A1']='Мой макет: '+title+' № {{Номер}}'
            buf=io.BytesIO();wb.save(buf)
            layout=api('layouts',dict(kind='shipment',title='Мой '+title,
                       file=base64.b64encode(buf.getvalue()).decode()))['id']
            for doc in (ship,one,large):
                generated=sheet(api(f"docs/{doc['id']}/layout-{layout}"))
                rows=list(generated.values)
                assert rows[0][0].startswith('Мой макет: '+title)
                assert '{{' not in str(rows)
                assert len([r for r in rows if isinstance(r[0],int)])==len(doc['items'])
                assert next(r[9] for r in rows if r[0]=='Итого:')==doc['total']/100
            bad(f"docs/{invoice['id']}/layout-{layout}")
        # No client/master record editing changes the saved document print snapshot.
        api('clients',dict(id=buyer,name='Демо другое имя'))
        for form in FORMS:
            _,_,flat=check(ship,form)
            assert not any('Демо другое имя' in str(x) for x in flat)
        config=api(f"docs/{ship['id']}/packet")
        def choice(form,copies=1):
            item=next(f for doc in config['documents'] if doc['id']==ship['id'] for f in doc['forms'] if f['form']==form)
            return dict(id=ship['id'],form=form,copies=copies,version=item['version'])
        payload=dict(source=ship['id'],rev=ship['rev'],rows=[choice('acceptance',2),choice('goods-receipt')])
        result=api('packet-print',payload)
        assert [x['copies'] for x in result]==[2,1] and all(x['grid']['styles'] for x in result)
        bad('packet-print',dict(payload,rows=[dict(choice('acceptance'),version=[0])]))
        if config['pdf']:
            pdf=fitz.open(stream=api('packet-pdf',payload),filetype='pdf')
            assert len(pdf)==3,[p.get_text() for p in pdf]
            for i,page in enumerate(pdf):
                assert abs(page.rect.width-595.28)<2 and abs(page.rect.height-841.89)<2
                assert ('АКТ ПРИЁМА-ПЕРЕДАЧИ' if i<2 else 'ТОВАРНЫЙ ЧЕК') in page.get_text()
        if shutil.which('soffice'):
            subprocess.run(['soffice','-env:UserInstallation='+(folder/'lo').as_uri(),'--headless',
                            '--convert-to','pdf','--outdir',str(folder),*[str(folder/(f+'.xlsx')) for f in FORMS]],
                           check=True,capture_output=True,timeout=90)
            for form in FORMS:
                pdf=fitz.open(folder/(form+'.pdf'))
                assert len(pdf)>1
                text=' '.join(p.get_text() for p in pdf)
                for i in range(60):assert text.count('ДЕМО-%03d'%i)==1,(form,i)
                for p in pdf:
                    assert abs(p.rect.width-595.28)<2 and abs(p.rect.height-841.89)<2
                assert 'Итого:' in text
        print('PASS: numbers, parties, snapshots, taxes, safe text, 1/2/60 lines, state gates, multipage A4 XLSX/PDF, packet.')
        with sync_playwright() as pw:
            br=pw.chromium.launch(executable_path=os.environ.get('CHROMIUM') or None,args=['--no-sandbox'])
            p=br.new_page(viewport={'width':390,'height':844},locale='ru-RU',accept_downloads=True)
            errors=[];p.on('pageerror',lambda err:errors.append(str(err)))
            p.goto(url)
            p.get_by_role('button',name='Отгрузки',exact=True).click()
            p.get_by_role('button',name=f'{ship["num"]:05}',exact=True).click()
            def menu():
                s=p.locator('summary').filter(has_text='Печать')
                if not p.locator('details[open] summary').filter(has_text='Печать').count():s.click()
            p.evaluate("window.print=()=>{document.body.dataset.printed='yes';window.printCount=(window.printCount||0)+1}")
            for form,title in FORMS.items():
                menu()
                with p.expect_download() as grab:p.get_by_role('link',name=title+' · Excel',exact=True).click()
                assert sheet(grab.value.path().read_bytes()).title==title
                menu()
                p.get_by_role('button',name=title+' · Печать',exact=True).click()
                expect(p.locator('#paper')).to_contain_text(title.upper())
                expect(p.locator('body')).to_have_attribute('data-printed','yes')
                assert p.evaluate('window.printCount')>=1
                pdf=fitz.open(stream=p.pdf(prefer_css_page_size=True),filetype='pdf')
                assert len(pdf)==1,(form,len(pdf))
                assert title.upper() in pdf[0].get_text()
                assert abs(pdf[0].rect.width-595.28)<2
            menu();p.get_by_role('button',name='Комплект…').click()
            box=p.locator('#print-packet')
            for title in FORMS.values():box.get_by_role('checkbox',name=title,exact=True).check()
            expect(box.locator('output')).to_contain_text('Экземпляров — 3')
            p.get_by_role('button',name='Отмена',exact=True).click()
            menu();p.get_by_role('button',name='Настроить...',exact=True).click()
            for title in ('Основа акта','Основа товарного чека'):
                with p.expect_download() as grab:p.get_by_role('link',name=title,exact=True).click()
                assert '{{Товар}}' in str(list(sheet(grab.value.path().read_bytes()).values))
            p.get_by_role('button',name='Вернуться к документу',exact=True).click()
            before=p.evaluate('window.printCount')
            p.locator('[data-key="address"]').fill('Несохранённая доставка')
            menu();p.get_by_role('button',name='Товарный чек · Печать',exact=True).click()
            expect(p.locator('#toast')).to_contain_text('Сначала сохрани изменения.')
            assert p.evaluate('window.printCount')==before
            assert not errors,errors
            br.close()
        print('PASS: original forms in mobile local UI, direct XLSX and browser PDF, packet choices, dirty draft guard.')
    finally:
        proc.terminate();proc.wait()

if __name__=='__main__':
    with tempfile.TemporaryDirectory() as t:run(Path(t))
