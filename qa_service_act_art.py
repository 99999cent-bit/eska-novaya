"""Verify service acts with generated test shapes and versioned document artwork."""
from base64 import b64decode, b64encode
from pathlib import Path
from tempfile import TemporaryDirectory
from urllib.error import HTTPError
from urllib.request import Request, urlopen
import json
import os
import subprocess
import sys

import fitz
from playwright.sync_api import expect, sync_playwright

from qa_invoice_art import artwork, book, graphic


TITLE='Акт оказанных услуг с факсимиле'
FORM='service-act-art'


def run(folder):
    root=Path(__file__).resolve().parent
    with subprocess.Popen([sys.executable,str(root/'server.py'),'--no-browser','--port','0',
                           '--db',str(folder/'test.sqlite')],stdout=subprocess.PIPE,text=True) as proc:
        try:
            check(proc.stdout.readline().split()[1])
        finally:
            proc.terminate()


def check(url):
    def api(path, body=None):
        req=Request(url+'api/'+path,data=None if body is None else json.dumps(body).encode(),
                    headers={'Content-Type':'application/json'})
        with urlopen(req,timeout=250) as res:
            return json.load(res) if 'json' in res.headers['Content-Type'] else res.read()

    def bad(path, body=None, message=''):
        try:
            api(path,body)
        except HTTPError as ex:
            assert ex.code==400
            assert message in json.load(ex)['error']
        else:
            raise AssertionError(path)

    org='Учебный исполнитель'
    director='Демо руководитель'
    settings=dict(organization=org,warehouse='Учебный склад',
                  requisites=dict(director=director,accountant='Демо бухгалтер'))
    api('settings',settings)
    client=api('clients',dict(name='Демо заказчик'))['id']
    product=api('catalog',dict(name='Демо изделие'))['id']
    service=api('catalog',dict(name='Демо настройка',item_type='service'))['id']
    g=dict(product=product,qty='2',price='150',vat_rate='20')
    s=dict(product=service,qty='1.5',price='200',discount='10',vat_rate='10')
    api('docs',dict(kind='receipt',items=[dict(g,qty='100')],posted=True))

    def doc(items,**overrides):
        return api('docs',dict(kind='shipment',client=client,items=items,posted=True,vat_mode='added')|overrides)

    def put(kind,color,signer,expected=0):
        return api('invoice-art',dict(organization=org,kind=kind,action='replace',expected=expected,
                   confirmed=True,signer=signer,file=b64encode(graphic(color)).decode()))

    def route(d,suffix=FORM+'-xlsx',rev=None):
        return f"docs/{d['id']}/{suffix}?rev={d['rev'] if rev is None else rev}"

    def packet(d):
        result=api(f"docs/{d['id']}/packet")
        return result,{x['form']:x for x in result['documents'][0]['forms']}

    before=doc([s])
    bad(route(before),message='Не сохранено изображение')
    assert FORM not in packet(before)[1]
    sig=put('director','#c00000',director)['current']['director']
    incomplete=doc([s])
    bad(route(incomplete),message='Печать организации')
    put('stamp','#0033cc',org)
    put('accountant','#009900','Демо бухгалтер')
    mixed=doc([g,s])
    assert FORM in packet(mixed)[1]
    plain=api(route(mixed,'service-act-xlsx'))
    assert not artwork(plain)
    goods=doc([g])
    bad(route(goods),message='нет подходящих позиций')
    assert FORM not in packet(goods)[1]
    bad(route(doc([s],posted=False)))
    bad(route(doc([s],status='cancel')))
    bad(route(doc([s],kind='order')))
    bad(route(mixed,rev=mixed['rev']+1))

    raw=api(route(mixed))
    originals=artwork(raw)
    assert len(originals)==2
    sheet=book(raw).active
    assert sheet.page_setup.orientation=='portrait'
    cells=list(sheet.values)
    assert sum(r[0]=='Итого:' and r[-1]==297 for r in cells)==1
    assert 'Демо изделие' not in str(cells)
    assert director in str(cells) and 'Демо бухгалтер' not in str(cells)
    assert 'Подпись заказчика' in str(cells)
    grid=api(route(mixed,'print-'+FORM))
    assert [b64decode(i['png']) for i in grid['images']]==originals
    assert [i['col'] for i in grid['images']]==[1,5]
    assert [img.anchor._from.row+1 for img in sheet._images]==[i['row'] for i in grid['images']]
    assert all(v['height']<=84 and v['width']<=132 for v in grid['images'])

    saved=api('packet-presets',dict(action='save',kind='shipment',rev=0,name='Акт услуг',
              default=False,rules=[dict(target='source',kind='shipment',form=FORM,copies=1)]))
    options,forms=packet(mixed)
    selected=next(x['selection']['rows'] for x in options['presets'] if x['id']==saved['id'])
    assert [x['form'] for x in selected]==[FORM]
    payload=dict(source=mixed['id'],rev=mixed['rev'],rows=selected)
    assert api('packet-print',payload)[0]['grid']['images']==grid['images']
    if options['pdf']:
        with fitz.open(stream=api('packet-pdf',payload),filetype='pdf') as pdf:
            assert len(pdf)==1 and len(pdf[0].get_images())>=2
            assert 'Демо настройка' in pdf[0].get_text()
            assert 'Демо изделие' not in pdf[0].get_text()

    for form in ('service-act',FORM):
        basis=api('layout-example/'+form)
        assert not artwork(basis)
        custom=api('layouts',dict(kind='shipment',title='Демо '+form,file=b64encode(basis).decode()))['id']
        rendered=api(route(mixed,'layout-'+str(custom))+'&layoutRev=1')
        assert artwork(rendered)==(originals if form==FORM else [])
        assert 'Демо изделие' not in str(list(book(rendered).active.values))
    many=doc([s]*60)
    many_book=book(api(route(many))).active
    assert len([r for r in many_book.values if isinstance(r[0],int)])==60
    assert len(many_book._images)==2 and many_book._images[0].anchor._from.row>60
    many_options,many_forms=packet(many)
    if many_options['pdf']:
        payload_many=dict(source=many['id'],rev=many['rev'],rows=[
            dict(id=many['id'],form=FORM,version=many_forms[FORM]['version'],copies=1)])
        with fitz.open(stream=api('packet-pdf',payload_many),filetype='pdf') as pdf:
            assert len(pdf)>1 and sum(p.get_text().count('Демо настройка') for p in pdf)==60
            assert len(pdf[-1].get_image_info())>=2 and all(not p.get_image_info() for p in pdf[:-1])

    put('director','#800000',director,expected=sig)
    assert artwork(api(route(mixed)))==originals
    fresh=api('invoice-art-refresh',dict(id=mixed['id'],rev=mixed['rev']))
    assert artwork(api(route(fresh)))[0]!=originals[0]
    bad(route(mixed))
    bad('packet-print',payload)
    api('settings',settings|{'requisites':dict(director='Другой руководитель')})
    assert FORM not in packet(doc([s]))[1]
    assert artwork(api(route(fresh)))[0]!=originals[0]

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
        click(f'{before["num"]:05}')
        menu()
        expect(page.get_by_role('link',name=TITLE+' · Excel',exact=True)).to_have_count(0)
        click('Закрыть')
        click(f'{fresh["num"]:05}')
        menu()
        with page.expect_download() as grab:
            page.get_by_role('link',name=TITLE+' · Excel',exact=True).click()
        assert len(artwork(grab.value.path().read_bytes()))==2
        page.evaluate("window.print=()=>document.body.dataset.printed='yes'")
        menu()
        click(TITLE+' · Печать')
        expect(page.locator('body')).to_have_attribute('data-printed','yes')
        expect(page.locator('#paper .invoice-art-print')).to_have_count(2)
        with fitz.open(stream=page.pdf(prefer_css_page_size=True),filetype='pdf') as pdf:
            assert len(pdf)==1 and len(pdf[0].get_images())>=2
        browser.close()
    print('PASS: service-only act, 60 lines, roles and totals, PNG anchors, editable layouts, browser and packet PDF, image versions and stale requests.')


if __name__=='__main__':
    with TemporaryDirectory() as tmp:
        run(Path(tmp))
