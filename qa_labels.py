"""Price and barcode printing on an independent, synthetic database."""
from pathlib import Path
import json
import os
import sqlite3
import subprocess
import sys
import tempfile
from urllib.request import Request,urlopen
from urllib.error import HTTPError

import fitz
from playwright.sync_api import sync_playwright,expect
import label_print

def test(folder):
    db=folder/'test.sqlite'
    proc=subprocess.Popen([sys.executable,str(Path(__file__).with_name('server.py')),'--no-browser','--port','0','--db',str(db)],
                          stdout=subprocess.PIPE,text=True)
    try:
        url=proc.stdout.readline().split()[1]
        def api(path,obj=None):
            data=json.dumps(obj).encode() if obj is not None else None
            with urlopen(Request(url+'api/'+path,data=data,headers={'Content-Type':'application/json'}),timeout=10) as res:
                return json.load(res)
        def bad(path,obj):
            try:api(path,obj)
            except HTTPError as exc:assert exc.code==400,json.load(exc)
            else:raise AssertionError(path)
        # Compare the complete standard Code 128 width table using an independent encoder.
        try:
            from reportlab.graphics.barcode import code128
        except ImportError:code128=None
        if code128:
            assert len(label_print.C128)==107
            for i,pattern in enumerate(label_print.C128):
                assert pattern==''.join(str(ord(x.lower())-96) for x in code128._patterns[i])
        assert label_print.barcode('4006381333931')==('EAN-13','0'*11+'101'+'0001101'+'0100111'+'0101111'+'0111101'+'0001001'+'0110011'+'01010'+'1000010'+'1000010'+'1000010'+'1110100'+'1000010'+'1100110'+'101'+'0'*7)
        assert label_print.barcode('96385074')[0]=='EAN-8'
        assert label_print.barcode('00123456789012')[0]=='Code 128'
        api('settings',dict(warehouse='Тест',organization='Демо склад',allow_negative=True))
        client=api('clients',dict(name='Учебный клиент'))['id']
        a=api('catalog',dict(name='Провод демо',sku='001',barcode='4006381333931',price='75'))['id']
        b=api('catalog',dict(name='Крепёж демо',sku='002',barcode='ABC-001',price='10'))['id']
        c=api('catalog',dict(name='Материал без кода',sku='003',price='11',unit='м'))['id']
        wrong=api('catalog',dict(name='Ошибка кода',barcode='4006381333939'))['id']
        products=dict(products=[a,b,c,wrong])
        catalog=api('label-options',products)
        assert catalog['rows'][0]['price']==7500 and catalog['rows'][2]['error'] and catalog['rows'][3]['error']
        def args(source,res,kind='thermal',paper='roll',choices=None):
            return dict(source,token=res['token'],format=kind,paper=paper,rows=choices or [dict(key=res['rows'][0]['key'],copies=2)])
        request=args(products,catalog)
        assert api('label-print',request)['count']==2
        for changes in (dict(rows=[dict(key=c,copies=1)]),dict(rows=[dict(key=wrong,copies=1)]),dict(rows=[dict(key=a,copies=501)]),
                        dict(rows=[dict(key=a,copies=1.5)]),dict(rows=[dict(key=a,copies=True)]),dict(rows=[dict(key=a,copies=1)]*2),
                        dict(rows=[dict(key=999,copies=1)]),dict(paper='large'),dict(token='stale')):
            bad('label-print',dict(request,**changes))
        bad('label-options',dict(products=[a,a]))
        items=[dict(product=a,qty=3,price='100',discount=10,vat_rate='20'),dict(product=b,qty=2,price='20',vat_rate='20'),dict(product=c,qty='1.125',price='20',vat_rate='20')]
        def create(kind,**kw):
            return api('docs',dict(kind=kind,posted=True,client=client,items=items,vat_mode='added',**kw))
        order=create('order')
        inv=create('invoice',parent=order['id'])
        ship=create('shipment',parent=inv['id'])
        for d in (order,inv,ship):
            source=dict(doc=d['id'],rev=d['rev'])
            res=api('label-options',source)
            assert res['rows'][0]['price']==10800 and res['rows'][0]['qty']==3000
            assert res['rows'][1]['price']==2400 and res['rows'][2]['qty']==1125
            out=api('label-print',args(source,res,'price','a4', [dict(key=1,copies=3),dict(key=2,copies=2)]))
            assert out['count']==5 and out['company']=='Демо склад'
            bad('label-options',dict(source,rev=999))
        # Change catalog data outside API only in test DB. Documents keep saved snapshots.
        with sqlite3.connect(db) as conn:conn.execute('update catalog set price=1234,barcode=? where id=?',('ABC-NEW',a))
        bad('label-print',request)
        res=api('label-options',dict(doc=order['id'],rev=order['rev']))
        assert res['rows'][0]['barcode']=='4006381333931' and res['rows'][0]['price']==10800
        assert api('label-options',dict(products=[a]))['rows'][0]['price']==1234
        before=api('data')
        with sync_playwright() as pw:
            br=pw.chromium.launch(executable_path=os.environ.get('CHROMIUM') or None,args=['--no-sandbox'])
            p=br.new_page(viewport={'width':390,'height':844},locale='ru-RU')
            p.set_default_timeout(6500)
            errors=[];p.on('pageerror',lambda ex:errors.append(str(ex)))
            p.goto(url)
            def click(name):p.get_by_role('button',name=name,exact=True).click()
            def menu():p.get_by_text('Печать ▾',exact=True).click()
            def render_pdf(name):
                path=folder/(name+'.pdf')
                p.pdf(path=str(path),prefer_css_page_size=True,print_background=True)
                return fitz.open(path)
            click('00001');menu();click('Ценники 70 × 49,5 мм')
            box=p.locator('#label-print');expect(box).to_be_visible()
            click('По количеству в документе')
            expect(box.locator('[role=alert]')).to_contain_text('дробные количества')
            box.get_by_label('Выбрать позицию 3').uncheck()
            click('По количеству в документе')
            expect(box.locator('output')).to_contain_text('5 из 500')
            box.get_by_label('Экземпляры позиции 1').fill('11')
            p.evaluate("window.print=()=>document.body.dataset.printed='yes'")
            click('Распечатать')
            expect(box).not_to_be_visible()
            expect(p.locator('#paper .label-card')).to_have_count(13)
            with render_pdf('price') as pdf:
                assert len(pdf)==2
                assert abs(pdf[0].rect.width-595.28)<2
                assert sum(page.get_text().count('Провод демо') for page in pdf)==11
                assert sum(page.get_text().count('Крепёж демо') for page in pdf)==2
                # Check physical width and height from price tag outlines.
                rect=[r['rect'] for r in pdf[0].get_drawings() if abs(r['rect'].width-70*72/25.4)<2 and abs(r['rect'].height-49.5*72/25.4)<2]
                assert len(rect)>=10,len(rect)
            menu();click('Этикетки 58 × 40 мм')
            expect(box.get_by_role('button',name='Распечатать')).to_be_disabled()
            box.get_by_label('Выбрать позицию 3').uncheck()
            box.get_by_label('Выбрать позицию 2').uncheck()
            expect(box.get_by_role('button',name='Распечатать')).to_be_enabled()
            box.get_by_label('Экземпляры позиции 1').fill('2')
            click('Распечатать')
            expect(p.locator('#paper .label-card')).to_have_count(2)
            with render_pdf('roll') as pdf:
                assert len(pdf)==2,len(pdf)
                for page in pdf:
                    assert abs(page.rect.width-58*72/25.4)<2 and abs(page.rect.height-40*72/25.4)<2,page.rect
                    assert '4006381333931' in page.get_text()
                    # Sample the raster mid-height of the printed barcode and verify every module.
                    bitmap=page.get_pixmap(matrix=fitz.Matrix(4,4),alpha=False)
                    black=[d['rect'] for d in page.get_drawings() if d['fill']==(0,0,0) and abs(d['rect'].height-12*72/25.4)<2]
                    assert black, 'barcode missing from PDF'
                    bits=label_print.barcode('4006381333931')[1]
                    x0=2*72/25.4
                    y=int((black[0].y0+black[0].height/2)*4)
                    observed=''.join('1' if max(bitmap.pixel(int((x0+(i+.5)*(54*72/25.4)/len(bits))*4),y)[:3])<100 else '0' for i in range(len(bits)))
                    assert observed==bits,(observed,bits)
            click('Закрыть');click('Товары')
            p.get_by_label('Выбрать товар Провод демо').check()
            p.get_by_label('Выбрать товар Крепёж демо').check()
            click('Ценники и этикетки (2)')
            box.locator('[name=format]').select_option('thermal')
            box.locator('[name=paper]').select_option('a4')
            box.get_by_label('Экземпляры позиции '+str(a)).fill('19')
            click('Распечатать')
            expect(box).not_to_be_visible()
            expect(p.locator('#paper .label-card')).to_have_count(20)
            with render_pdf('labels-a4') as pdf:
                assert len(pdf)==2
                assert sum(page.get_text().count('ABC-NEW') for page in pdf)==19,[page.get_text() for page in pdf]
                assert sum(page.get_text().count('ABC-001') for page in pdf)==1
            assert not errors,errors
            br.close()
        assert api('data')==before
        print('PASS: document and catalog label printing, EAN/Code128, checksums, discounts/VAT, snapshots, invalid quantities, actual PDF sizes, raster modules, pagination and no data changes.')
    finally:
        proc.terminate();proc.wait()

if __name__=='__main__':
    with tempfile.TemporaryDirectory() as tmp:test(Path(tmp))
