"""Versioned organization pictures in user workbooks, synthetic artwork only."""
from qa_invoice_art import graphic,book,artwork
from base64 import b64encode,b64decode
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from urllib.request import Request,urlopen
from urllib.error import HTTPError
import json,os,subprocess,sys
import fitz
from PIL import Image
from playwright.sync_api import sync_playwright,expect
import invoice_art

ROOT=Path(__file__).resolve().parent
def run(folder):
    proc=subprocess.Popen([sys.executable,str(ROOT/'server.py'),'--no-browser','--port','0','--db',str(folder/'test.sqlite')],stdout=subprocess.PIPE,text=True)
    try:
        url=proc.stdout.readline().split()[1]
        def api(path,obj=None):
            req=Request(url+'api/'+path,data=json.dumps(obj).encode() if obj is not None else None,headers={'Content-Type':'application/json'})
            with urlopen(req,timeout=240) as r:
                return json.load(r) if 'json' in r.headers['Content-Type'] else r.read()
        def bad(path,obj=None):
            try:api(path,obj)
            except HTTPError as e:assert e.code==400,(path,e.code,e.read())
            else:raise AssertionError(path)
        org='Учебная организация'
        h=dict(organization=org,warehouse='Учебный склад',allow_negative=True,
               requisites=dict(director='Демо руководитель',accountant='Демо бухгалтер'))
        api('settings',h)
        client=api('clients',dict(name='Демо покупатель'))['id']
        product=api('catalog',dict(name='Учебный товар',sku='ДЕМО',unit='шт'))['id']
        def create(kind,n=1,**kw):
            return api('docs',dict(kind=kind,posted=True,client=client,vat_mode='without',
                items=[dict(product=product,qty='1.25',price='100')]*n)|kw)
        def put(kind,color,expected=0):
            return api('invoice-art',dict(organization=org,kind=kind,action='replace',expected=expected,
                confirmed=True,signer=org if kind in ('stamp','logo') else h['requisites'][kind],
                file=b64encode(graphic(color,(320,160) if kind!='stamp' else (200,200))).decode()))
        def upload(kind,raw,title='Учебный макет'):
            return api('layouts',dict(kind=kind,title=title,file=b64encode(raw).decode())) | {'rev':1}
        def xlsx(d,l):return f"docs/{d['id']}/layout-{l['id']}"
        def grid(d,l):return f"docs/{d['id']}/print-layout-{l['id']}?rev={d['rev']}&layoutRev={l['rev']}"
        def change(raw,fn):
            w=book(raw);fn(w.active);out=BytesIO();w.save(out);return out.getvalue()
        old=create('order')
        for k,color in zip(('logo','director','accountant','stamp'),('#aa0011','#0022aa','#00aa22','#aa8800')):
            versions=put(k,color)['current']
        assert len(versions)==4
        layouts={};docs={}
        for kind,n in (('order',1),('invoice',2),('shipment',60)):
            raw=api('layout-example-art/'+kind)
            assert not artwork(raw)
            sample=book(raw).active
            assert len(api('data')['layoutInfo']['tags'][kind]['images'])==5
            assert ('targetAgent' if kind=='order' else 'sourceAgent') in sample['A1'].value
            l=layouts[kind]=upload(kind,raw)
            d=docs[kind]=create(kind,n)
            assert d['invoice_art']==versions
            output=api(xlsx(d,l));w=book(output).active;pics=artwork(output)
            assert len(w._images)==len(pics)==4
            assert [im.anchor._from.row+1 for im in w._images]==[1,7+n,7+n,7+n]
            assert [im.anchor._from.col+1 for im in w._images]==[1,1,4,7]
            assert len([r for r in w.values if isinstance(r[0],int)])==n
            assert not any('${' in str(v) or '{{' in str(v) for row in w.values for v in row)
            revquery=f"?rev={d['rev']}&layoutRev={l['rev']}"
            assert artwork(api(xlsx(d,l)+revquery))==pics
            bad(xlsx(d,l)+f"?rev={d['rev']+1}&layoutRev={l['rev']}")
            bad(xlsx(d,l)+f"?rev={d['rev']}&layoutRev={l['rev']+1}")
            g=api(grid(d,l));assert [b64decode(im['png']) for im in g['images']]==pics
            assert g['images'][0]['width']<=165 and g['images'][0]['height']<=112.5
            assert g['images'][-1]['width']<=108.75
            for png in pics:
                with Image.open(BytesIO(png)) as im:assert im.format=='PNG' and not im.info
            p=api(f"docs/{d['id']}/packet")
            f=next(f for doc in p['documents'] if doc['id']==d['id'] for f in doc['forms'] if f['form']==f"layout-{l['id']}")
            payload=dict(source=d['id'],rev=d['rev'],rows=[dict(id=d['id'],form=f['form'],version=f['version'],copies=1)])
            assert api('packet-print',payload)[0]['grid']['images']==g['images']
            if p['pdf'] and not os.getenv('SKIP_PACKET_PDF'):
                with fitz.open(stream=api('packet-pdf',payload),filetype='pdf') as pdf:
                    assert sum(len(page.get_images()) for page in pdf)>=4
                    assert sum(page.get_text().count('Учебный товар') for page in pdf)==n
        # Reject arbitrary expressions, wrong kind, text alongside tag, repeated row and vertical merge.
        raw=api('layout-example-art/order')
        for fn in (lambda w:setattr(w['A1'],'value',w['A1'].value+' текст'),
                   lambda w:setattr(w['A1'],'value','${formatter.image("https://example.invalid/x.png", true)}'),
                   lambda w:setattr(w['A5'],'value','{{Изображение.Логотип}}'),
                   lambda w:(w.unmerge_cells('A1:D1'),w.merge_cells('A1:D2')),
                   lambda w:[setattr(w.cell(10+i,1),'value','{{Изображение.Логотип}}') for i in range(9)]):
            bad('layouts',dict(kind='order',title='Неверный макет',file=b64encode(change(raw,fn)).decode()))
        bad('layouts',dict(kind='invoice',title='Неверный тип',file=b64encode(raw).decode()))
        bad('layout-example-art/payment')
        bad(xlsx(old,layouts['order']))
        old=api('invoice-art-refresh',dict(id=old['id'],rev=old['rev']))
        assert old['invoice_art']==versions
        original=artwork(api(xlsx(old,layouts['order'])))
        new=put('logo','#aa00aa',versions['logo'])['current']
        assert artwork(api(xlsx(old,layouts['order'])))==original
        fresh=create('order')
        assert fresh['invoice_art']==new and artwork(api(xlsx(fresh,layouts['order'])))[0]!=original[0]
        # Native alias is accepted too, and only requested image is required.
        native=change(raw,lambda w:setattr(w['A1'],'value','{{Изображение.Логотип}}'))
        nl=upload('order',native,'Учебный нативный макет')
        assert len(artwork(api(xlsx(fresh,nl))))==4
        api('invoice-art',dict(organization=org,kind='logo',action='remove',expected=new['logo']))
        bad(xlsx(create('order'),layouts['order']))
        assert artwork(api(xlsx(old,layouts['order'])))==original
        canceled=create('order',status='cancel')
        bad(xlsx(canceled,layouts['order']))
        bad(xlsx(create('shipment',posted=False),layouts['shipment']))
        # An image to the right of a vertical merge must keep its actual column.
        def vertical(w):
            w.unmerge_cells('A2:C2');w.unmerge_cells('A3:C3')
            w.merge_cells('A2:C3')
            w['D3']='{{Изображение.Логотип}}'
        vl=upload('order',change(raw,vertical),'Макет справа от объединения')
        assert [(im['row'],im['col']) for im in api(grid(old,vl))['images']][:2]==[(1,1),(3,4)]
        # Direct browser output loads the actual four images and honors reserved cells.
        with sync_playwright() as pw:
            br=pw.chromium.launch(executable_path=os.environ.get('CHROMIUM') or None,args=['--no-sandbox'])
            p=br.new_page(viewport={'width':390,'height':844},locale='ru-RU')
            errs=[];p.on('pageerror',lambda e:errs.append(str(e)))
            p.goto(url);p.get_by_role('button',name='Заказы покупателей',exact=True).click()
            p.get_by_role('button',name=f"{old['num']:05}",exact=True).click()
            expect(p.get_by_text('Изображения для пользовательских макетов:',exact=False)).to_be_visible()
            p.evaluate("window.print=()=>document.body.dataset.printed='yes'")
            p.locator('summary').filter(has_text='Печать').click()
            p.get_by_role('button',name='Учебный макет · Печать',exact=True).click()
            expect(p.locator('body')).to_have_attribute('data-printed','yes')
            expect(p.locator('#paper .invoice-art-print')).to_have_count(4)
            assert p.locator('#paper .invoice-art-print').evaluate_all('(imgs)=>imgs.every(img=>img.complete&&img.naturalWidth>0)')
            with fitz.open(stream=p.pdf(prefer_css_page_size=True),filetype='pdf') as pdf:
                assert len(pdf)==1 and len(pdf[0].get_images())>=4
            if not p.locator('details[open] summary').filter(has_text='Печать').count():
                p.locator('summary').filter(has_text='Печать').click()
            p.get_by_role('button',name='Макет справа от объединения · Печать',exact=True).click()
            expect(p.locator('#paper .invoice-art-print')).to_have_count(5)
            right=p.locator('#paper tr').filter(has=p.locator('img[alt="Логотип организации"]')).nth(1)
            assert right.locator('td img[alt="Логотип организации"]').count()==1
            assert right.locator('td').first.locator('img').count()==1
            assert not errs,errs
            br.close()
        print('PASS: image aliases by document kind, actual drawings and row relocation (1/2/60), print and PDF, versions, invalid layouts and missing artwork.')
    finally:
        proc.terminate();proc.wait()
if __name__=='__main__':
    with TemporaryDirectory() as t:run(Path(t))
