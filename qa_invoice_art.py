"""Private facsimile form: synthetic geometric artwork, never real signatures."""
from base64 import b64encode,b64decode
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from urllib.request import Request,urlopen
from urllib.error import HTTPError
from zipfile import ZipFile
import json,os,subprocess,sys,shutil

from PIL import Image,ImageDraw,PngImagePlugin
from openpyxl import load_workbook
from playwright.sync_api import sync_playwright,expect
import fitz

ROOT=Path(__file__).resolve().parent

def graphic(color,size=(260,110),fmt='PNG'):
    im=Image.new('RGB',size,'white')
    ImageDraw.Draw(im).rectangle((10,10,size[0]-11,size[1]-11),fill=color)
    out=BytesIO()
    if fmt=='PNG':
        meta=PngImagePlugin.PngInfo();meta.add_text('test-only','DEMO METADATA')
        im.save(out,fmt,pnginfo=meta)
    else:im.save(out,fmt,quality=95)
    return out.getvalue()

def book(data):return load_workbook(BytesIO(data))

def artwork(data):
    with ZipFile(BytesIO(data)) as z:
        return [z.read(n) for n in z.namelist() if n.startswith('xl/media/')]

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
        org='Учебная организация'
        h=dict(organization=org,warehouse='Учебный склад',
               requisites=dict(director='Демо руководитель',accountant='Демо бухгалтер',invoice_vat_status='without'))
        api('settings',h)
        client=api('clients',dict(name='Демо покупатель'))['id']
        product=api('catalog',dict(name='Учебный товар',sku='ДЕМО',unit='шт'))['id']
        def create(**kw):
            return api('docs',dict(kind='invoice',posted=True,client=client,vat_mode='without',
                                   items=[dict(product=product,qty='2.5',price='100',discount='10')])|kw)
        def route(d,suffix='invoice-art-xlsx',rev=None):return f"docs/{d['id']}/{suffix}?rev={d['rev'] if rev is None else rev}"
        old=create()
        bad(route(old));assert not artwork(api(f"docs/{old['id']}/invoice-xlsx"))
        def put(kind,data,expected=0,**kw):
            return dict(organization=org,kind=kind,action='replace',expected=expected,
                        confirmed=True,signer=org if kind=='stamp' else h['requisites'].get(kind,''),file=b64encode(data).decode())|kw
        red=graphic('#c00000');blue=graphic('#0033cc',fmt='JPEG');green=graphic('#008800',(140,140))
        for p in (put('director',red,confirmed=False),put('director',b'<svg/>'),
                  put('director',red,expected=99),put('director',red,organization='Другая'),put('director',red,signer='Другой подписант'),
                  put('director',graphic('#aa0000',(1601,40))),put('unknown',red)):
            bad('invoice-art',p)
        assert not api('data')['invoiceArtwork']['current']
        with sync_playwright() as pw:
            br=pw.chromium.launch(executable_path=os.environ.get('CHROMIUM') or None,args=['--no-sandbox'])
            p=br.new_page(viewport={'width':390,'height':844},locale='ru-RU',accept_downloads=True)
            errors=[];p.on('pageerror',lambda err:errors.append(str(err)))
            p.goto(url);p.get_by_role('button',name='Моя компания',exact=True).click()
            form=p.locator('.invoice-art-form[data-kind="director"]')
            form.locator('input[type=file]').set_input_files({'name':'demo.png','mimeType':'image/png','buffer':red})
            form.get_by_role('button',name='Загрузить или заменить').click()
            expect(p.locator('#toast')).to_contain_text('Подтвердите право')
            form.get_by_role('checkbox').check()
            form.get_by_role('button',name='Загрузить или заменить').click()
            expect(p.locator('#toast')).to_contain_text('Изображения обновлены')
            expect(form.locator('img')).to_be_visible()
            assert form.locator('img').evaluate('(img)=>img.naturalWidth')>0
            first=api('data')['invoiceArtwork']['current']['director']
            assert 'DEMO METADATA' not in str(api('data'))
            api('invoice-art',put('accountant',blue))
            config=api('invoice-art',put('stamp',green))
            assert config['eligible']==config['current'] and len(config['current'])==3
            # A normalized PNG, without input metadata, is the only retained image.
            for kind,ident in config['current'].items():
                normalized=api(f'invoice-art-current/{kind}?version={ident}')
                with Image.open(BytesIO(normalized)) as im:
                    assert im.format=='PNG' and not im.info
            bad(f'invoice-art-current/director?version={first+100}')
            inv=create()
            assert inv['invoice_art']==config['current']
            normal=api(f"docs/{inv['id']}/invoice-xlsx")
            assert not artwork(normal)
            raw=api(route(inv));media=artwork(raw)
            assert len(media)==3
            w=book(raw).active
            assert len(w._images)==3 and w.page_setup.orientation=='portrait'
            assert 225 in [v for row in w.values for v in row]
            assert any('Факсимильные изображения' in str(v) for row in w.values for v in row)
            grid=api(route(inv,'print-invoice-art'))
            assert [b64decode(im['png']) for im in grid['images']]==media
            assert all(im['col']==6 and im['height']<=80 for im in grid['images'])
            assert all(img.anchor._from.row+1==g['row'] for img,g in zip(w._images,grid['images']))
            bad(route(inv,rev=inv['rev']+1))
            bad(route(inv,'print-invoice-art',rev=inv['rev']+1))
            canceled=create(status='cancel')
            bad(route(canceled))
            order=create(kind='order');bad(route(order))
            bad('layouts',dict(kind='invoice',title='Запрещённые рисунки',file=b64encode(raw).decode()))
            # Edit prices; images remain pinned independently of settings.
            revised=create(id=inv['id'],rev=inv['rev'],items=[dict(product=product,qty='2',price='100')])
            assert revised['invoice_art']==inv['invoice_art']
            assert artwork(api(route(revised)))==media
            bad(route(inv))
            packet=api(f"docs/{revised['id']}/packet")
            choice=next(f for doc in packet['documents'] if doc['id']==revised['id'] for f in doc['forms'] if f['form']=='invoice-art')
            payload=dict(source=revised['id'],rev=revised['rev'],rows=[dict(id=revised['id'],form='invoice-art',version=choice['version'],copies=2)])
            frames=api('packet-print',payload)
            assert frames[0]['grid']['images']==api(route(revised,'print-invoice-art'))['images']
            if packet['pdf']:
                with fitz.open(stream=api('packet-pdf',payload),filetype='pdf') as pdf:
                    assert len(pdf)==2
                    for page in pdf:
                        assert len(page.get_images())>=3 and abs(page.rect.width-595.28)<2
                        assert 'Факсимильные изображения' in page.get_text()
            # Mobile direct printing: browser uses the actual generated pixels.
            p.reload();p.get_by_role('button',name='Счета покупателям',exact=True).click()
            p.get_by_role('button',name=f'{revised["num"]:05}',exact=True).click()
            def menu():
                if not p.locator('details[open] summary').filter(has_text='Печать').count():
                    p.locator('summary').filter(has_text='Печать').click()
            menu()
            with p.expect_download() as grab:p.get_by_role('link',name='Счёт с факсимиле · Excel',exact=True).click()
            assert artwork(grab.value.path().read_bytes())==media
            p.evaluate("window.print=()=>{document.body.dataset.printed='yes';window.printCount=(window.printCount||0)+1}")
            menu();p.get_by_role('button',name='Счёт с факсимиле · Печать',exact=True).click()
            expect(p.locator('body')).to_have_attribute('data-printed','yes')
            expect(p.locator('#paper .invoice-art-print')).to_have_count(3)
            assert p.locator('#paper .invoice-art-print').evaluate_all('(imgs)=>imgs.every(img=>img.complete&&img.naturalWidth>0)')
            with fitz.open(stream=p.pdf(prefer_css_page_size=True),filetype='pdf') as pdf:
                assert len(pdf)==1,(len(pdf),[page.get_text() for page in pdf])
                assert len(pdf[0].get_images())>=3 and 'Факсимильные изображения' in pdf[0].get_text()
            menu();p.get_by_role('button',name='Комплект…').click()
            box=p.locator('#print-packet')
            box.get_by_role('checkbox',name='Счёт на оплату',exact=True).uncheck()
            box.get_by_role('checkbox',name='Счёт с факсимиле',exact=True).check()
            before=p.evaluate('window.printCount')
            box.get_by_role('button',name='Печать в браузере' if packet['pdf'] else 'Распечатать',exact=True).click()
            expect(box).not_to_be_visible()
            assert p.evaluate('window.printCount')>before
            expect(p.locator('#paper .invoice-art-print')).to_have_count(3)
            p.locator('[data-key="comment"]').fill('Несохранённое изменение')
            before=p.evaluate('window.printCount')
            menu();p.get_by_role('button',name='Счёт с факсимиле · Печать',exact=True).click()
            expect(p.locator('#toast')).to_contain_text('Сначала сохрани изменения.')
            assert p.evaluate('window.printCount')==before
            assert not errors,errors
            br.close()
        # No accountant artwork is required: that signature remains a blank line.
        api('invoice-art',dict(organization=org,kind='accountant',action='remove',expected=config['current']['accountant']))
        no_accountant=create()
        two=api(route(no_accountant))
        assert len(artwork(two))==2
        assert any('Главный бухгалтер:' in str(v) and '_' in str(v) for row in book(two).active.values for v in row)
        api('invoice-art',put('accountant',blue))
        many=create(items=[dict(product=product,qty='1.25',price='100')]*60)
        long=api(route(many));assert len(artwork(long))==3
        assert len([r for r in book(long).active.values if isinstance(r[0],int)])==60
        if shutil.which('soffice'):
            path=folder/'long-art.xlsx';path.write_bytes(long)
            subprocess.run(['soffice','-env:UserInstallation='+(folder/'lo').as_uri(),'--headless',
                            '--convert-to','pdf','--outdir',str(folder),str(path)],check=True,capture_output=True,timeout=90)
            with fitz.open(folder/'long-art.pdf') as pdf:
                assert len(pdf)>1 and sum(page.get_text().count('Учебный товар') for page in pdf)==60
                assert len(pdf[-1].get_images())>=3 and 'Факсимильные изображения' in pdf[-1].get_text()
        # The old image can still be reproduced after replacement/removal.
        updated=api('invoice-art',put('director',graphic('#bb6600'),expected=first))
        assert updated['current']['director']!=first
        bad('invoice-art',put('director',red,expected=first))
        bad(f'invoice-art-current/director?version={first}')
        assert artwork(api(route(revised)))==media
        fresh=api('invoice-art-refresh',dict(id=old['id'],rev=old['rev']))
        assert fresh['invoice_art']==updated['current']
        bad(route(old));assert artwork(api(route(fresh)))[0]!=media[0]
        # A renamed signer cannot reuse an old signature in newly saved invoices.
        api('settings',h|{'requisites':h['requisites']|{'director':'Другой демо руководитель'}})
        status=api('data')['invoiceArtwork'];assert 'director' not in status['eligible']
        noart=create();bad(route(noart));assert 'director' not in noart['invoice_art']
        # Changing the old invoice's requisites clears its incompatible image.
        changed=api('invoice-requisites',dict(id=revised['id'],rev=revised['rev']))
        assert 'director' not in changed['invoice_art'];bad(route(changed))
        bad('packet-print',payload)
        # Removal affects new invoices only.
        api('invoice-art',dict(organization=org,kind='stamp',action='remove',expected=updated['current']['stamp']))
        assert len(artwork(api(route(fresh))))==3
        assert 'stamp' not in create()['invoice_art']
        api('settings',h|{'organization':'Другая учебная организация'})
        assert not api('data')['invoiceArtwork']['current']
        assert not create()['invoice_art']
        bad('invoice-art-refresh',dict(id=fresh['id'],rev=fresh['rev']))
        assert len(artwork(api(route(fresh))))==3
        proc.terminate();proc.wait()
        proc=subprocess.Popen([sys.executable,str(ROOT/'server.py'),'--no-browser','--port','0',
                               '--db',str(folder/'test.sqlite')],stdout=subprocess.PIPE,text=True)
        url=proc.stdout.readline().split()[1]
        assert len(artwork(api(route(fresh))))==3 and not api('data')['invoiceArtwork']['current']
        print('PASS: image upload/validation and private snapshot, true XLSX drawing/media, signer binding, stale state, PDF and browser print, packet, removal and organization boundary.')
    finally:
        proc.terminate();proc.wait()

if __name__=='__main__':
    with TemporaryDirectory() as t:run(Path(t))
