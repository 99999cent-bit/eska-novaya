from tempfile import TemporaryDirectory
from pathlib import Path
import base64, io, json, shutil, subprocess, sys
from urllib.request import Request,urlopen
from urllib.error import HTTPError
from openpyxl import load_workbook
from playwright.sync_api import sync_playwright,expect
import build_preview
ROOT=Path(__file__).resolve().parent

def sheet(b):return load_workbook(io.BytesIO(b),data_only=True).active
def vals(w):return [v for row in w.values for v in row if v is not None]
def run():
 with TemporaryDirectory() as t:
  path=Path(t)
  with subprocess.Popen([sys.executable,str(ROOT/'server.py'),'--port','0','--no-browser','--db',str(path/'db.sqlite')],stdout=subprocess.PIPE,text=True) as p:
   try:
    root=p.stdout.readline().strip().split(' ',1)[1]
    def api(route,d=None):
     q=Request(root+'api/'+route,data=None if d is None else json.dumps(d).encode(),headers={'Content-Type':'application/json'})
     with urlopen(q) as h:return json.load(h) if 'json' in h.headers.get('Content-Type','') else h.read()
    client=api('clients',dict(name='Демо плательщик',inn='0000000000',address='Тест: доставка'))['id']
    dest=api('clients',dict(name='Демо грузополучатель',legal_address='Тест: юр. адрес получателя',inn='000000000001'))['id']
    catalog=api('catalog',dict(name='Демо товар',price='450'))['id']
    org=dict(organization='Демо продавец',warehouse='Тестовый склад')
    try:api('settings',dict(org,requisites=dict(bank_bik='12')))
    except HTTPError as e:assert e.code==400 and 'БИК' in json.load(e)['error']
    else:raise AssertionError('short BIK accepted')
    org['requisites']=dict(bank_bik='000000000',bank_account='00000000000000000000',bank_corr='00000000000000000001',bank_name='Тестовый банк',inn='0000000000',kpp='000000001',director='Тестовый директор',accountant='Тестовый бухгалтер',invoice_vat_status='without')
    api('settings',org)
    line=dict(product=catalog,qty='2',price='450',discount='10')
    order=api('docs',dict(kind='order',posted=True,client=client,items=[line]))
    invoice=api('docs',dict(kind='invoice',posted=True,parent=order['id'],client=client,consignee=dest,items=[line]))
    target=f"docs/{invoice['id']}/invoice-xlsx"; data=api(target); w=sheet(data);v=vals(w)
    assert w.title=='Счёт' and w.page_setup.paperSize==9 and w.page_setup.orientation=='portrait'
    for k in ['Тестовый банк','000000000','00000000000000000000','00000000000000000001','Тестовый директор','Тестовый бухгалтер','НДС: без НДС',810]:
     assert k in v,k
    assert any('Демо плательщик' in str(x) for x in v)
    assert any('Демо грузополучатель' in str(x) for x in v)
    assert any('Заказ покупателя № 00001' in str(x) for x in v)
    assert any('Восемьсот десять рублей 00 копеек' in str(x) for x in v)
    api('clients',dict(id=client,name='Демо новый плательщик'))
    api('settings',dict(organization=org['organization'],warehouse=org['warehouse'],requisites={}))
    after=api(target);assert vals(sheet(after))==v
    updated=api('invoice-requisites',dict(id=invoice['id'],rev=invoice['rev']));assert updated['total']==81000 and updated['rev']==invoice['rev']+1
    assert any('Демо новый плательщик' in str(x) for x in vals(sheet(api(target))))
    newer=api('docs',dict(kind='invoice',posted=True,parent=order['id'],client=client,vat_mode='',items=[line]))
    v2=vals(sheet(api(f"docs/{newer['id']}/invoice-xlsx")))
    assert any('Демо новый плательщик' in str(x) for x in v2)
    assert any('Не заполнены реквизиты' in str(x) for x in v2)
    assert any('Режим НДС не указан' in str(x) for x in v2)
    assert not any('Без НДС' in str(x) for x in v2)
    (path/'invoice.xlsx').write_bytes(data)
    if shutil.which('soffice') and shutil.which('pdfinfo'):
     subprocess.run(['soffice','-env:UserInstallation='+(path/'lo').as_uri(),'--headless','--convert-to','pdf','--outdir',str(path),str(path/'invoice.xlsx')],check=True,capture_output=True,timeout=40)
     text=subprocess.check_output(['pdfinfo',str(path/'invoice.pdf')],text=True)
     assert int(next(x.split(':')[1] for x in text.splitlines() if x.startswith('Pages:')))==1
     pdftext=subprocess.check_output(['pdftotext','-layout',str(path/'invoice.pdf'),'-'],text=True)
     assert 'Тестовый банк' in pdftext and 'Тестовый бухгалтер' in pdftext
    with sync_playwright() as pw:
     exe=ROOT.parent/'eska-chromium-work/usr/lib/chromium/chromium-headless-shell'
     br=pw.chromium.launch(executable_path=str(exe),args=['--no-sandbox'])
     browser=br.new_page(viewport=dict(width=390,height=844),has_touch=True,is_mobile=True,accept_downloads=True)
     browser.goto(root)
     browser.get_by_role('button',name='Моя компания',exact=True).click()
     browser.get_by_label('Банк',exact=True).fill('Новый демо-банк')
     browser.get_by_role('button',name='Сохранить настройки',exact=True).click()
     expect(browser.locator('#toast')).to_have_text('Сохранено')
     assert api('data')['settings']['requisites']['bank_name']=='Новый демо-банк'
     browser.get_by_role('button',name='CRM',exact=True).click()
     browser.get_by_role('row',name='Демо новый плательщик',exact=False).get_by_role('button',name='Реквизиты',exact=True).click()
     browser.get_by_label('КПП',exact=True).fill('000000007')
     browser.get_by_role('button',name='Сохранить',exact=True).click()
     expect(browser.locator('#toast')).to_have_text('Сохранено')
     assert next(x for x in api('data')['clients'] if x['id']==client)['kpp']=='000000007'
     browser.goto((ROOT/'docs/index.html').as_uri())
     browser.get_by_role('button',name='Счета покупателям',exact=True).click()
     browser.get_by_role('button',name='00001',exact=True).click()
     browser.locator('summary').filter(has_text='Печать').click()
     with browser.expect_download() as grab:browser.get_by_role('link',name='Счёт на оплату · Excel').click()
     assert 'Учебный банк (пример)' in vals(sheet(grab.value.path().read_bytes()))
     br.close()
   finally:p.terminate();p.wait()
 print('PASS: invoice XLSX/A4 PDF; bank and client settings; distinct recipient; integer totals; stored snapshot; old/missing values; static demo.')
if __name__=='__main__':run()
