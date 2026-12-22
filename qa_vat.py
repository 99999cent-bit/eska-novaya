from tempfile import TemporaryDirectory
from pathlib import Path
import io, json, subprocess, sys
from urllib.request import Request, urlopen
from urllib.error import HTTPError
from openpyxl import load_workbook
from playwright.sync_api import sync_playwright, expect
from vat import line_amount

ROOT=Path(__file__).parent
assert line_amount(1000,3,0,'added','22')==(3,1,4)
assert line_amount(1000,12200,0,'included','22')==(10000,2200,12200)
assert line_amount(1000,10000,0,'added','without')==(10000,0,10000)
assert line_amount(1000,10000,0,'','22')==(None,None,10000)

with TemporaryDirectory() as td:
 with subprocess.Popen([sys.executable,str(ROOT/'server.py'),'--port','0','--no-browser','--db',str(Path(td)/'qa.sqlite')],stdout=subprocess.PIPE,text=True) as p:
  try:
   url=p.stdout.readline().strip().split(' ',1)[1]
   def api(path, body=None):
    q=Request(url+'api/'+path,data=None if body is None else json.dumps(body).encode(),headers={'Content-Type':'application/json'})
    with urlopen(q) as h:return json.load(h) if 'json' in h.headers.get('Content-Type','') else h.read()
   def rejected(path,body,fragment):
    try:api(path,body)
    except HTTPError as e:assert e.code==400 and fragment in json.load(e)['error']
    else:raise AssertionError('Expected validation failure')
   settings=dict(organization='Демо',warehouse='Демо',allow_negative=True,vat_default='added')
   api('settings',settings)
   pid=api('catalog',dict(name='Демо товар',price='100'))['id']
   cid=api('clients',dict(name='Демо покупатель'))['id']
   line=dict(product=pid,qty='2.5',price='100',discount='10',vat_rate='22')
   exempt=dict(line,qty='1',discount='0',vat_rate='without')
   zero=dict(exempt,vat_rate='0')
   base=dict(posted=True,client=cid,items=[line,exempt,zero])
   rejected('docs',dict(base,kind='order',items=[dict(line,vat_rate='')]),'ставку НДС')
   order=api('docs',dict(base,kind='order'))
   assert [order['vat_mode'],order['total']]==['added',47450]
   assert [(x['net'],x['vat'],x['total']) for x in order['items']]==[(22500,4950,27450),(10000,0,10000),(10000,0,10000)]
   # Default changes affect new standalone documents, not saved or linked documents.
   api('settings',dict(settings,vat_default='without'))
   invoice=api('docs',dict(base,kind='invoice',parent=order['id']))
   assert invoice['total']==order['total'] and invoice['vat_mode']=='added'
   rejected('docs',dict(base,kind='shipment',parent=invoice['id'],vat_mode='without'),'совпадать с основанием')
   shipping=api('docs',dict(base,kind='shipment',parent=invoice['id'],items=[dict(line,qty='1.25'),zero]))
   assert shipping['items'][0]['vat']==2475 and shipping['total']==23725
   vals=list(load_workbook(io.BytesIO(api(f'docs/{shipping["id"]}/waybill-xlsx')),data_only=True).active.values)
   assert any(row[11:15]==(112.5,'22%',24.75,137.25) for row in vals)
   assert any(row[11:15]==(100,'0%',0,100) for row in vals)
   assert any(row[11:15]==(212.5,'—',24.75,237.25) for row in vals)
   vals=list(load_workbook(io.BytesIO(api(f'docs/{invoice["id"]}/invoice-xlsx')),data_only=True).active.values)
   assert any(row[0]=='НДС в том числе' and row[9]==49.5 for row in vals)
   rejected('docs',dict(base,kind='return',parent=shipping['id'],items=[dict(line,qty='1.5')]),'превышает остаток')
   rejected('docs',dict(base,kind='return',parent=shipping['id'],items=[exempt]),'совпадать со строкой')
   r=api('docs',dict(base,kind='return',parent=shipping['id'],items=[dict(line,qty='1.25')]))
   assert r['total']==13725
   with sync_playwright() as pw:
    exe=ROOT.parent/'eska-chromium-work/usr/lib/chromium/chromium-headless-shell'
    b=pw.chromium.launch(executable_path=str(exe),args=['--no-sandbox'])
    page=b.new_page(viewport={'width':390,'height':844},has_touch=True,is_mobile=True)
    page.goto(url)
    page.get_by_role('button',name='+ Заказ покупателя',exact=True).click()
    page.get_by_label('Контрагент',exact=True).select_option(str(cid))
    page.get_by_role('button',name='+ Позиция').click()
    page.get_by_label('Товар 1',exact=True).select_option(str(pid))
    page.get_by_label('Режим НДС',exact=True).select_option('included')
    page.get_by_label('Цена 1',exact=True).fill('122')
    page.get_by_label('Ставка НДС 1',exact=True).select_option('22')
    expect(page.locator('#tax-summary')).to_contain_text('22,00')
    expect(page.locator('#total')).to_contain_text('122,00')
    page.get_by_role('button',name='Сохранить',exact=True).click()
    expect(page.get_by_text('Документ сохранён',exact=True)).to_be_visible()
    saved=next(d for d in api('data')['docs'] if d['kind']=='order' and d['id']!=order['id'])
    assert saved['vat_mode']=='included' and (saved['total'],saved['items'][0]['vat'])==(12200,2200)
    b.close()
  finally:p.terminate()
print('PASS: VAT arithmetic, missing rates, discounts, mixed line rates, legacy defaults, linked shipment, capped return, XLSX, mobile Chromium.')
