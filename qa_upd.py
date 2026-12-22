from tempfile import TemporaryDirectory
from pathlib import Path
import io,json,shutil,subprocess,sys
from urllib.request import Request,urlopen
from urllib.error import HTTPError
from openpyxl import load_workbook
from playwright.sync_api import sync_playwright,expect
ROOT=Path(__file__).parent

with TemporaryDirectory() as td0:
 td=Path(td0)
 with subprocess.Popen([sys.executable,str(ROOT/'server.py'),'--port','0','--no-browser','--db',str(td/'qa.sqlite')],stdout=subprocess.PIPE,text=True) as p:
  try:
   url=p.stdout.readline().strip().split(' ',1)[1]
   def api(path,body=None):
    q=Request(url+'api/'+path,data=None if body is None else json.dumps(body).encode(),headers={'Content-Type':'application/json'})
    with urlopen(q) as h:return json.load(h) if 'json' in h.headers.get('Content-Type','') else h.read()
   def bad(path,body=None,message=''):
    try:api(path,body)
    except HTTPError as e:assert e.code==400 and message in json.load(e)['error']
    else:raise AssertionError('Expected validation failure')
   api('settings',dict(organization='Демо продавец',warehouse='Демо',allow_negative=True,requisites=dict(inn='0000000000',legal_address='Демо адрес продавца')))
   pid=api('catalog',dict(name='Демо товар',sku='DEMO-1',price='122'))['id']
   cid=api('clients',dict(name='Демо покупатель',inn='0000000000',legal_address='Демо адрес покупателя'))['id']
   recv=api('clients',dict(name='Демо получатель',inn='0000000000',legal_address='Демо адрес получателя'))['id']
   line=dict(product=pid,qty='2',price='122',vat_rate='22')
   base=dict(posted=True,client=cid,items=[line],vat_mode='included')
   order=api('docs',dict(base,kind='order'))
   bad(f'docs/{order["id"]}/upd-xlsx',message='проведённой отгрузки')
   invoice=api('docs',dict(base,kind='invoice',parent=order['id'],consignee=recv))
   fields=dict(handover_date='2026-12-22',acceptance_date='2026-12-23',sender_responsible='Сотрудник А',buyer_responsible='Сотрудник Б',transfer_notes='=1+1')
   ship=dict(base,kind='shipment',parent=invoice['id'],posted=False,items=[dict(line,qty='1')],shipping=dict(released_by='Демо: отпустил',received_by='Демо: принял',basis_override='Демо договор № 9'),upd=fields)
   bad('docs',dict(ship,upd=dict(fields,acceptance_date='2026-12-21')),message='раньше даты передачи')
   draft=api('docs',ship); endpoint=f'docs/{draft["id"]}/upd-xlsx'
   bad(endpoint,message='проведённой отгрузки')
   doc=api('docs',dict(ship,id=draft['id'],rev=draft['rev'],posted=True))
   data=api(endpoint);ws=load_workbook(io.BytesIO(data),data_only=False).active
   assert ws.page_setup.orientation=='landscape' and ws.page_setup.paperSize==9 and ws.print_title_rows
   allcells=[c for row in ws for c in row if c.value is not None]
   for snippet in ('Статус 2','Без прослеживаемости','Демо продавец','Демо покупатель','Демо получатель','Демо договор № 9','22.12.2026','Сотрудник Б'):
    assert any(snippet in str(c.value) for c in allcells),snippet
   formula=next(c for c in allcells if c.value=='=1+1')
   assert formula.data_type=='s'
   assert next(row for row in ws.values if row[1]=='Демо товар')[5:11]==(1,100,100,'22%',22,122)
   api('clients',dict(id=recv,name='Демо получатель изменён'))
   assert set(c.value for c in allcells)==set(c.value for row in load_workbook(io.BytesIO(api(endpoint))).active for c in row if c.value is not None)
   file=td/'upd.xlsx';file.write_bytes(data)
   if shutil.which('soffice') and shutil.which('pdfinfo'):
    subprocess.run(['soffice','-env:UserInstallation='+(td/'lo').as_uri(),'--headless','--convert-to','pdf','--outdir',str(td),str(file)],check=True,capture_output=True,timeout=45)
    info=subprocess.check_output(['pdfinfo',str(td/'upd.pdf')],text=True)
    assert int(next(x.split(':')[1] for x in info.splitlines() if x.startswith('Pages:')))==1
    dims=next(x for x in info.splitlines() if x.startswith('Page size:')).split(':')[1].split()
    assert abs(float(dims[0])-842)<2 and abs(float(dims[2])-595)<2
   with sync_playwright() as pw:
    exe=ROOT.parent/'eska-chromium-work/usr/lib/chromium/chromium-headless-shell'
    b=pw.chromium.launch(executable_path=str(exe),args=['--no-sandbox'])
    page=b.new_page(viewport={'width':393,'height':852},has_touch=True,is_mobile=True,accept_downloads=True)
    page.goto((ROOT/'docs/index.html').as_uri())
    page.get_by_role('button',name='Отгрузки',exact=True).tap()
    page.get_by_role('button',name='00001',exact=True).tap()
    page.get_by_text('Печать ▾',exact=True).tap()
    with page.expect_download() as grab:page.get_by_role('link',name='УПД · проект Excel').tap()
    assert grab.value.suggested_filename=='eska-upd-draft.xlsx'
    expect(page.get_by_role('button',name='Сохранить',exact=True)).to_be_disabled()
    b.close()
  finally:p.terminate()
print('PASS: UPD status 2 draft; posting and date validation; snapshots, safe text, VAT and partial shipment; A4 PDF; mobile demo download.')
