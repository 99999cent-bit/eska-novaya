import os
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
def matrix(s):return [tuple(x) for x in s.values]
def run():
 with TemporaryDirectory() as t:
  path=Path(t)
  with subprocess.Popen([sys.executable,str(ROOT/'server.py'),'--port','0','--no-browser','--db',str(path/'db.sqlite')],stdout=subprocess.PIPE,text=True) as p:
   try:
    root=p.stdout.readline().strip().split(' ',1)[1]
    def api(route,d=None):
     q=Request(root+'api/'+route,data=None if d is None else json.dumps(d).encode(),headers={'Content-Type':'application/json'})
     with urlopen(q) as h:return json.load(h) if 'json' in h.headers.get('Content-Type','') else h.read()
    client=api('clients',dict(name='Плательщик демо',inn='0000000000'))['id']
    cons=api('clients',dict(name='Грузополучатель демо',legal_address='Демо, ул. Отдельная'))['id']
    pid=api('catalog',dict(name='Товар демо',sku='DEMO',unit='шт',price='450'))['id']
    settings=dict(organization='Поставщик демо',warehouse='Склад демо',requisites={'invoice_vat_status':'without','director':'Демо директор','accountant':'Демо бухгалтер'})
    api('settings',settings)
    def create(kind,qty,**kw):
     item=dict(product=pid,qty=qty,price='450',discount='10')
     item.update(kw.pop('item',{}))
     return api('docs',dict(kind=kind,posted=kw.pop('posted',True),client=client,items=[item],**kw))
    create('receipt','8')
    order=create('order','4')
    invoice=create('invoice','4',parent=order['id'],consignee=cons)
    draft=create('shipment','2',parent=invoice['id'],posted=False)
    try:api(f'docs/{draft["id"]}/waybill-xlsx')
    except HTTPError as e:assert e.code==400
    else:raise AssertionError('unposted shipment exported')
    shipment=create('shipment','2',id=draft['id'],rev=draft['rev'],parent=invoice['id'],shipping={'carrier_notes':'Демо № 42','accepted_by':'Кладовщик демо'},item={'gross_mass':'3.125','packages':'1','per_package':'2','okei':'796'})
    f=api(f'docs/{shipment["id"]}/waybill-xlsx');w=sheet(f)
    assert w.title=='ТОРГ-12' and w.page_setup.orientation=='landscape' and '$O$' in w.print_area
    rows=matrix(w);flat=[x for r in rows for x in r]
    assert 'Грузополучатель демо, Демо, ул. Отдельная' in flat
    assert 'Демо № 42' in flat and 'Груз принял: Кладовщик демо' in flat
    assert 'Счёт покупателю № 00001 от' in ' '.join(map(str,flat))
    data=next(r for r in rows if r[1]=='Товар демо (скидка 10%)')
    assert (data[4],data[6],data[7],data[8],data[9],data[11],data[12],data[14])==('796',2,1,3.125,2,810,'Без НДС',810),data
    spec=sheet(api(f'docs/{invoice["id"]}/spec-xlsx'))
    assert spec.title=='Спецификация' and 1620 in [v for r in spec.values for v in r]
    api('deals',dict(source=order['id'],source_rev=order['rev'],date='2026-12-01',days=4,unit='work'))
    basis=api('layout-example/spec')
    controls=sheet(basis)
    assert controls['B7'].value=='{{ТоварСоСкидкой}}' and controls.print_title_rows=='$6:$6'
    assert list(controls.merged_cells.ranges)
    large=api('docs',dict(kind='order',posted=True,client=client,vat_mode='included',
        items=[dict(product=pid,qty='1.25',price='450',discount='10',vat_rate=('20' if i%2 else '10')) for i in range(60)]))
    for kind,docs in (('order',(order,large)),('invoice',(invoice,))):
     layout=api('layouts',dict(kind=kind,title='Учебная спецификация',file=base64.b64encode(basis).decode()))['id']
     for document in docs:
      ident=document['id']
      actual=sheet(api(f'docs/{ident}/layout-{layout}'))
      standard=sheet(api(f'docs/{ident}/spec-xlsx'))
      assert [r for r in actual.values if isinstance(r[0],int)]==[r for r in standard.values if isinstance(r[0],int)]
      assert next(r[-1] for r in actual.values if r[0]=='Итого:')==document['total']/100
      assert '{{' not in str(list(actual.values)) and actual.print_title_rows=='$6:$6'
      packet=api(f'docs/{ident}/packet')
      entry=next(f for f in packet['documents'][0]['forms'] if f['form']==f'layout-{layout}')
      selected=api('packet-print',dict(source=ident,rev=packet['rev'],
          rows=[dict(id=ident,form=entry['form'],version=entry['version'],copies=1)]))
      assert 'СПЕЦИФИКАЦИЯ' in str(selected[0]['grid']['pages'])
      if document==large:
       assert len([r for r in actual.values if isinstance(r[0],int)])==60
       assert 'В т. ч. НДС ' in str(list(actual.values))
      else:
       assert 'Д-00001' in str(list(actual.values))
    (path/'torg12.xlsx').write_bytes(f)
    if shutil.which('soffice') and shutil.which('pdfinfo'):
     subprocess.run(['soffice','-env:UserInstallation='+(path/'lo').as_uri(),'--headless','--convert-to','pdf','--outdir',str(path),str(path/'torg12.xlsx')],check=True,capture_output=True,timeout=45)
     output=subprocess.check_output(['pdfinfo',str(path/'torg12.pdf')],text=True)
     info=next(x for x in output.splitlines() if x.startswith('Page size:'))
     assert 'A4' in info and float(info.split(':')[1].split('x')[0]) > float(info.split('x')[1].split()[0]) and next(x for x in output.splitlines() if x.startswith('Pages:')).split(':')[-1].strip()=='1',output
     pdftext=subprocess.check_output(['pdftotext','-layout',str(path/'torg12.pdf'),'-'],text=True);assert 'ТОВАРНАЯ НАКЛАДНАЯ' in pdftext
    with sync_playwright() as pw:
     exe=os.environ.get('CHROMIUM') or None
     br=pw.chromium.launch(executable_path=exe,args=['--no-sandbox'])
     browser=br.new_page(viewport=dict(width=390,height=844),has_touch=True,is_mobile=True,accept_downloads=True)
     browser.goto(root)
     browser.get_by_role('button',name='Моя компания',exact=True).click()
     browser.get_by_role('button',name='Печатные формы',exact=True).click()
     with browser.expect_download() as grab:browser.get_by_role('link',name='Основа спецификации',exact=True).click()
     assert sheet(grab.value.path().read_bytes())['B7'].value=='{{ТоварСоСкидкой}}'
     browser.goto((ROOT/'docs/index.html').as_uri())
     browser.get_by_role('button',name='Отгрузки',exact=True).click()
     browser.get_by_role('button',name='00001',exact=True).click()
     browser.locator('summary').filter(has_text='Печать').click()
     with browser.expect_download() as grab:browser.get_by_role('link',name='ТОРГ-12 · Excel').click()
     assert sheet(grab.value.path().read_bytes()).title=='ТОРГ-12'
     br.close()
   finally:p.terminate();p.wait()
 print('PASS: specification and partial shipment TORG-12; gross and quantity fields; posting gate; landscape A4 PDF; mobile demo download.')
if __name__=='__main__':run()
