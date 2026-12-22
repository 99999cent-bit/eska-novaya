from pathlib import Path
import tempfile,subprocess,sys,urllib.request as ur,urllib.error as ue,json,io
from openpyxl import load_workbook
from playwright.sync_api import sync_playwright,expect
ROOT=Path(__file__).parent
exe=ROOT.parent/'eska-chromium-work/usr/lib/chromium/chromium-headless-shell'
with tempfile.TemporaryDirectory() as td:
 path=Path(td)/'isolated-new.sqlite'
 def start():
  s=subprocess.Popen([sys.executable,str(ROOT/'server.py'),'--port','0','--no-browser','--db',str(path)],stdout=subprocess.PIPE,text=True)
  return s,s.stdout.readline().strip().split(' ',1)[1]
 s,url=start()
 def req(p,obj=None,headers=None):
  rq=ur.Request(url+p,data=json.dumps(obj).encode() if obj is not None else None,headers=headers or ({'Content-Type':'application/json'} if obj is not None else {}))
  with ur.urlopen(rq) as r:
   b=r.read();return json.loads(b) if r.headers.get_content_type()=='application/json' else b
 try:
  assert req('api/data')['docs']==[]
  with sync_playwright() as pw:
   br=pw.chromium.launch(executable_path=str(exe),args=['--no-sandbox'])
   p=br.new_page(viewport={'width':1180,'height':800},locale='ru-RU',accept_downloads=True)
   p.set_default_timeout(6500); errors=[];p.on('pageerror',lambda e: errors.append(str(e)))
   p.goto(url)
   def btn(n):return p.get_by_role('button',name=n,exact=True)
   expect(p.get_by_role('heading',name='Заказы покупателей')).to_be_visible()
   btn('Товары').click();btn('+ Товар').click();p.get_by_label('Наименование',exact=True).fill('Образец ESKA');p.get_by_label('Артикул').fill('N-1');p.get_by_label('Цена продажи, ₽').fill('1000');btn('Сохранить').click()
   expect(p.get_by_role('cell',name='Образец ESKA')).to_be_visible()
   btn('CRM').click();btn('+ Контрагент').click();p.get_by_label('Наименование',exact=True).fill('ООО Тест');p.get_by_label('Адрес доставки').fill('Тестовая ул., 5');btn('Сохранить').click()
   expect(p.get_by_role('cell',name='ООО Тест')).to_be_visible()
   pid=req('api/data')['catalog'][0]['id']; cid=req('api/data')['clients'][0]['id']
   btn('Склад').click();btn('+ Оприходование').click();btn('+ Позиция').click();p.get_by_label('Товар 1',exact=True).select_option(str(pid));p.get_by_label('Количество 1').fill('3');btn('Сохранить').click()
   expect(p.get_by_role('heading',name='Оприходование № 00001')).to_be_visible()
   assert req('api/data')['catalog'][0]['available']==3000
   btn('Продажи').click();btn('+ Заказ покупателя').click()
   p.get_by_label('Контрагент',exact=True).select_option(str(cid))
   expect(p.locator('[data-key=address]')).to_have_value('Тестовая ул., 5')
   btn('+ Позиция').click();p.get_by_label('Товар 1',exact=True).select_option(str(pid));p.get_by_label('Количество 1').fill('3')
   expect(p.locator('#total')).to_contain_text('3\u00a0000,00')
   btn('Сохранить').click();expect(p.get_by_role('heading',name='Заказ покупателя № 00001')).to_be_visible()
   order=next(x for x in req('api/data')['docs'] if x['kind']=='order')
   p.screenshot(path=str(ROOT/'draft-verified.png'))
   p.get_by_text('Создать документ ▾',exact=True).click();btn('Счёт покупателю').click()
   expect(p.get_by_role('heading',name='Счёт покупателю №',exact=True)).to_be_visible()
   expect(p.get_by_label('Количество 1')).to_have_value('3')
   btn('Сохранить').click();expect(p.get_by_role('heading',name='Счёт покупателю № 00001')).to_be_visible()
   inv=next(x for x in req('api/data')['docs'] if x['kind']=='invoice')
   p.get_by_text('Печать ▾',exact=True).click()
   with p.expect_download() as grab:p.get_by_role('link',name='Скачать данные XLSX').click()
   output=Path(td)/'invoice.xlsx';grab.value.save_as(output)
   rows=list(load_workbook(output,data_only=True).active.values)
   assert rows[0][0]=='Счёт покупателю' and rows[8][0]=='Образец ESKA' and rows[8][3]==3 and rows[8][6]==3000
   p.get_by_text('Создать документ ▾',exact=True).click();btn('Отгрузка').click()
   expect(p.get_by_role('heading',name='Отгрузка №',exact=True)).to_be_visible()
   p.get_by_label('Количество 1').fill('1');btn('Сохранить').click()
   expect(p.get_by_role('heading',name='Отгрузка № 00001')).to_be_visible()
   assert req('api/data')['catalog'][0]['available']==2000, str([(x['kind'],x['posted'],x['items']) for x in req('api/data')['docs']])
   p.get_by_text('Создать документ ▾',exact=True).click();btn('Возврат покупателя').click();btn('Сохранить').click()
   expect(p.get_by_role('heading',name='Возврат покупателя № 00001')).to_be_visible()
   assert req('api/data')['catalog'][0]['available']==3000
   p.get_by_role('tab',name='Связанные документы 3').click()
   expect(p.get_by_role('cell',name='Счёт покупателю',exact=True)).to_be_visible()
   alt={'kind':'payment','parent':inv['id'],'client':cid,'organization':order['organization'],'warehouse':order['warehouse'],'amount':600,'posted':True}
   pay=req('api/docs',alt);assert pay['total']==60000
   try:req('api/docs',{**alt,'amount':2500});raise AssertionError('overpayment allowed')
   except ue.HTTPError as ex:assert ex.code==400
   try:req('api/docs',{**alt,'amount':1},headers={'Content-Type':'application/json','Origin':'https://example.net'});raise AssertionError('cross origin was permitted')
   except ue.HTTPError as ex:assert ex.code==403
   assert not errors,errors
   mobile=br.new_page(viewport={'width':390,'height':844},has_touch=True,is_mobile=True)
   mobile.goto(url);expect(mobile.get_by_role('heading',name='Заказы покупателей')).to_be_visible()
   mobile.get_by_role('button',name='00001',exact=True).tap();expect(mobile.locator('.pos')).to_have_text('Частично оплачено')
   br.close()
 finally:s.terminate();s.wait()
 s,url=start()
 try:
  state=req('api/data');assert len(state['docs'])==6 and state['catalog'][0]['available']==3000
  inv2=next(x for x in state['docs'] if x['kind']=='invoice')
  assert inv2['total']-inv2['paid']==240000
  print('PASS: new independent SQLite; catalog, client, receipt, order, invoice, partial shipment, return, payment; true XLSX; stock, overpayment, origin guard, mobile and restart.')
 finally:s.terminate();s.wait()
