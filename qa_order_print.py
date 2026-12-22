import os
from pathlib import Path
from io import BytesIO
import base64, json, os, shutil, subprocess, sys
from tempfile import TemporaryDirectory
from openpyxl import load_workbook
from playwright.sync_api import sync_playwright,expect
import build_preview, server, order_print
ROOT=Path(__file__).resolve().parent

def run():
 demo=build_preview.model()
 d=next(x for x in demo['state']['docs'] if x['kind']=='order' and x['num']==1)
 key=d['id'];regular=base64.b64decode(demo['forms'][key])
 with TemporaryDirectory() as td0:
  td=Path(td0);path=td/'order.xlsx'
  path.write_bytes(regular);w=load_workbook(path,data_only=True);s=w.active
  assert s['A1'].value==d['organization']
  assert s['A3'].value=='ЗАКАЗ № 00001 от 21.12.2026'
  assert s['C4'].value=='ООО «Демо-покупатель»'
  assert s['A9'].value==1 and s['G9'].value==450 and s['H9'].value==4 and s['J9'].value==1800
  assert s['J10'].value==1800 and 'Одна тысяча восемьсот рублей 00 копеек' in s['A13'].value
  assert len(s.merged_cells.ranges)>=8 and s['J9'].has_style
  assert (s.page_setup.paperSize,s.page_setup.orientation,s.page_setup.fitToWidth,s.page_setup.fitToHeight)==(9,'portrait',1,0)
  assert s.print_title_rows=='$8:$8' and '$J$14' in s.print_area
  address='Учебный город\nТестовая улица\nКорпус 2\nСклад 1'
  buyer='Покупатель '+('Демо '*32)
  for count in (2,60):
   many=d|{'organization':'Демо\nПоставка','address':address,'due':'2026-12-30',
           'items':[d['items'][0]|{'name':f'Позиция {i}'} for i in range(count)],'total':count*d['items'][0]['total']}
   table=load_workbook(BytesIO(order_print.order_workbook(many,buyer,server.workbook))).active
   assert table['A1'].value==many['organization'] and table.row_dimensions[1].height>=30
   assert table['C4'].value==buyer and table.row_dimensions[4].height>=45
   assert table['C5'].value==address and table.row_dimensions[5].height>=60
   assert table['C6'].value=='30.12.2026'
   for i in range(count):
    assert table[f'A{9+i}'].value==i+1 and table[f'B{9+i}'].value.startswith(f'Позиция {i}')
    assert table[f'I{9+i}'].value==many['items'][i]['unit'] and table[f'J{9+i}'].value==1800
   assert table[f'J{9+count}'].value==1800*count
  long=d|{'items':[d['items'][0]|{'discount':1000,'qty':1500,'total':60750,'name':'Очень длинное название товара для проверки переноса строки ' * 3} for _ in range(52)],'total':52*60750}
  lw=order_print.order_workbook(long,'Демо',server.workbook)
  (td/'long.xlsx').write_bytes(lw);l=load_workbook(BytesIO(lw)).active
  assert l.row_dimensions[9].height>=45 and l['J61'].value==31590
  assert order_print.amount_in_words(22021022)=='Двести двадцать тысяч двести десять рублей 22 копейки'
  office=shutil.which('soffice'); info=shutil.which('pdfinfo')
  if office and info:
   subprocess.run([office,'-env:UserInstallation='+ (td/'lo').as_uri(),'--headless','--convert-to','pdf','--outdir',str(td),str(path),str(td/'long.xlsx')],check=True,capture_output=True,timeout=150)
   val=lambda file:next(x.split(':')[1].strip() for x in subprocess.check_output([info,str(td/file)],text=True).splitlines() if x.startswith('Pages:'))
   assert int(val('order.pdf'))==1
   assert int(val('long.pdf'))>1
   pdftext=subprocess.check_output(['pdftotext','-layout',str(td/'long.pdf'),'-'],text=True);assert pdftext.count('Наименование товара')==int(val('long.pdf'))
   assert '31590' in pdftext.replace(' ','').replace(',','').replace('\u00a0','') or '31,590.00' in pdftext
   print('PASS: A4 PDF via LibreOffice, one page / multipage with repeating table header.')
  exe=os.environ.get('CHROMIUM') or None
  with sync_playwright() as pw:
   br=pw.chromium.launch(executable_path=exe,args=['--no-sandbox'])
   p=br.new_page(viewport={'width':390,'height':844},has_touch=True,is_mobile=True,accept_downloads=True)
   p.goto((ROOT/'docs/index.html').as_uri())
   p.get_by_role('button',name='00001',exact=True).click()
   p.locator('summary').filter(has_text='Печать').click()
   with p.expect_download() as grab:p.get_by_role('link',name='Заказ · Excel').click()
   assert load_workbook(BytesIO(grab.value.path().read_bytes())).active.title=='Заказ'
   with p.expect_download() as raw:p.get_by_role('link',name='Скачать данные XLSX').click()
   assert load_workbook(BytesIO(raw.value.path().read_bytes())).active.title=='Документ'
   br.close()
 print('PASS: styled XLSX, correct rows, discounts, totals, spelling, and separate mobile downloads.')
if __name__=='__main__':run()
