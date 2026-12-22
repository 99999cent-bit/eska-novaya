"""Draft XLSX for a paper transfer document (status 2 only), not EDI."""
from decimal import Decimal
import math
from invoice_print import describe
from order_print import sheet_builder, styled_workbook
from shipment_print import UNIT_CODES, dt, dec
from vat import printable_line, printable_totals

UPD_FIELDS=(
 ('handover_date','Дата передачи'),('acceptance_date','Дата приёмки'),
 ('sender_responsible','Ответственный со стороны продавца'),
 ('buyer_responsible','Ответственный со стороны покупателя'),
 ('transfer_notes','Иные сведения о передаче'),('acceptance_notes','Иные сведения о приёмке'),
)

def upd_workbook(d,parties,base):
 rows,merges,row=sheet_builder()
 seller=dict(parties['org'],name=d['organization'])
 buyer=parties['payer']
 receiver=parties['consignee']
 meta=d.get('shipping',{})
 extra=d.get('upd',{})
 net_total,tax_total,tax_label=printable_totals(d,seller)
 def field(label,value=''):
  row(min(96,max(20,14*math.ceil(len(value)/91)+6)),[('A',label,1,'C'),('D',value,0,'L')])
 def fmt_date(value):
  return '.'.join(reversed(value.split('-'))) if value else ''
 row(29,[('A','Универсальный передаточный документ',2,'L')])
 row(24,[('A','Проект • Статус 2 (передаточный документ) • Без прослеживаемости, ЭДО и электронной подписи',1,'L')])
 field('Номер и дата',f'{d["num"]:05} от {dt(d)}')
 field('Продавец',describe(seller))
 field('Грузоотправитель',meta.get('shipper_override') or describe(seller))
 field('Покупатель',describe(buyer))
 field('Грузополучатель',meta.get('buyer_receiver_override') or describe(receiver))
 if d.get('address'):field('Адрес доставки',d['address'])
 field('Валюта','Российский рубль, код 643')
 field('Основание',meta.get('basis_override') or parties.get('basis') or '')
 if meta.get('carrier_notes'):field('Документ о перевозке',meta['carrier_notes'])
 missing=[]
 for party,name in ((seller,'продавца'),(buyer,'покупателя')):
  if not party.get('inn'):missing.append('ИНН '+name)
  if not party.get('legal_address'):missing.append('юридический адрес '+name)
 if tax_total is None:missing.append('режим НДС (сумма налога не рассчитана)')
 if missing:row(27,[('A','Проверьте реквизиты: '+', '.join(missing)+'.',1,'L')])
 hdr=len(rows)+1
 cols='ABCDEFGHIJKL'
 headers=('№','Наименование товара','Артикул','ОКЕИ','Ед.','Кол-во','Цена без НДС¹','Без НДС, ₽','Ставка НДС','НДС, ₽','Всего, ₽','Акциз')
 row(32,[(k,val,3,None) for k,val in zip(cols,headers)])
 for i,x in enumerate(d['items'],1):
  net,rate,tax=printable_line(d,x,seller)
  price=dec(net)*1000/x['qty'] if net is not None and x['qty'] else None
  name=x['name']
  values=(i,name,x.get('sku',''),x.get('okei') or UNIT_CODES.get(x['unit'].strip('. ').casefold(),''),x['unit'],dec(x['qty'],1000),price.quantize(Decimal('.01'),rounding='ROUND_HALF_UP') if price is not None else None,dec(net) if net is not None else None,rate,dec(tax) if tax is not None else None,dec(x['total']),'')
  row(min(125,max(24,14*math.ceil(len(name)/46))),[(k,val,style,None) for k,val,style in zip(cols,values,(4,5,5,4,4,7,6,6,4,6,6,4))])
 row(24,[('A','Всего к оплате:',9,'G'),('H',dec(net_total) if net_total is not None else None,8,None),
         ('I','Без НДС' if tax_label=='Без НДС' else '—',4,None),('J',dec(tax_total) if tax_total is not None else None,8,None),('K',dec(d['total']),8,None)])
 row(22,[('A','¹ Цена показана после скидки с округлением; суммы берутся из сохранённой отгрузки. Акциз не рассчитывается.',0,'L')])
 field('Доп. сведения о передаче',extra.get('transfer_notes',''))
 field('Доп. сведения о приёмке',extra.get('acceptance_notes',''))
 for left,right in [
  ('Передал: '+(meta.get('released_by') or '________________'),'Принял: '+(meta.get('received_by') or '________________')),
  ('Дата передачи: '+(fmt_date(extra.get('handover_date')) or '________________'),'Дата приёмки: '+(fmt_date(extra.get('acceptance_date')) or '________________')),
  ('Ответственный продавца: '+(extra.get('sender_responsible') or '________________'),'Ответственный покупателя: '+(extra.get('buyer_responsible') or '________________')),
  ('Подпись: _________________','Подпись: _________________')]:
  row(25,[('A',left,0,'F'),('G',right,0,'L')])
 return styled_workbook(rows,merges,(5,36,13,9,7,9,13,13,11,13,14,10),hdr,'УПД · проект',base,landscape=True,last='L')
