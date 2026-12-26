"""Shipment waybill and commercial specifications. Plain, editable XLSX."""
from decimal import Decimal
import math
import torg12
from vat import printable_line, printable_totals
from order_print import sheet_builder, styled_workbook, amount_in_words
from invoice_print import describe

SHIPMENT_FIELDS=(
 ('division','Подразделение'),('carrier_notes','Транспортная накладная (номер и дата)'),
 ('basis_override','Основание для печати (договор, заказ или счёт)'),
 ('shipper_override','Грузоотправитель (если отличается от продавца)'),
 ('buyer_receiver_override','Грузополучатель (если отличается от указанного в счёте)'),
 ('seller_okpo','ОКПО поставщика'),('payer_okpo','ОКПО плательщика'),('receiver_okpo','ОКПО грузополучателя'),
 ('released_by','Отпуск груза произвёл'),('accepted_by','Груз принял'),('received_by','Груз получил'),
 ('authority','Доверенность (номер, дата, кем выдана)'),('attachments','Приложения к накладной'),
 ('shipper_okpo','ОКПО грузоотправителя'),('activity_code','ОКДП'),('operation_code','Вид операции'),
 ('basis_no','Номер основания'),('basis_date','Дата основания'),('carrier_no','Номер транспортной накладной'),
 ('carrier_date','Дата транспортной накладной'),('attachment_pages','Листы приложения'),('cert_pages','Листы сертификатов'),
 ('authority_no','Номер доверенности'),('authority_date','Дата доверенности'),
 ('authority_issuer','Кем выдана'),('authority_to','Кому выдана'),('director_role','Должность разрешившего отпуск'),
 ('released_role','Должность отпустившего груз'),('accepted_role','Должность принявшего груз'),
 ('received_role','Должность получателя'),('release_date','Дата отпуска'),('receipt_date','Дата получения')
)
LINE_META=(('okei','ОКЕИ'),('package','Упаковка'),('per_package','Кол-во в месте'),('packages','Мест'),('gross_mass','Брутто, кг'))
UNIT_CODES={'шт':'796','кг':'166','уп':'778','м':'006','л':'112','компл':'839'}
def dt(d):return '.'.join(reversed(d['date'][:10].split('-')))
def dec(k,s=100):return Decimal(k)/s

def discounted_name(x):
 return x['name']+(f' (скидка {dec(x["discount"]):g}%)' if x.get('discount') else '')


def specification_sheet(base,heading,supplier,buyer,contract,positions,total,tax,words):
 rows,merges,row=sheet_builder()
 row(28,[('A',heading,2,'J')])
 row(24,[('A','Поставщик: '+supplier,1,'J')])
 row(31,[('A','Покупатель: '+buyer,0,'J')])
 if contract:row(28,[('A',contract,1,'J')])
 row(11)
 hdr=len(rows)+1
 row(23,[('A','№',3,None),('B','Наименование',3,'E'),('F','Артикул',3,None),('G','Цена',3,None),('H','Количество',3,None),('I','Ед. изм.',3,None),('J','Сумма',3,None)])
 for number,name,sku,price,qty,unit,amount in positions:
  row(min(115,max(23,14*math.ceil(len(name)/53))),[('A',number,4,None),('B',name,5,'E'),('F',sku,5,None),('G',price,6,None),
       ('H',qty,7,None),('I',unit,4,None),('J',amount,6,None)])
 row(23,[('A','Итого:',9,'I'),('J',total,8,None)])
 if tax:row(20,[('A',tax[0],9,'I'),('J',tax[1],8,None)])
 row(24,[('A','Итого прописью: '+words,1,'J')])
 row(23,[('A','Поставщик ___________________',0,'E'),('F','Покупатель ___________________',0,'J')])
 return styled_workbook(rows,merges,(5,7,23,9,10,13,11,11,9,14),hdr,'Спецификация',base)


def specification_workbook(d,parties,base):
 _,tax,caption=printable_totals(d,parties['org'])
 positions=((i,discounted_name(x),x.get('sku',''),dec(x['price']),dec(x['qty'],1000),x['unit'],dec(x['total']))
            for i,x in enumerate(d['items'],1))
 return specification_sheet(base,f'СПЕЦИФИКАЦИЯ к документу № {d["num"]:05} от {dt(d)}',
      describe(dict(parties['org'],name=d['organization'])),describe(parties['payer']),parties.get('contract'),
      positions,dec(d['total']),(caption,dec(tax)) if tax is not None else None,amount_in_words(d['total']))


def specification_basis(base):
 positions=[('{{№}}','{{ТоварСоСкидкой}}','{{Артикул}}','{{Цена}}','{{Количество}}','{{Ед}}','{{Сумма}}')]
 return specification_sheet(base,'СПЕЦИФИКАЦИЯ к документу № {{Номер}} от {{Дата}}','{{Поставщик}}',
      '{{Покупатель}}','{{Договор}}',positions,'{{Итого}}',('{{НалогТекст}}',None),'{{Прописью}}')


def waybill_workbook(d,p,base,portrait=False):
 if portrait:return torg12.workbook(d,p,base,UNIT_CODES)
 rows,merges,row=sheet_builder(); meta=d.get('shipping',{})
 org=dict(p['org'],name=d['organization']); payer=p['payer'];con=p['consignee']
 sum_net,sum_tax,_=printable_totals(d,org)
 def block(name,val,code=''):
  row(min(105,max(23,13*math.ceil(len(val)/105)+8)),[('A',name,1,'C'),('D',val,0,'M'),('N',code,0,'O')])
 def parties_text(o):
  v=describe(o)
  for key, name in [('bank_account','р/с'),('bank_name','банк'),('bank_bik','БИК')]:
   if o.get(key):v+=', '+name+' '+o[key]
  return v
 def maybe_okpo(key):return 'ОКПО '+meta[key] if meta.get(key) else ''
 row(18,[('L','Форма ТОРГ-12',0,'O')])
 row(18,[('L','ОКУД 0330212',1,'O')])
 block('Грузоотправитель',meta.get('shipper_override') or parties_text(org),maybe_okpo('seller_okpo') if not meta.get('shipper_override') else '')
 if meta.get('division'):block('Подразделение',meta['division'])
 block('Грузополучатель',meta.get('buyer_receiver_override') or parties_text(con),maybe_okpo('receiver_okpo'))
 block('Поставщик',parties_text(org),maybe_okpo('seller_okpo'))
 block('Плательщик',parties_text(payer),maybe_okpo('payer_okpo'))
 if d.get('address'):block('Адрес доставки',d['address'])
 block('Основание',meta.get('basis_override') or p.get('basis') or 'не указано')
 block('Транспортная накладная',meta.get('carrier_notes',''))
 row(30,[('A','ТОВАРНАЯ НАКЛАДНАЯ',2,'H'),('I',f'№ {d["num"]:05} от {dt(d)}',1,'O')])
 if sum_tax is None:row(18,[('A','Режим НДС не указан: поля налога не заполнены. Проверьте накладную перед использованием.',1,'O')])
 hdr=len(rows)+1
 headings=('№','Наименование товара','Код','Ед.','ОКЕИ','Упаковка','В месте','Мест','Брутто, кг','Кол-во (нетто)','Цена, руб.','Без НДС, руб.','Ставка НДС','НДС, руб.','Всего, руб.')
 cols='ABCDEFGHIJKLMNO'
 row(29,[(col,title,3,None) for col,title in zip(cols,headings)])
 row(17,[(col,i,3,None) for i,col in enumerate(cols,1)])
 for i,x in enumerate(d['items'],1):
  mq=lambda k:dec(x[k],1000) if x.get(k) is not None else None
  name=x['name']+(f' (скидка {dec(x["discount"]):g}%)' if x.get('discount') else '')
  net,rate,tax=printable_line(d,x,org)
  v=[i,name,x.get('sku',''),x['unit'],x.get('okei') or UNIT_CODES.get(x['unit'].strip('. ').casefold(),''),x.get('package',''),mq('per_package'),mq('packages'),
     mq('gross_mass'),dec(x['qty'],1000),dec(x['price']),dec(net) if net is not None else None,rate,dec(tax) if tax is not None else None,dec(x['total'])]
  styles=[4,5,5,4,4,4,7,7,7,7,6,6,4,6,6]
  row(min(105,max(22,14*math.ceil(len(name)/46))),[(col,y,st,None) for col,y,st in zip(cols,v,styles)])
 def summed(key):
  return dec(sum(x[key] for x in d['items']),1000) if d['items'] and all(x.get(key) is not None for x in d['items']) else None
 row(23,[('A','Всего по накладной:',9,'G'),('H',summed('packages'),7,None),('I',summed('gross_mass'),7,None),('J',summed('qty') if len({x['unit'] for x in d['items']})==1 else None,7,None),('K','—',4,None),('L',dec(sum_net) if sum_net is not None else None,8,None),('M','—',4,None),('N',dec(sum_tax) if sum_tax is not None else None,8,None),('O',dec(d['total']),8,None)])
 block('Приложения',meta.get('attachments',''))
 row(23,[('A',f'Количество строк: {len(d["items"])}. Всего отпущено на сумму: '+amount_in_words(d['total']),1,'O')])
 row(10)
 block('Доверенность',meta.get('authority',''))
 for left,right in [
  ('Отпуск груза разрешил: '+(org.get('director') or '___________________'),'Груз принял: '+(meta.get('accepted_by') or '___________________')),
  ('Главный бухгалтер: '+(org.get('accountant') or '___________________'),'Груз получил: '+(meta.get('received_by') or '___________________')),
  ('Отпуск груза произвёл: '+(meta.get('released_by') or '___________________'),'Подпись и дата: ___________________')]:
  row(25,[('A',left,0,'H'),('I',right,0,'O')])
 return styled_workbook(rows,merges,(5,36,13,7,8,12,8,8,10,12,13,13,11,12,14),hdr,'ТОРГ-12',base,landscape=not portrait,last='O')
