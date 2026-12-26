"""ESKA New: standalone local demonstration. Python standard library only."""
import acceptance_print, delivery_address, invoice_art, packing_check, packet_presets, transport_print
import sys, workflow, templates, import_export, journal_print, print_packet, label_print, inventory, template_tags
app=sys.modules[__name__]
import argparse, contextlib, datetime as dt, html, io, json, sqlite3, urllib.parse as up, webbrowser, zipfile
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from http.server import BaseHTTPRequestHandler,ThreadingHTTPServer
from pathlib import Path
from invoice_print import ORG_FIELDS, CLIENT_FIELDS, invoice_workbook
from shipment_print import SHIPMENT_FIELDS, UNIT_CODES, waybill_workbook, specification_workbook, specification_basis
import torg12
from upd_print import UPD_FIELDS, upd_workbook
from vat import MODES, RATES, KINDS as VAT_KINDS, vat_mode, line_amount
ROOT=Path(__file__).resolve().parent
TITLES={'purchase':'Заказ поставщику','supplier_invoice':'Счёт поставщика','accept':'Приёмка','supplier_return':'Возврат поставщику','outgoing':'Исходящий платёж','writeoff':'Списание','transfer':'Перемещение','order':'Заказ покупателя','invoice':'Счёт покупателю','shipment':'Отгрузка','return':'Возврат покупателя','payment':'Входящий платёж','receipt':'Оприходование'}
INTERNAL={'receipt','transfer','writeoff'}
PAYMENTS={'payment','outgoing'}
MOVEMENTS={'shipment':-1,'receipt':1,'return':1,'accept':1,'supplier_return':-1,'writeoff':-1,'transfer':-1}
CHILD={'purchase':{'supplier_invoice','accept','outgoing'},'supplier_invoice':{'accept','outgoing'},'accept':{'supplier_return','outgoing'},'order':{'invoice','shipment','payment'},'invoice':{'shipment','payment'},'shipment':{'return','payment'}}
STATUS={'new','confirmed','assembled','shipped','delivered','returned','cancel'}
SCHEMA="""
pragma foreign_keys=on;
create table if not exists catalog(id integer primary key, name text not null, sku text not null default '', unit text not null default 'шт', price integer not null default 0, code text not null default '', external_code text not null default '', barcode text not null default '', group_path text not null default '', description text not null default '', item_type text not null default 'product' check(item_type in ('product','service')));
create table if not exists clients(id integer primary key, name text not null, address text not null default '', code text not null default '', phone text not null default '', email text not null default '');
create table if not exists client_requisites(id integer primary key references clients(id) on delete cascade, body text not null);
create table if not exists seq(kind text primary key, n integer not null);
create table if not exists docs(id integer primary key, kind text not null, num integer not null, parent integer references docs(id), client integer references clients(id), organization text not null, warehouse text not null, body text not null, rev integer not null default 1, total integer not null, unique(kind,num));
create table if not exists app_settings(single integer primary key check(single=1), body text not null);
insert or ignore into app_settings(single,body) values(1,'{"organization":"Моя организация","warehouse":"Основной склад","allow_negative":false}');
""" + workflow.SCHEMA + templates.SCHEMA + import_export.SCHEMA + journal_print.SCHEMA + inventory.SCHEMA + template_tags.SCHEMA + invoice_art.SCHEMA + packet_presets.SCHEMA + delivery_address.SCHEMA + packing_check.SCHEMA
class Bad(ValueError): pass
def dump(v):return json.dumps(v,ensure_ascii=False,separators=(',',':'),allow_nan=False)
def txt(o,k,limit=200):
 v=o.get(k,'');return v.strip()[:limit] if isinstance(v,str) else ''
def positive(v,scale=1,limit=10**11,zero=True):
 try:
  n=Decimal(str(v).replace(',','.'))*scale
  if not n.is_finite() or n<0 or n>limit or (not zero and n==0):raise ValueError()
  rounded=int(n.quantize(1,rounding=ROUND_HALF_UP))
  if not zero and not rounded:raise ValueError()
  return rounded
 except (ValueError,TypeError,InvalidOperation):raise Bad('Укажите допустимое число.')
def parse_id(v):
 if isinstance(v,bool) or not str(v).isascii() or not str(v).isdigit() or len(str(v))>10 or int(v)<1:raise Bad('Неверная ссылка.')
 return int(v)
def validated_fields(p, spec):
 result={}
 for key,label,lengths in spec:
  raw=p.get(key,'')
  if lengths and isinstance(raw,str) and raw.strip():
   val=''.join(raw.split())
   if not val.isascii() or not val.isdigit() or len(val) not in lengths:
    raise Bad(label+': укажите '+ ' или '.join(map(str,lengths))+' цифр.')
   result[key]=val
  else:
   result[key]=txt(p,key,450 if key=='legal_address' else 200) if not lengths else ''
 return result
def client_record(c, id):
 src=c.execute('select c.*,r.body from clients c left join client_requisites r on r.id=c.id where c.id=?',(id,)).fetchone()
 if not src:raise Bad('Выберите контрагента.')
 result=dict(src); result.update(json.loads(result.pop('body') or '{}'))
 return result
def invoice_snapshot(c,d,consignee=None):
 h=settings(c)
 org=h.get('requisites',{}) if d['organization']==h['organization'] else {}
 payer=client_record(c,d['client'])
 dest=client_record(c,consignee) if consignee and consignee!=d['client'] else payer
 basis=''
 if d.get('parent'):
  source=get(c,d['parent'])
  basis=f'{TITLES[source["kind"]]} № {source["num"]:05} от '+'.'.join(reversed(source['date'][:10].split('-')))
 return dict(org=org,payer=payer,consignee=dest,basis=basis)
def shipment_snapshot(c,d):
 data=invoice_snapshot(c,d)
 if d.get('parent'):
  source=get(c,d['parent'])
  if source['kind']=='invoice' and source.get('invoice_snapshot'):
   data={**source['invoice_snapshot'],'basis':data['basis']}
 return data
def times():
 return dt.datetime.now().strftime('%Y-%m-%dT%H:%M')
def valid_date(x,stamp=False):
 if not x:return '' if not stamp else times()
 try:return dt.datetime.strptime(x,'%Y-%m-%dT%H:%M').isoformat(timespec='minutes') if stamp else dt.date.fromisoformat(x).isoformat()
 except ValueError:raise Bad('Проверьте дату.')
def connect(path):
 c=sqlite3.connect(path,timeout=8);c.row_factory=sqlite3.Row;c.execute('pragma foreign_keys=on');return c
def settings(c):
 return json.loads(c.execute('select body from app_settings where single=1').fetchone()[0])
def decoded(row):
 r=dict(row);r.update(json.loads(r.pop('body')));return r
def get(c,id):
 r=c.execute('select * from docs where id=?',(id,)).fetchone()
 if not r:raise Bad('Документ не найден.')
 return decoded(r)
def documents(c):
 return [decoded(r) for r in c.execute('select * from docs order by id desc')]
def ancestors(c,d):
 while d.get('parent'):d=get(c,d['parent'])
 return d
def descendants(c,id):
 return [decoded(r) for r in c.execute('with recursive tree(id) as (select ? union all select d.id from docs d join tree on d.parent=tree.id) select docs.* from docs join tree on docs.id=tree.id order by docs.id',(id,))]
def quantities(items):
 q={}
 for a in items:q[a['product']]=q.get(a['product'],0)+a['qty']
 return q
def shipment_quantity_limits(c,basis,items,old=None):
 requested=quantities(items)
 chain=ancestors(c,basis)
 others=[d for d in descendants(c,chain['id']) if d['kind']=='shipment' and d['id']!=(old or {}).get('id')
         and d['posted'] and d['status']!='cancel']
 checks=[(chain,others,'Количество превышает доступное по основанию.')]
 if basis['kind']=='invoice':
  checks.append((basis,[d for d in others if d['parent']==basis['id']],'Количество превышает остаток по счёту.'))
 for ref,shipments,message in checks:
  cap=quantities(ref['items'])
  used=quantities([x for d in shipments for x in d['items']])
  if any(n+used.get(pid,0)>cap.get(pid,0) for pid,n in requested.items()):raise Bad(message)
def commercial_terms(line):
 return line['price'],line['discount'],line.get('vat_rate','')
def check_terms_quantity(c,basis,kind,lines,old=None):
 def terms_qty(items):
  counts={}
  for x in items:
   key=(x['product'],*commercial_terms(x))
   counts[key]=counts.get(key,0)+x['qty']
  return counts
 cap=terms_qty(basis['items'])
 used=terms_qty([item for d in descendants(c,basis['id']) if d['kind']==kind and d['id']!=(old or {}).get('id')
                 and d['posted'] and d['status']!='cancel' for item in d['items']])
 if any(n+used.get(key,0)>cap.get(key,0) for key,n in terms_qty(lines).items()):
  raise Bad('Количество по цене, скидке и ставке НДС превышает остаток по основанию.')
def stock_items(items):
 return [x for x in items if x.get('item_type','product')=='product']
def document_items(d,items):
 """Keep printed totals consistent when a goods-only or services-only form filters lines."""
 return dict(d,items=items,total=sum(x['total'] for x in items))
def dockind(p):
 k=txt(p,'kind',20)
 if k not in TITLES:raise Bad('Этот тип документа ещё не реализован.')
 return k
def stock(c,rows=None):
 balances={}
 for x in (documents(c) if rows is None else rows):
  if not x.get('posted') or x['status']=='cancel' or x['kind'] not in MOVEMENTS:continue
  for k,n in quantities(stock_items(x['items'])).items():
   key=x['warehouse'],k
   balances[key]=balances.get(key,0)+n*MOVEMENTS[x['kind']]
   if x['kind']=='transfer':
    target=x['target'],k
    balances[target]=balances.get(target,0)+n
 return balances
def warehouse_state(rows):
 byid={d['id']:d for d in rows}
 done={}
 def root(d):
  while d.get('parent') in byid:d=byid[d['parent']]
  return d['id']
 def active(d):return d.get('posted') and d['status']!='cancel'
 for d in rows:
  if d['kind']=='shipment' and active(d):
   rid=root(d)
   for pid,n in quantities(stock_items(d['items'])).items():done[rid,pid]=done.get((rid,pid),0)+n
 per_order={};all_res={}
 for d in rows:
  if d['kind']!='order' or not active(d):continue
  total={}
  for item in stock_items(d['items']):
   pid=item['product']
   n=item['qty'] if d.get('reserve') else item.get('reserve_qty',0)
   total[pid]=total.get(pid,0)+n
  for pid,n in total.items():
   left=max(0,n-done.get((d['id'],pid),0))
   if left:
    per_order[d['id'],pid]=left
    key=(d['warehouse'],pid)
    all_res[key]=all_res.get(key,0)+left
 return all_res,per_order
def balances_for(c,wh,own=None,cached=None):
 physical,(reserved,orders)=cached or (stock(c),warehouse_state(documents(c)))
 result=[]
 for row in c.execute('select * from catalog order by name,id'):
  service=row['item_type']=='service';on_hand=None if service else physical.get((wh,row['id']),0)
  held=None if service else reserved.get((wh,row['id']),0)
  result.append(dict(row)|{'on_hand':on_hand,'reserved':held,
                           'own_reserved':None if service else orders.get((own,row['id']),0),
                           'available':None if service else on_hand-held})
 return result
def linked(c,d):
 return descendants(c,ancestors(c,d)['id'])
def pay_for(c,d):
 return sum(x['total'] for x in descendants(c,d['id']) if x['kind'] in PAYMENTS and x['posted'] and x['status']!='cancel')
def ship_for(c,d):
 return sum(x['total'] for x in descendants(c,d['id']) if x['kind'] in ('shipment','accept') and x['posted'] and x['status']!='cancel')
def present(c,d,full=False,reserve_totals=None):
 if reserve_totals is None and d['kind']=='order':
  _,by_order=warehouse_state(documents(c))
  reserve_totals={d['id']:sum(n for (order,_),n in by_order.items() if order==d['id'])}
 r={**d,'paid':pay_for(c,d),'shipped':ship_for(c,d),'reserved_qty':(reserve_totals or {}).get(d['id'],0)}
 if full:
  r['inventoryOrigin']=inventory.origin(c,d['id'])
  if d['kind']=='shipment':
   parties=with_contract(c,d,d.get('shipment_snapshot') or shipment_snapshot(c,d))
   goods=stock_items(d['items'])
   r['waybill_review']=torg12.review(document_items(d,goods),parties,UNIT_CODES) if goods else []
   r['transport_review']=transport_print.review(document_items(d,goods)) if goods else []
  if d['kind'] in packing_check.KINDS:r['packing_checked_at']=packing_check.checked(c,d)
  r['events']=[dict(x) for x in c.execute('select * from history where doc=? order by id desc',(d['id'],))]
  r['links']=[{k:x[k] for k in ('id','num','kind','status','total','parent','date','posted')} for x in linked(c,d)]
 return r
def make(c,p):
 kind=dockind(p); old=get(c,parse_id(p['id'])) if p.get('id') else None
 if old and inventory.origin(c,old['id']):raise Bad('Движение создано инвентаризацией. Для отмены откройте её и выполните сторно.')
 if old and (old['kind']!=kind or positive(p.get('rev',0))!=old['rev']):raise Bad('Документ изменился. Откройте его заново.')
 has_child=old and c.execute('select 1 from docs where parent=? limit 1',(old['id'],)).fetchone()
 if has_child and kind!='order':raise Bad('Есть дочерние документы. Редактирование основания пока отключено.')
 parent=old['parent'] if old else parse_id(p['parent']) if p.get('parent') else None
 basis=get(c,parent) if parent else None
 if parent and (kind not in CHILD.get(basis['kind'],set()) or basis['status']=='cancel'):raise Bad('Нельзя создать этот документ из выбранного основания.')
 h=settings(c)
 org=txt(p,'organization') or h['organization']; wh=txt(p,'warehouse') or h['warehouse']
 if kind not in INTERNAL and not p.get('client'):raise Bad('Выберите контрагента.')
 client=None if kind in INTERNAL else parse_id(p['client'])
 if client and not c.execute('select 1 from clients where id=?',(client,)).fetchone():raise Bad('Выберите контрагента.')
 if basis and (client,org,wh)!=(basis['client'],basis['organization'],basis['warehouse']):raise Bad('Стороны и склад должны совпадать с документом-основанием.')
 date=valid_date(txt(p,'date'),True); due=valid_date(txt(p,'due'))
 status=txt(p,'status') or 'new'
 if status not in STATUS:raise Bad('Неизвестный статус.')
 posted=p.get('posted') is True
 if kind=='supplier_return' and not basis:raise Bad('Создайте возврат из приёмки.')
 if kind in ('accept','supplier_return','shipment') and basis and not basis['posted']:raise Bad('Сначала проведите основание.')
 if kind=='return' and (not basis or not basis['posted']):raise Bad('Создайте возврат из проведённой отгрузки.')
 if kind in PAYMENTS and not basis:raise Bad('Создайте оплату из документа-основания.')
 saved_parent_org=((basis or {}).get('invoice_snapshot') or (basis or {}).get('shipment_snapshot') or {}).get('org',{})
 saved_old_org=((old or {}).get('invoice_snapshot') or (old or {}).get('shipment_snapshot') or {}).get('org',{})
 default_mode=vat_mode(old,saved_old_org) if old else vat_mode(basis,saved_parent_org) if basis else h.get('vat_default', (h.get('requisites',{}).get('invoice_vat_status') or '') if org==h['organization'] else '')
 mode=p.get('vat_mode',default_mode) if kind in VAT_KINDS else ''
 if mode not in MODES:raise Bad('Укажите допустимый режим НДС.')
 inherited_mode=vat_mode(basis,saved_parent_org) if basis else ''
 tax_locked=kind in ('return','supplier_return') or (kind in ('shipment','accept') and bool(inherited_mode))
 if tax_locked and mode!=inherited_mode:raise Bad('Режим НДС должен совпадать с основанием.')
 lines=[]; total=0
 if kind in PAYMENTS:
  total=positive(p.get('amount',''),100,zero=False)
  limit=basis
  while limit and posted and status!='cancel':
   used=sum(x['total'] for x in descendants(c,limit['id']) if x['id']!=(old or {}).get('id') and x['kind'] in PAYMENTS and x['posted'] and x['status']!='cancel')
   if total+used>limit['total']:raise Bad('Сумма превышает остаток по основанию. Учёт аванса ещё не реализован.')
   limit=get(c,limit['parent']) if limit.get('parent') else None
 else:
  items=p.get('items')
  if not isinstance(items,list) or not 1<=len(items)<=500:raise Bad('Добавьте от 1 до 500 товарных позиций.')
  for a in items:
   if not isinstance(a,dict):raise Bad('Некорректная позиция.')
   pid=parse_id(a.get('product','')); pr=c.execute('select * from catalog where id=?',(pid,)).fetchone()
   if not pr:raise Bad('Позиция не найдена в каталоге.')
   service=pr['item_type']=='service'
   if service and kind in INTERNAL:raise Bad('В складской документ можно добавить только товары.')
   qty=positive(a.get('qty',''),1000,zero=False); price=positive(a.get('price',''),100); disc=positive(a.get('discount',0),100,10000)
   rate=a.get('vat_rate','')
   if rate not in (*RATES,''):raise Bad('Неизвестная ставка НДС.')
   if mode in ('added','included'):
    if not rate:raise Bad('Выберите ставку НДС в каждой позиции (0% и «Без НДС» различаются).')
   else:rate=''
   net,vat,line=line_amount(qty,price,disc,mode,rate)
   total+=line
   if total>10**15:raise Bad('Итоговая сумма документа слишком велика.')
   rq=positive(a.get('reserve_qty') or 0,1000,limit=qty) if kind=='order' and pr['item_type']=='product' else 0
   lines.append(dict(product=pid,name=pr['name'],sku=pr['sku'],barcode=pr['barcode'],unit=pr['unit'],qty=qty,price=price,discount=disc,total=line,reserve_qty=rq))
   if service:lines[-1]['item_type']='service'
   if kind in VAT_KINDS:lines[-1].update(vat_rate=rate,net=net,vat=vat)
   if tax_locked and (kind in ('return','supplier_return') or mode in ('added','included')) and not any((old_line['product'],old_line['price'],old_line['discount'],old_line.get('vat_rate',''))==(pid,price,disc,rate) for old_line in basis['items']):
    raise Bad('Цена, скидка и ставка НДС должны совпадать со строкой основания.')
   if kind=='shipment' and not service:
    z=lines[-1]; z.update(validated_fields(a,[('okei','ОКЕИ',(3,)),('package','Упаковка',())]))
    z['slot']=txt(a,'slot',100)
    for key in ('per_package','packages','gross_mass','net_mass'):
     z[key]=None if a.get(key) in (None,'') else positive(a[key],1000)
    if z['net_mass'] is not None and z['gross_mass'] is not None and z['net_mass']>z['gross_mass']:
     raise Bad('Масса нетто превышает массу брутто.')

  if tax_locked and (kind in ('return','supplier_return') or mode in ('added','included')) and posted and status!='cancel':
   check_terms_quantity(c,basis,kind,lines,old)
  if basis and kind=='shipment' and posted and status!='cancel':
   shipment_quantity_limits(c,basis,lines,old)
  if basis and kind=='return' and posted and status!='cancel':
   chain=basis; limit=quantities(chain['items']); already={}
   for x in descendants(c,chain['id']):
    if x['kind']==kind and x['id']!=(old or {}).get('id') and x['posted'] and x['status']!='cancel':
     for pid,at in quantities(x['items']).items():already[pid]=already.get(pid,0)+at
   if any(q+already.get(pid,0)>limit.get(pid,0) for pid,q in quantities(lines).items()):raise Bad('Количество превышает доступное по основанию.')
  if kind in ('accept','supplier_return') and basis and posted and status!='cancel':
   for ref in {basis['id'],ancestors(c,basis)['id']} if kind=='accept' else {basis['id']}:
    cap=quantities(get(c,ref)['items'])
    other=[a for x in descendants(c,ref) if x['kind']==kind and x['posted'] and x['status']!='cancel' and x['id']!=(old or {}).get('id') for a in x['items']]
    if any(n>cap.get(pid,0) for pid,n in quantities(lines+other).items()):raise Bad('Количество превышает остаток по основанию.')
 if has_child:
  def contract_signature(ls):return [tuple(x.get(k,'') for k in ('product','qty','price','discount','vat_rate')) for x in ls]
  if mode!=default_mode:raise Bad('Режим НДС основания со связанными документами менять нельзя.')
  if status=='cancel' or (client,org,wh,posted,contract_signature(lines))!=(old['client'],old['organization'],old['warehouse'],old['posted'],contract_signature(old['items'])):
   raise Bad('У заказа есть связанные документы. Нельзя отменить заказ, изменить проведение, стороны, склад или позиции.')
  lines=[dict(before,reserve_qty=after['reserve_qty']) for before,after in zip(old['items'],lines)]
 if MOVEMENTS.get(kind)==-1 and posted and status!='cancel' and h.get('protect_reserve'):
  reserved,owned=warehouse_state(documents(c));physical=stock(c)
  rid=ancestors(c,basis)['id'] if basis else None
  previous=quantities(old['items']) if old and old['posted'] and old['status']!='cancel' else {}
  for pid,n in quantities(stock_items(lines)).items():
   held=reserved.get((wh,pid),0)-owned.get((rid,pid),0)
   if held>0 and n>physical.get((wh,pid),0)-held+(previous.get(pid,0) if old and old['warehouse']==wh else 0):
    raise Bad('Часть товара зарезервирована для другого заказа. Уменьшите количество или проверьте резерв.')
 if old: num=old['num']
 else:
  c.execute('insert into seq values(?,1) on conflict(kind) do update set n=n+1',(kind,))
  num=c.execute('select n from seq where kind=?',(kind,)).fetchone()[0]
 body=dict(date=date,due=due,status=status,posted=posted,reserve=kind=='order' and p.get('reserve') is True,comment=txt(p,'comment',3000),address=txt(p,'address',450),items=lines)
 if old and c.execute('select 1 from deals where source=?',(old['id'],)).fetchone():
  def fixed(items):return [{k:v for k,v in x.items() if k!='reserve_qty'} for x in items]
  if (client,org,fixed(lines),mode,status=='cancel')!=(old['client'],old['organization'],fixed(old['items']),old.get('vat_mode',''),False):
   raise Bad('Стороны и позиции зафиксированы в договоре. Изменения не сохранены.')
 if kind=='transfer':
  target=txt(p,'target')
  if not target or target.casefold()==wh.casefold():raise Bad('Укажите другой склад для приёмки.')
  body['target']=target
 if kind in PAYMENTS:body.update(incoming_no=txt(p,'incoming_no'),purpose=txt(p,'purpose',500))
 if kind in ('order','invoice','shipment','return'):
  body.update(project=txt(p,'project'),channel=txt(p,'channel'),address_note=txt(p,'address_note',450),external_code=txt(p,'external_code'))
 if kind in delivery_address.KINDS:
  default=delivery_address.default_address(c,client) if not old and not basis and not {'address','delivery_address','address_note'}&p.keys() else {}
  body.update(delivery_address.saved(app,default|p,old,basis))
 if kind=='order':
  body.update({key:(old or {}).get(key,False) for key in workflow.ORDER_MARKS})
  body['order_snapshot']=(old.get('order_snapshot') if old and (org,client)==(old['organization'],old['client']) else None) or invoice_snapshot(c,dict(organization=org,client=client))
 if kind in VAT_KINDS:body['vat_mode']=mode
 if kind=='invoice':
  v=p.get('consignee',old.get('consignee') if old else None)
  consignee=parse_id(v) if v else None
  previous=old.get('invoice_snapshot') if old and (org,client,consignee)==(old['organization'],old['client'],old.get('consignee')) else None
  body['consignee']=consignee
  body['invoice_snapshot']=previous or invoice_snapshot(c,dict(organization=org,client=client,parent=parent),consignee)
 if kind=='shipment':
  raw=p.get('shipping',old.get('shipping',{}) if old else {})
  if not isinstance(raw,dict):raise Bad('Некорректные поля накладной.')
  body['shipping']={key:txt(raw,key,450) for key,_ in SHIPMENT_FIELDS}
  shipping=body['shipping']
  for key in ('basis_date','carrier_date','authority_date','release_date','receipt_date'):
   shipping[key]=valid_date(shipping[key])
  if shipping['release_date'] and shipping['receipt_date'] and shipping['receipt_date']<shipping['release_date']:
   raise Bad('Дата получения груза раньше даты отпуска.')
  for key in ('cert_pages','attachment_pages'):
   if shipping[key] and (not shipping[key].isdecimal() or len(shipping[key])>5):
    raise Bad('Введите целое число листов от 0 до 99999.')
  upd=p.get('upd',old.get('upd',{}) if old else {})
  if not isinstance(upd,dict):raise Bad('Некорректные поля УПД.')
  fields={key:txt(upd,key,450) for key,_ in UPD_FIELDS}
  for key in ('handover_date','acceptance_date'):
   fields[key]=valid_date(fields[key])
  if fields['handover_date'] and fields['acceptance_date'] and fields['acceptance_date']<fields['handover_date']:
   raise Bad('Дата приёмки не может быть раньше даты передачи.')
  body['upd']=fields
  body['transport']=transport_print.validate(app,p,old)
  same=old and (org,client)==(old['organization'],old['client'])
  body['shipment_snapshot']=(old.get('shipment_snapshot') if same else None) or shipment_snapshot(c,dict(organization=org,client=client,parent=parent))
 if kind in invoice_art.DOCS:
  body['invoice_art']=invoice_art.bind(app,c,kind,org,body[invoice_art.DOCS[kind]],old,h['organization'])
 body['custom_values']=template_tags.document_values(app,c,kind,p,old)
 body=dump(body)
 if old:
  c.execute('update docs set client=?,organization=?,warehouse=?,body=?,total=?,rev=rev+1 where id=?',(client,org,wh,body,total,old['id']));id=old['id']
 else:
  id=c.execute('insert into docs(kind,num,parent,client,organization,warehouse,body,total) values(?,?,?,?,?,?,?,?)',(kind,num,parent,client,org,wh,body,total)).lastrowid
 if (old or posted) and kind in MOVEMENTS and not h['allow_negative'] and min(stock(c).values(),default=0)<0:raise Bad('Не хватает товара на складе. Документ не сохранён.')
 workflow.history(c,id,('Изменён документ' if old else 'Создан документ')+(' · проведён' if posted and status!='cancel' else ' · без проведения'))
 return present(c,get(c,id),True)
def update_transport(c,p):
 ident=parse_id(p.get('id')); rec=get(c,ident)
 if rec['kind']!='shipment' or rec['status']=='cancel' or not stock_items(rec['items']):
  raise Bad('Выберите действующую отгрузку с товарами.')
 if type(p.get('rev')) is not int or rec['rev']!=p['rev']:
  raise Bad('Отгрузка изменилась. Откройте её заново.')
 if 'transport' not in p:raise Bad('Укажите данные перевозки.')
 # Unlike document editing, this path never updates quantities, prices, parties,
 # posting status, parent, snapshots, or even TORG-12 metadata.
 values=transport_print.validate(app,p,rec)
 body=json.loads(c.execute('select body from docs where id=?',(ident,)).fetchone()[0])
 if body.get('transport')!=values:
  body['transport']=values
  c.execute('update docs set body=?,rev=rev+1 where id=?',(dump(body),ident))
  workflow.history(c,ident,'Обновлены данные перевозки')
 return present(c,get(c,ident),True)
def update_invoice_snapshot(c,p):
 ident=parse_id(p.get('id')); rec=get(c,ident)
 if rec['kind']!='invoice' or positive(p.get('rev',0))!=rec['rev']:
  raise Bad('Счёт изменился. Откройте его заново.')
 current=json.loads(c.execute('select body from docs where id=?',(ident,)).fetchone()[0])
 current['invoice_snapshot']=invoice_snapshot(c,rec,rec.get('consignee'))
 current['invoice_art']=invoice_art.match(c,rec['organization'],current['invoice_snapshot']['org'],current.get('invoice_art',{}))
 c.execute('update docs set body=?,rev=rev+1 where id=?',(dump(current),ident))
 return present(c,get(c,ident),True)
def workbook(rows):
 from xml.sax.saxutils import escape
 def col(n):
  out=''
  while n:n,r=divmod(n-1,26);out=chr(65+r)+out
  return out
 def cell(r,c,v):
  a=f'{col(c)}{r}'
  return f'<c r="{a}"><v>{v}</v></c>' if isinstance(v,(int,float,Decimal)) else f'<c r="{a}" t="inlineStr"><is><t xml:space="preserve">{escape(str(v))}</t></is></c>'
 def xmlhead(x):return '<?xml version="1.0" encoding="UTF-8"?>'+x
 ml='http://schemas.openxmlformats.org/spreadsheetml/2006/main'; rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships'; pkg='http://schemas.openxmlformats.org/package/2006'
 data=''.join(f'<row r="{n}">'+''.join(cell(n,j,x) for j,x in enumerate(row,1))+'</row>' for n,row in enumerate(rows,1))
 parts={'[Content_Types].xml':f'<Types xmlns="{pkg}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>',
 '_rels/.rels':f'<Relationships xmlns="{pkg}/relationships"><Relationship Id="rId1" Type="{rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>',
 'xl/workbook.xml':f'<workbook xmlns="{ml}" xmlns:r="{rel}"><sheets><sheet name="Документ" sheetId="1" r:id="rId1"/></sheets></workbook>',
 'xl/_rels/workbook.xml.rels':f'<Relationships xmlns="{pkg}/relationships"><Relationship Id="rId1" Type="{rel}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>',
 'xl/worksheets/sheet1.xml':f'<worksheet xmlns="{ml}"><cols><col min="1" max="1" width="38" customWidth="1"/><col min="2" max="7" width="18" customWidth="1"/></cols><sheetData>{data}</sheetData><pageSetup orientation="portrait" paperSize="9"/></worksheet>'}
 b=io.BytesIO()
 with zipfile.ZipFile(b,'w',zipfile.ZIP_DEFLATED) as z:
  for f,x in parts.items():z.writestr(f,xmlhead(x))
 return b.getvalue()
def export_rows(c,d):
 client=c.execute('select name from clients where id=?',(d['client'],)).fetchone()
 r=[[TITLES[d['kind']],f"{d['num']:05}",d['date'].replace('T',' ')],['Организация',d['organization']],['Контрагент',client[0] if client else ''],['Склад',d['warehouse']],['Адрес доставки',d['address']],['Комментарий',d['comment']],[],['Наименование','Артикул','Ед.','Количество','Цена, ₽','Скидка, %','Сумма, ₽']]
 r.extend([[x['name'],x['sku'],x['unit'],x['qty']/1000,x['price']/100,x['discount']/100,x['total']/100] for x in d['items']])
 r.extend([[],['Итого',d['total']/100]])
 if d.get('vat_mode'):
  from vat import printable_line, printable_totals
  net,vat,label=printable_totals(d)
  if vat is not None:
   r.extend([['Без НДС, ₽',net/100],[label,vat/100],[],['№ строки','Ставка НДС','Без НДС, ₽','НДС, ₽','Всего, ₽']])
   for i,x in enumerate(d['items'],1):
    a,b,t=printable_line(d,x); r.append([i,b,a/100,t/100,x['total']/100])
 return r
def order_export(c,d):
 from order_print import order_workbook
 if d['kind']!='order':raise Bad('Этот бланк предназначен для заказа покупателя.')
 client=c.execute('select name from clients where id=?',(d['client'],)).fetchone()
 return order_workbook(d,d.get('order_snapshot',{}).get('payer',{}).get('name') or (client[0] if client else ''),workbook)
def with_contract(c,d,parties):
 current=d
 while current:
  row=c.execute('select * from deals where source=?',(current['id'],)).fetchone()
  if row:
   v=decoded(row)
   ref='Договор № '+v['number']+' от '+'.'.join(reversed(v['date'].split('-')))
   return dict(parties,basis=' · '.join(filter(None,[parties.get('basis'),ref])),contract=ref,
               contract_no=v['number'],contract_date=v['date'])
  current=get(c,current['parent']) if current.get('parent') else None
 return parties
def invoice_export(c,d):
 if d['kind']!='invoice':raise Bad('Этот бланк предназначен для счёта покупателю.')
 return invoice_workbook(d,with_contract(c,d,d.get('invoice_snapshot') or d.get('order_snapshot') or invoice_snapshot(c,d,d.get('consignee'))),workbook)
def invoice_art_export(c,d):
 art=invoice_art.load(app,c,d)
 return invoice_workbook(d,with_contract(c,d,d.get('invoice_snapshot') or invoice_snapshot(c,d,d.get('consignee'))),workbook,art)
def specification_export(c,d):
 if d['kind'] not in ('order','invoice'):raise Bad('Спецификация доступна для заказа или счёта.')
 return specification_workbook(d,with_contract(c,d,d.get('invoice_snapshot') or d.get('order_snapshot') or invoice_snapshot(c,d,d.get('consignee'))),workbook)
def waybill_export(c,d,portrait=False):
 if d['kind']!='shipment':raise Bad('ТОРГ-12 формируется из отгрузки.')
 if not d['posted'] or d['status']=='cancel':raise Bad('Проведите отгрузку перед выгрузкой ТОРГ-12.')
 goods=stock_items(d['items'])
 if not goods:raise Bad('В отгрузке нет товаров для ТОРГ-12.')
 return waybill_workbook(document_items(d,goods),with_contract(c,d,d.get('shipment_snapshot') or shipment_snapshot(c,d)),workbook,portrait)
def upd_export(c,d):
 if d['kind']!='shipment' or not d['posted'] or d['status']=='cancel':raise Bad('Проект УПД можно выгрузить только из проведённой отгрузки.')
 return upd_workbook(d,with_contract(c,d,d.get('shipment_snapshot') or shipment_snapshot(c,d)),workbook)
def supplemental_export(c,d,form):
 if d['kind']!='shipment' or not d['posted'] or d['status']=='cancel':
  raise Bad('Эта форма доступна только из действующей проведённой отгрузки.')
 if form not in acceptance_print.FORMS:raise Bad('Неизвестная печатная форма.')
 if not acceptance_print.selected(d,form):raise Bad('В документе нет подходящих позиций для этой формы.')
 art=invoice_art.load_selected(app,c,d,acceptance_print.ART_KINDS) if form==acceptance_print.ART_FORM else None
 return acceptance_print.workbook(d,with_contract(c,d,d.get('shipment_snapshot') or shipment_snapshot(c,d)),workbook,form,artwork=art)
def transport_export(c,d):
 if d['kind']!='shipment' or not d['posted'] or d['status']=='cancel':
  raise Bad('Проект данных перевозки доступен из действующей проведённой отгрузки.')
 goods=stock_items(d['items'])
 if not goods:raise Bad('В отгрузке нет товаров для перевозки.')
 return transport_print.workbook(document_items(d,goods),with_contract(c,d,d.get('shipment_snapshot') or shipment_snapshot(c,d)),workbook)
def movement_export(c,d):
 if d['kind'] not in ('shipment','return'):raise Bad('Выберите отгрузку или возврат покупателя.')
 goods=stock_items(d['items'])
 if not goods:raise Bad('В документе нет товаров для накладной.')
 return templates.render(app,c,document_items(d,goods),raw=templates.example(workbook,d['kind']))
def picking_export(c,d):
 if d['kind']!='shipment':raise Bad('Сборочный лист формируется из отгрузки.')
 goods=stock_items(d['items'])
 if not goods:raise Bad('В отгрузке нет товаров для сборки.')
 return templates.render(app,c,document_items(d,goods),raw=templates.example(workbook,'picking'))
def main():
 ap=argparse.ArgumentParser();ap.add_argument('--port',type=int,default=8790);ap.add_argument('--db',type=Path,default=ROOT/'new-data'/'eska-new.sqlite');ap.add_argument('--no-browser',action='store_true');a=ap.parse_args()
 a.db=a.db.expanduser().resolve()
 if a.db.exists():
  with contextlib.closing(connect(a.db)) as c:
   names={r[0] for r in c.execute("select name from sqlite_master where type='table'")}
   if names and not {'docs','catalog','clients','seq','app_settings'}.issubset(names):raise SystemExit('Отказ: выбран файл другой программы. Укажите новую базу.')
 a.db.parent.mkdir(exist_ok=True,parents=True)
 with contextlib.closing(connect(a.db)) as c:
  c.executescript(SCHEMA);import_export.ensure_schema(c);c.commit()
 class H(BaseHTTPRequestHandler):
  def send(self,b,typ,code=200,extra=None):
   self.send_response(code);self.send_header('Content-Type',typ);self.send_header('Content-Length',str(len(b)));self.send_header('Cache-Control','no-store');self.send_header('X-Content-Type-Options','nosniff');self.send_header('Cross-Origin-Resource-Policy','same-origin')
   self.send_header('Content-Security-Policy',"default-src 'self'; style-src 'self'; script-src 'self'; img-src 'self' data:; connect-src 'self'; base-uri 'none'; frame-ancestors 'none'; form-action 'self'")
   if extra:
    for k,v in extra.items():self.send_header(k,v)
   try:self.end_headers();self.wfile.write(b)
   except (BrokenPipeError,ConnectionResetError):pass
  def result(self,x,code=200):self.send(dump(x).encode(),'application/json; charset=utf-8',code)
  def allowed(self):
   host=self.headers.get('Host','');accepted={f'127.0.0.1:{self.server.server_port}',f'localhost:{self.server.server_port}'}
   return host in accepted and self.headers.get('Origin',f'http://{host}')==f'http://{host}'
  def go(self,post=False):
   if not self.allowed():return self.result({'error':'Локальный доступ.'},403)
   path=up.urlparse(self.path).path
   if not post and path in ('/','/app.js','/app.css'):
    f={'/':'index.html','/app.js':'app.js','/app.css':'app.css'}[path]
    return self.send((ROOT/'web'/f).read_bytes(),{'/':'text/html','/app.js':'text/javascript','/app.css':'text/css'}[path]+'; charset=utf-8')
   try:
    with contextlib.closing(connect(a.db)) as c:
     if post:
      if self.headers.get_content_type()!='application/json':return self.result({'error':'Ожидается JSON.'},415)
      n=int(self.headers.get('Content-Length',0))
      if not 0<n<=1000000:return self.result({'error':'Слишком большой запрос.'},413)
      p=json.loads(self.rfile.read(n)); 
      if not isinstance(p,dict):raise Bad('Некорректный запрос.')
      if path=='/api/inventory-snapshot':
       c.execute('begin')
       return self.result(inventory.snapshot(app,c,p))
      if path=='/api/catalog-price-preview':
       c.execute('begin')
       return self.result(workflow.catalog_price_proposal(app,c,p))
      if path in ('/api/label-options','/api/label-print'):
       c.execute('begin')
       return self.result((label_print.options if path.endswith('options') else label_print.prepare)(app,c,p))
      if path in ('/api/packet-pdf','/api/packet-print','/api/packet-xlsx'):
       c.execute('begin')
       books=print_packet.prepare(app,c,p)
       c.rollback()  # release the read transaction before starting LibreOffice
       if path=='/api/packet-print':return self.result(print_packet.print_data(books))
       if path=='/api/packet-xlsx':
        return self.send(print_packet.xlsx_archive(books),'application/zip',
                         extra={'Content-Disposition':f'attachment; filename="eska-set-{parse_id(p["source"])}.zip"'})
       return self.send(print_packet.pdf(app,books),'application/pdf',
                        extra={'Content-Disposition':f'attachment; filename="eska-set-{parse_id(p["source"])}.pdf"'})
      if path in ('/api/journal-xlsx','/api/journal-print'):
       c.execute('begin')
       raw=journal_print.report(app,c,p)
       if path=='/api/journal-print':return self.result(workflow.print_grid(raw,custom='layout' in p))
       return self.send(raw,'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',extra={'Content-Disposition':'attachment; filename="journal.xlsx"'})
      with c:
       c.execute('begin immediate')
       if path=='/api/docs': r=make(c,p)
       elif path=='/api/packing-check':r=packing_check.confirm(app,c,p)
       elif path=='/api/transport-data':r=update_transport(c,p)
       elif path=='/api/inventory':r=inventory.save(app,c,p)
       elif path in ('/api/inventory-apply','/api/inventory-reverse'):r=inventory.transition(app,c,p,path.endswith('reverse'))
       elif path=='/api/journal-view':r=journal_print.save_view(app,c,p)
       elif path=='/api/import-preview':r=import_export.preview(app,c,p)
       elif path=='/api/import-apply':r=import_export.apply(app,c,p)
       elif path=='/api/layouts':r=templates.save(app,c,p)
       elif path=='/api/packet-presets':r=packet_presets.save(app,c,p)
       elif path=='/api/template-tags':r=template_tags.create(app,c,p)
       elif path=='/api/address-book':r=delivery_address.save_book(app,c,p)
       elif path=='/api/deals':r=workflow.deal(app,c,p)
       elif path=='/api/tasks':r=workflow.task(app,c,p)
       elif path=='/api/orders':r=workflow.update_orders(app,c,p)
       elif path=='/api/order-marks':r=workflow.update_order_marks(app,c,p)
       elif path=='/api/catalog-price-apply':r=workflow.save_catalog_prices(app,c,p)
       elif path=='/api/invoice-requisites':r=update_invoice_snapshot(c,p)
       elif path=='/api/invoice-art':r=invoice_art.save(app,c,p)
       elif path=='/api/invoice-art-refresh':r=invoice_art.refresh(app,c,p)
       elif path=='/api/catalog':
        name=txt(p,'name')
        if not name:raise Bad('Укажите название.')
        item_type=p.get('item_type','product')
        if item_type not in ('product','service'):raise Bad('Выберите товар или услугу.')
        r={'id':c.execute('insert into catalog(name,sku,unit,price,barcode,item_type) values(?,?,?,?,?,?)',(name,txt(p,'sku',70),txt(p,'unit',20) or ('усл.' if item_type=='service' else 'шт'),positive(p.get('price',0),100),txt(p,'barcode',100),item_type)).lastrowid}
       elif path=='/api/clients':
        name=txt(p,'name')
        if not name:raise Bad('Укажите название.')
        address=txt(p,'address',450)
        cid=parse_id(p['id']) if p.get('id') else None
        if cid:
         client_record(c,cid)
         c.execute('update clients set name=?,address=? where id=?',(name,address,cid))
        else:cid=c.execute('insert into clients(name,address) values(?,?)',(name,address)).lastrowid
        c.execute('insert into client_requisites(id,body) values(?,?) on conflict(id) do update set body=excluded.body',(cid,dump(validated_fields(p,CLIENT_FIELDS))))
        r={'id':cid}
       elif path=='/api/settings':
        r={'organization':txt(p,'organization'),'warehouse':txt(p,'warehouse'),'allow_negative':p.get('allow_negative') is True,'protect_reserve':p.get('protect_reserve') is True,'line_reserve':p.get('line_reserve') is True}
        if not r['organization'] or not r['warehouse']:raise Bad('Укажите организацию и склад.')
        kv=p.get('requisites')
        if isinstance(kv,dict):
         r['requisites']=validated_fields(kv,ORG_FIELDS)
         r['requisites']['invoice_vat_status']='without' if kv.get('invoice_vat_status')=='without' else ''
        else:
         oldh=settings(c)
         if oldh['organization']==r['organization']:r['requisites']=oldh.get('requisites',{})
        selected=p.get('vat_default',oldh.get('vat_default','') if not isinstance(kv,dict) and oldh['organization']==r['organization'] else r.get('requisites',{}).get('invoice_vat_status',''))
        if selected not in MODES:raise Bad('Неизвестный режим НДС по умолчанию.')
        r['vat_default']=selected
        if not r['allow_negative'] and min(stock(c).values(),default=0)<0:raise Bad('Сначала исправьте отрицательные остатки.')
        c.execute('update app_settings set body=? where single=1',(dump(r),))
       else:return self.result({'error':'Не найдено.'},404)
      return self.result(r)
     if path.startswith('/api/import-example/') or path.startswith('/api/export/'):
      kind=path.split('/')[-1]
      raw=import_export.example(app,kind) if path.startswith('/api/import-example/') else import_export.export(app,c,kind)
      return self.send(raw,'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',extra={'Content-Disposition':f'attachment; filename="eska-{kind}.xlsx"'})
     if path.startswith('/api/layout-example-art/'):
      kind=path.rsplit('/',1)[1]
      if kind not in invoice_art.DOCS:raise Bad('Для этого документа нет основы с изображениями.')
      raw=templates.artwork_example(workbook,kind)
      return self.send(raw,'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',extra={'Content-Disposition':f'attachment; filename="eska-art-{kind}.xlsx"'})
     if path.startswith('/api/layout-example-filter/'):
      parts=path.split('/')
      if len(parts)!=5 or parts[3] not in TITLES or parts[3] in PAYMENTS or parts[4] not in ('goods','services'):
       raise Bad('Выберите вид документа с позициями и тип отбора.')
      kind,scope=parts[3:]
      return self.send(templates.jxls_example(workbook,kind,scope=scope),'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',extra={'Content-Disposition':f'attachment; filename="eska-{scope}-{kind}.xlsx"'})
     if path.startswith(('/api/layout-example-ms/','/api/layout-example-block/')):
      kind=path.rsplit('/',1)[1];block=path.startswith('/api/layout-example-block/')
      if kind not in TITLES or block and kind in PAYMENTS:raise Bad('Неизвестный вид документа для этой основы.')
      return self.send(templates.jxls_example(workbook,kind,block),'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',extra={'Content-Disposition':f'attachment; filename="eska-jxls-{"block-" if block else ""}{kind}.xlsx"'})
     if path=='/api/layout-example' or path.startswith(('/api/layouts/','/api/layout-example/')):
      filename='eska-template'
      if path=='/api/layout-example':raw=templates.example(workbook)
      elif path.startswith('/api/layout-example/'):
       kind=path[len('/api/layout-example/'):]
       if kind in journal_print.SCHEMAS:raw=journal_print.basis(workbook,kind)
       elif kind in acceptance_print.FORMS:raw=acceptance_print.layout_basis(workbook,kind)
       elif kind==transport_print.FORM:raw=transport_print.layout_basis(workbook)
       elif kind=='spec':raw=specification_basis(workbook)
       elif kind in TITLES or kind in ('picking','torg12'):raw=templates.example(workbook,kind)
       else:raise Bad('Неизвестный вид документа.')
       filename+='-'+kind
      else:
       parts=path.split('/')
       ident=parse_id(parts[3])
       if len(parts)==5:
        version=parse_id(parts[4])
        raw=templates.previous(app,c,ident,version)
        filename+=f'-{ident}-v{version}'
       elif len(parts)==4:
        row=c.execute('select file from templates where id=?',(ident,)).fetchone()
        if not row:raise Bad('Макет не найден.')
        raw=row[0]
        filename+=f'-{ident}'
       else:raise Bad('Макет не найден.')
      return self.send(raw,'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',extra={'Content-Disposition':f'attachment; filename="{filename}.xlsx"'})
     if path.startswith('/api/inventory/'):
      c.execute('begin')
      parts=path.split('/')
      rec=inventory.get(app,c,parse_id(parts[3]))
      if len(parts)==4:return self.result(rec)
      if len(parts)==5 and parts[4] in ('xlsx','print'):
       raw=inventory.export(app,rec)
       if parts[4]=='print':return self.result(workflow.print_grid(raw,custom=True))
       return self.send(raw,'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',extra={'Content-Disposition':f'attachment; filename="inventory-{rec["id"]:05}.xlsx"'})
     if path.startswith('/api/invoice-art-current/'):
      kind=path.rsplit('/',1)[1]
      org=settings(c)['organization']
      query=up.parse_qs(up.urlparse(self.path).query)
      ident=parse_id(query.get('version',[''])[0])
      if kind not in invoice_art.KINDS or invoice_art.current(c,org).get(kind)!=ident:
       raise Bad('Изображение изменилось. Обновите настройки.')
      row=c.execute('select png from invoice_art_version where id=? and organization=? and kind=?',(ident,org,kind)).fetchone()
      if not row:raise Bad('Изображение недоступно.')
      return self.send(row['png'],'image/png')
     if path.startswith('/api/packet-presets/'):
      c.execute('begin')
      return self.result(packet_presets.editor(app,c,path.rsplit('/',1)[1]))
     if path=='/api/data':
      c.execute('begin');h=settings(c);rows=documents(c);reserved,by_order=warehouse_state(rows);totals={}
      phys=stock(c,rows)
      stores={h['warehouse']}|{x['warehouse'] for x in rows}|{x['target'] for x in rows if x.get('target')}
      balances={w:balances_for(c,w,cached=(phys,(reserved,by_order))) for w in stores}
      byid={d['id']:d for d in rows}
      checked=packing_check.current(c)
      for d in rows:
       d.update(paid=d['total'] if d['kind'] in PAYMENTS and d['posted'] and d['status']!='cancel' else 0,
                shipped=d['total'] if d['kind'] in ('shipment','accept') and d['posted'] and d['status']!='cancel' else 0)
       if d['kind'] in packing_check.KINDS:d['packing_checked_at']=checked.get(d['id'],'')
      for d in rows:
       if d['parent']:
        for k in ('paid','shipped'):byid[d['parent']][k]+=d[k]
      for (rid,_),n in by_order.items():totals[rid]=totals.get(rid,0)+n
      return self.result(dict(settings=h,invoiceArtwork=invoice_art.info(app,c,h['organization']),inventory=inventory.listing(c),journalViews={k:journal_print.view(c,k) for k in journal_print.TITLES},waybillFields=SHIPMENT_FIELDS,transportFields=transport_print.FIELDS,deliveryAddressFields=delivery_address.FIELDS,deliveryBooks=delivery_address.books(c),layoutInfo=dict(legacyXls=templates.legacy_xls.available(),tags=template_tags.dictionary(c,TITLES),tagTypes=template_tags.TYPES,journals=journal_print.SCHEMAS,fixed=templates.FIXED,line=templates.LINE,selectionFields=templates.SELECTION_FIELDS,waybill=templates.WAYBILL_FIELDS+templates.WAYBILL_LINES,transport=transport_print.TOKENS,templates=templates.listing(c)),importHistory=[dict(x) for x in c.execute('select * from import_history order by id desc limit 20')],deals=workflow.deals(app,c),tasks=[dict(x) for x in c.execute('select * from tasks order by done,due,id')],catalog=balances[h['warehouse']],balances=balances,clients=[client_record(c,x[0]) for x in c.execute('select id from clients order by name,id')],docs=[dict(x,reserved_qty=totals.get(x['id'],0)) for x in rows],titles=TITLES,child={k:sorted(v) for k,v in CHILD.items()}))
     if path=='/api/picking':
      c.execute('begin')
      q=up.parse_qs(up.urlparse(self.path).query)
      wh=q.get('warehouse',[''])[0].strip()[:200] or settings(c)['warehouse']
      own=q.get('own',[''])[0]
      if own:
       ref=get(c,parse_id(own));root=ancestors(c,ref)
       own=root['id'] if root['kind']=='order' and root['warehouse']==wh else None
      return self.result(dict(warehouse=wh,rows=balances_for(c,wh,own)))
     if path.startswith('/api/docs/'):
      c.execute('begin')
      parts=path.split('/'); d=get(c,parse_id(parts[3]))
      if len(parts)==5 and parts[4]=='packet':
       return self.result(packet_presets.packet(app,c,d))
      if len(parts)==5 and parts[4]=='packing-check':
       return self.result(packing_check.options(app,c,d))
      if len(parts)==5 and parts[4]=='contract-xlsx':
       return self.send(workflow.contract_book(app,c,d['id']),'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',extra={'Content-Disposition':f'attachment; filename="contract-{d["id"]}.xlsx"'})
      if len(parts)==5 and parts[4]=='portrait-xlsx':
       return self.send(waybill_export(c,d,True),'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',extra={'Content-Disposition':f'attachment; filename="torg12-{d["num"]:05}.xlsx"'})
      if len(parts)==5 and parts[4]=='picking-xlsx':
       return self.send(picking_export(c,d),'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',extra={'Content-Disposition':f'attachment; filename="picking-{d["num"]:05}.xlsx"'})
      if len(parts)==5 and parts[4]=='movement-xlsx':
       return self.send(movement_export(c,d),'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',extra={'Content-Disposition':f'attachment; filename="{d["kind"]}-{d["num"]:05}.xlsx"'})
      if len(parts)==5 and parts[4].startswith('print-layout-'):
       query=up.parse_qs(up.urlparse(self.path).query)
       ident=parse_id(parts[4][13:])
       if parse_id(query.get('rev',[''])[0])!=d['rev']:
        raise Bad('Документ изменился. Откройте его заново.')
       t=c.execute('select file from templates where id=? and rev=? and kind=? and active=1',
                   (ident,parse_id(query.get('layoutRev',[''])[0]),d['kind'])).fetchone()
       if not t:raise Bad('Макет изменён или скрыт. Обновите список.')
       raw=templates.render(app,c,d,raw=t['file'])
       return self.result(workflow.print_grid(raw,custom=True))
      if len(parts)==5 and parts[4] in ('print-invoice-art','invoice-art-xlsx'):
       query=up.parse_qs(up.urlparse(self.path).query)
       if parse_id(query.get('rev',[''])[0])!=d['rev']:raise Bad('Счёт изменился. Откройте его заново.')
       raw=invoice_art_export(c,d)
       if parts[4]=='print-invoice-art':return self.result(workflow.print_grid(raw,custom=True,images=True))
       return self.send(raw,'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',extra={'Content-Disposition':f'attachment; filename="invoice-art-{d["num"]:05}.xlsx"'})
      if len(parts)==5 and parts[4] in ('print-transport-draft','transport-draft-xlsx'):
       query=up.parse_qs(up.urlparse(self.path).query)
       if parse_id(query.get('rev',[''])[0])!=d['rev']:
        raise Bad('Документ изменился. Откройте его заново.')
       raw=transport_export(c,d)
       if parts[4]=='print-transport-draft':return self.result(workflow.print_grid(raw,custom=True))
       return self.send(raw,'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',extra={'Content-Disposition':f'attachment; filename="transport-draft-{d["num"]:05}.xlsx"'})
      if len(parts)==5 and parts[4] in acceptance_print.ROUTES:
       query=up.parse_qs(up.urlparse(self.path).query)
       if parse_id(query.get('rev',[''])[0])!=d['rev']:
        raise Bad('Документ изменился. Откройте его заново.')
       form,printing=acceptance_print.ROUTES[parts[4]]
       raw=supplemental_export(c,d,form)
       if printing:return self.result(workflow.print_grid(raw,custom=True))
       return self.send(raw,'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',extra={'Content-Disposition':f'attachment; filename="{form}-{d["num"]:05}.xlsx"'})
      if len(parts)==5 and parts[4].startswith('print-'):
       reports={'picking':picking_export,'movement':movement_export,'order':order_export,'invoice':invoice_export,'spec':specification_export,'waybill':lambda c,d:waybill_export(c,d,True),'upd':upd_export,'contract':lambda c,d:workflow.contract_book(app,c,d['id'])}
       name=parts[4][6:]
       if name not in reports:raise Bad('Нет печатной формы.')
       return self.result(workflow.print_grid(reports[name](c,d)))
      if len(parts)==5 and parts[4].startswith('layout-'):
       ident=parse_id(parts[4][7:]);query=up.parse_qs(up.urlparse(self.path).query)
       if 'rev' in query or 'layoutRev' in query:
        if parse_id(query.get('rev',[''])[0])!=d['rev']:raise Bad('Документ изменился. Откройте его заново.')
        t=c.execute('select file from templates where id=? and rev=? and kind=? and active=1',
                    (ident,parse_id(query.get('layoutRev',[''])[0]),d['kind'])).fetchone()
        if not t:raise Bad('Макет изменён или скрыт. Обновите список.')
        data=templates.render(app,c,d,raw=t['file'])
       else:data=templates.render(app,c,d,ident)
       return self.send(data,'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',extra={'Content-Disposition':f'attachment; filename="eska-{d["kind"]}-{d["num"]:05}.xlsx"'})
      if len(parts)==4:return self.result(present(c,d,True))
      if len(parts)==5 and parts[4]=='xlsx':return self.send(workbook(export_rows(c,d)),'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',extra={'Content-Disposition':f'attachment; filename="{d["kind"]}-{d["num"]:05}.xlsx"'})
      if len(parts)==5 and parts[4]=='order-xlsx':
       return self.send(order_export(c,d),'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',extra={'Content-Disposition':f'attachment; filename="order-form-{d["num"]:05}.xlsx"'})
      if len(parts)==5 and parts[4]=='invoice-xlsx':
       return self.send(invoice_export(c,d),'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',extra={'Content-Disposition':f'attachment; filename="invoice-form-{d["num"]:05}.xlsx"'})
      if len(parts)==5 and parts[4] in ('spec-xlsx','waybill-xlsx','upd-xlsx'):
       key=parts[4]; report={'waybill-xlsx':waybill_export,'spec-xlsx':specification_export,'upd-xlsx':upd_export}[key]
       return self.send(report(c,d),'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',extra={'Content-Disposition':f'attachment; filename="{key}-{d["num"]:05}.xlsx"'})
     return self.result({'error':'Не найдено.'},404)
   except (ValueError,UnicodeError,sqlite3.IntegrityError) as e:
    self.result({'error':str(e) if isinstance(e,Bad) else 'Не удалось сохранить или прочитать данные.'},400)
  def do_GET(self):self.go()
  def do_POST(self):self.go(True)
  def log_message(self,*a):pass
 s=ThreadingHTTPServer(('127.0.0.1',a.port),H);url=f'http://127.0.0.1:{s.server_port}/';print('ESKA-NEXT',url,flush=True)
 if not a.no_browser:webbrowser.open(url)
 s.serve_forever()
if __name__=='__main__':main()
