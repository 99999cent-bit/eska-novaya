"""Warehouse stock counts and auditable, atomic correction movements."""
from decimal import Decimal, InvalidOperation
import json
from order_print import sheet_builder,styled_workbook

SCHEMA="""
create table if not exists inventory_counts(
 id integer primary key, warehouse text not null, organization text not null,
 rev integer not null default 1, state text not null default 'draft',
 body text not null);
create table if not exists inventory_movements(
 doc integer primary key references docs(id),
 inventory integer not null references inventory_counts(id),
 phase text not null check(phase in ('apply','reverse')));
"""
LIMIT=500

def linked(c,ident):
    return [dict(r) for r in c.execute('''select m.doc as id,m.phase,d.kind,d.num,d.total
        from inventory_movements m join docs d on d.id=m.doc
        where m.inventory=? order by d.id''',(ident,))]

def origin(c,doc):
    row=c.execute('select inventory,phase from inventory_movements where doc=?',(doc,)).fetchone()
    return dict(row) if row else None

def decode(c,row):
    result=dict(row)
    result.update(json.loads(result.pop('body')))
    result['movements']=linked(c,result['id'])
    return result

def get(s,c,ident):
    row=c.execute('select * from inventory_counts where id=?',(ident,)).fetchone()
    if not row:raise s.Bad('Инвентаризация не найдена.')
    return decode(c,row)

def listing(c):
    return [decode(c,row) for row in c.execute('select * from inventory_counts order by id desc')]

def warehouse(s,c,wh):
    stores={s.settings(c)['warehouse']}
    for d in s.documents(c):
        stores.add(d['warehouse'])
        if d.get('target'):stores.add(d['target'])
    if wh not in stores:raise s.Bad('Выберите существующий склад.')
    return wh

def snapshot(s,c,p):
    wh=warehouse(s,c,s.txt(p,'warehouse'))
    current=s.stock(c)
    rows=[dict(product=r['id'],name=r['name'],sku=r['sku'],unit=r['unit'],barcode=r['barcode'],
               expected=current.get((wh,r['id']),0),price=r['price'])
          for r in c.execute("select * from catalog where item_type='product' order by name,id")]
    return dict(warehouse=wh,rows=rows)

def whole_qty(s,value):
    if value in ('',None):return None
    try:
        v=Decimal(str(value).replace(',','.'))*1000
        if not v.is_finite() or not 0<=v<=10**11 or v!=v.to_integral_value():raise ValueError()
        return int(v)
    except (ValueError,TypeError,InvalidOperation):raise s.Bad('Фактический остаток должен быть неотрицательным числом с точностью до 0,001.')

def check_rev(s,old,p):
    if type(p.get('rev'))!=int or p['rev']!=old['rev']:
        raise s.Bad('Инвентаризация изменена. Откройте её заново.')

def save(s,c,p):
    old=get(s,c,s.parse_id(p['id'])) if p.get('id') else None
    if old:
        check_rev(s,old,p)
        if old['state']!='draft':raise s.Bad('Изменять можно только черновик.')
    wh=warehouse(s,c,s.txt(p,'warehouse'))
    if old and wh!=old['warehouse']:raise s.Bad('Для другого склада создайте отдельную инвентаризацию.')
    current={x['product']:x for x in snapshot(s,c,{'warehouse':wh})['rows']}
    previous={x['product']:x for x in old['rows']} if old else {}
    entries=p.get('rows')
    if not isinstance(entries,list) or not 1<=len(entries)<=LIMIT:raise s.Bad('Выберите от 1 до 500 товаров.')
    update=p.get('recount') is True
    seen=set()
    rows=[]
    for entry in entries:
        if not isinstance(entry,dict):raise s.Bad('Некорректная строка.')
        ident=s.parse_id(entry.get('product'))
        if ident in seen or ident not in current:raise s.Bad('Товар отсутствует или выбран повторно.')
        seen.add(ident)
        source=current[ident]
        before=previous.get(ident)
        base=source if update or before is None else before
        # The client cannot supply an artificial baseline or valuation.
        if type(entry.get('expected'))!=int or entry['expected']!=base['expected']:
            raise s.Bad('Расчётный остаток изменился. Обновите учётные остатки и пересчитайте позиции.')
        actual=whole_qty(s,entry.get('actual'))
        if update and before is not None and before['expected']!=base['expected'] and actual is not None:
            raise s.Bad('После изменения учётного остатка внесите фактическое количество заново.')
        rows.append(dict(base,actual=actual))
    now=s.times()
    events=(old['events'] if old else [])+[dict(date=now,action='Обновлены учётные остатки' if update else 'Сохранён черновик')]
    body=s.dump(dict(date=old['date'] if old else now,comment=s.txt(p,'comment',3000),rows=rows,events=events))
    if old:
        ident=old['id']
        c.execute('update inventory_counts set rev=rev+1,body=? where id=?',(body,ident))
    else:
        ident=c.execute('insert into inventory_counts(warehouse,organization,body) values(?,?,?)',
                        (wh,s.settings(c)['organization'],body)).lastrowid
    return get(s,c,ident)

def transition(s,c,p,reverse=False):
    old=get(s,c,s.parse_id(p.get('id')))
    check_rev(s,old,p)
    if old['state']!=('applied' if reverse else 'draft'):
        raise s.Bad('Эту операцию нельзя повторить.')
    if any(x['actual'] is None for x in old['rows']):raise s.Bad('Заполните все фактические остатки.')
    if not reverse:
        physical=s.stock(c)
        if any(physical.get((old['warehouse'],x['product']),0)!=x['expected'] for x in old['rows']):
            raise s.Bad('Остатки на складе изменились. Обновите учётные остатки и пересчитайте товары.')
    phase='reverse' if reverse else 'apply'
    difference=lambda x:(x['actual']-x['expected'])*(-1 if reverse else 1)
    # Both moves share one immediate transaction. A shortage cannot leave a partial receipt.
    for kind,sign in (('receipt',1),('writeoff',-1)):
        positions=[dict(product=x['product'],qty=str(Decimal(abs(difference(x)))/1000),
                        price=str(Decimal(x['price'])/100),discount=0)
                   for x in old['rows'] if difference(x)*sign>0]
        if not positions:continue
        d=s.make(c,dict(kind=kind,warehouse=old['warehouse'],organization=old['organization'],
                        posted=True,status='new',items=positions,
                        comment=('Сторно · ' if reverse else '')+'Инвентаризация № '+f"{old['id']:05}"))
        c.execute('insert into inventory_movements values(?,?,?)',(d['id'],old['id'],phase))
        s.workflow.history(c,d['id'],'Связано с инвентаризацией № '+f"{old['id']:05}")
    state='reversed' if reverse else 'applied'
    body=s.dump(dict(date=old['date'],comment=old['comment'],rows=old['rows'],
                     events=old['events']+[dict(date=s.times(),action='Созданы обратные движения' if reverse else 'Проведены расхождения')]))
    c.execute('update inventory_counts set body=?,state=?,rev=rev+1 where id=?',(body,state,old['id']))
    return get(s,c,old['id'])

def export(s,count):
    rows,merges,row=sheet_builder()
    row(28,[('A','Инвентаризация № '+f"{count['id']:05}",2,'H')])
    row(23,[('A','Дата '+count['date'].replace('T',' '),0,'H')])
    row(23,[('A','Организация: '+count['organization']+' · Склад: '+count['warehouse'],0,'H')])
    state={'draft':'Черновик','applied':'Проведена','reversed':'Сторнирована'}[count['state']]
    row(22,[('A',state,1,'H')])
    row(24,[('A',count['comment'] or '',0,'H')])
    row(28,[(col,title,3,None) for col,title in zip('ABCDEFGH',('№','Товар','Артикул','Ед.','Учёт','Факт','Разница','Цена, ₽'))])
    def q(v):return Decimal(v)/1000 if v is not None else ''
    for i,x in enumerate(count['rows'],1):
        diff=None if x['actual'] is None else x['actual']-x['expected']
        row(max(24,min(120,14*(1+len(x['name'])//35))),[('A',i,4,None),('B',x['name'],5,None),
            ('C',x['sku'],5,None),('D',x['unit'],4,None),('E',q(x['expected']),7,None),('F',q(x['actual']),7,None),
            ('G',q(diff),7,None),('H',Decimal(x['price'])/100,6,None)])
    return styled_workbook(rows,merges,(6,36,16,8,14,14,14,16),6,'Инвентаризация',s.workbook,True,'H')
