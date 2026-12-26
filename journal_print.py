"""Export the selected rows of a sales journal in the visible order."""
from decimal import Decimal
import json
import packing_check
from order_print import sheet_builder,styled_workbook,column_number

SCHEMA="""create table if not exists journal_views(
 kind text primary key,rev integer not null,body text not null);"""
TITLES={'order':'Заказы покупателей','invoice':'Счета покупателям',
        'shipment':'Отгрузки','return':'Возвраты покупателей'}
BASIC={'num':('Номер',105),'date':('Дата и время',152),'customer':('Контрагент',200),
       'organization':('Организация',180),'total':('Сумма',126)}
ORDER={'billed':('Выставлено счетов',165),'paid':('Оплачено',126),'shipped':('Отгружено',126),
       'reserved_qty':('Зарезервировано',160),'due':('План. отгрузка',142)}
END={'state':('Статус',144),'comment':('Комментарий',230)}
MORE={'warehouse':('Склад',160),'posted':('Проведено',132),'project':('Проект',160),
      'channel':('Канал продаж',152),'address':('Адрес доставки',230),'external_code':('Внешний код',140)}
ORDER_MARKS={'printed':('Напечатано',128),'sent':('Отправлено',128)}
PACKING={'packing_checked_at':('Комплектация проверена',175)}

def defaults(kind):
    base={**BASIC,**(ORDER if kind=='order' else {}),**END}
    optional={**MORE,**(ORDER_MARKS if kind=='order' else {}),**(PACKING if kind in packing_check.KINDS else {})}
    return [dict(key=k,title=label,width=w,shown=k in base) for k,(label,w) in {**base,**optional}.items()]

def view(c,kind):
    stored=c.execute('select * from journal_views where kind=?',(kind,)).fetchone()
    base=defaults(kind)
    if stored:
        body=json.loads(stored['body'])
        existing={x['key'] for x in body['columns']}
        body['columns'].extend(x for x in base if x['key'] not in existing)
        return dict(body,rev=stored['rev'],defaults=base)
    return dict(rev=0,size=50,pin='',columns=base,defaults=base)

def save_view(s,c,p):
    kind=s.txt(p,'kind')
    if kind not in TITLES:raise s.Bad('Выберите журнал продаж.')
    old=view(c,kind)
    if old['rev']!=p.get('rev'):raise s.Bad('Настройки изменились. Обновите журнал.')
    known={x['key']:x for x in old['defaults']}
    columns=p.get('columns')
    if not isinstance(columns,list) or len(columns)!=len(known) or p.get('size') not in (25,50,100):
        raise s.Bad('Проверьте список колонок и количество строк.')
    clean=[]
    for column in columns:
        if not isinstance(column,dict):raise s.Bad('Проверьте колонки.')
        key=s.txt(column,'key')
        w=column.get('width')
        if key not in known or type(w)!=int or not 76<=w<=600 or type(column.get('shown'))!=bool:
            raise s.Bad('Выберите разные колонки с шириной от 76 до 600 пикселей.')
        clean.append(dict(known.pop(key),width=w,shown=column['shown']))
    visible=[x['key'] for x in clean if x['shown']]
    pin=s.txt(p,'pin')
    if 'num' not in visible or (pin and visible[0]!=pin):
        raise s.Bad('Оставьте номер документа и закрепляйте первую видимую колонку.')
    body=s.dump(dict(columns=clean,size=int(p['size']),pin=pin))
    c.execute('insert into journal_views values(?,?,?) on conflict(kind) do update set rev=excluded.rev,body=excluded.body',
              (kind,old['rev']+1,body))
    return view(c,kind)

REPORTS={
    'order':('Заказы покупателей', (3766,1316,3254,4022,4022,3254,3254,4242,4498,5083,5376,5888,5485),
             ('num','posted','date','client','organization','total','currency','billed','paid','shipped','status','comment','warehouse')),
    'return':('Возвраты покупателей',(363,3912,1608,3400,3509,3253,4021,4021,4021,3472,4715,3326),
              ('num','posted','date','total','currency','paid','warehouse','client','organization','status','comment'))
}
LABELS=dict(num='№',posted='Пров.',date='Время',client='Контрагент',organization='Организация',
            total='Сумма',currency='Валюта',billed='Выставлено счетов',paid='Оплачено',
            shipped='Отгружено',status='Статус',comment='Комментарий',warehouse='Склад')
STATUSES=dict(new='Новый',confirmed='Подтверждён',assembled='Собран',shipped='Отгружен',
              delivered='Доставлен',returned='Возврат',cancel='Отменён')

def field_name(key):
    key={'client':'customer','status':'state'}.get(key,key)
    captions={**BASIC,**ORDER,**END,**MORE,**ORDER_MARKS,**PACKING,'currency':('Валюта',)}
    names={'date':'ДатаВремя','due':'ПланОтгрузки','billed':'ВыставленоСчетов',
           'channel':'КаналПродаж','address':'АдресДоставки','external_code':'ВнешнийКод',
           'packing_checked_at':'КомплектацияПроверена'}
    return 'Строка.'+names.get(key,captions[key][0])

def schema(kind):
    fields=[x['key'] for x in defaults(kind)]+['currency']
    if kind=='return':fields.append('paid')
    totals=[key for key in fields if key in ('total','paid','shipped','billed','reserved_qty')]
    return dict(title='Список · '+TITLES[kind],keys=fields,totals=totals,
                fixed=['Журнал','Документов','ВремяПечати']+[total_name(k) for k in totals],
                line=['Строка.№']+[field_name(k) for k in fields])

def total_name(key):
    return field_name(key).replace('Строка.', 'Итого.')

SCHEMAS={'list-'+kind:schema(kind) for kind in TITLES}

def standard(kind):
    if kind in REPORTS:
        title,widths,keys=REPORTS[kind]
        labels=['Номер' if kind=='return' and key=='num' else LABELS[key] for key in keys]
    else:
        columns=[x for x in defaults(kind) if x['shown']]
        title=TITLES[kind]
        widths=[round(x['width']*256/7) for x in columns]
        keys=[x['key'] for x in columns]
        labels=[x['title'] for x in columns]
    return title,widths,keys,labels

def basis(base,layout_kind):
    """Match the fixed order and return forms, including the leading gutter."""
    title,widths,keys,labels=standard(layout_kind[5:])
    cols=[chr(65+i) for i in range(len(widths)-len(keys),len(widths))]
    rows,merges,row=sheet_builder()
    row(26,[(cols[0],'{{Журнал}}',2,cols[-1])])
    row(20,[(cols[0],'Отчёт создан {{ВремяПечати}} · Документов {{Документов}}',0,cols[-1])])
    row(32,[(col,label,3,None) for col,label in zip(cols,labels)])
    totals=SCHEMAS[layout_kind]['totals']
    row(32,[(col,'{{'+field_name(k)+'}}',6 if k in totals else 5,None) for col,k in zip(cols,keys)])
    label=keys[keys.index('total')-1] if layout_kind[5:] in REPORTS else 'num'
    row(24,[(col,'Итого:' if k==label else '{{'+total_name(k)+'}}',9 if k==label else 8,None)
            for col,k in zip(cols,keys) if k==label or k in totals])
    return styled_workbook(rows,merges,[v/256 for v in widths],3,title,base,True,cols[-1])

def decimal(key,value):
    return Decimal(value)/(1000 if key=='reserved_qty' else 100)

def line_height(widths,cells):
    lines=1
    for start,value,_,end in cells:
        width=sum(widths[column_number(start)-1:column_number(end or start)])
        capacity=max(1,int(width*256/305))
        count=sum(1+len(line)//capacity for line in str(value).split(chr(10)))
        lines=max(lines,count)
    return min(408,15*lines)

def custom_report(s,c,p,selected,records):
    kind='list-'+p['kind']
    spec=SCHEMAS[kind]
    layout=c.execute('select file from templates where id=? and kind=? and rev=? and active=1',
                     (s.parse_id(p['layout']),kind,s.parse_id(p.get('layoutRev')))).fetchone()
    if not layout:raise s.Bad('Макет списка изменён или скрыт. Обновите журнал.')
    parsed=s.templates.parse(layout['file'],spec)
    if len(selected)*len(parsed[2])>500000:
        raise s.Bad('Слишком большая таблица. Уменьшите выборку или число столбцов.')
    fixed={'Журнал':TITLES[p['kind']],'Документов':len(selected),'ВремяПечати':s.times().replace('T',' ')}
    for k in spec['totals']:
        fixed[total_name(k)]=decimal(k,sum(d[k] for d in selected.values()))
    def fields(i,d):
        v=records(d)
        return {'Строка.№':i,**{field_name(k):decimal(k,v[k]) if k in spec['totals'] else v.get(k,'')
                               for k in spec['keys']}}
    return s.templates.fill(s,parsed,fixed,selected.values(),fields,TITLES[p['kind']],line_height)

def report(s,c,p):
    kind=s.txt(p,'kind')
    requested=p.get('rows')
    custom='viewRev' in p
    template='layout' in p
    if custom and template:raise s.Bad('Выберите один вариант печати.')
    if kind not in (TITLES if custom or template else REPORTS) or not isinstance(requested,list) or not requested:
        raise s.Bad('Выберите строки журнала.')
    docs={d['id']:d for d in s.documents(c)}
    selected={}
    for item in requested:
        if not isinstance(item,dict):raise s.Bad('Некорректная строка журнала.')
        ident=s.parse_id(item.get('id'))
        doc=docs.get(ident)
        if not doc or doc['kind']!=kind or item.get('rev')!=doc['rev'] or ident in selected:
            raise s.Bad('Список изменился или содержит повторы. Обновите журнал.')
        selected[ident]=doc
    names=dict(c.execute('select id,name from clients'))
    for d in docs.values():
        d.update(paid=0,shipped=0,billed=0)
    for d in docs.values():
        metric={'invoice':'billed','payment':'paid','shipment':'shipped'}.get(d['kind'])
        if not metric or not d['posted'] or d['status']=='cancel':continue
        parent=d['parent']
        while parent:
            docs[parent][metric]+=d['total']
            parent=docs[parent]['parent']
    if custom:
        layout=view(c,kind)
        if p['viewRev']!=layout['rev']:raise s.Bad('Вид таблицы изменился. Обновите журнал.')
        columns=[x for x in layout['columns'] if x['shown']]
        title=TITLES[kind]
        widths=[round(x['width']*256/7) for x in columns]
        keys=[x['key'] for x in columns]
        labels=[x['title'] for x in columns]
    else:
        title,widths,keys,labels=standard(kind)
    if kind=='order' and (template or 'reserved_qty' in keys):
        _,reserved=s.warehouse_state(list(docs.values()))
        for d in selected.values():d['reserved_qty']=0
        for (ident,_),qty in reserved.items():
            if ident in selected:selected[ident]['reserved_qty']+=qty
    checked=packing_check.current(c) if kind in packing_check.KINDS else {}
    def records(d):
        values=dict(d,num=f"{d['num']:05}",posted='Да' if d['posted'] else 'Нет',
                    date='.'.join(reversed(d['date'][:10].split('-')))+' '+d['date'][11:16],
                    client=names.get(d['client'],''),currency='руб.',status=STATUSES.get(d['status'],d['status']))
        values.update(customer=values['client'],state=values['status'],
                      due='.'.join(reversed((d.get('due') or '').split('-'))) or '—')
        if kind=='order':
            values.update({key:'Да' if d.get(key) else 'Нет' for key in ORDER_MARKS})
        if kind in packing_check.KINDS:
            values['packing_checked_at']='Да' if checked.get(d['id']) else 'Нет'
        for key in keys:values.setdefault(key,'')
        return values
    if template:return custom_report(s,c,p,selected,records)
    cols=[chr(65+i) for i in range(len(widths)-len(keys),len(widths))]
    start,end=cols[0],cols[-1]
    rows,merges,row=sheet_builder()
    merged=end if end!=start else None
    row(26,[(start,title,2,merged)])
    row(20,[(start,'Отчёт создан '+s.times().replace('T',' ')+' · Документов '+str(len(selected)),0,merged)])
    hdr=len(rows)+1
    row(32,[(col,label,3,None) for col,label in zip(cols,labels)])
    sums={k:0 for k in keys if k in ('total','billed','paid','shipped','reserved_qty')}
    for d in selected.values():
        values=records(d)
        for key in sums:
            sums[key]+=values[key]
            values[key]=decimal(key,values[key])
        cells=[(col,values[key],7 if key=='reserved_qty' else 6 if key in sums else 5,None) for col,key in zip(cols,keys)]
        row(max(32,line_height([v/256 for v in widths],cells)),cells)
    label='num' if custom else keys[keys.index('total')-1]
    row(24,[(col,'Итого:' if k==label else decimal(k,sums[k]),9 if k==label else 7 if k=='reserved_qty' else 8,None)
            for col,k in zip(cols,keys) if k==label or k in sums])
    return styled_workbook(rows,merges,[v/256 for v in widths],hdr,title,s.workbook,True,end)
