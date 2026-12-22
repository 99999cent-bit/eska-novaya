"""Export the selected rows of a sales journal in the visible order."""
from decimal import Decimal
from order_print import sheet_builder,styled_workbook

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

def report(s,c,p):
    kind=s.txt(p,'kind')
    requested=p.get('rows')
    if kind not in REPORTS or not isinstance(requested,list) or not requested:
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
    title,widths,keys=REPORTS[kind]
    cols=[chr(65+i) for i in range(len(widths)-len(keys),len(widths))]
    start,end=cols[0],cols[-1]
    rows,merges,row=sheet_builder()
    row(26,[(start,title,2,end)])
    row(20,[(start,'Отчёт создан '+s.times().replace('T',' ')+' · Документов '+str(len(selected)),0,end)])
    hdr=len(rows)+1
    row(32,[(col,'Номер' if kind=='return' and key=='num' else LABELS[key],3,None) for col,key in zip(cols,keys)])
    sums={k:0 for k in keys if k in ('total','billed','paid','shipped')}
    for d in selected.values():
        values=dict(d,num=f"{d['num']:05}",posted='Да' if d['posted'] else 'Нет',
                    date='.'.join(reversed(d['date'][:10].split('-')))+' '+d['date'][11:16],
                    client=names.get(d['client'],''),currency='руб.',status=STATUSES.get(d['status'],d['status']))
        for key in sums:
            sums[key]+=values[key]
            values[key]=Decimal(values[key])/100
        def lines(col,key):
            capacity=max(1,int(widths[ord(col)-65]/305))
            return sum(1+len(line)//capacity for line in str(values[key]).split('\n'))
        height=max(32,min(408,15*max(lines(col,key) for col,key in zip(cols,keys))))
        row(height,[(col,values[key],6 if key in sums else 5,None) for col,key in zip(cols,keys)])
    row(24,[(cols[keys.index('total')-1],'Итого:',9,None)]+
        [(cols[keys.index(key)],Decimal(total)/100,8,None) for key,total in sums.items()])
    return styled_workbook(rows,merges,[v/256 for v in widths],hdr,title,s.workbook,True,end)
