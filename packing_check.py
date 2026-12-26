"""Verify counted sale goods against a saved revision."""

KINDS=('order','shipment')

SCHEMA="""create table if not exists packing_checks(
 doc integer primary key references docs(id) on delete cascade,
 rev integer not null, checked_at text not null);"""


def checked(c,d):
    row=c.execute('select checked_at from packing_checks where doc=? and rev=?',(d['id'],d['rev'])).fetchone()
    return row['checked_at'] if row else ''


def current(c):
    return dict(c.execute('select p.doc,p.checked_at from packing_checks p join docs d on d.id=p.doc and d.rev=p.rev'))


def options(s,c,d):
    if d['kind'] not in KINDS or d['status']=='cancel':
        raise s.Bad('Выберите действующий заказ или отгрузку.')
    rows={}
    for line in s.stock_items(d['items']):
        product=line['product']
        if product not in rows:
            rows[product]=dict(product=product,name=line['name'],sku=line['sku'],unit=line['unit'],
                               expected=0,barcodes=[])
        row=rows[product]
        row['expected']+=line['qty']
        code=line.get('barcode')
        if code and code not in row['barcodes']:
            row['barcodes'].append(code)
    if not rows:
        raise s.Bad('В документе нет товаров для проверки.')
    return dict(id=d['id'],rev=d['rev'],rows=list(rows.values()),checked_at=checked(c,d))


def confirm(s,c,p):
    d=s.get(c,s.parse_id(p.get('id')))
    if type(p.get('rev')) is not int or p['rev']!=d['rev']:
        raise s.Bad('Документ изменился. Откройте проверку заново.')
    state=options(s,c,d)
    expected={str(row['product']):row['expected'] for row in state['rows']}
    counts=p.get('counts')
    if not isinstance(counts,dict) or counts.keys()!=expected.keys() or any(
        type(count) is not int or count!=expected[key] for key,count in counts.items()
    ):
        raise s.Bad('Фактические количества должны совпадать по всем товарам.')
    if not state['checked_at']:
        stamp=s.times()
        c.execute('insert into packing_checks(doc,rev,checked_at) values(?,?,?) '
                  'on conflict(doc) do update set rev=excluded.rev,checked_at=excluded.checked_at',(d['id'],d['rev'],stamp))
        s.workflow.history(c,d['id'],'Комплектация проверена')
    return s.present(c,d,True)
