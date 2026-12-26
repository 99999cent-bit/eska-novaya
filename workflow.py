"""Operations share the caller's SQLite transaction. Amounts in kopecks, quantities in thousandths."""
import datetime as dt
import json
import print_styles
from decimal import Decimal, ROUND_HALF_UP
from order_print import sheet_builder, styled_workbook, amount_in_words, column_number
from invoice_print import describe
from vat import printable_totals, printable_line

SCHEMA="""
create table if not exists deals(
 id integer primary key, source integer unique not null references docs(id),
 number text not null collate nocase unique, body text not null, rev integer not null default 1);
create table if not exists tasks(
 id integer primary key, doc integer not null references docs(id), title text not null,
 due text not null, owner text not null, done integer not null default 0, rev integer not null default 1);
create table if not exists history(
 id integer primary key, doc integer not null references docs(id), stamp text not null, action text not null);
"""

def history(c,doc,action):
    c.execute('insert into history(doc,stamp,action) values(?,?,?)',(doc,dt.datetime.now().isoformat(timespec='minutes'),action))

def task(s,c,p):
    d=s.get(c,s.parse_id(p.get('doc')))
    if p.get('id'):
        done=p.get('done')
        if type(done)!=bool:raise s.Bad('Не указан статус задачи.')
        t=c.execute('select * from tasks where id=? and doc=? and rev=?',(s.parse_id(p['id']),d['id'],s.parse_id(p.get('rev')))).fetchone()
        if not t:raise s.Bad('Задача уже изменена. Обновите список.')
        c.execute('update tasks set done=?,rev=rev+1 where id=?',(done,t['id']))
        history(c,d['id'],('Выполнена' if done else 'Возобновлена')+' задача «'+t['title']+'»')
        return dict(id=t['id'])
    title=s.txt(p,'title',300)
    due=s.valid_date(s.txt(p,'due'))
    if not title or not due:raise s.Bad('Заполните задачу и срок.')
    rid=c.execute('insert into tasks(doc,title,due,owner) values(?,?,?,?)',(d['id'],title,due,s.txt(p,'owner'))).lastrowid
    history(c,d['id'],'Добавлена задача «'+title+'»')
    return dict(id=rid)

def deal(s,c,p):
    source=s.get(c,s.parse_id(p.get('source')))
    if source['kind'] not in ('order','invoice') or source['status']=='cancel':raise s.Bad('Выберите действующий заказ или счёт.')
    old=c.execute('select * from deals where source=?',(source['id'],)).fetchone()
    if old and (old['id']!=p.get('id') or old['rev']!=p.get('rev')) or not old and p.get('id'):
        raise s.Bad('Договор уже изменён. Обновите данные.')
    if source['rev']!=p.get('source_rev'):raise s.Bad('Основание изменено. Откройте его заново.')
    raw=p.get('days')
    if not str(raw).isascii() or not str(raw).isdigit() or len(str(raw))>4 or not 1<=int(raw)<=3650:raise s.Bad('Срок поставки от 1 до 3650 дней.')
    unit=s.txt(p,'unit')
    if unit not in ('work','calendar'):raise s.Bad('Выберите рабочие или календарные дни.')
    date=s.valid_date(s.txt(p,'date'))
    if not date:raise s.Bad('Укажите дату договора.')
    number=s.txt(p,'number',80)
    if not number and old:number=old['number']
    while not number:
        c.execute("insert into seq values('contract',1) on conflict(kind) do update set n=n+1")
        candidate='Д-%05d'%c.execute("select n from seq where kind='contract'").fetchone()[0]
        if not c.execute('select 1 from deals where number=?',(candidate,)).fetchone():number=candidate
    if c.execute('select 1 from deals where number=? and source<>?',(number,source['id'])).fetchone():raise s.Bad('Номер договора уже используется.')
    snap=json.loads(old['body'])['snapshot'] if old else dict(doc=source,parties=source.get('invoice_snapshot') or s.invoice_snapshot(c,source),label=s.TITLES[source['kind']])
    body=s.dump(dict(date=date,days=int(raw),unit=unit,terms=s.txt(p,'terms',3000),snapshot=snap))
    if old:
        c.execute('update deals set number=?,body=?,rev=rev+1 where id=?',(number,body,old['id']))
    else:c.execute('insert into deals(source,number,body) values(?,?,?)',(source['id'],number,body))
    history(c,source['id'],('Изменён' if old else 'Создан')+' договор № '+number)
    return s.decoded(c.execute('select * from deals where source=?',(source['id'],)).fetchone())

def deals(s,c):
    out=[]
    for r in c.execute('select * from deals order by id desc'):
        d=s.decoded(r)
        doc=d.pop('snapshot')['doc']
        out.append(dict(d,client=doc['client'],organization=doc['organization'],total=doc['total']))
    return out

def contract_book(s,c,source):
    from textwrap import wrap
    r=c.execute('select * from deals where source=?',(source,)).fetchone()
    if not r:raise s.Bad('Договор не найден.')
    v=s.decoded(r)
    snap=v['snapshot']
    d=snap['doc']
    org=snap['parties']['org']
    buyer=snap['parties']['payer']
    rows,merges,row=sheet_builder()
    fmt=lambda date: '.'.join(reversed(date[:10].split('-')))
    def paragraph(t,style=0):
        for line in t.splitlines():
            for chunk in wrap(line,88) or ['']:row(24,[('A',chunk,style,'J')])
    paragraph('Договор поставки № '+v['number']+' от '+fmt(v['date']),2)
    paragraph('Проект для согласования   •   '+snap['label']+' № %05d от '%d['num']+fmt(d['date']),10)
    paragraph('Поставщик — '+describe(dict(org,name=d['organization'])))
    paragraph('Покупатель — '+describe(buyer))
    paragraph('1. Предмет и стоимость поставки',1)
    hdr=len(rows)+1
    row(28,[('A','№',3,None),('B','Наименование и условия',3,'F'),('G','Ед.',3,None),('H','Кол-во',3,None),('I','Цена, ₽',3,None),('J','Сумма, ₽',3,None)])
    for i,x in enumerate(d['items'],1):
        rate=printable_line(d,x)[1]
        name=x['name']+(' · скидка %g%%'%(x['discount']/100) if x['discount'] else '')+(' · '+('НДС ' if rate!='Без НДС' else '')+rate if rate else '')
        row(18+15*len(wrap(name,36)),[('A',i,4,None),('B',name,5,'F'),('G',x['unit'],4,None),('H',Decimal(x['qty'])/1000,7,None),('I',Decimal(x['price'])/100,6,None),('J',Decimal(x['total'])/100,6,None)])
    row(24,[('A','Итого, ₽',9,'I'),('J',Decimal(d['total'])/100,8,None)])
    _,tax,caption=printable_totals(d)
    if tax is not None:row(20,[('A',caption,9,'I'),('J',Decimal(tax)/100,8,None)])
    else:paragraph('Режим НДС требует уточнения.')
    paragraph(amount_in_words(d['total']),1)
    paragraph('2. Поставка и расчёты',1)
    paragraph('Срок поставки в '+('рабочих' if v['unit']=='work' else 'календарных')+' днях — '+str(v['days'])+'.')
    paragraph('Адрес доставки — '+(d['address'] or '____________________________'))
    paragraph(v['terms'] or 'Порядок оплаты и начало срока поставки подлежат согласованию.')
    paragraph('3. Реквизиты и подписи сторон',1)
    for title,party in [('Поставщик',dict(org,name=d['organization'])),('Покупатель',buyer)]:
        paragraph(title+' — '+describe(party))
        bank=', '.join(prefix+party[k] for k,prefix in [('bank_account','р/с '),('bank_name',''),('bank_bik','БИК '),('bank_corr','к/с ')] if party.get(k))
        if bank:paragraph(bank)
    row(38,[('A','Поставщик  __________________',1,'E'),('F','Покупатель  __________________',1,'J')])
    return styled_workbook(rows,merges,(5,8,12,10,8,8,7,10,14,16),hdr,'Договор',s.workbook)

ORDER_MARKS={'printed':'Напечатано','sent':'Отправлено'}

def catalog_price_proposal(s,c,p):
    """Derive sale-price candidates from a saved document, never from client amounts."""
    doc=s.get(c,s.parse_id(p.get('id')))
    if doc['kind'] not in ('order','invoice','shipment') or doc['status']=='cancel':
        raise s.Bad('Выберите действующий документ продажи.')
    if type(p.get('rev')) is not int or p['rev']!=doc['rev']:
        raise s.Bad('Документ изменился. Откройте его заново.')
    prices={}
    for line in doc['items']:
        prices.setdefault(line['product'],set()).add(line['price'])
    result=[]
    for product,amounts in prices.items():
        card=c.execute('select name,sku,price from catalog where id=?',(product,)).fetchone()
        proposed=min(amounts) if len(amounts)==1 else None
        issue='Позиция отсутствует в справочнике.' if not card else (
            'В документе разные цены за единицу.' if proposed is None else '')
        result.append(dict(product=product,name=card['name'] if card else 'Позиция № '+str(product),
                           sku=card['sku'] if card else '',current=card['price'] if card else None,
                           proposed=proposed,issue=issue))
    return dict(id=doc['id'],rev=doc['rev'],rows=result)

def save_catalog_prices(s,c,p):
    if p.get('confirm') is not True:raise s.Bad('Подтвердите обновление цен продажи в справочнике.')
    proposal=catalog_price_proposal(s,c,p)
    candidates={row['product']:row for row in proposal['rows']}
    selected=p.get('rows')
    if not isinstance(selected,list) or not 1<=len(selected)<=500:
        raise s.Bad('Выберите позиции для обновления.')
    changes={}
    for entry in selected:
        if not isinstance(entry,dict):raise s.Bad('Проверьте выбранные позиции.')
        product=s.parse_id(entry.get('product'))
        row=candidates.get(product)
        if not row or row['issue'] or product in changes:
            raise s.Bad('Позиция недоступна для обновления или выбрана повторно.')
        if type(entry.get('expected')) is not int or entry['expected']!=row['current']:
            raise s.Bad('Цена в справочнике изменилась. Откройте предпросмотр заново.')
        changes[product]=row
    changed=[row for row in changes.values() if row['current']!=row['proposed']]
    c.executemany('update catalog set price=? where id=?',((r['proposed'],r['product']) for r in changed))
    if changed:
        history(c,proposal['id'],'Обновлены цены продажи в справочнике. Позиций: '+str(len(changed)))
    return dict(count=len(changed))

def update_order_marks(s,c,p):
    rows=p.get('rows')
    marks=p.get('marks')
    if not isinstance(rows,list) or not 1<=len(rows)<=500:
        raise s.Bad('Выберите от 1 до 500 заказов.')
    if not isinstance(marks,dict) or not marks or any(k not in ORDER_MARKS or type(v) is not bool for k,v in marks.items()):
        raise s.Bad('Укажите допустимую отметку заказа.')
    selected={}
    for row in rows:
        if not isinstance(row,dict):raise s.Bad('Ошибка выбора.')
        d=s.get(c,s.parse_id(row.get('id')))
        if d['kind']!='order' or type(row.get('rev')) is not int or row['rev']!=d['rev'] or d['id'] in selected:
            raise s.Bad('Список изменился или содержит повторы. Обновите журнал.')
        selected[d['id']]=d
    changed=0
    for ident,d in selected.items():
        updates={key:value for key,value in marks.items() if d.get(key,False)!=value}
        if not updates:continue
        args=tuple(part for k,v in updates.items() for part in ('$.'+k,s.dump(v)))
        slots=','.join('?,json(?)' for _ in updates)
        c.execute('update docs set body=json_set(body,'+slots+'),rev=rev+1 where id=?',(*args,ident))
        for key,value in updates.items():
            history(c,ident,'Ручная отметка «'+ORDER_MARKS[key]+'» '+('установлена' if value else 'снята'))
        changed+=1
    return {'count':changed}

def update_orders(s,c,p):
    records=p.get('rows')
    if not isinstance(records,list) or not 1<=len(records)<=500:raise s.Bad('Выберите от 1 до 500 заказов.')
    status=s.txt(p,'status')
    if status and status not in s.STATUS:raise s.Bad('Проверьте статус.')
    if not status and 'due' not in p:raise s.Bad('Выберите действие.')
    for entry in records:
        if not isinstance(entry,dict):raise s.Bad('Ошибка выбора.')
        d=s.get(c,s.parse_id(entry.get('id')))
        if d['kind']!='order' or d['rev']!=entry.get('rev'):raise s.Bad('Заказ изменён. Обновите список.')
        if status:
            if status=='cancel' and (len(s.descendants(c,d['id']))>1 or c.execute('select 1 from deals where source=?',(d['id'],)).fetchone()):raise s.Bad('Нельзя отменить заказ со связанными документами.')
            d['status']=status
        if 'due' in p:d['due']=s.valid_date(s.txt(p,'due'))
        c.execute('update docs set body=json_set(body,\'$.status\',?,\'$.due\',?),rev=rev+1 where id=?',(d['status'],d['due'],d['id']))
        history(c,d['id'],'Изменён статус заказа' if status else 'Изменена плановая дата отгрузки')
    return {'count':len(records)}

def waybill_pages(page,widths,ns,formats=None,visual=None):
    """Keep row and column spans, including blank space occupied by prior rows."""
    breaks={int(el.get('id')) for el in page.iter(ns+'brk')}
    spans={}
    for cell in page.iter(ns+'mergeCell'):
        start,end=cell.get('ref').split(':')
        spans[start]=(column_number(end)-column_number(start)+1,
                      int(end.lstrip('ABCDEFGHIJKLMNOPQRSTUVWXYZ'))-int(start.lstrip('ABCDEFGHIJKLMNOPQRSTUVWXYZ'))+1)
    pages=[[]]
    covered={}
    for row in page.iter(ns+'row'):
        n=int(row.get('r'))
        by_col={column_number(c.get('r')):c for c in row}
        cells=[]
        col=1
        while col<=len(widths):
            if covered.get(col,0)>=n:
                col+=1
                continue
            cell=by_col.get(col)
            if cell is None:
                first=col
                while col<=len(widths) and col not in by_col and covered.get(col,0)<n:col+=1
                cells.append([0,col-first,'',1])
                continue
            span,down=spans.get(cell.get('r'),(1,1))
            if down>1:
                for j in range(col,col+span):covered[j]=n+down-1
            style=int(cell.get('s','0'))
            if formats is None:kind='money' if style in (6,8) else 'number'
            else:style,kind=formats[style]
            value=cell.findtext(ns+'v')
            if visual is not None and value is not None and visual[style]['horizontal']=='general':
                align='center' if cell.get('t')=='b' else 'right'
                # Preserve the four-element cell protocol; give only general
                # numeric/boolean cells an explicit style variant.
                variant=style+(1000000 if align=='right' else 2000000)
                visual.setdefault(variant,dict(visual[style],horizontal=align))
                style=variant
            if value is None:value=''.join(v.text or '' for v in cell.iter(ns+'t'))
            elif cell.get('t')=='b':value='ИСТИНА' if value=='1' else 'ЛОЖЬ'
            elif formats is not None:value=print_styles.format_number(value,kind)
            elif kind=='money':
                value=str(Decimal(value).quantize(Decimal('.01'),rounding=ROUND_HALF_UP)).replace('.',',')
            else:value=value.replace('.',',')
            cells.append([style,span,value,down])
            col+=span
        pages[-1].append([float(row.get('ht')),cells])
        if n in breaks:pages.append([])
    return dict(pages=pages,widths=[round(w*100/sum(widths),4) for w in widths],
                landscape=page.find(ns+'pageSetup').get('orientation')=='landscape')

def print_grid(data,custom=False,images=False):
    """Read our own styled XLSX to keep browser print and export on the same data."""
    from io import BytesIO
    from zipfile import ZipFile
    from xml.etree import ElementTree as tree
    ns='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
    formats=None
    with ZipFile(BytesIO(data)) as z:
        page=tree.fromstring(z.read('xl/worksheets/sheet1.xml'))
        widths=[float(n.get('width')) for n in page.iter(ns+'col')]
        if custom:
            styles=tree.fromstring(z.read('xl/styles.xml'))
            formats,visual=print_styles.visual_styles(styles)
            grid=waybill_pages(page,widths,ns,formats,visual)
            used={cell[0] for rows in grid['pages'] for _,cells in rows for cell in cells}
            grid['styles']={i:visual[i] for i in used}
            # Excel width units depend on the default font; estimate with
            # seven CSS pixels per digit, then shrink to the A4 content area.
            grid['widthPt']=round(sum(widths)*7*.75,4)
            pm=page.find(ns+'pageMargins')
            defaults={'left':.30,'right':.30,'top':.40,'bottom':.40}
            grid['margins']={key:print_styles.number(pm.get(key) if pm is not None else None,default,0,10)
                             for key,default in defaults.items()}
            book=tree.fromstring(z.read('xl/workbook.xml'))
            for field in book.iter(ns+'definedName'):
                if field.get('name')=='_xlnm.Print_Titles':
                    grid['titles']=[int(n.strip('$')) for n in field.text.split('!')[-1].split(':')]
            if images or 'xl/drawings/drawing1.xml' in z.namelist():
                from invoice_art import grid_images
                grid['images']=grid_images(z)
            return grid
    if len(widths)>26:return waybill_pages(page,widths,ns,formats)
    def col(ref):
        return ord(ref[0])-65
    spans={}
    for m in page.iter(ns+'mergeCell'):
        a,b=m.get('ref').split(':')
        spans[a]=col(b)-col(a)+1
    rows=[]
    for row in page.iter(ns+'row'):
        cells=[]
        offset=0
        for cell in row:
            ref=cell.get('r')
            start=col(ref)
            if start<offset:continue  # styled empty cells covered by a merge
            if start>offset:cells.append([0,start-offset,''])
            style=int(cell.get('s','0'))
            value=cell.findtext(ns+'v')
            if value is None:value=''.join(v.text or '' for v in cell.iter(ns+'t'))
            elif cell.get('t')=='b':value='ИСТИНА' if value=='1' else 'ЛОЖЬ'
            elif style in (6,8):value=f'{Decimal(value):,.2f}'.replace(',',' ').replace('.',',')
            elif style==7:value=format(Decimal(value),'f').replace('.',',')
            span=spans.get(ref,1)
            if style==16 and len(widths) in (8,9):span=3  # include space before recipient signature
            cells.append([style,span,value])
            offset=start+span
        rows.append(cells)
    return dict(rows=rows,widths=[round(x*100/sum(widths),2) for x in widths],
                landscape=page.find(ns+'pageSetup').get('orientation')=='landscape')
