"""Previewed XLSX/CSV imports for catalogs and counterparties."""
from base64 import b64decode
from csv import reader as csv_reader
from datetime import datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from io import BytesIO, StringIO
from xml.etree import ElementTree as ET
import json, re, secrets, zipfile
import delivery_address
from vat import RATES

SCHEMA="""
create table if not exists import_batches(
 token text primary key, kind text not null, created text not null, body text not null);
create table if not exists import_history(
 id integer primary key, stamp text not null, kind text not null, file_name text not null,
 created integer not null, updated integer not null, skipped integer not null, errors integer not null);
"""
FIELDS={
 'catalog':(
  ('name','Наименование',('наименование','название','товар')),
  ('sku','Артикул',('артикул','sku')),
  ('code','Код',('код','код товара')),
  ('external_code','Внешний код',('внешний код','external code')),
  ('barcode','Штрихкод',('штрихкод','ean','ean13')),
  ('unit','Единица измерения',('единица измерения','ед. изм.','единица','ед')),
  ('price','Цена продажи',('цена продажи','цена','розничная цена')),
  ('group_path','Группа',('группа','путь группы')),
  ('description','Описание',('описание','комментарий')),
  ('item_type','Тип позиции',('тип позиции','тип','товар или услуга'))),
 'clients':(
  ('name','Наименование',('наименование','название','контрагент')),
  ('code','Код',('код','код контрагента')),
  ('inn','ИНН',('инн',)),('kpp','КПП',('кпп',)),
  ('address','Адрес',('адрес','адрес доставки')),
  ('legal_address','Юридический адрес',('юридический адрес','юр. адрес')),
  ('phone','Телефон',('телефон','мобильный телефон')),
  ('email','Email',('email','e-mail','электронная почта'))),
 'addresses':(
  ('client_code','Код контрагента',('код контрагента',)),
  ('client_name','Контрагент',('контрагент','имя контрагента')),
  ('name','Название адреса',('название адреса',)),
  ('address','Полный адрес',('полный адрес','адрес доставки')),
  ('address_note','Комментарий к доставке',('комментарий к доставке',)),
  ('default','По умолчанию',('по умолчанию',)))+
  tuple((key,label,(label.casefold(),)) for key,label,_,_ in delivery_address.FIELDS),
 'document-lines':(
  ('name','Наименование',('наименование','товар','услуга')),
  ('sku','Артикул',('артикул','sku')),
  ('code','Код',('код','код товара')),
  ('barcode','Штрихкод',('штрихкод','ean')),
  ('qty','Количество',('количество','кол-во')),
  ('price','Цена',('цена','цена продажи','цена, ₽')),
  ('discount','Скидка, %',('скидка','скидка, %')),
  ('vat_rate','НДС',('ндс','ставка ндс')))
}
MATCH={'catalog':('auto','code','name','external_code','barcode','sku'),
       'clients':('auto','code','name','inn'),'addresses':('auto','client_code','client_name'),
       'document-lines':('auto','sku','code','barcode','name')}
NS='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'

def ensure_schema(c):
    c.executescript(SCHEMA)
    additions={
      'catalog':{'code':'text not null default \'\'','external_code':'text not null default \'\'',
                 'barcode':'text not null default \'\'','group_path':'text not null default \'\'',
                 'description':'text not null default \'\'',
                 'item_type':"text not null default 'product'"},
      'clients':{'code':'text not null default \'\'','phone':'text not null default \'\'',
                 'email':'text not null default \'\''}}
    for table,cols in additions.items():
        existing={x[1] for x in c.execute('pragma table_info('+table+')')}
        for name,sql in cols.items():
            if name not in existing:c.execute('alter table '+table+' add column '+name+' '+sql)

def _clean(value):
    if value is None:return ''
    if isinstance(value,Decimal):
        text=format(value,'f')
        return text.rstrip('0').rstrip('.') if '.' in text else text
    return str(value).strip()

def _xlsx(raw):
    with zipfile.ZipFile(BytesIO(raw)) as z:
        names=z.namelist()
        if len(names)>120 or len(names)!=len(set(names)) or sum(x.file_size for x in z.infolist())>8_000_000:
            raise ValueError('Файл Excel слишком сложный или большой.')
        if any(re.search(r'vbaProject|externalLinks|embeddings',n,re.I) for n in names):
            raise ValueError('Макросы, вложения и внешние ссылки не поддерживаются.')
        book=ET.fromstring(z.read('xl/workbook.xml'))
        sheets=list(book.iter(NS+'sheet'))
        if len(sheets)!=1:raise ValueError('Оставьте в файле один лист.')
        shared=[]
        if 'xl/sharedStrings.xml' in names:
            root=ET.fromstring(z.read('xl/sharedStrings.xml'))
            shared=[''.join(t.text or '' for t in x.iter(NS+'t')) for x in root.iter(NS+'si')]
        sheet=ET.fromstring(z.read('xl/worksheets/sheet1.xml'))
        rows=[]
        for row in sheet.iter(NS+'row'):
            values={}
            for cell in row.findall(NS+'c'):
                ref=cell.get('r','')
                m=re.match(r'([A-Z]+)',ref)
                if not m:continue
                col=0
                for ch in m.group(1):col=col*26+ord(ch)-64
                kind=cell.get('t','n');v=cell.findtext(NS+'v')
                if kind=='inlineStr':v=''.join(t.text or '' for t in cell.iter(NS+'t'))
                elif kind=='s' and v is not None:v=shared[int(v)]
                elif kind=='b':v='Да' if v=='1' else 'Нет'
                elif v is not None:
                    try:v=Decimal(v)
                    except InvalidOperation:pass
                values[col-1]=_clean(v)
            if values:
                width=max(values)+1
                rows.append([values.get(i,'') for i in range(width)])
            if len(rows)>2001:raise ValueError('В одном импорте допускается не более 2000 строк данных.')
        return rows

def _csv(raw):
    text=None
    for encoding in ('utf-8-sig','cp1251'):
        try:text=raw.decode(encoding);break
        except UnicodeDecodeError:pass
    if text is None:raise ValueError('Сохраните CSV в UTF-8 или Windows-1251.')
    dialect=';' if text[:4096].count(';')>=text[:4096].count(',') else ','
    rows=[[_clean(x) for x in row] for row in csv_reader(StringIO(text),delimiter=dialect)]
    if len(rows)>2001:raise ValueError('В одном импорте допускается не более 2000 строк данных.')
    return rows

def _parse(raw,name):
    if len(raw)>700_000:raise ValueError('Размер файла превышает 700 КБ.')
    rows=_csv(raw) if name.lower().endswith('.csv') else _xlsx(raw)
    rows=[r for r in rows if any(x.strip() for x in r)]
    if len(rows)<2:raise ValueError('Добавьте строку заголовков и хотя бы одну строку данных.')
    width=max(map(len,rows));rows=[r+['']*(width-len(r)) for r in rows]
    return rows[0],rows[1:]

def _mapping(kind,headers):
    found={}
    for index,title in enumerate(headers):
        key=' '.join(title.lower().replace('_',' ').split())
        for field,_,aliases in FIELDS[kind]:
            if key in aliases and field not in found:found[field]=index
    return found

def example(s,kind):
    if kind not in FIELDS:raise s.Bad('Неизвестный вид справочника.')
    headers=[x[1] for x in FIELDS[kind]]
    if kind=='document-lines':
        return s.workbook([headers,['Учебный товар','ДЕМО-1','','','1.25','350.00','5','20%']])
    if kind=='addresses':
        sample=dict(client_code='К-00001',client_name='Демо покупатель',name='Пункт выдачи',
                    default='Да',postal_code='001234',city='Учебный город',street='Учебная улица')
        return s.workbook([headers,[sample.get(key,'') for key,_,_ in FIELDS[kind]]])
    values=(['Бумага A4','A4-001','00001','EXT-001','4600000000000','уп','450.00','Канцелярия','Демонстрационная строка','Товар']
            if kind=='catalog' else ['ООО «Демо»','К-00001','0000000000','000000000','Тестовый адрес','Тестовый юридический адрес','+7 000 000-00-00','demo@example.invalid'])
    return s.workbook([headers,values])

def export(s,c,kind):
    if kind=='catalog':
        headers=[x[1] for x in FIELDS[kind]]
        rows=[[Decimal(x[k])/100 if k=='price' else {'product':'Товар','service':'Услуга'}.get(x[k],x[k]) if k=='item_type' else x[k]
               for k,_,_ in FIELDS[kind]] for x in map(dict,c.execute('select * from catalog order by name,id'))]
    elif kind=='clients':
        headers=[x[1] for x in FIELDS[kind]]
        rows=[]
        for x in c.execute('select id from clients order by name,id'):
            r=s.client_record(c,x[0]);rows.append([r.get(k,'') for k,_,_ in FIELDS[kind]])
    elif kind=='addresses':
        headers=[x[1] for x in FIELDS[kind]]
        books=delivery_address.books(c)
        rows=[]
        for client in c.execute('select id,name,code from clients order by name,id'):
            for entry in books.get(client['id'],{}).get('rows',[]):
                record=dict(entry,client_code=client['code'],client_name=client['name'],
                            address=entry['address_text'],default='Да' if entry['default'] else 'Нет')
                record.update(entry.get('delivery_address',{}))
                rows.append([record.get(key,'') for key,_,_ in FIELDS[kind]])
    else:raise s.Bad('Неизвестный вид справочника.')
    return s.workbook([headers,*rows])

def preview(s,c,p):
    kind=s.txt(p,'kind',20);name=s.txt(p,'name',180)
    if kind not in FIELDS or not name.lower().endswith(('.xlsx','.csv')):raise s.Bad('Выберите XLSX или CSV для нужного справочника.')
    try:raw=b64decode(p.get('file',''),validate=True);headers,rows=_parse(raw,name)
    except ValueError as ex:raise s.Bad(str(ex))
    except Exception:raise s.Bad('Не удалось прочитать файл. Используйте XLSX без макросов или CSV.')
    token=secrets.token_urlsafe(24)
    body=json.dumps({'headers':headers,'rows':rows},ensure_ascii=False,separators=(',',':'))
    c.execute("delete from import_batches where created<datetime('now','-2 hours')")
    c.execute('insert into import_batches values(?,?,?,?)',(token,kind,datetime.utcnow().isoformat(timespec='seconds'),body))
    mapping=_mapping(kind,headers)
    return {'token':token,'kind':kind,'headers':headers,'rows':len(rows),'sample':rows[:8],
            'mapping':mapping,'fields':[[x[0],x[1]] for x in FIELDS[kind]],'match':list(MATCH[kind])}

def _number(s,value):
    try:
        n=Decimal(value.replace(' ','').replace(',','.'))
        if not n.is_finite() or n<0 or n>10**11:raise ValueError
        return int((n*100).quantize(1,rounding=ROUND_HALF_UP))
    except (InvalidOperation,ValueError):raise s.Bad('Цена должна быть неотрицательным числом.')

def apply_addresses(s,c,rows,clean,match,duplicates,update_only):
    clients={'client_code':{},'client_name':{}}
    for client in c.execute('select id,name,code from clients'):
        for key,column in (('client_code','code'),('client_name','name')):
            value=client[column].strip().casefold()
            if value:clients[key].setdefault(value,[]).append(client['id'])
    selected={}
    skipped=0
    for number,row in enumerate(rows,2):
        mapped={key:row[index] for key,index in clean.items()}
        key=('client_code' if mapped.get('client_code') else 'client_name') if match=='auto' else match
        ids=clients[key].get(mapped.get(key,'').casefold(),[])
        name=mapped['name']
        if len(ids)!=1 or not name:
            raise s.Bad(f'Строка {number}. Укажите существующего однозначного контрагента и название адреса.')
        ident=(ids[0],name.casefold())
        if ident in selected:
            if duplicates=='reject':raise s.Bad(f'Строка {number}. Адрес этого контрагента повторяется.')
            skipped+=1
            if duplicates=='first':continue
        selected[ident]=(number,mapped)
    books=delivery_address.books(c)
    edited={}
    defaults={}
    created=updated=0
    for (client,key),(number,mapped) in selected.items():
        existing=books.get(client,{'rev':0,'rows':[]})
        book=edited.get(client)
        if book is None:
            book={r['name'].casefold():dict(r,address=r['address_text']) for r in existing['rows']}
        current=book.get(key)
        if not current and update_only:
            skipped+=1
            continue
        row=dict(current or {'default':False})
        row.update({field:mapped[field] for field in ('name','address','address_note') if field in mapped})
        row['delivery_address']=dict(row.get('delivery_address',{}))|{
            field:mapped[field] for field,_,_,_ in delivery_address.FIELDS if field in mapped}
        flag=mapped.get('default','').casefold()
        if flag not in ('','да','нет','1','0','true','false'):
            raise s.Bad(f'Строка {number}. В колонке «По умолчанию» укажите «Да» или «Нет».')
        if flag:
            row['default']=flag in ('да','1','true')
            if row['default']:
                if client in defaults:raise s.Bad(f'Строка {number}. У контрагента два основных адреса.')
                defaults[client]=key
        book[key]=row
        edited[client]=book
        if current:updated+=1
        else:created+=1
    for client,book in edited.items():
        if client in defaults:
            for key,row in book.items():row['default']=key==defaults[client]
        delivery_address.save_book(s,c,dict(client=client,rev=books.get(client,{}).get('rev',0),rows=list(book.values())))
    return created,updated,skipped


def finish(c,s,p,kind,token,created,updated,skipped):
    c.execute('insert into import_history(stamp,kind,file_name,created,updated,skipped,errors) values(?,?,?,?,?,?,?)',
              (datetime.now().isoformat(timespec='minutes'),kind,s.txt(p,'name',180),created,updated,skipped,0))
    c.execute('delete from import_batches where token=?',(token,))
    return {'created':created,'updated':updated,'skipped':skipped,'errors':0}


def prepare_document_lines(s,c,rows,clean,match,basis=None):
    fields=MATCH['document-lines'][1:] if match=='auto' else (match,)
    if 'qty' not in clean or not set(clean).intersection(fields):
        raise s.Bad('Сопоставьте количество и поле поиска товара.')
    if len(rows)>500:
        raise s.Bad('В документе может быть не более 500 строк.')
    products={key:{} for key in fields}
    for product in c.execute('select id,name,sku,code,barcode,price from catalog'):
        for key in fields:
            value=product[key].strip().casefold()
            if value:products[key].setdefault(value,[]).append(product)

    def decimal(value,scale,limit,minimum=0):
        text=value.replace(',','.')
        if not re.fullmatch(r'[0-9]{1,14}(?:\.[0-9]{1,'+str(scale)+'})?',text):
            raise s.Bad('Проверьте количество, цену и скидку.')
        number=Decimal(text)
        if not minimum<=number<=limit:
            raise s.Bad('Количество, цена или скидка вне допустимого диапазона.')
        return format(number,'f')

    result=[]
    by_product={}
    if basis:
        for line in basis['items']:
            by_product.setdefault(line['product'],set()).add(s.commercial_terms(line))
    for number,row in enumerate(rows,2):
        data={key:row[index] for key,index in clean.items()}
        key=next((key for key in fields if data.get(key)),None)
        matches=products[key].get(data[key].casefold(),[]) if key else []
        if len(matches)!=1:
            raise s.Bad(f'Строка {number}. Укажите однозначный товар или услугу из справочника.')
        product=matches[0]
        try:
            amount=decimal(data['qty'],3,100000000,Decimal('0.001'))
            price=decimal(data['price'],2,1000000000) if data.get('price') else format(Decimal(product['price'])/100,'f')
            discount=decimal(data.get('discount') or '0',2,100)
            rate=data.get('vat_rate','').removesuffix('%').strip().casefold()
            rate='without' if rate=='без ндс' else rate
            if rate and rate not in RATES:raise s.Bad('Неизвестная ставка НДС.')
            if basis:
                options=[(p,d,v) for p,d,v in by_product.get(product['id'],set())
                         if (not data.get('price') or Decimal(price)*100==p)
                         and (not data.get('discount') or Decimal(discount)*100==d)
                         and (not rate or rate==v)]
                if len(options)!=1:
                    raise s.Bad('Укажите цену, скидку и НДС из одной строки основания. Товар должен быть в основании.')
                p,d,rate=options[0]
                price,discount=(format(Decimal(n)/100,'f') for n in (p,d))
        except s.Bad as ex:
            raise s.Bad(f'Строка {number}. {ex}') from ex
        result.append(dict(product=product['id'],qty=amount,price=price,discount=discount,vat_rate=rate))
    if basis:
        normalized=[dict(row,qty=s.positive(row['qty'],1000),price=s.positive(row['price'],100),
                         discount=s.positive(row['discount'],100)) for row in result]
        s.shipment_quantity_limits(c,basis,normalized)
        s.check_terms_quantity(c,basis,'shipment',normalized)
    return result


def apply(s,c,p):
    token=s.txt(p,'token',80);batch=c.execute('select * from import_batches where token=?',(token,)).fetchone()
    if not batch:raise s.Bad('Предпросмотр устарел. Загрузите файл заново.')
    kind=batch['kind'];data=json.loads(batch['body']);headers,rows=data['headers'],data['rows']
    mapping=p.get('mapping');match=s.txt(p,'match',30);duplicates=s.txt(p,'duplicates',20)
    if not isinstance(mapping,dict) or match not in MATCH[kind] or duplicates not in ('reject','first','last'):
        raise s.Bad('Проверьте настройки сопоставления.')
    allowed={x[0] for x in FIELDS[kind]};clean={}
    for field,index in mapping.items():
        if field not in allowed or isinstance(index,bool) or not str(index).isdigit() or int(index)>=len(headers):raise s.Bad('Проверьте соответствие колонок.')
        clean[field]=int(index)
    if len(set(clean.values()))!=len(clean):raise s.Bad('Одна колонка файла не может заполнять несколько полей.')
    if kind=='document-lines':
        basis=None
        if 'shipment_basis' in p:
            basis=s.get(c,s.parse_id(p['shipment_basis']))
            if basis['kind'] not in ('order','invoice') or not basis['posted'] or basis['status']=='cancel':
                raise s.Bad('Выберите действующий проведённый заказ или счёт.')
        prepared=prepare_document_lines(s,c,rows,clean,match,basis)
        c.execute('delete from import_batches where token=?',(token,))
        return {'items':prepared}
    if 'name' not in clean:raise s.Bad('Сопоставьте колонку «Наименование».')
    update_only=p.get('update_only') is True
    if kind=='addresses':
        if not set(clean)&{'client_code','client_name'} or match!='auto' and match not in clean:
            raise s.Bad('Сопоставьте колонку поиска контрагента.')
        return finish(c,s,p,kind,token,*apply_addresses(s,c,rows,clean,match,duplicates,update_only))
    def value(row,key,limit=450):return row[clean[key]].strip()[:limit] if key in clean else ''
    keys=[]
    for row in rows:
        if match=='auto':
            candidates=[value(row,k).casefold() for k in MATCH[kind][1:] if value(row,k)]
            keys.append(candidates[0] if candidates else '')
        else:keys.append(value(row,match).casefold())
    repeats={x for x in keys if x and keys.count(x)>1}
    if repeats and duplicates=='reject':raise s.Bad('В файле повторяются значения поиска. Выберите, какую строку оставить.')
    chosen={}
    order=range(len(rows)) if duplicates!='first' else reversed(range(len(rows)))
    for i in order:
        if keys[i]:chosen[keys[i]]=i
    created=updated=skipped=errors=0;details=[]
    for i,row in enumerate(rows):
        if keys[i] and chosen.get(keys[i])!=i:skipped+=1;details.append([i+2,'Пропущен повтор']);continue
        name=value(row,'name',200)
        if not name:errors+=1;details.append([i+2,'Нет наименования']);continue
        candidates=[]
        fields=MATCH[kind][1:] if match=='auto' else (match,)
        for field in fields:
            val=value(row,field)
            if not val:continue
            column='r.body' if kind=='clients' and field=='inn' else field
            if column=='r.body':
                found=list(c.execute("select c.id from clients c join client_requisites r on r.id=c.id where json_extract(r.body,'$.inn')=?",(val,)))
            else:found=list(c.execute('select id from '+kind+' where lower('+column+')=lower(?)',(val,)))
            candidates.extend(x[0] for x in found)
            if found:break
        candidates=list(dict.fromkeys(candidates))
        if len(candidates)>1:errors+=1;details.append([i+2,'Найдено несколько совпадений']);continue
        ident=candidates[0] if candidates else None
        if not ident and update_only:skipped+=1;details.append([i+2,'Новая запись пропущена']);continue
        try:
            if kind=='catalog':
                previous=dict(c.execute('select * from catalog where id=?',(ident,)).fetchone()) if ident else {}
                vals={k:(value(row,k,3000 if k=='description' else 200) if k in clean else previous.get(k,''))
                      for k in ('sku','code','external_code','barcode','unit','group_path','description')}
                item_type=value(row,'item_type',30).casefold() if 'item_type' in clean else ''
                item_type=item_type or previous.get('item_type','product')
                item_type={'товар':'product','product':'product','услуга':'service','service':'service'}.get(item_type)
                if not item_type:raise s.Bad('Тип позиции: укажите «Товар» или «Услуга».')
                if ident and item_type!=previous['item_type']:
                    raise s.Bad('Тип сохранённой позиции менять нельзя. Создайте отдельную карточку.')
                unit=vals['unit'] or ('усл.' if item_type=='service' else 'шт')
                price=_number(s,value(row,'price')) if 'price' in clean else previous.get('price',0)
                if ident:
                    c.execute('update catalog set name=?,sku=?,code=?,external_code=?,barcode=?,item_type=?,unit=?,price=?,group_path=?,description=? where id=?',
                              (name,vals['sku'],vals['code'],vals['external_code'],vals['barcode'],item_type,unit,price,vals['group_path'],vals['description'],ident));updated+=1
                else:
                    c.execute('insert into catalog(name,sku,code,external_code,barcode,item_type,unit,price,group_path,description) values(?,?,?,?,?,?,?,?,?,?)',
                              (name,vals['sku'],vals['code'],vals['external_code'],vals['barcode'],item_type,unit,price,vals['group_path'],vals['description']));created+=1
            else:
                previous=s.client_record(c,ident) if ident else {}
                vals={k:(value(row,k,450) if k in clean else previous.get(k,''))
                      for k in ('code','address','phone','email','inn','kpp','legal_address')}
                if vals['inn'] and (not vals['inn'].isdigit() or len(vals['inn']) not in (10,12)):raise s.Bad('ИНН: укажите 10 или 12 цифр.')
                if vals['kpp'] and (not vals['kpp'].isdigit() or len(vals['kpp'])!=9):raise s.Bad('КПП: укажите 9 цифр.')
                if ident:
                    c.execute('update clients set name=?,code=?,address=?,phone=?,email=? where id=?',(name,vals['code'],vals['address'],vals['phone'],vals['email'],ident));updated+=1
                else:
                    ident=c.execute('insert into clients(name,code,address,phone,email) values(?,?,?,?,?)',(name,vals['code'],vals['address'],vals['phone'],vals['email'])).lastrowid;created+=1
                saved=c.execute('select body from client_requisites where id=?',(ident,)).fetchone()
                req=json.loads(saved['body']) if saved else {}
                req.update({'inn':vals['inn'],'kpp':vals['kpp'],'legal_address':vals['legal_address']})
                c.execute('insert into client_requisites(id,body) values(?,?) on conflict(id) do update set body=excluded.body',(ident,s.dump(req)))
        except s.Bad as ex:errors+=1;details.append([i+2,str(ex)])
    if errors:raise s.Bad('Импорт не выполнен. Исправьте ошибки: '+ '; '.join('строка '+str(a)+': '+b for a,b in details[:8]))
    return finish(c,s,p,kind,token,created,updated,skipped)
