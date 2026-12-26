"""Structured, optional delivery addresses stored with sales documents."""
import json

KINDS=('order','invoice','shipment')
SCHEMA="""create table if not exists client_address_book(
 client integer primary key references clients(id) on delete cascade,
 rev integer not null, body text not null);"""
FIELDS=(
    ('postal_code','Индекс',24,'postalCode'),
    ('country','Страна',80,'country.name'),
    ('region','Регион',80,'region.name'),
    ('city','Город',100,'city'),
    ('street','Улица',100,'street'),
    ('house','Дом',35,'house'),
    ('apartment','Квартира или офис',35,'apartment'),
    ('additional','Другое',140,'addInfo'),
)


def saved(s,p,old,basis):
    source=old or basis or {}
    previous=source.get('delivery_address',{})
    freeform=s.txt(p,'address',450) if 'address' in p else source.get('address_text',source.get('address',''))
    if 'delivery_address' not in p and previous and freeform==source['address']:
        # Older clients round-trip the previously rendered full address.
        freeform=source.get('address_text','')
    raw=p.get('delivery_address',previous)
    if not isinstance(raw,dict):
        raise s.Bad('Заполните адрес доставки.')
    parts={}
    for key,label,limit,_ in FIELDS:
        value=raw.get(key,'')
        if not isinstance(value,str) or len(value.strip())>limit or any(ord(x)<32 for x in value.strip()):
            raise s.Bad(label+': проверьте текст адреса доставки.')
        if value.strip():
            parts[key]=value.strip()
    full=freeform or ', '.join(parts.values())
    if len(full)>450:
        raise s.Bad('Адрес доставки длиннее 450 символов.')
    result={'address':full,'address_note':s.txt(p,'address_note',450) if 'address_note' in p else source.get('address_note','')}
    if parts:
        result.update(delivery_address=parts,address_text=freeform)
    return result


def books(c):
    return {row['client']:dict(rev=row['rev'],rows=json.loads(row['body']))
            for row in c.execute('select client,rev,body from client_address_book')}


def default_address(c,client):
    stored=c.execute('select body from client_address_book where client=?',(client,)).fetchone()
    if not stored:
        return {}
    row=next((x for x in json.loads(stored['body']) if x['default']),None)
    return dict(address=row['address_text'],delivery_address=row.get('delivery_address',{}),
                address_note=row['address_note']) if row else {}


def save_book(s,c,p):
    client=s.parse_id(p.get('client'))
    if not c.execute('select 1 from clients where id=?',(client,)).fetchone():
        raise s.Bad('Выберите контрагента.')
    old=c.execute('select rev from client_address_book where client=?',(client,)).fetchone()
    rev=old['rev'] if old else 0
    if type(p.get('rev')) is not int or p['rev']!=rev:
        raise s.Bad('Справочник адресов изменился. Откройте его заново.')
    rows=p.get('rows')
    if not isinstance(rows,list) or len(rows)>20:
        raise s.Bad('У контрагента может быть до 20 адресов доставки.')
    result=[]
    names=set()
    for row in rows:
        if not isinstance(row,dict) or type(row.get('default')) is not bool:
            raise s.Bad('Проверьте строки адресов.')
        name=row.get('name')
        if not isinstance(name,str) or not name.strip() or len(name.strip())>100 or name.strip().casefold() in names:
            raise s.Bad('Укажите разные названия адресов длиной до 100 символов.')
        name=name.strip()
        names.add(name.casefold())
        for key in ('address','address_note'):
            value=row.get(key,'')
            if not isinstance(value,str) or len(value.strip())>450 or any(ord(x)<32 and x!='\n' for x in value):
                raise s.Bad('Проверьте адрес и комментарий к нему.')
        fields=saved(s,row,None,None)
        if not fields['address']:
            raise s.Bad('Укажите адрес для «'+name+'».')
        fields.setdefault('address_text',fields['address'])
        result.append(dict(fields,name=name,default=row['default']))
    if sum(row['default'] for row in result)>1:
        raise s.Bad('Выберите один адрес по умолчанию.')
    c.execute('insert into client_address_book(client,rev,body) values(?,?,?) '
              'on conflict(client) do update set rev=excluded.rev,body=excluded.body',(client,rev+1,s.dump(result)))
    return dict(rev=rev+1,rows=result)
