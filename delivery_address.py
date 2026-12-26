"""Structured, optional delivery addresses stored with sales documents."""

KINDS=('order','invoice','shipment')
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
