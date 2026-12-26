"""Allowlisted JXLS-style document variables and per-document user attributes.
No expression evaluator: only documented, explicitly implemented expressions are accepted.
"""
import datetime as dt
import re
from decimal import Decimal
from vat import round_ratio
import delivery_address, transport_print, invoice_art
from order_print import number_in_words, amount_in_words

SCHEMA="""create table if not exists document_tag(
 id integer primary key, kind text not null, name text not null,
 type text not null, default_value text not null default '', unique(kind,name));"""
TYPES={'string':'Строка','text':'Текст','integer':'Целое число','decimal':'Дробное число','date':'Дата','boolean':'Флажок'}
STATUS={'new':'Новый','confirmed':'Подтверждён','assembled':'Собран','shipped':'Отгружен','delivered':'Доставлен','returned':'Возврат','cancel':'Отменён'}
# (expression, field key, description). Identical syntax to the published formulas,
# but deliberately limited to data and calculations available in ESKA.
DOC=[
 ('o.name','Номер','Номер документа'),
 ('formatter.getExcelDate(o.moment)','MS.Date','Дата и время (Excel)'),
 ('formatter.printIf(o.applicable, "Да")','MS.Posted','Проведено'),
 ('o.state.name','MS.Status','Статус'),
 ('o.description','Комментарий','Комментарий'),
 ('o.addressFull','АдресДоставки','Адрес доставки'),
 ('o.id','MS.Id','Идентификатор ЭСКА'),
 ('o.sum.sum / 100','Итого','Сумма документа, ₽'),
 ('o.sum.sumInCurrency / 100','Итого','Сумма в валюте документа, ₽'),
 ('formatter.printAmount(formatter.getCurrency(o), o.sum.sumInCurrency)','Прописью','Сумма прописью'),
 ('o.currency.letterCode','MS.Currency','Код валюты'),
 ('o.currency.code','MS.CurrencyCode','Числовой код валюты'),
 ('o.currency.name','MS.CurrencyName','Краткое название валюты'),
 ('o.currency.fullName','MS.CurrencyFull','Полное название валюты'),
 ('o.rate','MS.CurrencyRate','Курс валюты документа (только рубли)'),
 ('o.currency.rate','MS.CurrencyRate','Курс валюты справочника (только рубли)'),
]
PRODUCT_DOC=[
 ('formatter.calcTotalQuantity(o)','ВсегоКоличество','Общее количество'),
 ('o.getPositions().size()','Позиций','Число позиций'),
 ('formatter.printNumber(o.getPositions().size())','MS.CountWords','Число позиций прописью'),
 ('formatter.allSum(o)/100','MS.BaseSum','Сумма до скидок (без добавляемого сверху НДС)'),
 ('formatter.allDiscount(o)/100','MS.DiscountSum','Сумма скидок'),
 ('formatter.calcVat(o.getPositions())','MS.Vat','Сумма НДС'),
 ('formatter.printAmount(formatter.getCurrency(o), formatter.calcVat(o.getPositions())*100)','MS.VatWords','Сумма НДС прописью'),
]
POSITION=[
 ('position.good.name','Товар','Наименование товара'),
 ('position.printName','Товар','Наименование позиции'),
 ('position.good.productCode','Артикул','Артикул'),
 ('position.good.id','MS.ProductId','Идентификатор товара ЭСКА'),
 ('position.good.code','MS.ProductCode','Код из карточки товара'),
 ('position.good.externalCode','MS.ProductExternal','Внешний код из карточки товара'),
 ('position.good.description','MS.ProductDescription','Описание из карточки товара'),
 ('position.good.uom.code','MS.UnitCode','Код ОКЕИ'),
 ('position.good.uom.name','Ед','Единица измерения'),
 ('position.quantity','Количество','Количество'),
 ('position.discount','Скидка','Скидка, %'),
 ('position.basePrice.sumInCurrency / 100','Цена','Цена до скидки'),
 ('position.price.sumInCurrency / 100','MS.DiscountPrice','Цена после скидки'),
 ('formatter.round(position.basePrice.sumInCurrency * position.quantity) / 100.0','MS.LineBase','Сумма до скидки'),
 ('formatter.round(position.price.sumInCurrency * position.quantity) / 100.0','MS.LineDiscounted','Сумма после скидки (без добавляемого сверху НДС)'),
]
PARTY_FIELDS=[
 ('agent.name','name','Название'),('legalAddress','legal_address','Юридический адрес'),
 ('INN','inn','ИНН'),('KPP','kpp','КПП'),
 ('account.BIC','bank_bik','БИК'),('account.bankName','bank_name','Банк'),
 ('account.correspondentAccount','bank_corr','Корреспондентский счёт'),
 ('account.accountNumber','bank_account','Расчётный счёт'),
 ('agent.director','director','Руководитель'),('agent.contact.phones','phone','Телефон'),
 ('agent.contact.email','email','Электронная почта'),('agent.code','code','Код'),
]
SHIPMENT_TRANSPORT=[
 ('o.extension.carrier.requisite.agent.name','carrier_name','Наименование перевозчика'),
 ('o.extension.transportFacility','vehicle','Транспортное средство'),
 ('o.extension.carNumber','vehicle_number','Регистрационный знак автомобиля'),
 ('o.extension.loadName','cargo_name','Наименование груза'),
 ('o.extension.consignorIndication','shipper_instructions','Указания грузоотправителя'),
]

def standard(kind):
    fixed=list(DOC);line=[]
    if kind not in ('payment','outgoing'):
        fixed+=PRODUCT_DOC;line+=POSITION
    if kind=='order':line.append(('position.reserve','MS.Reserve','Резерв позиции в заказе'))
    if kind in ('order','shipment'):
        fixed += [('o.address.'+expr,'MS.Address.'+key,label)
                  for key,label,_,expr in delivery_address.FIELDS]
    if kind in ('order','purchase'):
        fixed.append(('formatter.getExcelDate(o.deliveryPlannedMoment)','MS.Due','Плановая дата отгрузки / приёмки'))
    if kind in ('invoice','supplier_invoice'):
        fixed.append(('formatter.getExcelDate(o.paymentPlannedMoment)','MS.Due','Плановая дата оплаты'))
    if kind in ('order','invoice','shipment','return'):
        fixed += [('o.externalCode','MS.External','Внешний код'),('o.project.name','Проект','Проект'),('o.salesChannel.name','Канал','Канал продаж'),
                  ('o.address.comment','MS.AddressNote','Комментарий к доставке'),('o.contract.name','MS.ContractNo','Номер договора'),
                  ('formatter.getExcelDate(o.contract.moment)','MS.ContractDate','Дата договора'),
                  ('o.tail.payedSum / 100','MS.Paid','Оплачено по дочерним платежам'),
                  ('(o.sum.sum - o.tail.payedSum) / 100','MS.Unpaid','Осталось оплатить')]
    if kind in ('payment','outgoing'):
        fixed.append(('o.incomingNumber','ВходящийНомер','Номер платёжного документа'))
    if kind=='shipment':
        fixed += [(expr,'MS.Transport.'+field,label) for expr,field,label in SHIPMENT_TRANSPORT]
        fixed += [('o.extension.consignee.requisite.agent.name','MS.Consignee','Название грузополучателя'),
                  ('o.extension.goodPackQuantity','MS.Packages','Всего мест по товарным позициям')]
    if kind in ('order','purchase','invoice','supplier_invoice','shipment','supplier_return','writeoff','transfer','receipt','accept','return'):
        side='target' if kind in ('purchase','supplier_invoice','receipt','accept','return') else 'source'
        fixed.append(('o.'+side+'Store.name','Склад','Склад документа'))
        if kind=='transfer':fixed.append(('o.targetStore.name','ВторойСклад','Склад назначения'))
    # Published order convention differs from invoice/shipment. Do not guess for
    # other document types. Only list contact/bank fields stored on that party.
    if kind in ('order','invoice','shipment'):
        for side in ('source','target'):
            org=(side=='target') if kind=='order' else (side=='source')
            role='Организация' if org else 'Контрагент'
            available={'name','legal_address','inn','kpp','bank_bik','bank_name','bank_corr','bank_account','director'} if org else {'name','legal_address','inn','kpp','phone','email','code'}
            fixed += [('o.'+side+'AgentRequisite.'+expr,'MS.Party.'+side+'.'+field,role+' · '+label)
                      for expr,field,label in PARTY_FIELDS if field in available]
    return fixed,line

def definitions(c,kind=None):
    if kind is not None:
        return [dict(x) for x in c.execute('select * from document_tag where kind=? order by id',(kind,))]
    return [dict(x) for x in c.execute('select * from document_tag order by id')]

def aliases(field):
    base='formatter.findAttribute(o, "'+field['name']+'").'
    if field['type']=='boolean':
        return ['formatter.printIfElse('+base+'booleanValue=="true", "Да", "Нет")']
    suffix={'string':'valueString','text':'valueText','integer':'longValue','decimal':'doubleValue','date':'timeValue'}[field['type']]
    return [base+suffix]

def native(field):
    return 'Доп.'+field['name']

def dictionary(c,titles):
    data={}
    for kind in titles:
        fixed,line=standard(kind)
        fields=definitions(c,kind)
        data[kind]={'fixed':[{'tag':'${'+expr+'}','label':label} for expr,_,label in fixed],
                    'line':[{'tag':'${'+expr+'}','label':label} for expr,_,label in line],
                    'images':[{'tag':'${'+expr+'}','native':'{{'+key+'}}','label':label} for expr,key,label in invoice_art.formulas(kind)],
                    'custom':[dict(f,tag='{{'+native(f)+'}}',formula='${'+aliases(f)[0]+'}') for f in fields]}
    return data

def normalize(expr):
    # Whitespace outside quoted text is immaterial. Keep attribute names and
    # quoted values exactly as entered, including spaces and case.
    return ''.join(part if part.startswith('"') else re.sub(r'\s+','',part)
                   for part in re.split(r'("[^"]*")',expr))

def profile(c,kind):
    fixed,line=standard(kind); fields=definitions(c,kind)
    image_formulas=invoice_art.formulas(kind)
    fixed+=image_formulas
    for f in fields:
        fixed += [(expr,native(f),f['name']) for expr in aliases(f)]
    return dict(fixed=tuple(dict.fromkeys([key for _,key,_ in fixed]+[native(f) for f in fields]+(list(transport_print.TOKENS) if kind=='shipment' else []))),
                line=tuple(dict.fromkeys(key for _,key,_ in line)),
                aliases={normalize(expr):key for expr,key,_ in fixed+line},
                images=tuple(key for _,key,_ in image_formulas))

def validate_value(field,value):
    typ=field['type']
    if not isinstance(value,str):raise ValueError('Ожидается текстовое представление поля.')
    value=value.strip()
    if not value:return ''
    if typ in ('string','text'):
        if len(value)>(250 if typ=='string' else 3000):raise ValueError('Слишком длинное значение.')
        return value
    if typ=='date':
        date=dt.date.fromisoformat(value)
        if date<dt.date(1900,3,1) or value!=date.isoformat():raise ValueError('Укажите дату начиная с 01.03.1900.')
        return value
    if typ=='boolean':
        if value not in ('yes','no'):raise ValueError('Выберите Да или Нет.')
        return value
    value=value.replace(',','.')
    if len(value)>32 or not re.fullmatch(r'-?\d+(?:\.\d{1,6})?' if typ=='decimal' else r'-?\d+',value):
        raise ValueError('Укажите '+('целое число.' if typ=='integer' else 'число до 6 знаков после запятой.'))
    number=Decimal(value)
    if abs(number)>10**12:raise ValueError('Слишком большое число.')
    return format(number.normalize(),'f')

def create(s,c,p):
    kind=s.txt(p,'kind');typ=s.txt(p,'type')
    name=p.get('name','')
    if not isinstance(name,str):raise s.Bad('Укажите название поля.')
    name=name.strip()
    if kind not in s.TITLES or typ not in TYPES or not re.fullmatch(r'[\w][\w .-]{0,79}',name):raise s.Bad('Выберите документ и тип. В названии поля используйте буквы, цифры, пробелы, точку, дефис или подчёркивание.')
    fields=definitions(c,kind)
    if len(fields)>=50:raise s.Bad('Не более 50 собственных полей на документ.')
    if any(f['name'].casefold()==name.casefold() for f in fields):raise s.Bad('Поле с таким названием уже существует.')
    try:value=validate_value({'type':typ},p.get('default_value',''))
    except ValueError as ex:raise s.Bad(str(ex))
    ident=c.execute('insert into document_tag(kind,name,type,default_value) values(?,?,?,?)',(kind,name,typ,value)).lastrowid
    return {'id':ident}

def document_values(s,c,kind,p,old):
    fields=definitions(c,kind)
    previous=(old or {}).get('custom_values',{})
    submitted=p.get('custom_values',{})
    if not isinstance(submitted,dict):raise s.Bad('Неверные дополнительные поля.')
    valid={str(f['id']) for f in fields}
    if set(submitted)-valid:raise s.Bad('Дополнительное поле не относится к этому документу.')
    values={}
    for f in fields:
        key=str(f['id'])
        value=submitted.get(key,previous.get(key,'' if old else f['default_value']))
        try:values[key]=validate_value(f,value)
        except ValueError as ex:raise s.Bad(f['name']+': '+str(ex))
    return values

def excel_date(raw):
    if not raw:return ''
    delta=dt.datetime.fromisoformat(raw)-dt.datetime(1899,12,30)
    return Decimal(delta.days)+Decimal(delta.seconds)/86400

def custom_export(c,d):
    values=d.get('custom_values',{})
    result={}
    for f in definitions(c,d['kind']):
        value=values.get(str(f['id']),'')
        if value:
            if f['type'] in ('integer','decimal'):value=Decimal(value)
            elif f['type']=='date':value=excel_date(value)
            elif f['type']=='boolean':value='Да' if value=='yes' else 'Нет'
        result[native(f)]=value
    return result

def extra_values(s,c,d,parties,tax):
    items=d['items']
    base_sum=sum(round_ratio(x['qty']*x['price'],1000) for x in items)
    discounted=sum(round_ratio(x['qty']*x['price']*(10000-x['discount']),10000000) for x in items)
    paid=s.pay_for(c,d)
    fixed={
        'MS.Date':excel_date(d['date']),'MS.Due':excel_date(d.get('due')),
        'MS.Posted':'Да' if d['posted'] and d['status']!='cancel' else '',
        'MS.Status':STATUS[d['status']], 'MS.Id':str(d['id']),
        'MS.Currency':'RUB','MS.CurrencyCode':'643','MS.CurrencyName':'руб.','MS.CurrencyFull':'Российский рубль','MS.CurrencyRate':1,
        'MS.CountWords':number_in_words(len(items)),
        'MS.BaseSum':Decimal(base_sum)/100,'MS.DiscountSum':Decimal(base_sum-discounted)/100,
        'MS.Vat':'' if tax is None else Decimal(tax)/100,'MS.VatWords':'' if tax is None else amount_in_words(tax),
        'MS.External':d.get('external_code',''),'MS.AddressNote':d.get('address_note',''),
        'MS.Paid':Decimal(paid)/100,'MS.Unpaid':Decimal(d['total']-paid)/100,
        'MS.ContractNo':parties.get('contract_no',''),'MS.ContractDate':excel_date(parties.get('contract_date')),
    }
    for side in ('source','target'):
        is_org=(side=='target') if d['kind']=='order' else (side=='source')
        party=dict(parties['org'],name=d['organization']) if is_org else parties['payer']
        for field in PARTY_FIELDS:fixed['MS.Party.'+side+'.'+field[1]]=party.get(field[1],'')
    if d['kind']=='shipment':
        transport=d.get('transport',{})
        fixed.update({'MS.Transport.'+field:transport.get(field,'') for _,field,_ in SHIPMENT_TRANSPORT})
        fixed['MS.Consignee']=parties.get('consignee',{}).get('name','')
        packages=transport_print.totals(d)['packages']
        fixed['MS.Packages']='' if packages is None else packages
    address=d.get('delivery_address',{})
    fixed.update({'MS.Address.'+key:address.get(key,'') for key,_,_,_ in delivery_address.FIELDS})
    fixed.update(custom_export(c,d))
    return fixed

def line_values(s,c,d,x):
    product=c.execute('select code,external_code,description from catalog where id=?',(x['product'],)).fetchone()
    info=dict(product) if product else {}
    return {'MS.ProductId':str(x['product']),'MS.ProductCode':info.get('code',''),
            'MS.ProductExternal':info.get('external_code',''),'MS.ProductDescription':info.get('description',''),
            'MS.UnitCode':x.get('okei') or s.UNIT_CODES.get(x['unit'].strip('. ').casefold(),''),
            'MS.Reserve':Decimal(x['qty'] if d.get('reserve') else x.get('reserve_qty',0))/1000,'MS.DiscountPrice':Decimal(x['price'])*(10000-x['discount'])/1000000,
            'MS.LineBase':Decimal(round_ratio(x['qty']*x['price'],1000))/100,
            'MS.LineDiscounted':Decimal(round_ratio(x['qty']*x['price']*(10000-x['discount']),10000000))/100}
