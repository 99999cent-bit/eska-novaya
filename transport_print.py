"""Shipment transport data and an original preparation worksheet, not an ЭТрН.
No carrier lookup, signatures, XML, submission, or legally valid paper form.
"""
import datetime as dt
from decimal import Decimal
import math
import re
import unicodedata

from invoice_print import describe
from order_print import sheet_builder, styled_workbook

FORM='transport-draft'
TITLE='Транспортная накладная · проект данных'
NOTICE='ПРОЕКТ ДЛЯ ПОДГОТОВКИ. Не ЭТрН и не перевозочный документ.'
# All metadata is local to this shipment; no guesses from master data for actual loading/delivery.
# key, label, input type, ESKA tag, maximum characters
FIELDS=(
 ('organizer','Заказчик организации перевозки / экспедитор','text','ЗаказчикПеревозки',450),
 ('carrier_name','Наименование перевозчика','text','НазваниеПеревозчика',200),
 ('carrier','Перевозчик (наименование, ИНН, адрес)','text','Перевозчик',450),
 ('carrier_contact','Контакты перевозчика','text','КонтактыПеревозчика',200),
 ('driver','Водитель (ФИО)','text','Водитель',200),
 ('driver_contact','Телефон водителя','text','ТелефонВодителя',100),
 ('driver_license','Удостоверение водителя','text','УдостоверениеВодителя',100),
 ('vehicle','Автомобиль (марка, регистрационный знак)','text','Автомобиль',200),
 ('vehicle_number','Регистрационный знак автомобиля','text','ГосномерАвтомобиля',40),
 ('trailer','Прицеп (марка, регистрационный знак)','text','Прицеп',200),
 ('travel_sheet','Путевой лист','text','ПутевойЛист',100),
 ('carriage_type','Вид перевозки','text','ВидПеревозки',200),
 ('request_no','Номер заказа / заявки на перевозку','text','ЗаявкаПеревозкиНомер',100),
 ('request_date','Дата заказа / заявки','date','ЗаявкаПеревозкиДата',10),
 ('load_address','Место погрузки (точный адрес)','text','ПунктПогрузки',450),
 ('unload_address','Место выгрузки (точный адрес)','text','ПунктРазгрузки',450),
 ('planned_load','Плановое время погрузки','datetime-local','ПогрузкаПлан',16),
 ('planned_unload','Плановое время выгрузки','datetime-local','РазгрузкаПлан',16),
 ('actual_load','Фактическое время приёма груза','datetime-local','ПогрузкаФакт',16),
 ('actual_unload','Фактическое время сдачи груза','datetime-local','РазгрузкаФакт',16),
 ('accepted_by','Принял к перевозке','text','ПринялКПеревозке',200),
 ('cargo_name','Наименование груза','text','НазваниеГруза',200),
 ('cargo_state','Состояние, маркировка и особенности груза','text','СостояниеГруза',450),
 ('cargo_docs','Сопроводительные документы','text','ДокументыГруза',450),
 ('conditions','Указания, условия и ограничения перевозки','text','УсловияПеревозки',450),
 ('shipper_instructions','Указания грузоотправителя','text','УказанияГрузоотправителя',450),
 ('load_notes','Замечания при приёме груза','text','ЗамечанияПогрузки',450),
 ('unload_notes','Замечания при сдаче груза','text','ЗамечанияРазгрузки',450),
 ('reroute','Переадресовка (если была)','text','Переадресовка',450),
 ('freight','Стоимость перевозки, ₽ (введённая сумма)','money','СтоимостьПеревозки',30),
 ('payment_terms','Условия расчёта за перевозку','text','ОплатаПеревозки',450),
)
TOKENS=tuple(t[3] for t in FIELDS)+('МестИтого','БруттоИтого','НеттоИтого','ПроверкаПеревозки')
LABELS={key:label for key,label,*_ in FIELDS}
MASS=(('packages','МестИтого','Грузовых мест'),('gross_mass','БруттоИтого','Брутто, кг'),('net_mass','НеттоИтого','Нетто, кг'))
WIDTHS=(5,16,12,12,8,11,12,11,12,12)
MARGINS={'left':.3,'right':.3,'top':.35,'bottom':.35}

def validate(s,p,old):
    raw=p.get('transport',(old or {}).get('transport',{}))
    if not isinstance(raw,dict):raise s.Bad('Некорректные данные перевозки.')
    result={}
    for key,label,typ,_,limit in FIELDS:
        value=raw.get(key,'')
        if not isinstance(value,str):raise s.Bad(label+': введите текстовое значение.')
        value=value.strip()
        if len(value)>limit or any(unicodedata.category(x).startswith('C') and x!='\n' for x in value):
            raise s.Bad(label+': недопустимое значение или слишком длинный текст.')
        if value and typ in ('date','datetime-local'):
            fmt='%Y-%m-%d' if typ=='date' else '%Y-%m-%dT%H:%M'
            try:
                if not re.fullmatch(r'\d{4}-\d{2}-\d{2}'+(r'T\d{2}:\d{2}' if typ!='date' else ''),value,flags=re.ASCII):
                    raise ValueError()
                dt.datetime.strptime(value,fmt)
            except ValueError:raise s.Bad(label+': проверьте дату и время.')
        if value and typ=='money':
            if not re.fullmatch(r'[0-9]{1,9}(?:[.,][0-9]{1,2})?',value):
                raise s.Bad(label+': сумма от 0 до 999999999,99, не более двух знаков после запятой.')
            value=format(Decimal(value.replace(',','.')),'.2f')
        result[key]=value
    for start,end in (('planned_load','planned_unload'),('actual_load','actual_unload')):
        if result[start] and result[end] and result[end]<result[start]:
            raise s.Bad(LABELS[end]+': время не может быть раньше '+LABELS[start].lower()+'.')
    return result

def moment(value):
    return '.'.join(reversed(value[:10].split('-')))+(' '+value[11:16] if len(value)>10 else '') if value else ''

def totals(d):
    rows=[x for x in d.get('items',[]) if x.get('item_type')!='service']
    return {key:Decimal(sum(x[key] for x in rows))/1000 if rows and all(x.get(key) is not None for x in rows) else None
            for key,_,_ in MASS}

def review(d):
    transport=d.get('transport',{});ship=d.get('shipping',{})
    missing=[LABELS[k] for k in ('carrier','driver','vehicle','load_address','unload_address') if not transport.get(k)]
    if not ship.get('carrier_no'):missing.append('Номер транспортной накладной')
    if not ship.get('carrier_date'):missing.append('Дата транспортной накладной')
    sums=totals(d)
    for key,_,label in MASS:
        if sums[key] is None:missing.append(label+' (не по всем позициям)')
    return missing

def fields(d):
    if d['kind']!='shipment':return {k:'' for k in TOKENS}
    meta=d.get('transport',{})
    result={}
    for key,_,typ,tag,_ in FIELDS:
        value=meta.get(key,'')
        result[tag]=moment(value) if typ in ('date','datetime-local') else Decimal(value) if value and typ=='money' else value
    sums=totals(d)
    for key,tag,_ in MASS:
        value=sums[key];result[tag]=value if value is not None else ''
    result['ПроверкаПеревозки']='Не заполнены: '+', '.join(review(d)) if review(d) else 'Основные сведения заполнены. Нужна проверка перевозчиком.'
    return result

def build(base,values,items,tagged=False):
    rows,merges,row=sheet_builder()
    def height(value,cap,minimum=23):
        text='' if value is None else str(value)
        return min(408,max(minimum,sum(max(1,math.ceil(len(line)/cap)) for line in text.split('\n'))*14+8))
    def title(text):
        row(25,[('A',text,1,'J')])
    def field(label,value,style=0):
        if tagged or value not in ('',None):
            row(max(height(label,24),height(value,70,30 if tagged else 23)),[('A',label,1,'C'),('D',value,style,'J')])
        else:
            row(height(label,24),[('A',label,1,'C'),('D','—',0,'J')])
    row(28,[('A','ТРАНСПОРТНАЯ НАКЛАДНАЯ · ПРОЕКТ ДАННЫХ',2,'J')])
    row(23,[('A',NOTICE,1,'J')])
    row(26,[('A','Отгрузка № '+str(values['Номер'])+' от '+str(values['Дата']),1,'J')])
    title('Состав груза по сохранённой отгрузке')
    row(30,[('A','№',3,None),('B','Груз / артикул',3,'D'),('E','Ед.',3,None),('F','Кол-во',3,None),
            ('G','Упаковка',3,None),('H','Мест',3,None),('I','Брутто, кг',3,None),('J','Нетто, кг',3,None)])
    for item in items:
        row(max(height(item[1],40,26),height(item[4],12,26)),
            [(col,value,style,end) for col,value,style,end in zip(
                ('A','B','E','F','G','H','I','J'),item,(4,5,4,7,5,7,7,7),(None,'D',None,None,None,None,None,None))])
    row(25,[('A','Итого по грузу',9,'G'),('H',values['МестИтого'],7,None),
            ('I',values['БруттоИтого'],7,None),('J',values['НеттоИтого'],7,None)])
    row(25,[('A','Пустое значение массы/мест означает, что сведения не указаны. Количества в разных единицах не суммируются.',0,'J')])
    field('Номер / дата ТН',str(values['ТранспортнаяНомер'])+' / '+str(values['ТранспортнаяДата']))
    title('Участники и маршрут')
    for label,tag in (('Грузоотправитель','Грузоотправитель'),('Грузополучатель','Грузополучатель'),
                      ('Основание отгрузки','Основание'),('Адрес доставки в отгрузке','АдресДоставки')):
        field(label,values[tag])
    for key,label,_,tag,_ in FIELDS:
        if key=='cargo_name':title('Груз и условия')
        if key=='freight':title('Расчёт за перевозку')
        field(label,values[tag],6 if key=='freight' else 0)
    field('Приложения к отгрузке',values['Приложения'])
    field('Проверка заполнения',values['ПроверкаПеревозки'])
    row(25,[('A','Для оформления перевозки перенесите проверенные сведения в применимую форму или систему ЭДО.',1,'J')])
    return styled_workbook(rows,merges,WIDTHS,1,'Проект ТН',base,header_end=5,margins=MARGINS)

def layout_basis(base):
    tags=('Номер','Дата','ТранспортнаяНомер','ТранспортнаяДата','Грузоотправитель','Грузополучатель','Основание','АдресДоставки','Приложения')+TOKENS
    return build(base,{k:'{{'+k+'}}' for k in tags},[('{{№}}','{{Товар}}\nАрт. {{Артикул}}','{{Ед}}','{{Количество}}','{{Упаковка}}','{{Мест}}','{{Брутто}}','{{Нетто}}')],True)

def workbook(d,parties,base):
    ship=d.get('shipping',{}); org=dict(parties['org'],name=d['organization'])
    values=dict(fields(d),Номер=f'{d["num"]:05}',Дата=moment(d['date'][:10]),
        ТранспортнаяНомер=ship.get('carrier_no',''),ТранспортнаяДата=moment(ship.get('carrier_date','')),
        Грузоотправитель=ship.get('shipper_override') or describe(org),
        Грузополучатель=ship.get('buyer_receiver_override') or describe(parties['consignee']),
        Основание=ship.get('basis_override') or parties.get('basis',''),АдресДоставки=d.get('address',''),
        Приложения=ship.get('attachments',''))
    def amount(x,k):
        return Decimal(x[k])/1000 if x.get(k) is not None else None
    values.update({tag:totals(d)[key] for key,tag,_ in MASS})
    return build(base,values,[(i,x['name']+('\nАрт. '+x['sku'] if x.get('sku') else ''),x['unit'],amount(x,'qty'),
                x.get('package',''),amount(x,'packages'),amount(x,'gross_mass'),amount(x,'net_mass'))
                for i,x in enumerate(d['items'],1)])
