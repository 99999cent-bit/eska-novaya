"""Portrait ТОРГ-12. Build only the printable grid from saved shipment values."""
from decimal import Decimal
from math import ceil
from xml.etree import ElementTree as ET

from invoice_print import describe
from order_print import (_styles, amount_in_words, number_in_words, sheet_builder,
                         styled_workbook)
from vat import printable_line, printable_totals, vat_mode

WIDTHS=(292,402,548,512,548,914,768,512,438,621,402,621,548,585,621,512,841,621,1097,
        585,585,731,512,475,621,475,877,329,329,768,365,950,1024,621,402,694,694,
        694,950,877,841,1133,987,804,1389,548,950,585,621,804,621,877,585,548,658,1243)
COLUMNS='A:C D:P Q:S T:V W:Y Z:AB AC:AE AF:AG AH:AJ AK:AM AN:AP AQ:AS AT:AV AW:AZ BA:BD'.split()
NS='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'

def styles():
    root=ET.fromstring(_styles())
    fonts=root.find(NS+'fonts')
    for font,size in zip(fonts,(8,8,11,7)):
        font.find(NS+'sz').set('val',str(size))
    fonts[3].remove(fonts[3].find(NS+'b'))
    ET.SubElement(ET.SubElement(fonts,NS+'font'),NS+'sz',val='6')
    ET.SubElement(fonts[-1],NS+'name',val='Arial')
    fonts.set('count',str(len(fonts)))
    borders=root.find(NS+'borders')
    underline=ET.SubElement(borders,NS+'border')
    ET.SubElement(underline,NS+'bottom',style='thin')
    borders.set('count',str(len(borders)))
    formats=root.find(NS+'cellXfs')
    for i in (3,8,9):formats[i].set('fillId','0')
    for i in (2,3,4,6,7,8,9):
        align=formats[i].find(NS+'alignment')
        align.set('wrapText','0')
        align.set('shrinkToFit','1')
        if i==2:align.set('horizontal','center')
    # 11 captions, 12 labels, 13 underlined fields, 14 signatures,
    # 15 document codes, 16 small right notes, 17 left note, 18 total in words.
    for font,border,align,wrap in [(4,0,'center',0),(0,0,'right',0),(0,2,'left',1),
                                  (0,2,'center',0),(1,1,'center',0),(4,0,'right',0),
                                  (0,0,'left',0),(1,2,'left',1)]:
        xf=ET.SubElement(formats,NS+'xf',numFmtId='0',fontId=str(font),fillId='0',
                         borderId=str(border),xfId='0',applyAlignment='1')
        ET.SubElement(xf,NS+'alignment',horizontal=align,vertical='center',
                      wrapText=str(wrap),shrinkToFit=str(1-wrap))
    xf=ET.SubElement(formats,NS+'xf',numFmtId='0',fontId='4',fillId='0',borderId='1',
                     xfId='0',applyAlignment='1')
    ET.SubElement(xf,NS+'alignment',horizontal='center',vertical='center',wrapText='1')
    formats.set('count',str(len(formats)))
    return ET.tostring(root,encoding='utf-8',xml_declaration=True)

def date(value):
    return '.'.join(reversed(value[:10].split('-'))) if value else ''

def party(record):
    details=[describe(record)]
    for key,label in [('bank_account','р/с'),('bank_name','банк'),('bank_bik','БИК'),('bank_corr','к/с')]:
        if record.get(key):details.append(label+' '+record[key])
    return ', '.join(details)

def review(d,p,codes):
    """Hints for the saved version, without treating optional fields as errors."""
    meta=d.get('shipping',{})
    notes=[]
    if not (meta.get('basis_override') or p.get('basis')):notes.append('Не указано основание отгрузки.')
    if not vat_mode(d,p['org']):notes.append('Не выбран режим НДС. Суммы без налога и НДС останутся пустыми.')
    for role,record in [('поставщика',p['org']),('плательщика',p['payer'])]:
        missing=[name for k,name in [('inn','ИНН'),('legal_address','адрес')] if not record.get(k)]
        if missing:notes.append('В реквизитах '+role+' отсутствуют '+', '.join(missing)+'.')
    if not (meta.get('buyer_receiver_override') or p['consignee'].get('legal_address') or d.get('address')):
        notes.append('Нет адреса грузополучателя или доставки.')
    for label,keys in [('Доверенность',('authority_no','authority_date','authority_issuer','authority_to')),
                       ('Транспортная накладная',('carrier_no','carrier_date'))]:
        filled=[bool(meta.get(k)) for k in keys]
        if any(filled) and not all(filled):notes.append(label+' заполнена частично.')
    rows=[str(i) for i,x in enumerate(d['items'],1) if not x.get('okei') and x['unit'].strip('. ').casefold() not in codes]
    if rows:notes.append('Проверьте код ОКЕИ в строках '+', '.join(rows)+'.')
    for key,label in [('net_mass','массу нетто'),('gross_mass','массу брутто'),('packages','количество мест')]:
        count=sum(x.get(key) is not None for x in d['items'])
        if 0<count<len(d['items']):notes.append('Укажите '+label+' во всех строках для подсчёта итога.')
    if len({x['unit'] for x in d['items']})>1:notes.append('Разные единицы измерения. Общее количество не выводится.')
    return notes

def height(value,capacity,minimum=11.25):
    lines=sum(max(1,ceil(len(line)/capacity)) for line in value.split('\n'))
    return min(408,max(minimum,lines*10+2 if lines>1 else 0))

def basis_details(meta,p):
    # A manually supplied basis must never pick up an unrelated contract date.
    if any(meta.get(k) for k in ('basis_override','basis_no','basis_date')):
        return (meta.get('basis_override',''),meta.get('basis_no',''),meta.get('basis_date',''))
    if p.get('contract_no'):return 'Договор',p['contract_no'],p['contract_date']
    return p.get('basis',''),'',''

def heading(d,p,org):
    meta=d.get('shipping',{})
    get=lambda key:meta.get(key,'')
    seller=party(org)
    shipper=get('shipper_override') or seller
    okpo=get('shipper_okpo') or ('' if get('shipper_override') else get('seller_okpo'))
    receiver=get('buyer_receiver_override') or party(p['consignee'])
    payer=party(p['payer'])
    basis,basis_no,basis_date=basis_details(meta,p)
    code=('AW:BA','по ОКПО',12)
    note=('H:AR','наименование организации, адрес, телефон, банковские реквизиты',11)
    yield 1,[]
    yield 11.25,[]
    yield 9,[('AK:BD','Унифицированная форма № ТОРГ-12',16)]
    yield 9,[('AK:BD','Утверждена постановлением Госкомстата России от 25.12.98 № 132',16)]
    yield 9,[('BB:BD','Код',3)]
    yield 10.5,[('AR:BA','Форма по ОКУД',12),('BB:BD','0330212',15)]
    yield height(shipper,135,9),[('A:AX',shipper,13,2),('AY:BA','по ОКПО',12,2),('BB:BD',okpo,15,2)]
    yield 3.75,[]
    yield 6.75,[('A:AR','организация — грузоотправитель, адрес, телефон, банковские реквизиты',11),('BB:BD','',4,2)]
    yield height(get('division'),120,8.1),[('A:AV',get('division'),13)]
    yield 7.5,[('A:AR','структурное подразделение',11),('BB:BD',get('activity_code'),4,2)]
    yield 9.75,[('A:AI','',0),('AR:BA','Вид деятельности по ОКДП',12)]
    yield height(receiver,105),[('A:G','Грузополучатель',12),('H:AV',receiver,13),code,('BB:BD',get('receiver_okpo'),15)]
    yield .75,[]
    yield 7.5,[note,('BB:BD',get('seller_okpo'),15,2)]
    yield height(seller,105,9.75),[('A:G','Поставщик',12),('H:AV',seller,13),code]
    yield .75,[]
    yield 7.5,[note,('BB:BD',get('payer_okpo'),15,2)]
    yield height(payer,105,9.75),[('A:G','Плательщик',12),('H:AV',payer,13),code]
    yield 1.5,[]
    yield 7.5,[note,('AZ:BA','номер',12,2),('BB:BD',basis_no,4,2)]
    yield height(basis,105,9.75),[('A:G','Основание',12),('H:AV',basis,13)]
    yield 9.75,[('H:AR','наименование документа (договор, заказ-наряд)',11),('AZ:BA','дата',12),('BB:BD',date(basis_date),4)]
    address=('Адрес доставки: '+d['address']) if d.get('address') else ''
    yield height(address,94,9.75),[('A:AQ',address,0),('AR:AX','Транспортная накладная',12),
                                  ('AZ:BA','номер',12),('BB:BD',get('carrier_no'),4)]
    yield height(get('carrier_notes'),94,9.75),[('A:AQ',get('carrier_notes'),0),('AZ:BA','дата',12),('BB:BD',date(get('carrier_date')),4)]
    yield 9.75,[('W:AB','Номер документа',3),('AC:AG','Дата составления',3),
                ('AR:BA','Вид операции',12),('BB:BD',get('operation_code'),4)]
    yield 12.75,[('L:V','ТОВАРНАЯ НАКЛАДНАЯ',2),('W:AB',f"{d['num']:05}",4),('AC:AG',date(d['date']),4)]
    yield 9,[('A:BD','Режим НДС не указан. Суммы без НДС и налог не рассчитаны.' if not vat_mode(d,org) else '',17)]

def table_head(repeated):
    # Explicit lines keep narrow headings legible without relying on Excel auto-height.
    top=[('A:C','№\nп/п',19,3),('D:S','Товар',3),('T:Y','Единица измерения',3),
         ('Z:AB','Вид\nупаковки',19,3),('AC:AG','Количество',3),
         ('AH:AJ','Масса\nбрутто',19,3),('AK:AM','Количество\n(масса\nнетто)',19,3),
         ('AN:AP','Цена,\nруб. коп.',19,3),('AQ:AS','Сумма без\nучета НДС,\nруб. коп.',19,3),
         ('AT:AZ','НДС',3),('BA:BD','Сумма с\nучетом НДС,\nруб. коп.',19,3)]
    sub=[('D:P','наименование, характеристика,\nартикул товара',19,2),('Q:S','код',3,2),
         ('T:V','наиме-\nнование',19,2),('W:Y','Код по\nОКЕИ',19,2),('AC:AE','в одном\nместе',19,2),
         ('AF:AG','мест,\nштук',19,2),('AT:AV','ставка, %',3,2),('AW:AZ','сумма,\nруб. коп.',19,2)]
    heights=(10.5,9,9.75,9) if repeated else (9.75,9,9.75,9.75)
    return list(zip(heights,[top,sub,[],[(c,i,3) for i,c in enumerate(COLUMNS,1)]]))

def amount(value,scale=100):
    return Decimal(value)/scale if value is not None else None

def item_row(index,d,x,org,codes):
    name=x['name']
    if x.get('discount'):name+=' (скидка '+str(amount(x['discount'])).replace('.',',')+'%)'
    net,rate,tax=printable_line(d,x,org)
    unit=x['unit']
    # Preserve the unit price precision independently of the rounded line total.
    price=amount(x['price'])*(10000-x.get('discount',0))/10000
    if vat_mode(d,org)=='included' and rate.endswith('%'):price=price*100/(100+int(rate[:-1]))
    values=[index,name,x.get('sku',''),unit,x.get('okei') or codes.get(unit.strip('. ').casefold(),''),
            x.get('package',''),*(amount(x.get(k),1000) for k in ('per_package','packages','gross_mass','qty')),
            price,amount(net),rate,amount(tax),amount(x['total'])]
    styles=(4,5,4,4,4,4,7,7,7,7,6,6,4,6,6)
    return height(name,29),list(zip(COLUMNS,values,styles))

def total(items,org,d,final=False):
    net,tax,_=printable_totals(dict(d,items=items),org)
    def summed(key):
        if all(x.get(key) is not None for x in items):return amount(sum(x[key] for x in items),1000)
    qty=summed('qty') if len({x['unit'] for x in items})==1 else None
    values=[summed('packages'),summed('gross_mass'),qty,'х',amount(net),'х',amount(tax),amount(sum(x['total'] for x in items))]
    title='Всего по накладной:' if final else 'Итого:'
    return (10.5 if final else 11.25),[('A:AE',title,12),*zip(COLUMNS[7:],values,(7,7,7,4,8,4,8,8))]

def spelled(thousandths):
    if thousandths is None:return ''
    whole,frac=divmod(thousandths,1000)
    return number_in_words(whole)+(f' {frac:03}/1000' if frac else '')

def footer(d,org):
    meta=d.get('shipping',{})
    get=lambda key:meta.get(key,'')
    def complete(key):
        if all(x.get(key) is not None for x in d['items']):return sum(x[key] for x in d['items'])
    gross,net=complete('gross_mass'),complete('net_mass')
    words=amount_in_words(d['total'])
    yield 8.25,[]
    yield 11.25,[('A:P','Товарная накладная имеет приложение на',17),('Q:AK',get('attachment_pages'),14),('AL:BD','листах',17)]
    yield 11.25,[('A:E','и содержит',17),('F:AK',number_in_words(len(d['items'])),14),('AL:BD','порядковых номеров записей',17)]
    yield 8.25,[('F:AK','прописью',11),('AP:BC',amount(net,1000),14,2)]
    yield 9.75,[('S:X','Масса груза (нетто)',12),('Y:AN',spelled(net),14)]
    yield 7.5,[('Y:AN','прописью',11),('AP:BC',amount(gross,1000),14,2)]
    yield 11.25,[('A:E','Всего мест',12),('F:P',spelled(complete('packages')),14),
                 ('R:X','Масса груза (брутто)',12),('Y:AN',spelled(gross),14)]
    yield 7.5,[('F:P','прописью',11),('Y:AN','прописью',11)]
    yield .75,[]
    yield 11.25,[('A:Q','Приложение (паспорта, сертификаты) на',17),('R:Z',get('cert_pages'),14),
                 ('AA:AD','листах',17),('AE:AJ','По доверенности №',17),('AK:AP',get('authority_no'),14),
                 ('AQ','от',17),('AR:BC',date(get('authority_date')),14)]
    yield height(get('authority_issuer'),51),[('R:Z','прописью',11),('AE:AG','выданной',17),('AH:BC',get('authority_issuer'),13)]
    yield 11.25,[('A:AD','Всего отпущено на сумму',17),('AI:BC','кем, кому (организация, должность, Ф. И. О.)',11)]
    yield height(words,56),[('A:AA',words,18)]
    legacy=' · '.join(filter(None,(get('authority_to'),get('authority'))))
    yield max(height(legacy,53,8.25),height(get('attachments'),56,8.25)),[('A:AD',get('attachments') or 'прописью',11),('AH:BC',legacy,13)]
    for i,(left,job,person,right,title,recipient) in enumerate([
        ('Отпуск груза разрешил',get('director_role'),org.get('director',''),'Груз принял',get('accepted_role'),get('accepted_by')),
        ('Главный (старший) бухгалтер','',org.get('accountant',''),'Груз получил',get('received_role'),get('received_by')),
        ('Отпуск груза произвёл',get('released_role'),get('released_by'),'','','')]):
        line=[('A:P' if i==1 else 'A:H',left,17)]
        captions=[]
        if i!=1:
            line.append(('I:O',job,14))
            captions.append(('I:O','должность',11))
        line.extend([('Q:U','',14),('W:AC' if i==2 else 'V:AD',person,14)])
        captions.extend([('Q:U','подпись',11),('W:AC','расшифровка подписи',11)])
        if right:
            line.extend([('AE:AH',right,17),('AI:AP',title,14),('AR:AV','',14),('AX:BC',recipient,14)])
            if i==1:captions.append(('AE:AI','грузополучатель',17))
            captions.extend([('AJ:AP','должность',11),('AR:AV','подпись',11),('AX:BC','расшифровка подписи',11)])
        yield (14.25 if i==0 else 9.75),line
        yield 7.5,captions
    yield 9.75,[('E:G','М.П.',17),('H:O',date(get('release_date')),14),('AI:AK','М.П.',17),('AN:AW',date(get('receipt_date')),14)]


# The editable form shares the printed cell layout. Its only variable row is 33.
# Page subtotals are reserved for the built-in version with explicit pagination.
FORM_FIELDS={
    'A7':'ОтправительТОРГ','BB7':'КодОтправителя','A10':'Подразделение','BB11':'ОКДП',
    'H13':'ПолучательТОРГ','BB13':'КодПолучателя','BB15':'КодПоставщика','H16':'ПоставщикТОРГ',
    'BB18':'КодПлательщика','H19':'ПлательщикТОРГ','BB21':'НомерОснованияТОРГ','H22':'ВидОснованияТОРГ',
    'BB23':'ДатаОснованияТОРГ','A24':'ДоставкаТОРГ','BB24':'НомерТН','A25':'СведенияТН',
    'BB25':'ДатаТН','BB26':'ВидОперации','A28':'ПредупреждениеНДС',
    'AF34':'ВсегоМест','AH34':'ВсегоБрутто','AK34':'КоличествоТОРГ','AW34':'СуммаНалога',
    'Q36':'ЛистовПриложения','F37':'ПозицийПрописью','AP38':'ВсегоНетто','Y39':'НеттоПрописью',
    'F41':'МестПрописью','Y41':'БруттоПрописью','R44':'ЛистовСертификатов',
    'A48':'ПриложенияТОРГ','AH48':'ДоверенноеЛицо','I49':'ДолжностьРуководителя',
    'AI49':'ДолжностьПринявшего','AI51':'ДолжностьПолучателя','I53':'ДолжностьОтпустившего'}

def frame(d,p):
    org=dict(p['org'],name=d['organization'])
    return [*heading(d,p,org),*table_head(False),None,total(d['items'],org,d,True),*footer(d,org)]

def form_values(d,p):
    result={}
    for n,entry in enumerate(frame(d,p),1):
        if not entry:continue
        for ref,value,*_ in entry[1]:
            key=FORM_FIELDS.get(ref.split(':')[0]+str(n))
            if key:result[key]=value if value is not None else ''
    return result

def template(base):
    rows,merges,emit=builder()
    empty=dict(organization='',num=0,date='',total=0,items=[],vat_mode='without')
    entries=frame(empty,dict(org={},payer={},consignee={}))
    keys=dict(FORM_FIELDS,W27='Номер',AC27='Дата',AQ34='БезНДС',BA34='Итого',AP40='ВсегоБрутто',
              AK44='ДоверенностьНомер',AR44='ДоверенностьДата',AH45='ДоверенностьКем',A47='Прописью',
              V49='Руководитель',AX49='Принял',V51='Бухгалтер',AX51='Получил',W53='Отпустил',
              H55='ДатаОтпуска',AN55='ДатаПолучения')
    tokens=('№','НаименованиеТОРГ','Артикул','Ед','КодОКЕИ','Упаковка','ВОдномМесте',
            'Мест','Брутто','Количество','ЦенаБезНДС','БезНДССтроки','Ставка','НДССтроки','Сумма')
    entries[32]=(12,list(zip(COLUMNS,['{{'+key+'}}' for key in tokens],(4,5,4,4,4,4,7,7,7,7,6,6,4,6,6))))
    for n,(h,cells) in enumerate(entries,1):
        output=[]
        for ref,value,*fmt in cells:
            key=keys.get(ref.split(':')[0]+str(n))
            output.append((ref,'{{'+key+'}}' if key else value,*fmt))
        emit((h,output))
    return styled_workbook(rows,merges,[v/256 for v in WIDTHS],29,'ТОРГ-12',base,
                           last='BD',header_end=32,styles=styles())

def builder():
    rows,merges,row=sheet_builder()
    def emit(entry):
        h,cells=entry
        n=len(rows)+1
        output=[]
        for ref,value,style,*vertical in cells:
            start,_,end=ref.partition(':')
            if vertical:
                merges.append(f'<mergeCell ref="{start}{n}:{end}{n+vertical[0]-1}"/>')
                end=None
            output.append((start,value,style,end or None))
        row(h,output)
    return rows,merges,emit

def workbook(d,p,base,codes):
    rows,merges,emit=builder()
    org=dict(p['org'],name=d['organization'])
    head=list(heading(d,p,org))
    tail=list(footer(d,org))
    data=[item_row(i,d,x,org,codes) for i,x in enumerate(d['items'],1)]
    def size(entries):return sum(h for h,_ in entries)
    breaks=[]
    start=0
    while start<len(data):
        if start:
            breaks.append(len(rows))
            head=[(14.25,[('A:BD',f"Продолжение накладной № {d['num']:05} от {date(d['date'])}     Страница {len(breaks)+1}",12)])]
        page=head+table_head(bool(start))
        # Reserve space for both totals and the signature block on the last sheet.
        room=930-size(page)-12
        end=start
        if size(data[start:])+size(tail)+11<=room:end=len(data)
        else:
            while end<len(data)-1 and room>=data[end][0]:
                room-=data[end][0]
                end+=1
            if end>start+3 and len(data)-end<3:end=len(data)-3
            end=max(start+1,end)
        for entry in page+data[start:end]:emit(entry)
        emit(total(d['items'][start:end],org,d))
        start=end
    emit(total(d['items'],org,d,True))
    for entry in tail:emit(entry)
    return styled_workbook(rows,merges,[v/256 for v in WIDTHS],None,'ТОРГ-12',base,
                           last='BD',styles=styles(),breaks=breaks,scale=68)
