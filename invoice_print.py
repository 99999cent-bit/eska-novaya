"""Editable XLSX invoice presentation with an explicit tax treatment."""
from decimal import Decimal
import math
import invoice_art
from vat import printable_line, printable_totals
from order_print import amount_in_words, sheet_builder, styled_workbook

ORG_FIELDS=(('inn','ИНН',(10,12)),('kpp','КПП',(9,)),('legal_address','Юридический адрес',()),('bank_name','Банк',()),('bank_bik','БИК',(9,)),('bank_corr','Корр. счёт',(20,)),('bank_account','Расчётный счёт',(20,)),('director','Руководитель',()),('accountant','Главный бухгалтер',()))
CLIENT_FIELDS=ORG_FIELDS[:3]

def describe(p):
    tokens=[p.get('name','') or 'не указан']
    for k,label in [('inn','ИНН'),('kpp','КПП')]:
        if p.get(k):tokens.append(label+' '+p[k])
    if p.get('legal_address'):tokens.append(p['legal_address'])
    return ', '.join(tokens)

def invoice_workbook(d, parties, base_workbook, artwork=None):
    rows, merged, row=sheet_builder()
    org,payer,consignee=(parties[key] for key in ('org','payer','consignee'))
    def labeled(label,value, length=85, height=20):
        row(min(105,max(height,13*math.ceil(len(value)/length)+6)),[('A',label,1,'B'),('C',value,0,'J')])
    row(24,[('A',d['organization'],1,'J')])
    if org.get('legal_address'):row(28,[('A',org['legal_address'],0,'J')])
    row(10)
    row(23,[('A','Образец заполнения платёжного поручения',1,'J')])
    row(24,[('A',org.get('bank_name','') or 'Банк не указан',5,'F'),('G','БИК',3,None),('H',org.get('bank_bik',''),5,'J')])
    row(20,[('A','Банк получателя',5,'F'),('G','Корр. счёт',3,None),('H',org.get('bank_corr',''),5,'J')])
    row(21,[('A','ИНН '+org.get('inn',''),5,'C'),('D','КПП '+org.get('kpp',''),5,'F'),('G','Счёт №',3,None),('H',org.get('bank_account',''),5,'J')])
    row(24,[('A','Получатель: '+d['organization'],5,'J')])
    missing=[]
    for field,label in [('inn','ИНН'),('bank_name','банк'),('bank_bik','БИК'),('bank_account','расчётный счёт')]:
        if not org.get(field):missing.append(label)
    if missing:row(28,[('A','Не заполнены реквизиты для оплаты: '+', '.join(missing)+'.',1,'J')])
    row(12)
    date='.'.join(reversed(d['date'][:10].split('-')))
    row(30,[('A',f'СЧЁТ № {d["num"]:05} от {date}',2,'J')])
    if parties.get('basis'):labeled('Основание',parties['basis'])
    labeled('Плательщик',describe(payer))
    labeled('Грузополучатель',describe(consignee),height=26)
    if d.get('address'):labeled('Доставка',d['address'])
    row(10)
    hdr=len(rows)+1
    row(24,[('A','№',3,None),('B','Наименование товара',3,'F'),('G','Цена',3,None),('H','Кол-во',3,None),('I','Ед. изм.',3,None),('J','Сумма',3,None)])
    for i,x in enumerate(d['items'],1):
        name=x['name']
        if x.get('discount'):name+=f' (скидка {Decimal(x["discount"])/100:g}%)'
        _, rate, _=printable_line(d,x,org)
        if rate and rate!='Без НДС':name+=' (НДС '+rate+')'
        lines=sum(max(1,math.ceil(len(t)/57)) for t in name.split('\n'))
        row(min(110,max(19,lines*13+6)),[('A',i,4,None),('B',name,5,'F'),('G',Decimal(x['price'])/100,6,None),
              ('H',Decimal(x['qty'])/1000,7,None),('I',x['unit'],4,None),('J',Decimal(x['total'])/100,6,None)])
    row(24,[('A','Итого:',9,'I'),('J',Decimal(d['total'])/100,8,None)])
    _, tax, caption=printable_totals(d,org)
    if tax is not None:
        row(21,[('A','НДС: без НДС' if caption=='Без НДС' else caption,9,'I'),('J',Decimal(tax)/100,8,None)])
    else:row(22,[('A','Режим НДС не указан. Проверьте сумму до передачи счёта.',1,'J')])
    row(10)
    row(24,[('A','Итого к оплате: '+amount_in_words(d['total']),1,'J')])
    if d.get('comment'):labeled('Примечание',d['comment'],100)
    row(12)
    images=[]
    if artwork:
        for kind,name in [('director','Руководитель'),('accountant','Главный бухгалтер'),('stamp','Печать организации')]:
            if kind not in artwork:
                row(24,[('A',name+': _______________',0,'F'),('G',org.get(kind,''),0,'J')])
                continue
            tall=kind=='stamp'
            row(90 if tall else 54,[('A',name,1,'E'),('F','',0,'H'),('I',org.get(kind,''),0,'J')])
            images.append(invoice_art.placement(kind,artwork[kind],len(rows),6,125,80 if tall else 46))
        row(24,[('A','Факсимильные изображения. Не электронная подпись.',0,'J')])
    else:
        row(24,[('A','Руководитель: __________________',0,'F'),('G',org.get('director',''),0,'J')])
        row(24,[('A','Главный бухгалтер: _______________',0,'F'),('G',org.get('accountant',''),0,'J')])
    widths=tuple(w/256 for w in (1097,2925,2194,2560,2194,1462,3291,2194,2194,3291))
    data=styled_workbook(rows,merged,widths,hdr,'Счёт',base_workbook)
    return invoice_art.embed(data,images) if images else data
