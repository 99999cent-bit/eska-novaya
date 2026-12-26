"""Original ESKA forms for a posted shipment, with explicit line scopes."""
from decimal import Decimal
import math

import invoice_art
from invoice_print import describe
from order_print import amount_in_words, sheet_builder, styled_workbook
from vat import printable_line, printable_totals

ART_FORM='service-act-art'
ART_KINDS=('director','stamp')
FORMS={'acceptance':'Акт приёма-передачи','service-act':'Акт оказанных услуг',
       'goods-receipt':'Товарный чек',ART_FORM:'Акт оказанных услуг с факсимиле'}
ROUTES={**{'print-'+key:(key,True) for key in FORMS},
        **{key+'-xlsx':(key,False) for key in FORMS}}
WIDTHS=(5,18,14,14,8,11,13,11,11,15)
MARGINS={'left':.35,'right':.35,'top':.4,'bottom':.4}

def table_header(row):
    row(30,[('A','№',3,None),('B','Наименование / артикул',3,'D'),
            ('E','Ед.',3,None),('F','Кол-во',3,None),('G','Цена, ₽',3,None),
            ('H','Скидка, %',3,None),('I','НДС',3,None),('J','Всего, ₽',3,None)])

def table_line(row,height,values):
    row(height,[(col,value,style,end) for col,value,style,end in zip(
        ('A','B','E','F','G','H','I','J'),values,(4,5,4,7,6,7,4,6),(None,'D',None,None,None,None,None,None))])

def service_form(form):
    return form in ('service-act',ART_FORM)

def selected(d,form):
    if service_form(form):return [x for x in d['items'] if x.get('item_type')=='service']
    if form=='goods-receipt':return [x for x in d['items'] if x.get('item_type','product')=='product']
    return list(d['items'])

def available(d,form):
    if form==ART_FORM and not all(d.get('invoice_art',{}).get(kind) for kind in ART_KINDS):
        return False
    return bool(selected(d,form))

def art_headings(row,director):
    row(25,[('A','Руководитель исполнителя',1,'D'),('E','Печать исполнителя',1,'F'),
            ('G','Подпись заказчика',1,'J')])
    row(26,[('A',director,0,'D'),('G','____________________',0,'J')])

def art_slots(row,director='',stamp=''):
    row(94,[('A',director,0,'D'),('E',stamp,0,'F')])
    row(24,[('A','Факсимильные изображения исполнителя. Не электронная подпись.',0,'J')])

def layout_basis(base_workbook,form):
    """Editable tagged starting point, independently usable as a shipment layout."""
    title=FORMS[form]
    rows,merges,row=sheet_builder()
    row(30,[('A',title.upper()+' № {{Номер}} от {{Дата}}',2,'J')])
    if service_form(form):
        for label,tag in [('Исполнитель','Поставщик'),('Заказчик','Покупатель'),('Основание','Основание'),
                          ('Место оказания услуг','АдресДоставки')]:
            row(35,[('A',label,1,'B'),('C','{{'+tag+'}}',0,'J')])
        hdr=len(rows)+1
        table_header(row)
        table_line(row,34,('<jx:forEach items="${formatter.getServices(o)}" var="position">{{№}}',
                          '{{Товар}}','{{Ед}}','{{Количество}}','{{Цена}}','{{Скидка}}',
                          '{{Ставка}}','{{Сумма}}</jx:forEach>'))
        row(25,[('A','Итого за услуги:',9,'I'),('J','{{ИтогоОтобранных}}',8,None)])
        row(23,[('A','НДС по услугам, ₽:',9,'I'),('J','{{НДСОтобранных}}',8,None)])
        row(25,[('A','Сумма прописью: {{ПрописьюОтобранных}}',1,'J')])
        row(24,[('A','Замечания по оказанным услугам: ____________________________________',0,'J')])
        if form==ART_FORM:
            art_headings(row,'{{Руководитель}}')
            art_slots(row,'{{Изображение.ПодписьРуководителя}}','{{Изображение.Печать}}')
        else:
            row(28,[('A','От исполнителя: {{Руководитель}}',0,'D'),('E','Заказчик __________________',0,'J')])
            row(30,[('A','Подпись исполнителя __________________',0,'D'),('E','Подпись заказчика __________________',0,'J')])
        row(26,[('A','Дата приёмки услуг: __________________',0,'J')])
        return styled_workbook(rows,merges,WIDTHS,hdr,'Макет акта услуг',base_workbook,margins=MARGINS)
    for label,tag in [('Поставщик','Поставщик'),('Покупатель','Покупатель'),
                      ('Получатель','Грузополучатель'),('Основание','Основание'),('Доставка','АдресДоставки')]:
        row(35,[('A',label,1,'B'),('C','{{'+tag+'}}',0,'J')])
    row(9)
    hdr=len(rows)+1
    table_header(row)
    table_line(row,34,('{{№}}','{{Товар}}\nАрт. {{Артикул}}','{{Ед}}','{{Количество}}',
                       '{{Цена}}','{{Скидка}}','{{Ставка}}','{{Сумма}}'))
    row(25,[('A','Итого:',9,'I'),('J','{{Итого}}',8,None)])
    row(22,[('A','{{НалогТекст}}',1,'J')])
    row(28,[('A','Сумма прописью: {{Прописью}}',1,'J')])
    row(24,[('A','Позиций: {{Позиций}}. Цена до скидки; итог учитывает скидку и режим НДС.',0,'J')])
    if form=='acceptance':
        row(25,[('A','Замечания при приёмке: __________________________________________',0,'J')])
        row(28,[('A','Передал: {{Отпустил}}',0,'J')])
        row(28,[('A','Принял: {{Получил}}',0,'J')])
        row(30,[('A','Подпись передавшего __________________',0,'D'),
                ('E','Подпись принявшего __________________',0,'J')])
        row(26,[('A','Дата фактической приёмки: __________________',0,'J')])
    else:
        row(28,[('A','Состав и стоимость отгруженных позиций. Не кассовый чек и не подтверждение оплаты.',1,'J')])
        row(28,[('A','Отпустил: {{Отпустил}}',0,'J')])
        row(30,[('A','Подпись продавца __________________     Дата __________________',0,'J')])
    return styled_workbook(rows,merges,WIDTHS,hdr,title,base_workbook,margins=MARGINS)


def workbook(d, parties, base_workbook, form, artwork=None):
    title=FORMS[form]
    positions=selected(d,form)
    if not positions:raise ValueError('В документе нет подходящих позиций для этой формы.')
    d=dict(d,items=positions,total=sum(x['total'] for x in positions))
    rows, merges, row=sheet_builder()
    org=dict(parties['org'],name=d['organization'])
    payer=parties['payer']
    recipient=parties['consignee']
    shipping=d.get('shipping',{})
    service_act=service_form(form)
    if form==ART_FORM and not all(kind in (artwork or {}) for kind in ART_KINDS):
        raise ValueError('Укажите сохранённые подпись и печать исполнителя.')
    is_act=form=='acceptance' or service_act
    money=lambda cents:Decimal(cents)/100 if cents is not None else None
    def height(value,capacity,minimum=20):
        lines=sum(max(1,math.ceil(len(line)/capacity)) for line in value.split('\n'))
        return min(408,max(minimum,lines*14+7))
    def field(label,value):
        if value:
            row(height(value,76),[('A',label,1,'B'),('C',value,0,'J')])
    date='.'.join(reversed(d['date'][:10].split('-')))
    row(30,[('A',f'{title.upper()} № {d["num"]:05} от {date}',2,'J')])
    field('Исполнитель' if service_act else 'Поставщик' if is_act else 'Продавец',describe(org))
    field('Заказчик' if service_act else 'Покупатель',describe(payer))
    if not service_act and (recipient!=payer or shipping.get('buyer_receiver_override')):
        field('Получатель',shipping.get('buyer_receiver_override') or describe(recipient))
    field('Основание',shipping.get('basis_override') or parties.get('basis'))
    field('Место оказания услуг' if service_act else 'Доставка',d.get('address'))
    row(9)
    hdr=len(rows)+1
    table_header(row)
    for i,x in enumerate(positions,1):
        name=x['name']+('\nАрт. '+x['sku'] if x.get('sku') else '')
        _, rate, _=printable_line(d,x,org)
        table_line(row,height(name,42,24),(i,name,x['unit'],Decimal(x['qty'])/1000,
                   money(x['price']),money(x.get('discount',0)),rate,money(x['total'])))
    row(25,[('A','Итого:',9,'I'),('J',money(d['total']),8,None)])
    net,tax,caption=printable_totals(d,org)
    if tax is not None:
        if caption!='Без НДС':
            row(21,[('A','Сумма без НДС:',9,'I'),('J',money(net),8,None)])
            row(21,[('A',caption+':',9,'I'),('J',money(tax),8,None)])
        else:row(21,[('A','Без НДС',1,'J')])
    else:
        row(22,[('A','Режим НДС не указан. Проверьте реквизиты до использования.',1,'J')])
    words='Сумма прописью: '+amount_in_words(d['total'])
    row(height(words,92,25),[('A',words,1,'J')])
    row(20,[('A',f'Позиций: {len(d["items"])}. Цена указана до скидки; итог — с учётом скидки и режима НДС.',0,'J')])
    images=[]
    if service_act:
        row(24,[('A','Замечания по оказанным услугам: ____________________________________',0,'J')])
        if form==ART_FORM:
            art_headings(row,org.get('director',''))
            image_row=len(rows)+1
            art_slots(row)
            for kind,col,width in (('director',1,132),('stamp',5,85)):
                images.append(invoice_art.placement(kind,artwork[kind],image_row,col,width,84))
        else:
            field('От исполнителя',org.get('director'))
            row(30,[('A','Подпись исполнителя __________________',0,'D'),
                    ('E','Подпись заказчика __________________',0,'J')])
        row(26,[('A','Дата приёмки услуг: __________________',0,'J')])
    elif is_act:
        row(24,[('A','Замечания при приёмке: __________________________________________',0,'J')])
        field('Передал',shipping.get('released_by') or org.get('director'))
        field('Принял',shipping.get('received_by') or shipping.get('accepted_by'))
        row(30,[('A','Подпись передавшего __________________',0,'D'),
                ('E','Подпись принявшего __________________',0,'J')])
        row(26,[('A','Дата фактической приёмки: __________________',0,'J')])
    else:
        row(28,[('A','Состав и стоимость отгруженных позиций. Не кассовый чек и не подтверждение оплаты.',1,'J')])
        field('Отпустил',shipping.get('released_by'))
        row(30,[('A','Подпись продавца __________________     Дата __________________',0,'J')])
    name='Акт услуг с факсимиле' if form==ART_FORM else title
    raw=styled_workbook(rows,merges,WIDTHS,hdr,name,base_workbook,margins=MARGINS)
    return invoice_art.embed(raw,images) if images else raw
