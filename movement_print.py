"""Editable A4 layouts for outgoing goods and customer returns."""
from xml.etree import ElementTree as ET
from order_print import _styles, sheet_builder, styled_workbook

NS='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
WIDTHS={
    'shipment':(292,1462,2779,841,5302,2011,3254,2486,3730),
    'return':(1499,2816,877,5302,2048,3254,2523,3730),
}
TITLES={'shipment':'Расходная накладная','return':'Возврат от покупателя'}

def styles(picking=False):
    root=ET.fromstring(_styles())
    fonts=root.find(NS+'fonts')
    for font,size in zip(fonts,[8,8,14,8]):
        font.find(NS+'sz').set('val',str(size))
    fonts.append(ET.fromstring(f'<font xmlns="{NS[1:-1]}"><sz val="6"/><name val="Arial"/></font>'))
    fonts.set('count',str(len(fonts)))
    formats=root.find(NS+'cellXfs')
    for idx in (2,3,8):
        formats[idx].set('fillId','0')
    formats[2].find(NS+'alignment').set('horizontal','left' if picking else 'center')
    if picking:
        for line in root.find(NS+'borders')[1]:
            if line.get('style'):line.set('style','hair')
    formats[8].set('fontId','0')
    for font,align in [(1,'right'),(0,'right'),(4,'center'),(0,'center'),(4,'left'),(0,'left')]:
        xf=ET.SubElement(formats,NS+'xf',numFmtId='0',fontId=str(font),fillId='0',borderId='0',
                         xfId='0',applyAlignment='1')
        ET.SubElement(xf,NS+'alignment',horizontal=align,vertical='center',wrapText='0',shrinkToFit='1')
    formats.set('count',str(len(formats)))
    return ET.tostring(root,encoding='utf-8',xml_declaration=True)

def picking_basis(base):
    rows,merges,row=sheet_builder()
    row(19.35,[('B','Сборочный лист – Отгрузка № {{Номер}} от {{Дата}}',2,'F')])
    row(5.85,[('B','',0,'F')])
    for label,key in [('Организация','Организация'),('Контрагент','Контрагент'),('Склад','Склад'),
                      ('Проект','Проект'),('Распечатано','ВремяПечати')]:
        row(12.75,[('B',label+':',0,None),('C','{{'+key+'}}',0,'F')])
        row(5.85)
    labels=('Ячейка','Наименование товара','Штрихкод товара','Количество','Единица измерения')
    row(12.75,[(col,label,3,None) for col,label in zip('BCDEF',labels)])
    row(12.75,[('B','{{Ячейка}}',5,None),('C','{{Товар}}',5,None),('D','{{Штрихкод}}',7,None),
               ('E','{{Количество}}',7,None),('F','{{Ед}}',5,None)])
    row(5.85)
    row(5.85)
    row(12.75,[('D','Общее количество',11,None),('E','{{ВсегоКоличество}}',7,None)])
    row(5.85)
    widths=(426,7978,15957,5888,3626,5077)
    return styled_workbook(rows,merges,[v/256 for v in widths],13,'Сборочный лист',base,
                           last='F',styles=styles(picking=True))

def basis(base,kind):
    rows,merges,row=sheet_builder()
    outgoing=kind=='shipment'
    if outgoing:row(12.75)
    a,b,c,d,e,f,g,h='BCDEFGHI' if outgoing else 'ABCDEFGH'
    row(23.45,[(a,TITLES[kind]+' № {{Номер}} от {{Дата}}',2,h)])
    for label in ('Поставщик','Покупатель','Склад'):
        start,stop=(a,b) if outgoing and label!='Склад' else (b,None)
        row(13.9 if label=='Склад' else 22.15,[(start,label+':',11,stop),(c,'{{'+label+'}}',1,h)])
    row(6.6)
    header=len(rows)+1
    columns=[(a,'№ п.п.','№',4,a),(b,'Наименование','ТоварСПараметрами',5,d),
             (e,'Ед. изм.','Ед',4,e),(f,'Цена','Цена',6,f),
             (g,'Кол-во','Количество',7,g),(h,'Сумма','Сумма',6,h)]
    row(12.75,[(col,title,3,None) for col,title,_,_,_ in columns])
    row(12.75)
    for col,_,_,_,end in columns:
        merges.append(f'<mergeCell ref="{col}{header}:{end}{header+1}"/>')
    row(12.75,[(col,'{{'+key+'}}',style,end if col!=end else None) for col,_,key,style,end in columns])
    row(12.75,[(g,'Итого' if outgoing else 'Итого:',12,None),(h,'{{Итого}}',8,None)])
    row(6.6)
    row(14.1 if outgoing else 12.75,[(a,'Всего наименований {{Позиций}}, на сумму {{ИтогоТекст}} руб. {{НалогТекст}}',0,h)])
    row(12.75,[(a,'{{Прописью}}',0,None)])
    merges.append(f'<mergeCell ref="{a}{len(rows)}:{h}{len(rows)+1}"/>')
    row(13.15)
    row(11.25,[(a,'прописью',13,h)])
    row(21.75,[('A','Отпустил',15,'B' if outgoing else None),(b,'________ {{Отпустил}}',16,None),
               (e,'Получил',12,None),(f,'________ {{Получил}}',0,h)])
    return styled_workbook(rows,merges,[v/256 for v in WIDTHS[kind]],header,'Макет',base,
                           last=h,header_end=header+1,styles=styles())
