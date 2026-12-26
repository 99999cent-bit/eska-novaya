"""One-sheet XLSX templates. Rebuild the workbook from plain cells, merges, sizes and styles."""
from base64 import b64decode
from decimal import Decimal
from io import BytesIO
from xml.etree import ElementTree as ET
import math,re,zipfile
import movement_print,torg12,template_tags,legacy_xls,print_styles,transport_print,invoice_art
from torg12 import basis_details
from invoice_print import describe
from shipment_print import discounted_name
from order_print import amount_in_words,sheet_builder,styled_workbook,column_name,column_number
from vat import printable_line,printable_totals

SCHEMA="""create table if not exists templates(
 id integer primary key, kind text not null, title text not null, file blob not null, active integer not null default 1,
 rev integer not null default 1, unique(kind,title));
create table if not exists template_order(
 template integer primary key references templates(id), position integer not null);
create table if not exists template_scope(
 template integer primary key references templates(id),
 scope text not null check(scope in ('goods','services')));
create table if not exists template_history(
 template integer not null references templates(id), version integer not null, file blob not null,
 primary key(template,version));"""
NS='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
TOKEN=re.compile(r'\{\{([^{}]+)\}\}')
JXLS=re.compile(r'\$\{([^{}]+)\}')
LOOP_COLLECTIONS={'o.positions':'all','formatter.getGoods(o)':'goods','formatter.getServices(o)':'services'}
LOOP=re.compile(r'<jx:forEach\s+items="\$\{(o\.positions|formatter\.getGoods\(o\)|formatter\.getServices\(o\))\}"\s+var="position"\s*>')
LOOP_END='</jx:forEach>'
LINE=('№','Товар','Артикул','Ед','Количество','Цена','Скидка','Ставка','НДССтроки','Сумма')
FIXED=('Номер','Дата','Документ','Организация','ИНН','КПП','Банк','БИК','РасчётныйСчёт','КоррСчёт','АдресОрганизации','Контрагент','ИННКонтрагента','КППКонтрагента','АдресКонтрагента','Склад','АдресДоставки','Комментарий','Основание','Договор','Итого','НДС','Прописью')
FIXED+=('Грузоотправитель','Грузополучатель','Поставщик','Покупатель','Руководитель',
        'Бухгалтер','Отпустил','Принял','Получил','Срок','ВторойСклад','Назначение',
        'ВходящийНомер','Проект','Канал','БезНДС','РежимНДС','Позиций','ПроверкаРеквизитов')
FIXED+=('ИтогоТекст','НалогТекст','ВремяПечати','ВсегоКоличество')
SELECTION_FIELDS=('ПозицийОтобранных','ИтогоОтобранных','БезНДСОтобранных','НДСОтобранных','ПрописьюОтобранных')
SHIPPING_TOKENS={'ДоверенностьНомер':'authority_no','ДоверенностьДата':'authority_date',
                 'ДоверенностьКем':'authority_issuer','ДоверенностьКому':'authority_to',
                 'ОснованиеНомер':'basis_no','ОснованиеДата':'basis_date',
                 'ТранспортнаяНомер':'carrier_no','ТранспортнаяДата':'carrier_date',
                 'ДатаОтпуска':'release_date','ДатаПолучения':'receipt_date',
                 'Приложения':'attachments','ОКПОПоставщика':'seller_okpo','ОКПОПлательщика':'payer_okpo',
                 'ОКПОГрузополучателя':'receiver_okpo','ОКПОГрузоотправителя':'shipper_okpo'}
FIXED+=tuple(SHIPPING_TOKENS)
LINE+=('БезНДССтроки','ОКЕИ','Упаковка','Мест','Брутто','ТоварСПараметрами','Штрихкод','Ячейка')
LINE+=('Нетто','ВОдномМесте','ТоварСоСкидкой')
MAX_COLS=64
WAYBILL_FIELDS=tuple(torg12.FORM_FIELDS.values())
WAYBILL_LINES=('НаименованиеТОРГ','КодОКЕИ','ЦенаБезНДС')

def example(base,kind=None):
    """Keep the original generic example available to existing installations."""
    if kind=='picking':return movement_print.picking_basis(base)
    if kind=='torg12':return torg12.template(base)
    if kind:return basis(base,kind)
    rows,merges,row=sheet_builder()
    row(34,[('A','{{Документ}} № {{Номер}} от {{Дата}}',2,'J')])
    for key,value in [('Организация','{{Организация}}, ИНН {{ИНН}}'),('Контрагент','{{Контрагент}}, ИНН {{ИННКонтрагента}}'),('Адрес доставки','{{АдресДоставки}}'),('Основание','{{Основание}}')]:
        row(32,[('A',key,1,'C'),('D',value,0,'J')])
    row(24,[(a,b,3,c) for a,b,c in [('A','№',None),('B','Наименование','E'),('F','Ед.',None),('G','Кол-во',None),('H','Цена',None),('I','Скидка, %',None),('J','Сумма',None)]])
    row(32,[('A','{{№}}',4,None),('B','{{Товар}}',5,'E'),('F','{{Ед}}',4,None),('G','{{Количество}}',7,None),('H','{{Цена}}',6,None),('I','{{Скидка}}',6,None),('J','{{Сумма}}',6,None)])
    row(25,[('A','Итого, ₽',9,'I'),('J','{{Итого}}',8,None)])
    row(30,[('A','{{Прописью}}',1,'J')])
    row(35,[('A','Поставщик ___________________',0,'E'),('F','Покупатель ___________________',0,'J')])
    return styled_workbook(rows,merges,(6,8,7,10,12,8,10,13,12,15),6,'Макет',base)

def jxls_example(base,kind,block=False,scope='all'):
    rows,merges,row=sheet_builder()
    row(32,[('A','Документ № ${o.name}',2,'J')])
    row(26,[('A','Статус',1,'C'),('D','${o.state.name}',0,'J')])
    row(26,[('A','Комментарий',1,'C'),('D','${o.description}',0,'J')])
    if kind not in ('payment','outgoing'):
        row(26,([('A','№',3,None)] if block else [])+[('B','Наименование',3,'D'),('E','Кол-во',3,None),('F','Цена',3,'G'),('H','Сумма',3,'I')])
        collection=next(key for key,value in LOOP_COLLECTIONS.items() if value==scope)
        row(30,[('A','<jx:forEach items="${'+collection+'}" var="position">'+('{{№}}' if block else ''),4 if block else 0,None),
                ('B','${position.good.name}',5,'D'),('E','${position.quantity}',7,None),
                ('F','${position.basePrice.sumInCurrency / 100}',6,'G'),
                ('H','${formatter.round(position.price.sumInCurrency * position.quantity) / 100.0}',6,'I'),
                ('J','' if block else '</jx:forEach>',0,None)])
        if block:
            row(25,[('B','Артикул: ${position.good.productCode}',5,'C'),
                    ('D','Описание: ${position.good.description}',5,'I'),('J','</jx:forEach>',0,None)])
            merges.append('<mergeCell ref="A5:A6"/>')
    row(26,[('A','Всего по документу, ₽',9,'I'),('J','${o.sum.sum / 100}',8,None)])
    row(25,[('A','${formatter.printAmount(formatter.getCurrency(o), o.sum.sumInCurrency)}',1,'J')])
    if scope!='all':
        row(26,[('A','Итого за '+('товары' if scope=='goods' else 'услуги')+', ₽',9,'I'),
                ('J','{{ИтогоОтобранных}}',8,None)])
        row(25,[('A','Прописью: {{ПрописьюОтобранных}}',1,'J')])
    return styled_workbook(rows,merges,(5,14,12,12,12,12,12,12,12,15),4 if kind not in ('payment','outgoing') else 1,'Макет',base)


def artwork_example(base,kind):
    """Editable reserved cells, no actual images or data in the template."""
    tags={key:'${'+expr+'}' for expr,key,_ in invoice_art.formulas(kind)}
    rows,merges,row=sheet_builder()
    row(90,[('A',tags['Изображение.Логотип220x150'],0,'D'),
            ('E','{{Документ}} № {{Номер}} от {{Дата}}',2,'J')])
    row(32,[('A','Организация',1,'C'),('D','{{Организация}}',0,'J')])
    row(32,[('A','Контрагент',1,'C'),('D','{{Контрагент}}',0,'J')])
    hdr=len(rows)+1
    row(24,[('A','№',3,None),('B','Наименование',3,'E'),('F','Ед.',3,None),
            ('G','Количество',3,None),('H','Цена',3,'I'),('J','Сумма',3,None)])
    row(28,[('A','{{№}}',4,None),('B','{{Товар}}',5,'E'),('F','{{Ед}}',4,None),
            ('G','{{Количество}}',7,None),('H','{{Цена}}',6,'I'),('J','{{Сумма}}',6,None)])
    row(25,[('A','Итого',9,'I'),('J','{{Итого}}',8,None)])
    row(25,[('A','Руководитель',1,'C'),('D','Бухгалтер',1,'F'),('G','Печать организации',1,'J')])
    row(120,[('A',tags['Изображение.ПодписьРуководителя'],0,'C'),
             ('D',tags['Изображение.ПодписьБухгалтера'],0,'F'),
             ('G',tags['Изображение.Печать'],0,'J')])
    row(25,[('A','{{Руководитель}}',0,'C'),('D','{{Бухгалтер}}',0,'F')])
    return styled_workbook(rows,merges,(7,14,12,12,11,11,12,10,10,15),hdr,'Макет',base)

def basis(base,kind):
    if kind in movement_print.WIDTHS:return movement_print.basis(base,kind)
    rows,merges,row=sheet_builder()
    widths=(6,12,17,10,10,10,12,12,13,16)
    def field(name,content,height=27):
        row(height,[('A',name,1,'C'),('D',content,0,'J')])
    title='Счёт на оплату' if kind=='invoice' else '{{Документ}}'
    row(32,[('A',title+' № {{Номер}} от {{Дата}}',2,'J')])
    if kind=='invoice':
        row(22,[('A','Банковские реквизиты получателя',3,'J')])
        row(34,[('A','{{Банк}}',5,'F'),('G','БИК',3,None),('H','{{БИК}}',5,'J')])
        row(24,[('A','ИНН {{ИНН}}',5,'C'),('D','КПП {{КПП}}',5,'F'),('G','Кор. счёт',3,None),('H','{{КоррСчёт}}',5,'J')])
        row(30,[('A','{{Организация}}',5,'F'),('G','Р/с',3,None),('H','{{РасчётныйСчёт}}',5,'J')])
        row(28,[('A','{{ПроверкаРеквизитов}}',10,'J')])
    internal=kind in ('transfer','receipt','writeoff')
    payment=kind in ('payment','outgoing')
    if internal or payment:
        field('Организация','{{Организация}}')
        if payment:
            field('Контрагент','{{Контрагент}}')
            field('Номер операции','{{ВходящийНомер}}')
            field('Назначение платежа','{{Назначение}}',46)
            field('Основание','{{Основание}}')
        else:
            field('Со склада' if kind=='transfer' else 'Склад','{{Склад}}')
            if kind=='transfer':field('На склад','{{ВторойСклад}}')
    else:
        field('Поставщик','{{Поставщик}}',39)
        field('Покупатель','{{Покупатель}}',39)
        if kind=='invoice':field('Грузополучатель','{{Грузополучатель}}',39)
        if kind in ('order','invoice'):field('Доставка','{{АдресДоставки}}',32)
        if kind in ('order','purchase','invoice','supplier_invoice'):field('Срок','{{Срок}}')
        if kind!='invoice':field('Склад','{{Склад}}')
        field('Основание','{{Основание}}')
    if not payment:
        hdr=len(rows)+1
        columns=[('A','№','№',4,None),('B','Наименование','Товар',5,'C'),
                 ('D','Ед.','Ед',4,None),('E','Кол-во','Количество',7,None),
                 ('F','Цена, ₽','Цена',6,None),('G','Скидка, %','Скидка',6,None),
                 ('H','Ставка','Ставка',4,None),('I','НДС, ₽','НДССтроки',6,None),
                 ('J','Сумма, ₽','Сумма',6,None)]
        if internal:
            columns=columns[:6]+[('H','Артикул','Артикул',5,'I'),columns[-1]]
        row(29,[(col,label,3,end) for col,label,_,_,end in columns])
        row(28,[(col,'{{'+key+'}}',style,end) for col,_,key,style,end in columns])
        if not internal:
            row(24,[('A','{{РежимНДС}}',1,'E'),('F','НДС, ₽',9,'I'),('J','{{НДС}}',8,None)])
    else:hdr=1
    row(26,[('A','Итого, ₽',9,'I'),('J','{{Итого}}',8,None)])
    row(34,[('A','{{Прописью}}',1,'J')])
    row(29,[('A','{{Комментарий}}',0,'J')])
    if kind=='invoice':
        field('Руководитель','_____________  {{Руководитель}}')
        field('Главный бухгалтер','_____________  {{Бухгалтер}}')
    elif kind=='supplier_return':
        row(32,[('A','Сдал ________________',0,'E'),('F','Принял ________________',0,'J')])
    else:
        row(32,[('A','Ответственный _____________________',0,'J')])
    return styled_workbook(rows,merges,widths,hdr,'Макет',base)

def parse(raw,schema=None,profile=None):
    if schema:
        lines=schema['line']
        allowed=schema['fixed']+lines
    else:
        lines=LINE+WAYBILL_LINES
        allowed=FIXED+SELECTION_FIELDS+WAYBILL_FIELDS+lines
        if profile:
            lines+=profile["line"]
            allowed+=profile["fixed"]+profile["line"]
    def require(ok,message='Поддерживается один лист XLSX, до 64 столбцов и 400 строк.'):
        if not ok:raise ValueError(message)
    def read(name):
        data=z.read(name)
        require(b'<!' not in data and b'\x00' not in data,'Неподдерживаемая разметка XLSX.')
        return ET.fromstring(data)
    def text(node):
        return ''.join(t.text or '' for t in node.iter(NS+'t'))
    with zipfile.ZipFile(BytesIO(raw)) as z:
        names=z.namelist()
        require(len(names)<100 and len(names)==len(set(names)) and sum(m.file_size for m in z.infolist())<3000000,'Уменьшите размер макета.')
        require(not any(re.search('vbaProject|externalLinks|embeddings|drawings|media/',n,re.I) for n in names),'Макросы, встроенные изображения и внешние ссылки не поддерживаются.')
        book=read('xl/workbook.xml')
        require(len(list(book.iter(NS+'sheet')))==1)
        sheet=read('xl/worksheets/sheet1.xml')
        require(not any(t.tag==NS+'f' for t in sheet.iter()),'Вместо формул используйте поля из словаря.')
        styles=read('xl/styles.xml')
        require(styles.tag==NS+'styleSheet')
        # The filled workbook is rebuilt without the source theme package.
        # Preserve its effective basic colors/fonts as explicit style values.
        theme=read('xl/theme/theme1.xml') if 'xl/theme/theme1.xml' in names else None
        print_styles.freeze_theme(styles,theme)
        for child in list(styles):
            if child.tag not in {NS+k for k in ('numFmts','fonts','fills','borders','cellStyleXfs','cellXfs','cellStyles','dxfs','tableStyles','colors')}:styles.remove(child)
        strings=[text(si) for si in read('xl/sharedStrings.xml').iter(NS+'si')] if 'xl/sharedStrings.xml' in names else []
        widths=[12.0]*MAX_COLS
        for el in sheet.iter(NS+'col'):
            for i in range(max(1,int(el.get('min'))),min(MAX_COLS,int(el.get('max')))+1):
                widths[i-1]=min(130,max(1,float(el.get('width','12'))))
        landscape=any(t.get('orientation')=='landscape' for t in sheet.iter(NS+'pageSetup'))
        merges={};occupied=set();end=1;vertical=[]
        for item in sheet.iter(NS+'mergeCell'):
            m=re.fullmatch(r'([A-Z]{1,2})([1-9]\d{0,2}):([A-Z]{1,2})([1-9]\d{0,2})',item.get('ref'))
            require(m and column_number(m[1])<=column_number(m[3])<=MAX_COLS and 1<=int(m[2])<=int(m[4])<=400)
            first,last=int(m[2]),int(m[4])
            anchor=m[1]+m[2]
            for n in range(first,last+1):
                for i in range(column_number(m[1]),column_number(m[3])+1):
                    coord=column_name(i)+str(n)
                    require(coord not in occupied and coord not in merges,'В макете пересекаются объединённые ячейки.')
                    if coord!=anchor:occupied.add(coord)
            if first!=last:vertical.append((m[1],first,m[3],last))
            merges[anchor]=m[3] if first==last and m[1]!=m[3] else None
            end=max(end,column_number(m[3]))
        rows={};repeat=set();found=False;starts=[];ends=[];pictures=[];scope='all'
        for row in sheet.iter(NS+'row'):
            n=int(row.get('r'))
            require(1<=n<=400 and n not in rows)
            cells=[]
            seen=set()
            for cell in row.findall(NS+'c'):
                pos=cell.get('r')
                match=re.fullmatch('([A-Z]{1,2})'+str(n),pos)
                require(match and column_number(pos)<=MAX_COLS and pos not in seen)
                seen.add(pos)
                if pos in occupied:continue
                end=max(end,column_number(pos))
                style=int(cell.get('s',0))
                require(0<=style<len(styles.find(NS+'cellXfs')))
                t=cell.get('t','n')
                v=cell.findtext(NS+'v')
                if t=='inlineStr':v=text(cell)
                elif t=='s':v=strings[int(v)]
                elif t=='b':
                    require(v in ('0','1'),'Неверное логическое значение.')
                    v=v=='1'
                elif t=='n' and v is not None:
                    v=Decimal(v);require(v.is_finite())
                if isinstance(v,str):
                    require(len(v)<=6000)
                    collections=LOOP.findall(v)
                    if collections or LOOP_END in v:
                        require(profile and not schema,'Цикл JXLS допустим только в поддерживаемом макете документа.')
                        if collections:scope=LOOP_COLLECTIONS[collections[0]]
                        starts.extend([n]*len(collections));ends.extend([n]*v.count(LOOP_END))
                        v=LOOP.sub('',v).replace(LOOP_END,'')
                    require('<jx:' not in v and '</jx:' not in v,'Выберите один поддерживаемый цикл с переменной position.')
                    def canonical(match):
                        key=(profile or {}).get('aliases',{}).get(template_tags.normalize(match[1]))
                        require(key is not None,'Неподдерживаемая формула «'+match[1][:100]+'». Проверьте словарь.')
                        return '{{'+key+'}}'
                    v=JXLS.sub(canonical,v)
                    plain=TOKEN.sub('',v)
                    require('${' not in plain,'Проверьте скобки в формуле '+pos+'.')
                    require('{{' not in plain and '}}' not in plain,'Проверьте скобки в поле '+pos+'.')
                    for key in TOKEN.findall(v):
                        found=True
                        require(key in allowed,'Неизвестное поле «'+key[:60]+'».')
                        if key in (profile or {}).get('images',()):
                            require(v=='{{'+key+'}}','Формула изображения должна занимать отдельную ячейку без текста.')
                            require(not any(a==match[1] and first==n for a,first,_,last in vertical),
                                    'Для изображения используйте одну ячейку или горизонтальное объединение.')
                            pictures.append((n,match[1],key))
                        if key in lines:repeat.add(n)
                cells.append((match[1],v,style,merges.get(pos)))
            rows[n]=(min(408,max(1,float(row.get('ht',20)))),cells)
        require(found,'Добавьте поля из словаря, например '+('{{Строка.Номер}}.' if schema else '{{Номер}}.'))
        # The old implicit row and the marker-only neighboring rows remain
        # supported. A multi-row body needs one explicit, bounded cycle.
        block=None
        if repeat:
            block=(min(repeat),max(repeat))
        if starts or ends:
            require(len(starts)==len(ends)==1 and block is not None
                    and starts[0]<=block[0]<=block[1]<=ends[0],
                    'Цикл должен охватывать все строки с полями позиции.')
            require((ends[0]-starts[0]<=2 if block[0]==block[1] else
                     block[0]-starts[0]<=1 and ends[0]-block[1]<=1),
                    'Поместите маркеры на границы блока или в соседние пустые строки.')
            for marker_row in set(starts+ends):
                if not block[0]<=marker_row<=block[1]:
                    require(not any(v not in (None,'') for _,v,_,_ in rows[marker_row][1]),
                            'За пределами повторяемого блока в строке маркера не должно быть других значений.')
            require(block[1]-block[0]+1<=20,'Цикл может повторять не более 20 строк на позицию.')
        else:
            require(len(repeat)<=1,'Все поля «Строка» должны быть в одной строке.' if schema else
                    'Для нескольких строк позиции добавьте явный цикл JXLS.')
        require(len(pictures)<=8,'Не более восьми изображений на пользовательский макет.')
        for n,col,key in pictures:
            require(not block or not block[0]<=n<=block[1],'Изображение организации не может находиться в повторяемом блоке.')
            limit=merges.get(col+str(n)) or col
            require(rows[n][0]>=10 and sum(widths[column_number(col)-1:column_number(limit)])*7*.75>=10,
                    'Увеличьте высоту строки и ширину ячейки изображения.')
        if schema:require(repeat,'Добавьте строку документов из словаря журнала.')
        line=block[0] if block else None
        for _,first,_,last in vertical:
            if block:
                overlap=first<=block[1] and last>=block[0]
                require(not overlap or (block[0]<=first<=last<=block[1]),
                        'Объединение по вертикали пересекает границу повторяемого блока.')
            rows.setdefault(last,(15,[]))
        titles=None
        for el in book.iter(NS+'definedName'):
            if el.get('name')!='_xlnm.Print_Titles':continue
            match=re.search(r'!\$?(\d+):\$?(\d+)(?:,|$)',el.text or '')
            if match:
                first,last=map(int,match.groups())
                if 1<=first<=last<(line or max(rows)+1):titles=(first,last)
        margins=None
        pm=sheet.find(NS+'pageMargins')
        if pm is not None:
            margins={key:float(pm.get(key,default)) for key,default in
                     [('left','.30'),('right','.30'),('top','.40'),('bottom','.40'),('header','.12'),('footer','.12')]}
            require(all(math.isfinite(v) and 0<=v<10 for v in margins.values())
                    and margins['left']+margins['right']<(11.69 if landscape else 8.27)
                    and margins['top']+margins['bottom']<(8.27 if landscape else 11.69),
                    'Поля печати не помещаются на лист A4.')
        cuts=set()
        rowbreaks=sheet.find(NS+'rowBreaks')
        if rowbreaks is not None:
            for br in rowbreaks.findall(NS+'brk'):
                n=int(br.get('id'))
                if 1<=n<max(rows) and br.get('man') in ('1','true'):
                    require(not block or not block[0]<=n<block[1],
                            'Разрыв страницы внутри повторяемого блока не поддерживается.')
                    cuts.add(n)
        return rows,block,widths[:end],landscape,ET.tostring(styles,encoding='utf-8',xml_declaration=True),vertical,titles,margins,tuple(sorted(cuts)),tuple(pictures),scope

def upload(s,c,p,kind):
    try:
        raw=b64decode(p.get('file',''),validate=True)
        if len(raw)>700000:raise ValueError('Размер шаблона превышает 700 КБ.')
        if raw.startswith(legacy_xls.SIGNATURE):raw=legacy_xls.normalize(raw)
        scope=validate_layout(s,c,kind,raw)
    except ValueError as ex:raise s.Bad(str(ex) or 'Проверьте формат XLS/XLSX.')
    except Exception:raise s.Bad('Не удалось разобрать файл Excel. Скачайте пример и проверьте структуру.')
    return raw,scope

def validate_layout(s,c,kind,raw):
    profile=template_tags.profile(c,kind) if kind in s.TITLES else None
    parsed=parse(raw,s.journal_print.SCHEMAS.get(kind),profile)
    if kind!='shipment' and waybill_keys(parsed[0]):
        raise ValueError('Этот макет использует поля ТОРГ-12. Выберите отгрузку.')
    if parsed[1] and kind in s.PAYMENTS:
        raise ValueError('В платеже нет товарных позиций. Скачайте основу для платежа.')
    return parsed[-1]

def listing(c):
    return [dict(t) for t in c.execute('''select id,title,kind,rev,active,coalesce(scope,'all') as scope,
        1+(select count(*) from template_history where template=templates.id) as version
        from templates left join template_order on template_order.template=templates.id
        left join template_scope on template_scope.template=templates.id
        order by position,id desc''')]

def reorder(s,c,p):
    kind=s.txt(p,'kind')
    before=p.get('before')
    after=p.get('after')
    current=[t['id'] for t in listing(c) if t['kind']==kind]
    if not current or before!=current:raise s.Bad('Порядок макетов изменился. Обновите список.')
    if (not isinstance(after,list) or any(type(i)!=int for i in after)
            or sorted(after)!=sorted(current)):
        raise s.Bad('Проверьте состав списка макетов.')
    c.executemany('insert or replace into template_order(template,position) values(?,?)',
                  ((ident,n) for n,ident in enumerate(after)))
    return {'ok':True}

def previous(s,c,ident,version):
    row=c.execute('select file from template_history where template=? and version=?',(ident,version)).fetchone()
    if not row:raise s.Bad('Нет такой сохранённой версии.')
    return row['file']

def save_scope(c,ident,scope):
    if scope=='all':
        c.execute('delete from template_scope where template=?',(ident,))
    else:
        c.execute('insert or replace into template_scope values(?,?)',(ident,scope))

def save(s,c,p):
    if p.get('action')=='reorder':return reorder(s,c,p)
    if p.get('id'):
        ident=s.parse_id(p['id'])
        t=c.execute('select * from templates where id=? and rev=?',(ident,s.parse_id(p.get('rev')))).fetchone()
        if not t:raise s.Bad('Обновите список шаблонов.')
        action=p.get('action','toggle')
        if action=='toggle':
            c.execute('update templates set active=1-active,rev=rev+1 where id=?',(ident,))
            return {'ok':True}
        if action=='restore':
            raw=previous(s,c,ident,s.parse_id(p.get('version')))
            scope=validate_layout(s,c,t['kind'],raw)
        elif action=='replace':raw,scope=upload(s,c,p,t['kind'])
        else:raise s.Bad('Неизвестное действие с макетом.')
        if raw==t['file']:raise s.Bad('Эта версия уже используется.')
        version=c.execute('select count(*)+1 from template_history where template=?',(ident,)).fetchone()[0]
        c.execute('insert into template_history values(?,?,?)',(ident,version,t['file']))
        c.execute('update templates set file=?,rev=rev+1 where id=?',(raw,ident))
        save_scope(c,ident,scope)
        return {'id':ident,'version':version+1}
    kind=s.txt(p,'kind');title=s.txt(p,'title',80)
    if (kind not in s.TITLES and kind not in s.journal_print.SCHEMAS) or not title:raise s.Bad('Заполните название и вид документа.')
    raw,scope=upload(s,c,p,kind)
    if c.execute('select 1 from templates where kind=? and title=?',(kind,title)).fetchone():raise s.Bad('Выберите другое название для новой версии.')
    ident=c.execute('insert into templates(kind,title,file) values(?,?,?)',(kind,title,raw)).lastrowid
    save_scope(c,ident,scope)
    return dict(id=ident)

def parties(s,c,d):
    snap=d.get('invoice_snapshot') or d.get('shipment_snapshot') or d.get('order_snapshot')
    if d['kind']=='return':
        parent=s.get(c,d['parent'])
        snap=dict(parent.get('shipment_snapshot') or s.shipment_snapshot(c,parent),
                  basis='Отгрузка № %05d от %s'%(parent['num'],date(parent['date'])))
    if not snap:
        settings=s.settings(c)
        org=settings.get('requisites',{}) if d['organization']==settings['organization'] else {}
        snap=s.invoice_snapshot(c,d) if d['client'] else {'org':org,'payer':{}}
    return s.with_contract(c,d,snap)

def date(raw):
    return '.'.join(reversed(raw[:10].split('-'))) if raw else ''

def fields(s,c,d):
    snap=parties(s,c,d)
    org=snap['org'];buyer=snap['payer']
    net,tax,caption=printable_totals(d,org)
    company=describe(dict(org,name=d['organization']))
    other=describe(buyer) if buyer else ''
    supplier,customer=(other,company) if d['kind'] in ('purchase','supplier_invoice','accept','supplier_return','outgoing') else (company,other)
    meta=dict(d.get('shipping',{}))
    if d['kind']=='shipment':
        _,meta['basis_no'],meta['basis_date']=basis_details(meta,snap)
    missing=[title for key,title in [('inn','ИНН'),('bank_name','банк'),('bank_bik','БИК'),('bank_account','расчётный счёт')] if not org.get(key)]
    mode={'added':'НДС сверх цены','included':'НДС в цене','without':'Без НДС'}.get(d.get('vat_mode'),'Режим НДС не указан')
    if caption=='Без НДС':mode=caption
    values=[
        f"{d['num']:05}",'.'.join(reversed(d['date'][:10].split('-'))),s.TITLES[d['kind']],d['organization'],
        *(org.get(k,'') for k in ('inn','kpp','bank_name','bank_bik','bank_account','bank_corr','legal_address')),
        *(buyer.get(k,'') for k in ('name','inn','kpp','legal_address')),
        d['warehouse'],d['address'],d['comment'],meta.get('basis_override') or snap.get('basis',''),snap.get('contract',''),Decimal(d['total'])/100,
        '' if tax is None else caption if caption=='Без НДС' else Decimal(tax)/100,amount_in_words(d['total']),
        meta.get('shipper_override') or supplier,meta.get('buyer_receiver_override') or (describe(snap['consignee']) if snap.get('consignee') else customer),
        supplier,customer,org.get('director',''),org.get('accountant',''),
        *(meta.get(k,'') for k in ('released_by','accepted_by','received_by')),
        date(d.get('due')),*(d.get(k,'') for k in ('target','purpose','incoming_no','project','channel')),
        '' if net is None else Decimal(net)/100,mode,len(d['items']),
        'Не заполнены реквизиты для оплаты: '+', '.join(missing) if missing else '',
        format(Decimal(d['total'])/100,'.2f').replace('.',','),
        mode if tax is None or caption=='Без НДС' else 'В т. ч. НДС '+format(Decimal(tax)/100,'.2f').replace('.',',')+' руб.']
    stamp=s.times()
    values.extend([date(stamp)+' '+stamp[11:16],Decimal(sum(x['qty'] for x in d['items']))/1000])
    values.extend(date(meta.get(k)) if k.endswith('_date') else meta.get(k,'') for k in SHIPPING_TOKENS.values())
    return dict(zip(FIXED,values))|transport_print.fields(d),org

def waybill_keys(source):
    return any(key in WAYBILL_FIELDS+WAYBILL_LINES for _,cells in source.values()
               for _,v,_,_ in cells if isinstance(v,str) for key in TOKEN.findall(v))

def select_items(items,scope):
    if scope=='all':return items
    return [x for x in items if (x.get('item_type')=='service')==(scope=='services')]

def render(s,c,d,ident=None,*,raw=None):
    if d['kind'] in ('shipment','return') and (not d['posted'] or d['status']=='cancel'):
        raise s.Bad('Сначала проведите документ.')
    if raw is None:
        t=c.execute('select * from templates where id=? and active=1 and kind=?',(ident,d['kind'])).fetchone()
        if not t:raise s.Bad('Выберите активный шаблон этого документа.')
        raw=t['file']
    parsed=parse(raw,profile=template_tags.profile(c,d["kind"]))
    source,repeat=parsed[:2]
    pictures,scope=parsed[-2:]
    items=select_items(d['items'],scope)
    if scope!='all' and not items:
        raise s.Bad('В документе нет '+('услуг' if scope=='services' else 'товаров')+' для этого макета.')
    f,org=fields(s,c,d)
    snap=parties(s,c,d)
    _,tax,_=printable_totals(d,org)
    f.update(template_tags.extra_values(s,c,d,snap,tax))
    detailed=waybill_keys(source)
    if detailed:f.update(torg12.form_values(d,parties(s,c,d)))
    selection=s.document_items(d,items)
    net,selected_tax,_=printable_totals(selection,org)
    f.update(zip(SELECTION_FIELDS,(len(items),Decimal(selection['total'])/100,
                '' if net is None else Decimal(net)/100,
                '' if selected_tax is None else Decimal(selected_tax)/100,
                amount_in_words(selection['total']))))
    if repeat and any('{{Ячейка}}' in str(v) for n in range(repeat[0],repeat[1]+1)
                      for _,v,_,_ in source.get(n,(15,[]))[1]):
        def slot_key(item):
            slot=item.get('slot','').casefold()
            return (not slot,[int(p) if p.isdecimal() else p for p in re.split(r'(\d+)',slot)])
        items=sorted(items,key=slot_key)
    def item_fields(i,x):
        net,rate,vat=printable_line(d,x,org)
        name=x['name']
        if x['discount']:name+=' (скидка '+str(Decimal(x['discount'])/100).replace('.',',')+'%)'
        if rate and rate!='Без НДС':name+=' (НДС '+rate+')'
        values={}
        values.update(zip(LINE,[i,x['name'],x['sku'],x['unit'],Decimal(x['qty'])/1000,Decimal(x['price'])/100,
            Decimal(x['discount'])/100,rate,'' if vat is None else Decimal(vat)/100,Decimal(x['total'])/100,
            '' if net is None else Decimal(net)/100,x.get('okei',''),x.get('package',''),
            *('' if x.get(k) is None else Decimal(x[k])/1000 for k in ('packages','gross_mass')),name,
            x.get('barcode',''),x.get('slot',''),
            *('' if x.get(k) is None else Decimal(x[k])/1000 for k in ('net_mass','per_package')),discounted_name(x)]))
        values.update(template_tags.line_values(s,c,d,x))
        if detailed:
            _,detail=torg12.item_row(i,d,x,org,s.UNIT_CODES)
            values.update(zip(WAYBILL_LINES,(detail[j][1] for j in (1,4,10))))
        return values
    art=invoice_art.load_selected(s,c,d,{invoice_art.TAGS[k][0] for _,_,k in pictures}) if pictures else {}
    return fill(s,parsed,f,items,item_fields,artwork=art)

def fill(s,parsed,f,items,item_fields,title='Документ',line_height=None,artwork=None):
    """Expand a bounded row block, retaining source order and per-item merges."""
    source,repeat,widths,landscape,styles,vertical,titles,margins,cuts,pictures,_=parsed
    picture_cells={(n,col):key for n,col,key in pictures};images=[];artwork=artwork or {}
    items=list(items)
    first,last=repeat if repeat else (0,0)
    length=last-first+1 if repeat else 0
    shift=length*(len(items)-1)
    if (max(source)+shift)*len(widths)>500000:
        raise s.Bad('Слишком большая печатная форма. Уменьшите блок строк или число позиций.')
    rows,merged,row=sheet_builder()
    header=(first or 2)-1
    header_start=header
    spans={}
    for left,a,right,b in vertical:
        if repeat and first<=a<=last:
            offsets=(length*i for i in range(len(items)))
        else:offsets=(shift if repeat and a>last else 0,)
        for offset in offsets:
            merged.append(f'<mergeCell ref="{left}{a+offset}:{right}{b+offset}"/>')
        spans[left,a]=(right,sum(source.get(i,(15,[]))[0] for i in range(a+1,b+1)))
        if b==header:header_start=min(header_start,a)
    if titles:header_start,header=titles
    def sub(v,fields):
        if not isinstance(v,str):return v
        m=TOKEN.fullmatch(v)
        return fields[m[1]] if m else TOKEN.sub(lambda m:str(fields[m[1]]),v)
    def emit(n,values,repeated=False):
        height,cells=source.get(n,(15,[]))
        filled=[(a,'' if (n,a) in picture_cells else sub(v,values),style,end) for a,v,style,end in cells]
        if repeated and line_height:
            row(max(height,line_height(widths,filled)),filled)
            return
        actual=height
        for (a,val,style,end),(_,original,_,_) in zip(filled,cells):
            if isinstance(val,str) and isinstance(original,str) and TOKEN.search(original):
                right,extra=spans.get((a,n),(end or a,0))
                width=max(1,sum(widths[column_number(a)-1:column_number(right)])*.88)
                count=sum(max(1,math.ceil(len(line)/width)) for line in val.split('\n'))
                if count>1:actual=max(actual,min(408,14*count+6-extra))
        for a,val,style,end in filled:
            tag=picture_cells.get((n,a))
            if not tag:continue
            kind,cap=invoice_art.TAGS[tag]
            art=artwork[kind]
            max_width=sum(widths[column_number(a)-1:column_number(end or a)])*7*.75-4
            max_height=actual-4
            bound=cap or (art['width'],art['height'])
            max_width=min(max_width,bound[0]*.75)
            max_height=min(max_height,bound[1]*.75)
            images.append(invoice_art.placement(kind,art,len(rows)+1,column_number(a),max_width,max_height))
        row(actual,filled)
    n=1
    while n<=max(source):
        if repeat and n==first:
            for i,x in enumerate(items,1):
                values=dict(f,**item_fields(i,x))
                for block_row in range(first,last+1):emit(block_row,values,True)
            n=last+1
        else:
            emit(n,f)
            n+=1
    breaks=tuple(n+(shift if repeat and n>=last else 0) for n in cuts)
    raw=styled_workbook(rows,merged,widths,header_start,title,s.workbook,landscape,
                           column_name(len(widths)),header,styles,breaks=breaks,margins=margins)
    return invoice_art.embed(raw,images) if images else raw
