"""One-sheet XLSX templates. Rebuild the workbook from plain cells, merges, sizes and styles."""
from base64 import b64decode
from decimal import Decimal
from io import BytesIO
from xml.etree import ElementTree as ET
import re,zipfile
from order_print import amount_in_words,sheet_builder,styled_workbook
from vat import printable_line,printable_totals

SCHEMA="""create table if not exists templates(
 id integer primary key, kind text not null, title text not null, file blob not null, active integer not null default 1,
 rev integer not null default 1, unique(kind,title));"""
NS='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
TOKEN=re.compile(r'\{\{([^{}]+)\}\}')
LINE=('№','Товар','Артикул','Ед','Количество','Цена','Скидка','Ставка','НДССтроки','Сумма')
FIXED=('Номер','Дата','Документ','Организация','ИНН','КПП','Банк','БИК','РасчётныйСчёт','КоррСчёт','АдресОрганизации','Контрагент','ИННКонтрагента','КППКонтрагента','АдресКонтрагента','Склад','АдресДоставки','Комментарий','Основание','Договор','Итого','НДС','Прописью')
def example(base):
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

def parse(raw):
    def require(ok,message='Поддерживается один лист XLSX, до 26 столбцов и 400 строк.'):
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
        require(not any(re.search('vbaProject|externalLinks|embeddings|drawings|media/',n,re.I) for n in names),'Макросы, изображения и внешние ссылки не поддерживаются.')
        require(len(list(read('xl/workbook.xml').iter(NS+'sheet')))==1)
        sheet=read('xl/worksheets/sheet1.xml')
        require(not any(t.tag==NS+'f' for t in sheet.iter()),'Вместо формул используйте поля из словаря.')
        styles=read('xl/styles.xml')
        require(styles.tag==NS+'styleSheet')
        for child in list(styles):
            if child.tag not in {NS+k for k in ('numFmts','fonts','fills','borders','cellStyleXfs','cellXfs','cellStyles','dxfs','tableStyles','colors')}:styles.remove(child)
        strings=[text(si) for si in read('xl/sharedStrings.xml').iter(NS+'si')] if 'xl/sharedStrings.xml' in names else []
        widths=[12.0]*26
        for el in sheet.iter(NS+'col'):
            for i in range(max(1,int(el.get('min'))),min(26,int(el.get('max')))+1):
                widths[i-1]=min(130,max(1,float(el.get('width','12'))))
        landscape=any(t.get('orientation')=='landscape' for t in sheet.iter(NS+'pageSetup'))
        merges={};occupied=set();end=1
        for item in sheet.iter(NS+'mergeCell'):
            m=re.fullmatch(r'([A-Z])(\d+):([A-Z])(\d+)',item.get('ref'))
            require(m and m[2]==m[4] and m[1]<m[3],'Объединяйте ячейки только в пределах одной строки.')
            merges[m[1]+m[2]]=m[3];end=max(end,ord(m[3])-64)
            for i in range(ord(m[1])+1,ord(m[3])+1):occupied.add(chr(i)+m[2])
        rows={};repeat=set();found=False
        for row in sheet.iter(NS+'row'):
            n=int(row.get('r'))
            require(1<=n<=400)
            cells=[]
            for cell in row.findall(NS+'c'):
                pos=cell.get('r')
                require(re.fullmatch('[A-Z]'+str(n),pos))
                if pos in occupied:continue
                end=max(end,ord(pos[0])-64)
                style=int(cell.get('s',0))
                require(0<=style<len(styles.find(NS+'cellXfs')))
                t=cell.get('t','n')
                v=cell.findtext(NS+'v')
                if t=='inlineStr':v=text(cell)
                elif t=='s':v=strings[int(v)]
                elif t=='n' and v is not None:
                    v=Decimal(v);require(v.is_finite())
                if isinstance(v,str):
                    require(len(v)<=6000)
                    for key in TOKEN.findall(v):
                        found=True
                        require(key in FIXED+LINE,'Неизвестное поле «'+key[:60]+'».')
                        if key in LINE:repeat.add(n)
                cells.append((pos[0],v,style,merges.get(pos)))
            rows[n]=(min(408,max(1,float(row.get('ht',20)))),cells)
        require(found,'Добавьте поля из словаря, например {{Номер}}.')
        require(len(repeat)<=1,'Все поля позиции должны быть в одной строке.')
        return rows,next(iter(repeat),None),widths[:end],landscape,ET.tostring(styles,encoding='utf-8',xml_declaration=True)

def save(s,c,p):
    if p.get('id'):
        row=c.execute('update templates set active=1-active,rev=rev+1 where id=? and rev=?',(s.parse_id(p['id']),s.parse_id(p.get('rev'))))
        if not row.rowcount:raise s.Bad('Обновите список шаблонов.')
        return {'ok':True}
    kind=s.txt(p,'kind');title=s.txt(p,'title',80)
    if kind not in s.TITLES or not title:raise s.Bad('Заполните название и вид документа.')
    try:
        raw=b64decode(p.get('file',''),validate=True)
        parse(raw)
    except ValueError as ex:raise s.Bad(str(ex) or 'Проверьте формат XLSX.')
    except Exception:raise s.Bad('Не удалось разобрать XLSX. Скачайте пример и проверьте структуру.')
    if c.execute('select 1 from templates where kind=? and title=?',(kind,title)).fetchone():raise s.Bad('Выберите другое название для новой версии.')
    return dict(id=c.execute('insert into templates(kind,title,file) values(?,?,?)',(kind,title,raw)).lastrowid)

def render(s,c,d,ident):
    t=c.execute('select * from templates where id=? and active=1 and kind=?',(ident,d['kind'])).fetchone()
    if not t:raise s.Bad('Выберите активный шаблон этого документа.')
    source,repeat,widths,landscape,styles=parse(t['file'])
    snap=d.get('invoice_snapshot') or d.get('shipment_snapshot') or d.get('order_snapshot')
    if not snap:snap=s.invoice_snapshot(c,d) if d['client'] else {'org':{},'payer':{}}
    snap=s.with_contract(c,d,snap)
    org=snap['org'];buyer=snap['payer']
    _,tax,caption=printable_totals(d)
    f=dict(zip(FIXED,[
        f"{d['num']:05}",'.'.join(reversed(d['date'][:10].split('-'))),s.TITLES[d['kind']],d['organization'],
        *(org.get(k,'') for k in ('inn','kpp','bank_name','bank_bik','bank_account','bank_corr','legal_address')),
        *(buyer.get(k,'') for k in ('name','inn','kpp','legal_address')),
        d['warehouse'],d['address'],d['comment'],snap.get('basis',''),snap.get('contract',''),Decimal(d['total'])/100,
        '' if tax is None else caption if caption=='Без НДС' else Decimal(tax)/100,amount_in_words(d['total'])]))
    rows,merged,row=sheet_builder()
    def sub(v,fields):
        if not isinstance(v,str):return v
        m=TOKEN.fullmatch(v)
        return fields[m[1]] if m else TOKEN.sub(lambda m:str(fields[m[1]]),v)
    for n in range(1,max(source)+1):
        height,cells=source.get(n,(15,[]))
        for i,x in enumerate(d['items'] if repeat==n else [None],1):
            values=f.copy()
            if x:
                _,rate,vat=printable_line(d,x)
                values.update(zip(LINE,[i,x['name'],x['sku'],x['unit'],Decimal(x['qty'])/1000,Decimal(x['price'])/100,
                    Decimal(x['discount'])/100,rate,'' if vat is None else Decimal(vat)/100,Decimal(x['total'])/100]))
            row(height,[(a,sub(v,values),style,end) for a,v,style,end in cells])
    data=styled_workbook(rows,merged,widths,max(1,(repeat or 2)-1),'Документ',s.workbook,landscape,chr(64+len(widths)))
    out=BytesIO()
    with zipfile.ZipFile(BytesIO(data)) as original, zipfile.ZipFile(out,'w',zipfile.ZIP_DEFLATED) as z:
        for path in original.namelist():
            z.writestr(path,styles if path=='xl/styles.xml' else original.read(path))
    return out.getvalue()
