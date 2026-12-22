"""Styled order Excel form. No runtime package dependencies."""
from decimal import Decimal
from io import BytesIO
from pathlib import Path
import math, re, zipfile
from xml.sax.saxutils import escape

def plural(n, names):
    return names[2] if 11 <= n%100 <= 14 else names[0] if n%10 == 1 else names[1] if 2 <= n%10 <= 4 else names[2]

def number_in_words(num):
    units=('', 'один','два','три','четыре','пять','шесть','семь','восемь','девять')
    female=('', 'одна','две',*units[3:])
    teens=('десять','одиннадцать','двенадцать','тринадцать','четырнадцать','пятнадцать','шестнадцать','семнадцать','восемнадцать','девятнадцать')
    tens=('', '', 'двадцать','тридцать','сорок','пятьдесят','шестьдесят','семьдесят','восемьдесят','девяносто')
    h=('', 'сто','двести','триста','четыреста','пятьсот','шестьсот','семьсот','восемьсот','девятьсот')
    scales=[None,('тысяча','тысячи','тысяч'),('миллион','миллиона','миллионов'),('миллиард','миллиарда','миллиардов'),('триллион','триллиона','триллионов'),('квадриллион','квадриллиона','квадриллионов'),('квинтиллион','квинтиллиона','квинтиллионов')]
    groups=[]; i=0
    while num:
        num, part=divmod(num,1000); n=part%100
        seq=[h[part//100]]+([teens[n-10]] if 10<=n<=19 else [tens[n//10],(female if i==1 else units)[n%10]])
        if i and part:seq.append(plural(part,scales[i]))
        if part:groups.insert(0,' '.join(x for x in seq if x))
        i+=1
    return ' '.join(groups) or 'ноль'

def amount_in_words(cents):
    rub,kop=divmod(cents,100)
    return (number_in_words(rub)+' '+plural(rub,('рубль','рубля','рублей'))+f' {kop:02d} '+plural(kop,('копейка','копейки','копеек'))).capitalize()

def column_name(n):
    name=''
    while n:
        n,digit=divmod(n-1,26)
        name=chr(65+digit)+name
    return name

def column_number(name):
    n=0
    for ch in name:
        if not 'A'<=ch<='Z':break
        n=26*n+ord(ch)-64
    return n

def _styles():
    fonts=''.join('<font>'+('<b/>' if bold else '')+f'<sz val="{size}"/><name val="Arial"/></font>' for bold,size in [(False,10),(True,11),(True,16),(True,10)])
    b=''.join(f'<{side} style="thin"><color rgb="FF555555"/></{side}>' for side in ['left','right','top','bottom'])
    styles=[(0,0,0,0,'left'),(1,0,0,0,'left'),(2,0,0,0,'left'),(3,2,1,0,'center'),
            (0,0,1,0,'center'),(0,0,1,0,'left'),(0,0,1,164,'right'),(0,0,1,165,'right'),
            (3,2,1,164,'right'),(3,2,1,0,'right'),(0,0,0,0,'left')]
    entries=''.join(f'<xf numFmtId="{n}" fontId="{f}" fillId="{fi}" borderId="{bo}" xfId="0" applyAlignment="1" applyNumberFormat="1"><alignment horizontal="{a}" vertical="center" wrapText="1"/></xf>' for f,fi,bo,n,a in styles)
    return ('<?xml version="1.0" encoding="UTF-8"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<numFmts count="2"><numFmt numFmtId="164" formatCode="#,##0.00"/><numFmt numFmtId="165" formatCode="0.###"/></numFmts>'
            f'<fonts count="4">{fonts}</fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFF0F0F0"/><bgColor indexed="64"/></patternFill></fill></fills>'
            f'<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border>{b}<diagonal/></border></borders>'
            f'<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="11">{entries}</cellXfs>'
            '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>')

def sheet_builder():
    rows=[];merged=[]
    def clean(x):return escape(re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', '', str(x)))
    def row(height,cells=()):
        n=len(rows)+1
        rs=[]
        for start,value,style,end in cells:
            ref=f'{start}{n}'
            if isinstance(value,bool):
                rs.append(f'<c r="{ref}" s="{style}" t="b"><v>{int(value)}</v></c>')
            elif isinstance(value,(Decimal,int)):
                rs.append(f'<c r="{ref}" s="{style}"><v>{value}</v></c>')
            elif value is None:
                rs.append(f'<c r="{ref}" s="{style}"/>')
            else:
                rs.append(f'<c r="{ref}" s="{style}" t="inlineStr"><is><t xml:space="preserve">{clean(value)}</t></is></c>')
            if end:
                merged.append(f'<mergeCell ref="{ref}:{end}{n}"/>')
                for code in range(column_number(start)+1,column_number(end)+1):
                    rs.append(f'<c r="{column_name(code)}{n}" s="{style}"/>')
        rows.append(f'<row r="{n}" ht="{height}" customHeight="1">'+''.join(rs)+'</row>')
    return rows,merged,row

def order_workbook(d, client, base_workbook):
    """Build the order form from the same saved numbers as the journal."""
    rows,merged,row=sheet_builder()
    def height(text,capacity,minimum):
        lines=sum(max(1,math.ceil(len(line)/capacity)) for line in text.split('\n'))
        return min(408,max(minimum,lines*15+5))
    row(height(d['organization'],90,22),[('A',d['organization'],1,'J')])
    row(12)
    date='.'.join(reversed(d['date'][:10].split('-')))
    row(29,[('A',f'ЗАКАЗ № {d["num"]:05} от {date}',2,'J')])
    row(height(client,80,20),[('A','Заказчик',1,'B'),('C',client,0,'J')])
    if d.get('address'):row(height(d['address'],80,28),[('A','Доставка',1,'B'),('C',d['address'],0,'J')])
    if d.get('due'):row(18,[('A','Срок',1,'B'),('C','.'.join(reversed(d['due'].split('-'))),0,'J')])
    row(12)
    hdr=len(rows)+1
    row(24,[('A','№',3,None),('B','Наименование товара',3,'F'),('G','Цена',3,None),('H','Кол-во',3,None),('I','Ед. изм.',3,None),('J','Сумма',3,None)])
    from vat import printable_line, printable_totals
    has_discount=False
    for i,x in enumerate(d['items'],1):
        name=x['name']
        if x.get('discount'):
            has_discount=True
            name+=f' (скидка {Decimal(x["discount"])/100:g}%)'
        _, rate, _=printable_line(d,x)
        if rate and rate!='Без НДС':name+=' (НДС '+rate+')'
        lines=sum(max(1,math.ceil(len(line)/57)) for line in name.split('\n'))
        row(min(110,max(19,lines*13+6)),[('A',i,4,None),('B',name,5,'F'),('G',Decimal(x['price'])/100,6,None),
              ('H',Decimal(x['qty'])/1000,7,None),('I',x['unit'],4,None),('J',Decimal(x['total'])/100,6,None)])
    row(25,[('A','Итого:',9,'I'),('J',Decimal(d['total'])/100,8,None)])
    _, tax, caption=printable_totals(d)
    if tax is not None:row(20,[('A',caption,9,'I'),('J',Decimal(tax)/100,8,None)])
    row(10)
    words='Итого к оплате: '+amount_in_words(d['total'])
    row(height(words,90,24),[('A',words,1,'J')])
    if has_discount:row(18,[('A','Итог включает скидки, указанные в строках.',10,'J')])
    if d.get('comment'):row(height('Комментарий: '+d['comment'],100,26),[('A','Комментарий: '+d['comment'],10,'J')])
    widths=tuple(w/256 for w in (1499,841,8813,1133,1974,1389,2486,2230,2304,2889))
    return styled_workbook(rows,merged,widths,hdr,"Заказ",base_workbook)

def styled_workbook(rows,merged,widths,hdr,title,base_workbook,landscape=False,last="J",header_end=None,styles=None,breaks=(),scale=None,margins=None):
    cols=''.join(f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>' for i,w in enumerate(widths,1))
    br=''
    if breaks:
        cuts=''.join(f'<brk id="{i}" min="0" max="16383" man="1"/>' for i in breaks)
        br=f'<rowBreaks count="{len(breaks)}" manualBreakCount="{len(breaks)}">{cuts}</rowBreaks>'
    scaling=f'scale="{scale}"' if scale else 'fitToWidth="1" fitToHeight="0"'
    options='<printOptions horizontalCentered="1"/>' if scale else ''
    pm={'left':.30,'right':.30,'top':.40,'bottom':.40,'header':.12,'footer':.12}
    if margins is not None:pm.update(margins)
    margin_xml='<pageMargins '+' '.join(f'{k}="{v:.12g}"' for k,v in pm.items())+'/>'
    sh=('<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'<sheetPr><pageSetUpPr fitToPage="{0 if scale else 1}"/></sheetPr><sheetViews><sheetView workbookViewId="0" showGridLines="0"/></sheetViews>'
        f'<cols>{cols}</cols><sheetData>{"".join(rows)}</sheetData><mergeCells count="{len(merged)}">{"".join(merged)}</mergeCells>{options}'+
        margin_xml+
        f'<pageSetup paperSize="9" orientation="{ "landscape" if landscape else "portrait" }" {scaling}/>{br}</worksheet>')
    style_rel='<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
    override='<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
    output=BytesIO()
    with zipfile.ZipFile(BytesIO(base_workbook([]))) as z, zipfile.ZipFile(output,'w',zipfile.ZIP_DEFLATED) as out:
        for member in z.namelist():
            if member=='xl/worksheets/sheet1.xml':body=sh
            else:
                body=z.read(member).decode()
                if member=='xl/_rels/workbook.xml.rels':body=body.replace('</Relationships>',style_rel+'</Relationships>')
                if member=='[Content_Types].xml':body=body.replace('</Types>',override+'</Types>')
                if member=='xl/workbook.xml':
                    body=body.replace('name="Документ"',f'name="{title}"')
                    repeat=f"""<definedName name="_xlnm.Print_Titles" localSheetId="0">'{title}'!${hdr}:${header_end or hdr}</definedName>""" if hdr else ''
                    names=f"""<definedNames><definedName name="_xlnm.Print_Area" localSheetId="0">'{title}'!$A$1:${last}${len(rows)}</definedName>{repeat}</definedNames>"""
                    body=body.replace('</workbook>',names+'</workbook>')
            out.writestr(member,body)
        out.writestr('xl/styles.xml',styles if styles is not None else _styles())
    return output.getvalue()
