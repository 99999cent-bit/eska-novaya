"""Generate data for independently designed shelf prices and barcode labels."""
from hashlib import sha256
from vat import round_ratio

LIMIT=500
KINDS={'order','invoice','shipment'}
# EAN symbol encoding (module widths); checksum is checked, never silently changed.
L=('0001101','0011001','0010011','0111101','0100011','0110001','0101111','0111011','0110111','0001011')
PARITY=('LLLLLL','LLGLGG','LLGGLG','LLGGGL','LGLLGG','LGGLLG','LGGGLL','LGLGLG','LGLGGL','LGGLGL')
# Code 128 bar/space widths in symbol-value order (0 through stop).
C128="""212222 222122 222221 121223 121322 131222 122213 122312 132212 221213
221312 231212 112232 122132 122231 113222 123122 123221 223211 221132
221231 213212 223112 312131 311222 321122 321221 312212 322112 322211
212123 212321 232121 111323 131123 131321 112313 132113 132311 211313
231113 231311 112133 112331 132131 113123 113321 133121 313121 211331
231131 213113 213311 213131 311123 311321 331121 312113 312311 332111
314111 221411 431111 111224 111422 121124 121421 141122 141221 112214
112412 122114 122411 142112 142211 241211 221114 413111 241112 134111
111242 121142 121241 114212 124112 124211 411212 421112 421211 212141
214121 412121 111143 111341 131141 114113 114311 411113 411311 113141
114131 311141 411131 211412 211214 211232 2331112""".split()

def inverse(bits):
    return bits.translate(str.maketrans('01','10'))

def barcode(value):
    """Return quiet zones plus complete EAN or Code 128 modules. No GS1 claims."""
    if not value:raise ValueError('Штрихкод не заполнен.')
    numeric=value.isascii() and value.isdigit()
    if numeric and len(value) in (8,13):
        check=(10-sum(int(d)*(3 if i%2==0 else 1) for i,d in enumerate(reversed(value[:-1])))%10)%10
        if check!=int(value[-1]):raise ValueError('Неверная контрольная цифра EAN.')
        if len(value)==13:
            left=''.join(L[int(n)] if p=='L' else inverse(L[int(n)])[::-1] for n,p in zip(value[1:7],PARITY[int(value[0])]))
            right=value[7:]
            bits='0'*11+'101'+left+'01010'+''.join(inverse(L[int(n)]) for n in right)+'101'+'0'*7
        else:
            bits='0'*7+'101'+''.join(L[int(n)] for n in value[:4])+'01010'+''.join(inverse(L[int(n)]) for n in value[4:])+'101'+'0'*7
        return ('EAN-'+str(len(value)),bits)
    if numeric and len(value)%2==0:
        codes=[105]+[int(value[i:i+2]) for i in range(0,len(value),2)]
    elif all(32<=ord(c)<=126 for c in value):
        codes=[104]+[ord(c)-32 for c in value]
    else:raise ValueError('Поддерживаются EAN и Code 128 с печатными ASCII-символами.')
    codes.extend([(codes[0]+sum(i*x for i,x in enumerate(codes[1:],1)))%103,106])
    bits='0'*10+''.join(''.join(('1' if n%2==0 else '0')*int(w) for n,w in enumerate(C128[x])) for x in codes)+'0'*10
    if len(bits)>216:raise ValueError('Штрихкод слишком длинный для этикетки 58×40 мм.')
    return ('Code 128',bits)

def options(s,c,p):
    doc=None
    rows=[]
    if p.get('doc') is not None:
        doc=s.get(c,s.parse_id(p['doc']))
        if doc['kind'] not in KINDS or doc['status']=='cancel' or (doc['kind']=='shipment' and not doc['posted']):
            raise s.Bad('Выберите действующий документ продажи. Отгрузку нужно провести.')
        if doc['rev']!=p.get('rev'):raise s.Bad('Документ изменился. Откройте карточку заново.')
        for i,x in enumerate(doc['items']):
            rows.append(dict(key=i+1,name=x['name'],sku=x['sku'],unit=x['unit'],barcode=x.get('barcode',''),
                             qty=x['qty'],price=round_ratio(x['total']*1000,x['qty'])))
    else:
        ids=p.get('products')
        if not isinstance(ids,list) or not 1<=len(ids)<=LIMIT:raise s.Bad('Выберите от 1 до 500 товаров.')
        ids=[s.parse_id(x) for x in ids]
        if len(set(ids))!=len(ids):raise s.Bad('Товар выбран повторно.')
        for ident in ids:
            row=c.execute('select id,name,sku,unit,barcode,price from catalog where id=?',(ident,)).fetchone()
            if not row:raise s.Bad('Справочник изменился. Обновите список.')
            rows.append(dict(key=ident,**{k:row[k] for k in ('name','sku','unit','barcode','price')},qty=1000))
    company=doc['organization'] if doc else s.settings(c)['organization']
    token=sha256(s.dump([company,rows]).encode()).hexdigest()
    for row in rows:
        try:row['symbology'],_=barcode(row['barcode']);row['error']=''
        except ValueError as exc:row['error']=str(exc)
    return dict(rows=rows,limit=LIMIT,token=token,company=company)

def prepare(s,c,p):
    data=options(s,c,p)
    if p.get('token')!=data['token']:raise s.Bad('Данные изменились. Откройте печать заново.')
    kind=p.get('format')
    if kind not in ('price','thermal'):raise s.Bad('Выберите вид печати.')
    paper=p.get('paper')
    if paper not in ('a4','roll') or (kind=='price' and paper!='a4'):raise s.Bad('Неподдерживаемый тип бумаги.')
    entries=p.get('rows')
    if not isinstance(entries,list) or not entries or len(entries)>LIMIT:raise s.Bad('Выберите позиции для печати.')
    available={row['key']:row for row in data['rows']}
    result=[]
    count=0
    for entry in entries:
        if not isinstance(entry,dict):raise s.Bad('Некорректная позиция.')
        key=s.parse_id(entry.get('key'))
        row=available.pop(key,None)
        copies=entry.get('copies')
        if not row or type(copies)!=int or not 1<=copies<=LIMIT or count+copies>LIMIT:
            raise s.Bad('Проверьте выбранные позиции и число экземпляров (до 500).')
        item={**row,'copies':copies}
        if kind=='thermal':
            if row['error']:raise s.Bad(row['name']+' · '+row['error'])
            item['symbology'],item['modules']=barcode(row['barcode'])
        result.append(item)
        count+=copies
    return dict(format=kind,paper=paper,count=count,company=data['company'],rows=result)
