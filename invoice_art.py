"""Private local invoice artwork. Versions are immutable; documents store only IDs."""
from base64 import b64decode, b64encode
from binascii import Error as B64Error
from io import BytesIO
from importlib.util import find_spec
from xml.etree import ElementTree as ET
from zipfile import ZipFile, ZIP_DEFLATED

KINDS={'director':'Подпись руководителя','accountant':'Подпись бухгалтера','stamp':'Печать организации'}
FORM='invoice-art'
TITLE='Счёт с факсимиле'
MAX_BYTES=400000
SCHEMA="""
create table if not exists invoice_art_version(
 id integer primary key, organization text not null, kind text not null, signer text not null,
 png blob not null, width integer not null, height integer not null);
create table if not exists invoice_art_current(
 organization text not null, kind text not null,
 version integer not null references invoice_art_version(id),
 primary key(organization,kind));
"""
def available():
    return find_spec('PIL') is not None

def current(c,org):
    return {r['kind']:r['version'] for r in c.execute(
        'select kind,version from invoice_art_current where organization=?',(org,))}

def match(c,org,requisites,versions):
    result={}
    for kind,ident in versions.items():
        name=org if kind=='stamp' else requisites.get(kind,'')
        if not name or kind not in KINDS:continue
        row=c.execute('select 1 from invoice_art_version where id=? and organization=? and kind=? and signer=?',
                      (ident,org,kind,name)).fetchone()
        if row:result[kind]=ident
    return result

def eligible(c,org,requisites):
    return match(c,org,requisites,current(c,org))

def info(s,c,org):
    current_versions=current(c,org)
    return dict(available=available(),current=current_versions,
                eligible=match(c,org,s.settings(c).get('requisites',{}),current_versions),maxBytes=MAX_BYTES)

def normalize(s,encoded):
    if not available():
        raise s.Bad('Для загрузки изображений установите Pillow из requirements-print.txt.')
    if not isinstance(encoded,str) or len(encoded)>((MAX_BYTES+2)//3)*4:
        raise s.Bad('Изображение должно быть PNG или JPEG размером до 400 КБ.')
    from PIL import Image, ImageOps, UnidentifiedImageError
    try:
        raw=b64decode(encoded,validate=True)
        if not raw or len(raw)>MAX_BYTES:raise ValueError()
        with Image.open(BytesIO(raw),formats=['PNG','JPEG']) as im:
            if im.width>1600 or im.height>1600 or getattr(im,'n_frames',1)!=1:raise ValueError()
            im.verify()
        with Image.open(BytesIO(raw),formats=['PNG','JPEG']) as im:
            loaded=ImageOps.exif_transpose(im).convert('RGBA')
            # New pixel-only image: do not copy source metadata, profile or text.
            loaded.thumbnail((800,800),Image.Resampling.LANCZOS)
            clean=Image.frombytes('RGBA',loaded.size,loaded.tobytes())
            out=BytesIO();clean.save(out,format='PNG',optimize=True)
            data=out.getvalue()
            if len(data)>MAX_BYTES:raise ValueError()
            return data,clean.width,clean.height
    except (B64Error,ValueError,OSError,UnidentifiedImageError,Image.DecompressionBombError) as exc:
        raise s.Bad('Нужен корректный однокадровый PNG/JPEG до 400 КБ и 1600×1600; уменьшите сложное изображение.') from exc

def save(s,c,p):
    settings=s.settings(c);org=settings['organization']
    kind=p.get('kind')
    if not isinstance(kind,str) or kind not in KINDS or p.get('organization')!=org:
        raise s.Bad('Организация или вид изображения изменились. Обновите настройки.')
    before=current(c,org).get(kind,0)
    if type(p.get('expected')) is not int or p['expected']!=before:
        raise s.Bad('Изображение изменилось. Обновите настройки.')
    action=p.get('action')
    if action=='remove':
        c.execute('delete from invoice_art_current where organization=? and kind=?',(org,kind))
    elif action=='replace':
        if p.get('confirmed') is not True:raise s.Bad('Подтвердите право использовать это изображение.')
        name=org if kind=='stamp' else settings.get('requisites',{}).get(kind,'')
        if not name:raise s.Bad('Сначала укажите ФИО подписанта в реквизитах организации.')
        if p.get('signer')!=name:raise s.Bad('ФИО подписанта изменилось. Обновите настройки.')
        data,w,h=normalize(s,p.get('file'))
        ident=c.execute('insert into invoice_art_version(organization,kind,signer,png,width,height) values(?,?,?,?,?,?)',
                        (org,kind,name,data,w,h)).lastrowid
        c.execute('insert into invoice_art_current values(?,?,?) on conflict(organization,kind) do update set version=excluded.version',
                  (org,kind,ident))
    else:raise s.Bad('Неизвестное действие.')
    return info(s,c,org)

def ready(d):
    m=d.get('invoice_art',{})
    return d['kind']=='invoice' and d['status']!='cancel' and bool(m.get('director') and m.get('stamp'))

def load(s,c,d):
    if not ready(d):raise s.Bad('Для счёта сохраните подпись руководителя и печать, затем обновите изображения в счёте.')
    result={}
    req=d.get('invoice_snapshot',{}).get('org',{})
    if match(c,d['organization'],req,d['invoice_art'])!=d['invoice_art']:
        raise s.Bad('Изображения не соответствуют сохранённым подписантам. Обновите реквизиты и изображения.')
    for kind,ident in d.get('invoice_art',{}).items():
        if kind not in KINDS:continue
        row=c.execute('select png,width,height from invoice_art_version where id=? and organization=? and kind=?',
                      (ident,d['organization'],kind)).fetchone()
        if not row:raise s.Bad('Сохранённое изображение недоступно. Обновите изображения в счёте.')
        result[kind]=dict(row)
    return result

def refresh(s,c,p):
    d=s.get(c,s.parse_id(p.get('id')))
    if d['kind']!='invoice' or d['status']=='cancel' or type(p.get('rev')) is not int or p['rev']!=d['rev']:
        raise s.Bad('Счёт изменился или недействителен. Откройте его заново.')
    if d['organization']!=s.settings(c)['organization']:
        raise s.Bad('Изображения доступны только для текущей организации.')
    import json
    body=json.loads(c.execute('select body from docs where id=?',(d['id'],)).fetchone()[0])
    if not body.get('invoice_snapshot'):body['invoice_snapshot']=s.invoice_snapshot(c,d,d.get('consignee'))
    body['invoice_art']=eligible(c,d['organization'],body['invoice_snapshot']['org'])
    c.execute('update docs set body=?,rev=rev+1 where id=?',(s.dump(body),d['id']))
    s.workflow.history(c,d['id'],'Обновлены изображения для факсимильного бланка')
    return s.present(c,s.get(c,d['id']),True)

# Only drawings generated by ESKA are read back for browser printing. User
# layout imports still reject drawings; they do not use this code.
REL='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PKG='http://schemas.openxmlformats.org/package/2006/relationships'
XDR='http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
A='http://schemas.openxmlformats.org/drawingml/2006/main'
EMU=12700
OFFSET=2

def placement(kind,art,row,col,max_width,max_height):
    scale=min(max_width/art['width'],max_height/art['height'])
    return dict(kind=kind,png=art['png'],row=row,col=col,
                width=round(art['width']*scale*EMU),height=round(art['height']*scale*EMU))

def embed(raw,images):
    anchors=[];rels=[]
    for i,im in enumerate(images,1):
        cx,cy=im['width'],im['height']
        anchors.append(f'<xdr:oneCellAnchor><xdr:from><xdr:col>{im["col"]-1}</xdr:col><xdr:colOff>{OFFSET*EMU}</xdr:colOff><xdr:row>{im["row"]-1}</xdr:row><xdr:rowOff>{OFFSET*EMU}</xdr:rowOff></xdr:from><xdr:ext cx="{cx}" cy="{cy}"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="{i}" name="{im["kind"]}"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId{i}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>')
        rels.append(f'<Relationship Id="rId{i}" Type="{REL}/image" Target="../media/invoice-art-{i}.png"/>')
    drawing=f'<xdr:wsDr xmlns:xdr="{XDR}" xmlns:a="{A}" xmlns:r="{REL}">{"".join(anchors)}</xdr:wsDr>'
    output=BytesIO()
    with ZipFile(BytesIO(raw)) as z,ZipFile(output,'w',ZIP_DEFLATED) as out:
        for name in z.namelist():
            data=z.read(name)
            if name=='xl/worksheets/sheet1.xml':
                data=data.replace(b'</worksheet>',f'<drawing xmlns:r="{REL}" r:id="rId1"/></worksheet>'.encode())
            elif name=='[Content_Types].xml':
                data=data.replace(b'</Types>',b'<Default Extension="png" ContentType="image/png"/><Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>')
            out.writestr(name,data)
        out.writestr('xl/worksheets/_rels/sheet1.xml.rels',f'<Relationships xmlns="{PKG}"><Relationship Id="rId1" Type="{REL}/drawing" Target="../drawings/drawing1.xml"/></Relationships>')
        out.writestr('xl/drawings/drawing1.xml',drawing)
        out.writestr('xl/drawings/_rels/drawing1.xml.rels',f'<Relationships xmlns="{PKG}">{"".join(rels)}</Relationships>')
        for i,im in enumerate(images,1):out.writestr(f'xl/media/invoice-art-{i}.png',im['png'])
    return output.getvalue()

def grid_images(z):
    ns='{'+XDR+'}'
    anchors=ET.fromstring(z.read('xl/drawings/drawing1.xml'))
    result=[]
    for i,anchor in enumerate(anchors,1):
        start=anchor.find(ns+'from');ext=anchor.find(ns+'ext')
        kind=anchor.find('.//'+ns+'cNvPr').get('name')
        data=z.read(f'xl/media/invoice-art-{i}.png')
        result.append(dict(row=int(start.findtext(ns+'row'))+1,col=int(start.findtext(ns+'col'))+1,
                           width=int(ext.get('cx'))/EMU,height=int(ext.get('cy'))/EMU,
                           label=KINDS[kind],png=b64encode(data).decode('ascii')))
    return result
