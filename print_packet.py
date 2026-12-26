"""Local printing of a selection of forms belonging to a single sale."""
import importlib.util
from io import BytesIO
import os
from pathlib import Path
import shutil
import subprocess
import tempfile
from zipfile import ZipFile

import acceptance_print, invoice_art, transport_print
import templates
import workflow

FORMS={
    'order':(('order','Заказ покупателя'),('spec','Спецификация')),
    'invoice':(('invoice','Счёт на оплату'),('spec','Спецификация')),
    'shipment':(('waybill','ТОРГ-12 · книжная A4'),('movement','Расходная накладная'),
                ('picking','Сборочный лист'),('upd','УПД · проект'),('landscape','ТОРГ-12 · альбомная'))+tuple(acceptance_print.FORMS.items())+((transport_print.FORM,transport_print.TITLE),),
    'return':(('movement','Возврат покупателя'),),
}
LIMIT=50

def tools():
    office=shutil.which('soffice') or shutil.which('libreoffice')
    if not office:
        paths=[Path('/Applications/LibreOffice.app/Contents/MacOS/soffice')]
        for key in ('ProgramFiles','ProgramFiles(x86)'):
            if os.environ.get(key):paths.append(Path(os.environ[key])/'LibreOffice/program/soffice.com')
        office=next((str(p) for p in paths if p.is_file()),None)
    return office,shutil.which('pdfunite'),importlib.util.find_spec('pypdf') is not None

def available():
    office,merge,python_pdf=tools()
    return bool(office and (merge or python_pdf))

def options(s,c,source):
    if source['kind'] not in FORMS or source['status']=='cancel':
        raise s.Bad('Выберите действующий документ продажи.')
    if source['kind'] in ('return','shipment') and not source['posted']:
        raise s.Bad('Сначала проведите документ.')
    docs={d['id']:d for d in s.linked(c,source)}
    deals={r['source']:r for r in c.execute('select source,number,rev from deals') if r['source'] in docs}
    layouts=[t for t in templates.listing(c) if t['active']]
    result=[]
    for d in sorted(docs.values(),key=lambda d:(d['id']!=source['id'],d['id'])):
        kind=d['kind']
        if kind not in FORMS or d['status']=='cancel' or (not d['posted'] and kind in ('shipment','return')):continue
        parent=d
        while parent and parent['id'] not in deals:parent=docs.get(parent['parent'])
        contract=deals[parent['id']] if parent else None
        version=[d['rev'],contract['source'] if contract else 0,contract['rev'] if contract else 0]
        goods=s.stock_items(d['items'])
        goods_forms={'waybill','movement','picking','landscape',transport_print.FORM}
        forms=[dict(form=key,title=label,version=version) for key,label in FORMS[kind]
               if (key not in goods_forms or goods)
               and (key not in acceptance_print.FORMS or acceptance_print.available(d,key))]
        if invoice_art.ready(d):forms.append(dict(form=invoice_art.FORM,title=invoice_art.TITLE,version=version))
        if d['id'] in deals:
            forms.append(dict(form='contract',title='Договор № '+deals[d['id']]['number'],version=version))
        for t in layouts:
            if t['kind']==kind and (t['scope']=='all' or templates.select_items(d['items'],t['scope'])):
                forms.append(dict(form='layout-'+str(t['id']),title=t['title'],version=version+[t['rev']]))
        result.append(dict(id=d['id'],kind=kind,num=d['num'],date=d['date'],forms=forms))
    return result

def export(s,c,d,key):
    if key==invoice_art.FORM:return s.invoice_art_export(c,d)
    if key==transport_print.FORM:return s.transport_export(c,d)
    if key in acceptance_print.FORMS:return s.supplemental_export(c,d,key)
    if key.startswith('layout-'):return templates.render(s,c,d,int(key[7:]))
    writers={'order':s.order_export,'invoice':s.invoice_export,'spec':s.specification_export,
             'movement':s.movement_export,'picking':s.picking_export,'upd':s.upd_export,
             'waybill':lambda c,d:s.waybill_export(c,d,True),'landscape':s.waybill_export,
             'contract':lambda c,d:workflow.contract_book(s,c,d['id'])}
    return writers[key](c,d)

def prepare(s,c,p):
    source=s.get(c,s.parse_id(p.get('source')))
    if type(p.get('rev')) is not int or source['rev']!=p.get('rev'):raise s.Bad('Карточка изменилась. Откройте её заново.')
    forms={(doc['id'],item['form']):item for doc in options(s,c,source) for item in doc['forms']}
    rows=p.get('rows')
    if not isinstance(rows,list) or not 1<=len(rows)<=LIMIT:raise s.Bad('Отметьте формы для печати.')
    seen=set()
    selected=[]
    total=0
    for row in rows:
        if not isinstance(row,dict):raise s.Bad('Проверьте состав комплекта.')
        ident=s.parse_id(row.get('id'))
        key=s.txt(row,'form')
        item=forms.get((ident,key))
        version=row.get('version')
        if not item or not isinstance(version,list) or any(type(v) is not int for v in version) or item['version']!=version or (ident,key) in seen:
            raise s.Bad('Документ или макет изменился. Откройте комплект заново.')
        seen.add((ident,key))
        count=row.get('copies')
        if type(count)!=int or count<1 or total+count>LIMIT:
            raise s.Bad(f'Выберите от 1 до {LIMIT} экземпляров на весь комплект.')
        total+=count
        selected.append((ident,key,count))
    return [(key,count,export(s,c,s.get(c,ident),key)) for ident,key,count in selected]

def print_data(books):
    return [dict(form=key,copies=count,grid=workflow.print_grid(raw,custom=key.startswith('layout-') or key in acceptance_print.FORMS or key in (invoice_art.FORM,transport_print.FORM),images=key==invoice_art.FORM))
            for key,count,raw in books]

def xlsx_archive(books):
    """Keep the original workbook bytes and the same form/copy order as PDF."""
    buffer=BytesIO()
    with ZipFile(buffer,'w') as archive:
        for index,(key,count,data) in enumerate(books,1):
            for copy in range(1,count+1):
                archive.writestr(f'{index:02d}-{key}-{copy:02d}.xlsx',data)
    return buffer.getvalue()


def pdf(s,books):
    office,merge,python_pdf=tools()
    if not office or not (merge or python_pdf):
        raise s.Bad('Для автоматической загрузки PDF нужны LibreOffice и pdfunite или pypdf. Выберите печать в браузере.')
    # Convert only regenerated workbooks, never the original files supplied by users.
    with tempfile.TemporaryDirectory(prefix='eska-print-') as tmp:
        folder=Path(tmp).resolve()
        files=[]
        ordered=[]
        for i,(_,copies,data) in enumerate(books):
            path=folder/f'form-{i}.xlsx'
            path.write_bytes(data)
            files.append(str(path))
            ordered.extend([path.with_suffix('.pdf')]*copies)
        def run(args):
            subprocess.run(args,cwd=folder,stdin=subprocess.DEVNULL,stdout=subprocess.DEVNULL,
                           stderr=subprocess.DEVNULL,check=True,timeout=240)
        dest=folder/'set.pdf'
        try:
            run([office,'-env:UserInstallation='+(folder/'profile').as_uri(),'--headless','--norestore',
                 '--convert-to','pdf:calc_pdf_Export','--outdir',str(folder),*files])
            if not all(p.is_file() and p.stat().st_size>0 for p in ordered):
                raise s.Bad('Не удалось преобразовать все формы. Проверьте макеты или выберите печать в браузере.')
            if len(ordered)==1:dest=ordered[0]
            elif merge:run([merge,*map(str,ordered),str(dest)])
            else:
                from pypdf import PdfWriter
                from pypdf.errors import PyPdfError
                writer=PdfWriter()
                try:
                    for part in ordered:writer.append(str(part))
                    writer.write(str(dest))
                except PyPdfError as exc:
                    raise s.Bad('Не удалось объединить страницы PDF. Выберите печать в браузере.') from exc
                finally:writer.close()
            result=dest.read_bytes()
            if not result.startswith(b'%PDF-'):raise s.Bad('Не удалось собрать PDF.')
            return result
        except s.Bad:raise
        except (OSError,subprocess.SubprocessError,ValueError,ImportError) as exc:
            raise s.Bad('Ошибка сборки PDF. Проверьте LibreOffice или выберите печать в браузере.') from exc
