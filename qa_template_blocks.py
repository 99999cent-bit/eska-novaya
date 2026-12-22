"""Synthetic multi-row layout: validation, order, merges, export and browser print."""
import base64, io, json, os, re, subprocess, sys, tempfile
from pathlib import Path
from urllib.error import HTTPError
from urllib.request import Request, urlopen
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.worksheet.pagebreak import Break
from playwright.sync_api import sync_playwright, expect
import fitz

ROOT=Path(__file__).parent.resolve()
START='<jx:forEach items="${o.positions}" var="position">'
END='</jx:forEach>'

def layout():
    w=Workbook();s=w.active
    s['A1']='Поставка ${o.name}';s.merge_cells('A1:D2')
    s['A3']='№';s['B3']='Товар';s['D3']='Количество'
    s['A4']=START+'{{№}}';s.merge_cells('A4:A6')
    s['B4']='${position.good.name}';s.merge_cells('B4:C4')
    s['D4']='${position.quantity}';s['D4'].number_format='0.00'
    s['B5']='Артикул: ${position.good.productCode}';s.merge_cells('B5:C6')
    s['D5']='Сумма';s['D6']='{{Сумма}}'+END;s['D6'].number_format='0.00'
    s['A7']='Итого';s.merge_cells('A7:C8');s['D8']='${o.sum.sum / 100}'
    s['D8'].number_format='0.00';s['A9']='Конец'
    s['B4'].font=Font(name='Arial',size=13,bold=True,color='244767')
    s['B4'].fill=PatternFill('solid',fgColor='DCE8F2')
    s['B5'].alignment=Alignment(wrap_text=True,vertical='center')
    s['D6'].border=Border(bottom=Side(style='double',color='111111'))
    for i in range(1,10):s.row_dimensions[i].height=18 if i!=4 else 29
    for col,width in zip('ABCD',(6,25,25,18)):s.column_dimensions[col].width=width
    s.page_setup.orientation='landscape';s.page_setup.paperSize=9
    s.print_title_rows='3:3';s.row_breaks.append(Break(id=6))
    return w

def encoded(w):
    data=io.BytesIO();w.save(data);return data.getvalue()

def test(td):
    def start():
        p=subprocess.Popen([sys.executable,str(ROOT/'server.py'),'--port','0','--no-browser','--db',str(td/'db.sqlite')],stdout=subprocess.PIPE,text=True)
        return p,p.stdout.readline().strip().split()[1]
    proc,url=start()
    def api(path,obj=None):
        with urlopen(Request(url+'api/'+path,data=json.dumps(obj).encode() if obj is not None else None,headers={'Content-Type':'application/json'}),timeout=60) as res:
            return json.load(res) if 'json' in res.headers.get('Content-Type','') else res.read()
    def upload(w,title='Блок позиций',kind='order'):
        return dict(kind=kind,title=title,file=base64.b64encode(encoded(w)).decode())
    def bad(path,obj=None,contains=None):
        try:api(path,obj)
        except HTTPError as ex:
            assert ex.code==400,(ex.code,ex.read())
            if contains:assert contains in json.load(ex)['error']
        else:raise AssertionError(path)
    def download(d,l):return f'docs/{d["id"]}/layout-{l}'
    def print_path(d,l,lr=1,rev=None):return f'docs/{d["id"]}/print-layout-{l}?rev={d["rev"] if rev is None else rev}&layoutRev={lr}'
    try:
        client=api('clients',dict(name='Учебный заказчик'))['id']
        catalog=[api('catalog',dict(name=('=Т' if i==1 else 'Т')+f'овар T{i:04}',sku=f'{i:05}'))['id'] for i in range(1,61)]
        def doc(n):return api('docs',dict(kind='order',client=client,posted=True,vat_mode='without',
                      items=[dict(product=catalog[i%60],qty='2.5',price='8.24') for i in range(n)]))
        docs=[doc(n) for n in (1,2,60)]
        # All invalid workbooks must be refused without changing the layout list.
        variants=[]
        w=layout();w.active['A4']='{{№}}';w.active['D6']='{{Сумма}}';variants.append(w)
        w=layout();w.active['A4']=START+START+'{{№}}';variants.append(w)
        w=layout();w.active['A4']='{{№}}';w.active['D6']='{{Сумма}}'+END+START;variants.append(w)
        w=layout();w.active['A3']='${position.good.name}';variants.append(w)
        w=layout();w.active.unmerge_cells('A4:A6');w.active.merge_cells('A3:A6');variants.append(w)
        w=layout();w.active['D6']='{{Сумма}}';w.active['D27']='{{Сумма}}'+END;variants.append(w)
        w=layout();w.active.row_breaks.append(Break(id=5));variants.append(w)
        w=layout();w.active['B5']='${unsupported()}';variants.append(w)
        for w in variants:bad('layouts',upload(w,'Неверный'))
        bad('layouts',upload(layout(),'Журнал','list-order'))
        bad('layouts',upload(layout(),'Платёж','payment'))
        assert not api('data')['layoutInfo']['templates']
        bad('layout-example-block/payment')
        bad('layout-example-block/list-order')
        # Upload and select using the actual mobile UI.
        raw=encoded(layout());path=td/'block.xlsx';path.write_bytes(raw)
        with sync_playwright() as pw:
            br=pw.chromium.launch(executable_path=os.environ.get('CHROMIUM') or None,args=['--no-sandbox'])
            p=br.new_page(locale='ru-RU',viewport={'width':430,'height':920},is_mobile=True,has_touch=True)
            p.set_default_timeout(7000);p.goto(url)
            errors=[];p.on('pageerror',lambda e:errors.append(str(e)))
            def click(t):p.get_by_role('button',name=t,exact=True).click()
            click('Моя компания');click('Печатные формы')
            with p.expect_download() as grab:p.get_by_role('link',name='Основа с блоком строк').click()
            sample=load_workbook(io.BytesIO(grab.value.path().read_bytes()))
            assert sample.active['B5'].value=='${position.good.name}' and 'A5:A6' in sample.active.merged_cells
            p.locator('#layout-form input[name=title]').fill('Блок позиций')
            p.locator('#layout-form input[type=file]').set_input_files(path);click('Загрузить шаблон')
            expect(p.locator('#main tbody')).to_contain_text('Блок позиций')
            click('Продажи');click('00002');p.locator('summary').filter(has_text='Печать').click()
            with p.expect_download() as grab:p.get_by_role('link',name='Блок позиций · Excel').click()
            wb=load_workbook(io.BytesIO(grab.value.path().read_bytes()));assert wb.active['B7'].value=='Товар T0002'
            p.evaluate("() => {delete document.body.dataset.printed; window.print=()=>document.body.dataset.printed='yes';}")
            # Unsaved draft must not print.
            comment=p.locator('[data-key="comment"]');comment.fill('Несохранённое изменение')
            if not p.locator('details[open] summary').filter(has_text='Печать').count():p.locator('summary').filter(has_text='Печать').click()
            click('Блок позиций · Печать');expect(p.locator('#toast')).to_contain_text('Сначала сохрани')
            assert p.locator('body').get_attribute('data-printed') is None
            comment.fill('')
            if not p.locator('details[open] summary').filter(has_text='Печать').count():p.locator('summary').filter(has_text='Печать').click()
            click('Блок позиций · Печать');expect(p.locator('body')).to_have_attribute('data-printed','yes')
            paper=p.locator('#paper');expect(paper.locator('.custom-layout.wide-page')).to_have_count(1)
            expect(paper.locator('td[rowspan="3"]')).to_have_count(2)
            expect(paper.locator('thead')).to_have_count(2)
            expect(paper.locator('.manual-page')).to_have_count(1)
            assert 'T0001' in paper.text_content() and 'T0002' in paper.text_content()
            pdf=td/'browser.pdf';p.pdf(path=str(pdf),prefer_css_page_size=True)
            with fitz.open(pdf) as f:
                assert len(f)>=2 and all(abs(pg.rect.width-841.89)<2 and abs(pg.rect.height-595.28)<2 for pg in f)
                content='\n'.join(pg.get_text() for pg in f)
                assert content.count('T0001')==content.count('T0002')==1
            assert not errors,errors
            br.close()
        lid=api('data')['layoutInfo']['templates'][0]['id']
        assert api(f'layouts/{lid}')==raw
        for kind in api('data')['titles']:
            if kind in ('payment','outgoing'):continue
            sample=api('layout-example-block/'+kind)
            l=api('layouts',dict(kind=kind,title='Основа блока',file=base64.b64encode(sample).decode()))['id']
            if kind=='order':
                sh=load_workbook(io.BytesIO(api(download(docs[1],l)))).active
                assert sh['B5'].value=='=Товар T0001' and sh['B7'].value=='Товар T0002'
                assert sh['A7'].value==2 and 'A7:A8' in sh.merged_cells
        for d in docs:
            n=len(d['items']);data=api(download(d,lid));s=load_workbook(io.BytesIO(data)).active
            assert s.max_row==6+3*n and s['A1'].value==f'Поставка {d["num"]:05d}'
            assert s.print_title_rows=='$3:$3' and s.page_setup.orientation=='landscape'
            assert [x.id for x in s.row_breaks.brk]==[3+3*n]
            for i in range(n):
                k=4+3*i
                assert s.cell(k,1).value==i+1 and s.cell(k,2).value==('=Т' if i==0 else 'Т')+f'овар T{i+1:04}'
                assert s.cell(k,2).data_type=='s'
                assert s.cell(k,4).value==2.5 and s.cell(k+2,4).value==20.6
                assert s.cell(k+1,2).value=='Артикул: '+f'{i+1:05}' and s.cell(k+1,4).value=='Сумма'
                assert s.cell(k,2).font.b and s.cell(k,2).fill.fgColor.rgb=='00DCE8F2'
                assert s.cell(k+2,4).border.bottom.style=='double' and s.row_dimensions[k].height==29
                for merge in (f'A{k}:A{k+2}',f'B{k}:C{k}',f'B{k+1}:C{k+2}'):
                    assert merge in s.merged_cells,merge
            assert s.cell(4+3*n,1).value=='Итого' and abs(s.cell(5+3*n,4).value-20.6*n)<1e-8
            assert f'A{4+3*n}:C{5+3*n}' in s.merged_cells and s.cell(6+3*n,1).value=='Конец'
            assert len(s.merged_cells.ranges)==3*n+2
            grid=api(print_path(d,lid));assert len(grid['pages'])==2 and grid['titles']==[3,3]
            assert sum(1 for page in grid['pages'] for _,cells in page for cell in cells if cell[3]==3)==n
            (td/f'filled-{n}.xlsx').write_bytes(data)
        # Legacy single-row formats and marker-only boundary rows still work,
        # including a multi-row block bracketed by separate blank markers.
        w=Workbook();s=w.active;s['A1']=START;s['A2']='{{№}}';s['A3']='${position.quantity}';s['A4']=END;s['A5']='{{Итого}}'
        l=api('layouts',upload(w,'Отдельные маркеры'))['id']
        s=load_workbook(io.BytesIO(api(download(docs[1],l)))).active
        assert [s.cell(i,1).value for i in range(2,6)]==[1,2.5,2,2.5] and s['A6'].value in ('',None) and s['A7'].value==41.2
        w=Workbook();s=w.active;s['A1']=START;s['A3']='{{№}}'+END;s['A4']='{{Итого}}'
        l=api('layouts',upload(w,'Старый цикл с отступом'))['id']
        s=load_workbook(io.BytesIO(api(download(docs[1],l)))).active
        assert [s.cell(i,1).value for i in (3,4,5)]==[1,2,41.2]
        # A nonprinting mutation is refused, versions and type are checked.
        bad(print_path(docs[0],lid,rev=999));bad(print_path(docs[0],lid,lr=999))
        api('layouts',dict(id=lid,rev=1));bad(print_path(docs[0],lid,lr=2))
        api('layouts',dict(id=lid,rev=2));bad(print_path(docs[0],lid,lr=1))
        assert api(print_path(docs[0],lid,lr=3))['pages']
        # 500 positions x 20 rows x 64 columns exceeds the cell budget.
        w=Workbook();s=w.active;s['A1']=START+'{{№}}';s['BL20']='{{Количество}}'+END
        huge=api('layouts',upload(w,'Большой блок'))['id'];d=doc(500)
        bad(download(d,huge),contains='Слишком большая печатная форма')
        bad(print_path(d,huge),contains='Слишком большая печатная форма')
        proc.terminate();proc.wait();proc,url=start()
        assert load_workbook(io.BytesIO(api(download(docs[1],lid)))).active['D11'].value==41.2
        assert api(f'layouts/{lid}')==raw
        print('PASS: 1/2/60 blocks, typed cells, internal and shifted merges, bounds, marker rejection, direct print, browser PDF, stale and disabled revisions, restart.')
        subprocess.run(['soffice','-env:UserInstallation='+(td/'profile').as_uri(),'--headless','--convert-to','pdf:calc_pdf_Export','--outdir',str(td),str(td/'filled-60.xlsx')],check=True,capture_output=True,timeout=180)
        with fitz.open(td/'filled-60.pdf') as pdf:
            assert len(pdf)>1 and all(abs(pg.rect.width-841.89)<2 and abs(pg.rect.height-595.28)<2 for pg in pdf)
            text='\n'.join(pg.get_text() for pg in pdf)
            assert sorted(re.findall(r'T\d{4}',text))==[f'T{i:04}' for i in range(1,61)]
            assert text.count('Количество')>1
        print('PASS: actual A4 landscape PDF via LibreOffice, repeated heading and exactly 60 numbered products.')
        # The same bounded body must survive the optional legacy import.
        import legacy_xls
        if legacy_xls.available():
            subprocess.run(['soffice','-env:UserInstallation='+(td/'xls-profile').as_uri(),'--headless',
                '--convert-to','xls:MS Excel 97','--outdir',str(td),str(path)],check=True,capture_output=True,timeout=180)
            old=path.with_suffix('.xls').read_bytes()
            l=api('layouts',dict(kind='order',title='Блок XLS',file=base64.b64encode(old).decode()))['id']
            assert api(f'layouts/{l}').startswith(b'PK')
            sh=load_workbook(io.BytesIO(api(download(docs[1],l)))).active
            assert sh['B4'].value=='=Товар T0001' and sh['B7'].value=='Товар T0002'
            assert 'A7:A9' in sh.merged_cells and sh['D11'].value==41.2
            print('PASS: multi-row BIFF8 layout imported and expanded after XLSX normalization.')
    finally:proc.terminate();proc.wait()

if __name__=='__main__':
    with tempfile.TemporaryDirectory() as td:test(Path(td))
