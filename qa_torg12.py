"""Synthetic ТОРГ-12. Pass one external blank XLS to compare the measured layout."""
import base64
import io
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
from urllib.error import HTTPError
from urllib.request import Request,urlopen

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from playwright.sync_api import sync_playwright,expect

ROOT=Path(__file__).resolve().parent

def sheet(raw):
    return load_workbook(io.BytesIO(raw)).active

def compare(blank,ws):
    import xlrd
    src=xlrd.open_workbook(blank,formatting_info=True).sheet_by_index(0)
    for i in range(56):
        assert ws.column_dimensions[get_column_letter(i+1)].width==src.colinfo_map[i].width/256
    for i in [*range(2,7),8,9,11,12,14,15,17,18,20,21,23,26,27,28,29,32]:
        assert ws.row_dimensions[i].height==src.rowinfo_map[i-1].height/20
    # Match the common header and one line, omitting the template's loop marker.
    expected={(c+1,r+1-(r==33),d,s-(r==33)) for r,s,c,d in src.merged_cells if r<32 or r==33}
    actual={x.bounds for x in ws.merged_cells.ranges}
    assert expected<=actual,expected-actual
    assert [ws.cell(32,i).value for i in range(1,57)]==[src.cell_value(31,i) or None for i in range(56)]
    print('MATCH: 56 widths, 21 fixed heights,',len(expected),'source merges and all 15 numbered columns.')

def pdf(path,pages):
    info=subprocess.check_output(['pdfinfo',str(path)],text=True)
    assert 'A4' in info and int(next(x for x in info.splitlines() if x.startswith('Pages:')).split(':')[1])==pages,info
    raw=subprocess.check_output(['pdftotext','-layout',str(path),'-'],text=True)
    text=[' '.join(part.split()) for part in raw.split('\f') if part.strip()]
    assert len(text)==pages and 'ТОВАРНАЯ НАКЛАДНАЯ' in text[0]
    assert all('Итого:' in p and '###' not in p and 'Товар' in p for p in text)
    assert 'Всего по накладной:' in text[-1] and 'Груз принял' in text[-1]
    assert 'ДЕМО-57' in text[-1] and 'Груз принял' not in ''.join(text[:-1])
    return text

def test(tmp,blank=None):
    cmd=[sys.executable,str(ROOT/'server.py'),'--no-browser','--port','0','--db',str(tmp/'test.db')]
    proc=subprocess.Popen(cmd,text=True,stdout=subprocess.PIPE)
    try:
        url=proc.stdout.readline().split()[1]
        def api(path,obj=None):
            data=json.dumps(obj).encode() if obj is not None else None
            req=Request(url+'api/'+path,data=data,headers={'Content-Type':'application/json'})
            with urlopen(req,timeout=12) as res:
                return json.load(res) if 'json' in res.headers['Content-Type'] else res.read()
        def bad(path,obj=None):
            try:api(path,obj)
            except HTTPError as e:assert e.code==400,json.load(e)
            else:raise AssertionError(path)
        api('settings',dict(organization='Учебная организация',warehouse='Склад',allow_negative=True,
                            requisites=dict(director='Демо директор',accountant='Демо бухгалтер')))
        buyer=api('clients',dict(name='Плательщик тест',legal_address='Тестовый адрес'))['id']
        product=api('catalog',dict(name='Кабель демо',sku='001',unit='м'))['id']
        other=api('catalog',dict(name='=Товар с длинным названием '*4,sku='002',unit='набор'))['id']
        line=dict(product=product,qty='2.5',price='120',discount=10,vat_rate='20',
                  packages=2,per_package='1.25',gross_mass='3.125',net_mass='2.8')
        meta=dict(authority_no='ДЕМО-57',authority_date='2026-12-01',authority_issuer='Организация тест',
                  authority_to='Демо получатель',accepted_by='Демо кладовщик',accepted_role='Кладовщик',
                  basis_no='00017',basis_date='2026-11-25',carrier_no='ТК-0007',carrier_date='2026-12-02',
                  release_date='2026-12-02',receipt_date='2026-12-03',attachment_pages='2',
                  cert_pages='1',seller_okpo='00123456',buyer_receiver_override='Демо получатель')
        doc=dict(kind='shipment',date='2026-12-02T10:00',client=buyer,items=[line],shipping=meta,vat_mode='included',posted=True)
        for change in (dict(authority_date='2026-02-31'),dict(receipt_date='2026-11-29'),dict(cert_pages='2.5')):
            bad('docs',dict(doc,shipping=dict(meta,**change)))
        bad('docs',dict(doc,items=[dict(line,net_mass='3.126')]))
        assert not api('data')['docs']
        single=api('docs',doc)
        def route(d,name='portrait-xlsx'):return f"docs/{d['id']}/{name}"
        bad(route(api('docs',dict(doc,posted=False))))
        bad(route(api('docs',dict(doc,status='cancel')),'print-waybill'))
        raw=api(route(single))
        ws=sheet(raw)
        assert ws.page_setup.orientation=='portrait' and ws.page_setup.paperSize==9
        assert '$BD$' in ws.print_area and ws.max_column==56 and ws.row_breaks.count==0
        assert ws['BB7'].value=='00123456' and ws['H13'].value=='Демо получатель'
        assert ws['BB21'].value=='00017' and ws['BB23'].value=='25.11.2026'
        assert ws['BB24'].value=='ТК-0007' and ws['BB25'].value=='02.12.2026'
        assert [ws[k+'33'].value for k in ('A','Q','W','AC','AF','AH','AK','AN','AQ','AT','AW','BA')]==[
            1,'001','006',1.25,2,3.125,2.5,90,225,'20%',45,270]
        assert [ws[k].value for k in ('AK45','AR45','AH46','AH49','AX50','AP39','AP41')]==[
            'ДЕМО-57','01.12.2026','Организация тест','Демо получатель','Демо кладовщик',2.8,3.125]
        assert ws['A48'].value=='Двести семьдесят рублей 00 копеек'
        if blank:compare(blank,ws)
        (tmp/'one.xlsx').write_bytes(raw)
        two=api('docs',dict(doc,vat_mode='added',items=[line,dict(line,product=other,vat_rate='0',gross_mass='')]))
        assert any('ОКЕИ' in v for v in two['waybill_review']) and any('брутто' in v for v in two['waybill_review'])
        w=sheet(api(route(two)))
        assert w['D34'].data_type=='s' and w.row_dimensions[34].height>w.row_dimensions[33].height
        assert w['AH36'].value is None and w['AK36'].value is None
        assert [w[k+'36'].value for k in ('AQ','AW','BA')]==[540,54,594]
        many=api('docs',dict(doc,items=[line]*60,address='Синтетический адрес\n'*3))
        raw=api(route(many))
        (tmp/'many.xlsx').write_bytes(raw)
        long=sheet(raw)
        breaks=[b.id for b in long.row_breaks.brk]
        assert breaks and all(long[f'A{r+1}'].value.startswith('Продолжение') for r in breaks)
        rows=[r for r in long.values if r[3]=='Кабель демо (скидка 10%)']
        assert [r[0] for r in rows]==list(range(1,61))
        sums=[r[52] for r in long.values if r[0]=='Итого:']
        assert len(sums)==len(breaks)+1 and sum(sums)==16200
        assert [r[52] for r in long.values if r[0]=='Всего по накладной:']==[16200]
        custom=load_workbook(io.BytesIO(api('layout-example/shipment')))
        custom.active['C9']='{{Нетто}}'
        custom.active['D3']='{{ДоверенностьНомер}} от {{ДоверенностьДата}}'
        buf=io.BytesIO()
        custom.save(buf)
        layout=api('layouts',dict(kind='shipment',title='Масса',file=base64.b64encode(buf.getvalue()).decode()))
        filled=sheet(api(route(single,'layout-'+str(layout['id']))))
        assert filled['D3'].value=='ДЕМО-57 от 01.12.2026' and filled['C9'].value==2.8
        with sync_playwright() as pw:
            br=pw.chromium.launch(executable_path=os.environ.get('CHROMIUM') or None,args=['--no-sandbox'])
            p=br.new_page(viewport={'width':390,'height':844},locale='ru-RU')
            p.set_default_timeout(6000)
            p.goto(url)
            def click(name):p.get_by_role('button',name=name,exact=True).click()
            click('Отгрузки')
            click('00001')
            expect(p.locator('#waybill-review')).to_contain_text('основание')
            def details():p.locator('summary').filter(has_text='сборочного листа').click()
            details()
            expect(p.get_by_label('Нетто, кг позиции 1')).to_have_value('2.8')
            p.locator('[data-ship="authority_to"]').fill('Новый получатель')
            p.locator('[data-ship="basis_override"]').fill('Демо договор')
            click('Сохранить')
            expect(p.locator('#waybill-review')).not_to_contain_text('основание')
            def menu():p.locator('summary').filter(has_text='Печать').click()
            menu()
            with p.expect_download() as grab:
                p.get_by_role('link',name='ТОРГ-12 · книжная A4',exact=True).click()
            assert sheet(grab.value.path().read_bytes())['AH49'].value=='Новый получатель'
            click('Закрыть')
            click(f"{many['num']:05}")
            menu()
            p.evaluate("window.print=()=>document.body.dataset.printed='yes'")
            click('Печатная форма')
            expect(p.locator('body')).to_have_attribute('data-printed','yes')
            expect(p.locator('#paper .waybill')).to_have_count(len(breaks)+1)
            expect(p.locator('#paper td[rowspan="3"]').first).to_contain_text('№')
            expect(p.locator('#paper')).to_contain_text('16200,00')
            p.pdf(path=str(tmp/'browser.pdf'),prefer_css_page_size=True)
            br.close()
        if all(shutil.which(exe) for exe in ('pdfinfo','pdftotext')):
            pdf(tmp/'browser.pdf',len(breaks)+1)
            if shutil.which('soffice'):
                subprocess.run(['soffice','-env:UserInstallation='+(tmp/'lo').as_uri(),'--headless','--convert-to','pdf',
                               '--outdir',str(tmp),str(tmp/'one.xlsx'),str(tmp/'many.xlsx')],check=True,timeout=120)
                pdf(tmp/'one.pdf',1)
                pages=pdf(tmp/'many.pdf',len(breaks)+1)
                assert sum(part.count('Кабель демо') for part in pages)==60
                print('PASS: Chromium and LibreOffice portrait A4, continuation, page totals, signatures.')
        proc.terminate()
        proc.wait()
        proc=subprocess.Popen(cmd,text=True,stdout=subprocess.PIPE)
        url=proc.stdout.readline().split()[1]
        assert sheet(api(route(single)))['AH49'].value=='Новый получатель'
        print('PASS: 1/2/60 lines, VAT, authority, saved fields, rollback, Excel, print, restart.')
    finally:
        proc.terminate()
        proc.wait()

if __name__=='__main__':
    with tempfile.TemporaryDirectory() as tmp:
        test(Path(tmp),sys.argv[1] if len(sys.argv)>1 else None)
