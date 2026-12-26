import base64, io, json, os, sqlite3, subprocess, sys, tempfile
from pathlib import Path
from urllib.error import HTTPError
from urllib.request import Request, urlopen
from openpyxl import load_workbook
from playwright.sync_api import sync_playwright, expect

ROOT=Path(__file__).resolve().parent

def run(folder):
    db=folder/'import.sqlite'
    with sqlite3.connect(db) as legacy:
        legacy.executescript("""
        create table catalog(id integer primary key,name text not null,sku text not null default '',unit text not null default 'шт',price integer not null default 0);
        create table clients(id integer primary key,name text not null,address text not null default '');
        create table client_requisites(id integer primary key,body text not null);
        create table seq(kind text primary key,n integer not null);
        create table docs(id integer primary key,kind text not null,num integer not null,parent integer,client integer,organization text not null,warehouse text not null,body text not null,rev integer not null default 1,total integer not null,unique(kind,num));
        create table app_settings(single integer primary key,body text not null);
        insert into app_settings values(1,'{"organization":"Моя организация","warehouse":"Основной склад","allow_negative":false}');
        """)
    process=subprocess.Popen([sys.executable,str(ROOT/'server.py'),'--port','0','--no-browser','--db',str(db)],stdout=subprocess.PIPE,text=True)
    try:
        root=process.stdout.readline().strip().split()[1]
        def api(path,body=None):
            req=Request(root+'api/'+path,data=json.dumps(body).encode() if body is not None else None,headers={'Content-Type':'application/json'} if body is not None else {})
            with urlopen(req) as response:
                data=response.read()
                return json.loads(data) if 'json' in response.headers.get('Content-Type','') else data
        def upload(path,kind):
            return api('import-preview',{'kind':kind,'name':path.name,'file':base64.b64encode(path.read_bytes()).decode()})

        source=load_workbook(io.BytesIO(api('import-example/catalog')))
        sheet=source.active
        sheet.delete_rows(2)
        sheet.append(['Бумага','A-1','C-1','E-1','4600000000001','уп',450,'Канцелярия','Первая'])
        sheet.append(['Бумага новая','A-1','C-2','E-2','4600000000002','уп',500,'Канцелярия','Повтор артикула'])
        sheet.append(['Кабель','K-1','C-3','','','шт',350,'Техника','Вторая'])
        products=folder/'products.xlsx';source.save(products)
        preview=upload(products,'catalog')
        assert preview['rows']==3 and preview['mapping']['sku']==1 and preview['mapping']['price']==6
        body={'token':preview['token'],'name':products.name,'mapping':preview['mapping'],'match':'sku','duplicates':'reject','update_only':False}
        try:api('import-apply',body)
        except HTTPError as ex:assert ex.code==400
        else:raise AssertionError('duplicate import was accepted')
        assert api('data')['catalog']==[]
        preview=upload(products,'catalog');body['token']=preview['token'];body['duplicates']='last'
        result=api('import-apply',body)
        assert result=={'created':2,'updated':0,'skipped':1,'errors':0}
        catalog=api('data')['catalog']
        assert next(x for x in catalog if x['sku']=='A-1')['name']=='Бумага новая'
        assert next(x for x in catalog if x['sku']=='A-1')['price']==50000

        update=folder/'update.csv'
        update.write_text('Наименование;Артикул;Цена продажи\nКабель HDMI;K-1;399,50\nНовый;N-1;100\n',encoding='cp1251')
        preview=upload(update,'catalog')
        result=api('import-apply',{'token':preview['token'],'name':update.name,'mapping':preview['mapping'],'match':'sku','duplicates':'reject','update_only':True})
        assert result=={'created':0,'updated':1,'skipped':1,'errors':0}
        cable=next(x for x in api('data')['catalog'] if x['sku']=='K-1')
        assert cable['price']==39950 and cable['code']=='C-3' and cable['unit']=='шт'
        exported=load_workbook(io.BytesIO(api('export/catalog')),data_only=True).active
        values=list(exported.values)
        assert values[0][:4]==('Наименование','Артикул','Код','Внешний код')
        assert any(row[0]=='Кабель HDMI' and row[6]==399.5 for row in values)

        clients=load_workbook(io.BytesIO(api('import-example/clients')))
        sheet=clients.active;sheet.delete_rows(2)
        sheet.append(['ООО Первый','P-1','0000000000','000000000','Адрес 1','Юр. адрес 1','+7001','one@example.invalid'])
        sheet.append(['ИП Второй','P-2','000000000002','','Адрес 2','Юр. адрес 2','+7002','two@example.invalid'])
        people=folder/'clients.xlsx';clients.save(people)
        preview=upload(people,'clients')
        result=api('import-apply',{'token':preview['token'],'name':people.name,'mapping':preview['mapping'],'match':'inn','duplicates':'reject','update_only':False})
        assert result['created']==2
        state=api('data')
        assert next(x for x in state['clients'] if x['code']=='P-2')['email']=='two@example.invalid'
        assert len(state['importHistory'])==3
        first=next(x for x in state['clients'] if x['code']=='P-1')
        partial=folder/'client-update.csv';partial.write_text('Наименование;Код;Телефон\nООО Первый новый;P-1;+7999\n',encoding='utf-8')
        preview=upload(partial,'clients')
        result=api('import-apply',{'token':preview['token'],'name':partial.name,'mapping':preview['mapping'],'match':'code','duplicates':'reject','update_only':True})
        assert result['updated']==1
        first=next(x for x in api('data')['clients'] if x['code']=='P-1')
        assert first['name']=='ООО Первый новый' and first['phone']=='+7999' and first['inn']=='0000000000' and first['legal_address']=='Юр. адрес 1'

        with sync_playwright() as pw:
            browser=pw.chromium.launch(executable_path=os.environ.get('CHROMIUM') or None,args=['--no-sandbox'])
            page=browser.new_page(locale='ru-RU');page.set_default_timeout(5000);page.goto(root)
            page.get_by_role('button',name='Товары',exact=True).click()
            page.get_by_role('button',name='Импорт',exact=True).click()
            expect(page.get_by_role('heading',name='Импорт товаров из Excel или CSV')).to_be_visible()
            page.locator('#import-upload input[type=file]').set_input_files(update)
            page.get_by_role('button',name='Продолжить',exact=True).click()
            expect(page.get_by_role('heading',name='Предпросмотр импорта')).to_be_visible()
            expect(page.locator('#importbox tbody tr')).to_have_count(2)
            page.locator('#import-apply [name=match]').select_option('sku')
            page.locator('#import-apply [name=update_only]').check()
            page.get_by_role('button',name='Выполнить импорт',exact=True).click()
            expect(page.locator('#toast')).to_contain_text('обновлено 1')
            expect(page.locator('#main')).to_contain_text('Кабель HDMI')
            assert not page.locator('#importbox').is_visible()
            check_addresses(folder,api,upload,page,first['id'])
            check_document_lines(folder,api,upload,page,first['id'])
            browser.close()
        print('PASS: XLSX/CSV preview, mapping, duplicate policy, atomic rollback, update-only, catalog and client export/import, browser workflow.')
    finally:
        process.terminate();process.wait()


def check_addresses(folder,api,upload,page,client):
    source=folder/'named-addresses.csv'
    header='Код контрагента;Название адреса;Полный адрес;Индекс;Город;По умолчанию\n'
    source.write_text(header+'P-1;Пункт;=Учебный адрес;001234;Учебный город;Да\n'
                      'P-1;Склад;;001235;Демо город;Нет\n'
                      'P-2;Пункт;Другой адрес;;;Да\n',encoding='utf-8')
    page.get_by_role('button',name='CRM',exact=True).click()
    page.get_by_role('button',name='Импорт адресов',exact=True).click()
    page.locator('#import-upload input[type=file]').set_input_files(source)
    page.get_by_role('button',name='Продолжить',exact=True).click()
    expect(page.locator('#importbox tbody tr')).to_have_count(3)
    page.get_by_role('button',name='Выполнить импорт',exact=True).click()
    expect(page.locator('#toast')).to_contain_text('создано 3')
    before=api('data')['deliveryBooks']
    assert before[str(client)]['rows'][0]['delivery_address']['postal_code']=='001234'
    example=load_workbook(io.BytesIO(api('import-example/addresses'))).active
    assert 'Название адреса' in next(example.values)
    workbook=load_workbook(io.BytesIO(api('export/addresses')))
    formula_lookalike=next(cell for row in workbook.active for cell in row if cell.value=='=Учебный адрес')
    assert formula_lookalike.data_type=='s'
    exported=folder/'roundtrip.xlsx';workbook.save(exported)

    def apply(path,**options):
        preview=upload(path,'addresses')
        data=dict(token=preview['token'],name=path.name,mapping=preview['mapping'],match='auto',
                  duplicates='reject',update_only=False)
        return api('import-apply',data|options)

    assert apply(exported)['updated']==3
    after=api('data')['deliveryBooks']
    assert {k:v['rows'] for k,v in before.items()}=={k:v['rows'] for k,v in after.items()}
    source.write_text(header+'P-1;Склад;Обновление;;;Да\nP-2;Пункт;;;;Нет\n',encoding='utf-8')
    try:apply(source)
    except HTTPError as ex:assert ex.code==400
    else:raise AssertionError('The invalid address batch was accepted')
    assert api('data')['deliveryBooks']==after
    source.write_text('Контрагент;Название адреса;Комментарий к доставке;По умолчанию\n'
                      'ооо первый новый;Склад;Новый комментарий;Да\n'
                      'ооо первый новый;Склад;Повтор;Да\n'
                      'ооо первый новый;Новый;Пропустить;Нет\n',encoding='utf-8')
    assert apply(source,match='client_name',duplicates='first',update_only=True)=={
        'created':0,'updated':1,'skipped':2,'errors':0}
    entries=api('data')['deliveryBooks'][str(client)]['rows']
    assert len(entries)==2 and not entries[0]['default'] and entries[1]['default']
    assert entries[1]['address_note']=='Новый комментарий' and entries[1]['delivery_address']['postal_code']=='001235'
    print('PASS: address import UI, XLSX round trip, textual postal codes, default reassignment, duplicates and multi-client rollback.')


def check_document_lines(folder,api,upload,page,client):
    source=folder/'shipment-lines.csv'
    header='Артикул;Количество;Цена;Скидка, %;НДС\n'
    source.write_text(header+'K-1;1,250;;5;20%\nK-1;2;120,50;0;10%\n',encoding='utf-8')
    api('catalog',dict(name='Демо с общим артикулом',sku='AMB'))
    api('catalog',dict(name='Второй с общим артикулом',sku='AMB'))
    workbook=load_workbook(io.BytesIO(api('import-example/document-lines')))
    assert 'Количество' in next(workbook.active.values)
    spreadsheet=folder/'lines.xlsx'
    workbook.active.delete_rows(2)
    workbook.active.append(['','K-1','','',2.5,120.50,5,'20%'])
    workbook.save(spreadsheet)

    def apply(path):
        state=upload(path,'document-lines')
        return api('import-apply',dict(token=state['token'],mapping=state['mapping'],match='auto',duplicates='reject'))

    before=api('data')
    result=apply(spreadsheet)['items']
    assert result[0]['qty']=='2.5' and result[0]['discount']=='5'
    for row in ('AMB;1;;0;20','NONE;1;;0;20','K-1;0;;0;20','K-1;1.1234;;0;20',
                'K-1;1;2.555;0;20','K-1;1;;101;20','K-1;1;;1;19'):
        invalid=folder/'bad-lines.csv'
        invalid.write_text(header+'K-1;1;;0;20\n'+row+'\n',encoding='utf-8')
        try:apply(invalid)
        except HTTPError as ex:assert ex.code==400
        else:raise AssertionError('The invalid positions were accepted')
    for key in ('docs','catalog','importHistory'):
        assert api('data')[key]==before[key]
    def click(name):page.get_by_role('button',name=name,exact=True).click()
    click('Продажи');click('+ Заказ покупателя')
    page.get_by_label('Контрагент',exact=True).select_option(str(client))
    page.get_by_label('Режим НДС',exact=True).select_option('included')
    click('Импорт позиций')
    page.locator('#import-upload input[type=file]').set_input_files(invalid)
    click('Продолжить');click('Добавить в документ')
    expect(page.locator('#import-apply [role=alert]')).to_contain_text('Строка 3')
    click('Отмена')
    expect(page.locator('[data-line]')).to_have_count(0)
    click('Импорт позиций')
    page.locator('#import-upload input[type=file]').set_input_files(source)
    click('Продолжить');click('Добавить в документ')
    expect(page.locator('[data-line]')).to_have_count(2)
    expect(page.get_by_label('Цена 1',exact=True)).to_have_value('399.5')
    expect(page.get_by_label('Цена 2',exact=True)).to_have_value('120.50')
    assert api('data')['docs']==before['docs']
    click('Сохранить')
    expect(page.locator('#toast')).to_contain_text('Документ сохранён')
    order=next(d for d in api('data')['docs'] if d['kind']=='order')
    assert [(x['qty'],x['discount'],x['vat_rate']) for x in order['items']]==[(1250,500,'20'),(2000,0,'10')]
    page.locator('summary').filter(has_text='Создать документ').click()
    click('Счёт покупателю')
    expect(page.get_by_role('button',name='Импорт позиций',exact=True)).to_have_count(0)
    click('Отгрузки');click('+ Отгрузка')
    page.get_by_label('Контрагент',exact=True).select_option(str(client))
    page.get_by_label('Проведено',exact=True).uncheck()
    click('Импорт позиций')
    page.locator('#import-upload input[type=file]').set_input_files(spreadsheet)
    click('Продолжить');click('Добавить в документ')
    expect(page.get_by_label('Количество 1',exact=True)).to_have_value('2.5')
    click('Сохранить')
    expect(page.locator('#toast')).to_contain_text('Документ сохранён')
    shipment=next(d for d in api('data')['docs'] if d['kind']=='shipment')
    assert shipment['items'][0]['qty']==2500 and not shipment['posted']
    check_linked_import(folder,api,upload,page,order)
    print('PASS: document-line XLSX and CSV, strict validation, catalog price, duplicate lines, draft-only import and saved VAT.')


def check_linked_import(folder,api,upload,page,order):
    source=folder/'linked.csv'
    product=order['items'][0]['product']
    line=dict(product=product,qty='0.5',price='399.5',discount='5',vat_rate='20')
    common=dict(client=order['client'],organization=order['organization'],warehouse=order['warehouse'],posted=True)
    api('docs',dict(common,kind='receipt',items=[dict(product=product,qty='5',price='10')]))
    api('docs',dict(common,kind='shipment',parent=order['id'],items=[line],vat_mode='included'))
    invoice=api('docs',dict(common,kind='invoice',parent=order['id'],items=[line],vat_mode='included'))
    header='Артикул;Количество;Цена;Скидка, %;НДС\n'
    before=api('data')['docs']
    for basis,row,message in (
        (order,'K-1;1;;;;','одной строки основания'),
        (order,'K-1;0.8;399.5;;;','по цене, скидке и ставке НДС'),
        (order,'A-1;1;;;;','Товар должен быть в основании'),
        (invoice,'K-1;0.6;;;;','остаток по счёту'),
    ):
        source.write_text(header+row+'\n',encoding='utf-8')
        preview=upload(source,'document-lines')
        try:
            api('import-apply',dict(token=preview['token'],mapping=preview['mapping'],match='auto',
                                   duplicates='reject',shipment_basis=basis['id']))
        except HTTPError as ex:
            assert ex.code==400 and message in json.load(ex)['error']
        else:
            raise AssertionError('Invalid linked shipment composition accepted')
    assert api('data')['docs']==before
    source.write_text(header+'K-1;0.75;399.5;;;\n',encoding='utf-8')
    def click(name):page.get_by_role('button',name=name,exact=True).click()
    page.reload()
    click('00001')
    page.locator('summary').filter(has_text='Создать документ').click()
    click('Отгрузка');click('Импорт позиций')
    page.locator('#import-upload input[type=file]').set_input_files(source)
    click('Продолжить');click('Заменить позиции черновика')
    expect(page.locator('table.lines [data-line]')).to_have_count(1)
    expect(page.get_by_label('Количество 1',exact=True)).to_have_value('0.75')
    expect(page.get_by_label('Скидка 1',exact=True)).to_have_value('5')
    assert api('data')['docs']==before
    click('Сохранить')
    expect(page.locator('#toast')).to_contain_text('Документ сохранён')
    saved=next(d for d in api('data')['docs'] if d['kind']=='shipment' and d['id'] not in {x['id'] for x in before})
    assert saved['posted'] and saved['parent']==order['id']
    assert saved['items'][0]['qty']==750 and saved['items'][0]['vat_rate']=='20'
    expect(page.get_by_role('button',name='Импорт позиций',exact=True)).to_have_count(0)
    print('PASS: linked shipment replacement, agreement terms, subtotal and invoice caps, unchanged draft source and posted save.')


if __name__=='__main__':
    if len(sys.argv)>1:run(Path(sys.argv[1]).resolve())
    else:
        with tempfile.TemporaryDirectory() as folder:run(Path(folder))
