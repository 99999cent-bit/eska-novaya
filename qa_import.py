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
            browser.close()
        print('PASS: XLSX/CSV preview, mapping, duplicate policy, atomic rollback, update-only, catalog and client export/import, browser workflow.')
    finally:
        process.terminate();process.wait()

if __name__=='__main__':
    if len(sys.argv)>1:run(Path(sys.argv[1]).resolve())
    else:
        with tempfile.TemporaryDirectory() as folder:run(Path(folder))
