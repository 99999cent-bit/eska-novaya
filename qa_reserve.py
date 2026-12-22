import os,subprocess,tempfile,sys,json,urllib.request as u, urllib.error as e
from pathlib import Path
from playwright.sync_api import sync_playwright,expect
ROOT=Path(__file__).resolve().parent
def run():
  with tempfile.TemporaryDirectory() as td:
   db=str(Path(td)/'reserve.sqlite')
   proc=subprocess.Popen([sys.executable,str(ROOT/'server.py'),'--port','0','--no-browser','--db',db],stdout=subprocess.PIPE,text=True)
   try:
    url=proc.stdout.readline().strip().split(' ',1)[1]
    def api(p,data=None):
     q=u.Request(url+'api/'+p,data=None if data is None else json.dumps(data).encode(),headers={'Content-Type':'application/json'})
     with u.urlopen(q) as h:return json.load(h)
    def denied(p,data,reason):
     try:api(p,data)
     except e.HTTPError as ex:assert reason in json.load(ex)['error']
     else:raise AssertionError('unexpected save')
    pid=api('catalog',dict(name='Бумага A4',sku='A4-001',price='450'))['id']
    client=api('clients',dict(name='ООО Пример',address='Казань'))['id']
    wh='Основной склад'
    api('settings',dict(warehouse=wh,organization='Моя организация',protect_reserve=True,line_reserve=True))
    def save(kind,q,**extra):return api('docs',dict(kind=kind,posted=True,client=client,items=[dict(product=pid,qty=q,price=450,reserve_qty=extra.pop('reserve_qty',0))],**extra))
    def balances(hand,held,available,own=None,expect_own=0):
     d=api('picking'+('?own='+str(own) if own else ''))['rows'][0]
     assert (d['on_hand'],d['reserved'],d['available'],d['own_reserved'])==tuple(round(x*1000) for x in (hand,held,available,expect_own)),d
    save('receipt',5.5)
    order=save('order',4,reserve=True)
    balances(5.5,4,1.5,order['id'],4)
    other=save('order',2)
    denied('docs',dict(kind='shipment',parent=other['id'],client=client,posted=True,items=[dict(product=pid,qty='2',price='450')]),'зарезервирована')
    invoice=save('invoice',4,parent=order['id'])
    ship=save('shipment',1.25,parent=invoice['id'])
    balances(4.25,2.75,1.5,invoice['id'],2.75)
    save('return',0.25,parent=ship['id'])
    balances(4.5,2.75,1.75)
    changed=save('order',4,id=order['id'],rev=order['rev'],reserve=False,reserve_qty=2)
    balances(4.5,0.75,3.75)
    save('order',4,id=order['id'],rev=changed['rev'],reserve=False,reserve_qty=0)
    balances(4.5,0,4.5)
    excess=save('order',8,reserve=True)
    balances(4.5,8,-3.5)
    save('order',8,id=excess['id'],rev=excess['rev'],reserve=True,status='cancel')
    balances(4.5,0,4.5)
    with sync_playwright() as pw:
     b=pw.chromium.launch(executable_path=str(ROOT.parent/'eska-chromium-work/usr/lib/chromium/chromium-headless-shell'),args=['--no-sandbox'])
     p=b.new_page(viewport={'width':390,'height':844},is_mobile=True,has_touch=True)
     errors=[];p.on('pageerror',lambda ex:errors.append(str(ex)))
     p.goto(url);expect(p.get_by_role('heading',name='Заказы покупателей')).to_be_visible()
     p.get_by_role('button',name='+ Заказ покупателя',exact=True).click()
     p.get_by_label('Контрагент',exact=True).select_option(str(client))
     p.get_by_role('button',name='Добавить из справочника').click()
     expect(p.get_by_role('dialog')).to_be_visible()
     p.get_by_label('Поиск товара').fill('нет такого')
     expect(p.locator('#pick-meta')).to_have_text('Найдено: 0')
     p.get_by_label('Поиск товара').fill('001')
     p.get_by_label('Количество: Бумага A4').fill('1')
     p.get_by_role('button',name='Выбрать',exact=True).click()
     p.get_by_role('button',name='Добавить из справочника').click()
     p.get_by_label('Количество: Бумага A4').fill('2')
     p.get_by_role('button',name='Выбрать',exact=True).click()
     expect(p.locator('[data-line]')).to_have_count(1)
     expect(p.get_by_label('Количество 1')).to_have_value('3')
     p.get_by_label('Резерв позиции 1').fill('1.5')
     p.get_by_role('button',name='Сохранить',exact=True).click()
     expect(p.locator('#toast')).to_have_text('Документ сохранён')
     balances(4.5,1.5,3)
     p.get_by_role('button',name='Снять весь резерв').click()
     p.get_by_role('button',name='Сохранить',exact=True).click()
     expect(p.get_by_role('button',name='Снять весь резерв')).to_have_count(0)
     expect(p.locator('#toast')).to_have_text('Документ сохранён')
     balances(4.5,0,4.5)
     assert not errors,errors
     b.close()
    print('PASS: quantity and protection, invoice chain and partial shipment, returns, release and cancellation, future stock, mobile picker, merge, individual reserve, settings')
   finally:proc.terminate();proc.wait()
if __name__=='__main__': run()
