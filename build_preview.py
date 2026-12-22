"""Generate a standalone, read-only browser demo. Uses only synthetic data."""
from pathlib import Path
import base64, json, sqlite3, sys
import server as s

ROOT=Path(__file__).resolve().parent
def action(c,kind,qty,client=1,parent=None,reserve=False,pid=1,price='450',amount='',vat_rate=''):
 return s.make(c,dict(kind=kind,items=[dict(product=pid,qty=qty,price=price,vat_rate=vat_rate)],client=client,parent=parent,reserve=reserve,posted=True,
      date='2026-12-21T11:30',due='2026-12-24',amount=amount,address='Тестовый адрес доставки' if kind!='receipt' else '',comment='Демонстрационные данные'))
def model():
 with sqlite3.connect(':memory:') as c:
  c.row_factory=sqlite3.Row;c.executescript(s.SCHEMA)
  c.execute("insert into clients(name,address) values('ООО «Демо-покупатель»','Тестовый адрес доставки')")
  demo_req={'legal_address':'Тестовый адрес продавца','bank_name':'Учебный банк (пример)','bank_bik':'000000000','bank_account':'00000000000000000000','bank_corr':'00000000000000000000','inn':'0000000000','kpp':'000000000','director':'Демо: руководитель','accountant':'Демо: бухгалтер','invoice_vat_status':'without'}
  h=s.settings(c);h['requisites']=demo_req
  c.execute('update app_settings set body=? where single=1',(json.dumps(h),))
  c.execute('insert into client_requisites(id,body) values(1,?)',(json.dumps({'inn':'0000000000','legal_address':'Тестовый адрес покупателя'}),))
  c.executemany('insert into catalog(name,sku,unit,price) values(?,?,?,?)',[('Бумага A4','DEMO-A4','уп',45000),('Кабель HDMI 2 м','DEMO-HDMI','шт',35000)])
  action(c,'receipt',8);action(c,'receipt',12,pid=2,price='350')
  order=action(c,'order',4,reserve=True)
  invoice=action(c,'invoice',4,parent=order['id'])
  shipment=action(c,'shipment',2,parent=invoice['id'])
  action(c,'payment',0,parent=invoice['id'],amount='450')
  action(c,'return',1,parent=shipment['id'])
  vat_order=s.make(c,dict(kind='order',items=[dict(product=2,qty='3',price='350',vat_rate='22')],client=1,posted=True,
      date='2026-12-21T11:30',due='2026-12-24',vat_mode='added',address='Тестовый адрес доставки',comment='Демонстрационные данные: НДС сверх цены'))
  action(c,'invoice',3,parent=vat_order['id'],pid=2,price='350',vat_rate='22')
  h=s.settings(c);h.update(line_reserve=True,protect_reserve=True)
  import workflow
  workflow.deal(s,c,dict(source=order['id'],source_rev=order['rev'],date='2026-12-21',unit='work',days='5',terms='Демонстрационный договор. Начало срока поставки согласуется сторонами.'))
  workflow.task(s,c,dict(doc=order['id'],title='Согласовать время доставки',owner='Менеджер',due='2026-12-24'))
  purchase=action(c,'purchase',4,pid=2,price='215')
  action(c,'accept',2,parent=purchase['id'],pid=2,price='215')
  action(c,'outgoing',0,parent=purchase['id'],amount='430')
  rows=s.documents(c)
  grids={}
  for d in rows:
   for name,export in dict(order=s.order_export,invoice=s.invoice_export,spec=s.specification_export,waybill=s.waybill_export,upd=s.upd_export,contract=lambda c,d:workflow.contract_book(s,c,d['id'])).items():
    try:grids[str(d['id'])+'/print-'+name]=workflow.print_grid(s.waybill_export(c,d,True) if name=='waybill' else export(c,d))
    except s.Bad:pass

  return dict(grids=grids,contracts={order['id']:base64.b64encode(workflow.contract_book(s,c,order['id'])).decode()},portraits={shipment['id']:base64.b64encode(s.waybill_export(c,shipment,True)).decode()},upds={x['id']:base64.b64encode(s.upd_export(c,x)).decode() for x in rows if x['kind']=='shipment' and x['posted']},specs={x['id']:base64.b64encode(s.specification_export(c,x)).decode() for x in rows if x['kind'] in ('order','invoice')},waybills={x['id']:base64.b64encode(s.waybill_export(c,x)).decode() for x in rows if x['kind']=='shipment' and x['posted']},invoices={x['id']:base64.b64encode(s.invoice_export(c,x)).decode() for x in rows if x['kind']=='invoice'},forms={x['id']:base64.b64encode(s.order_export(c,x)).decode() for x in rows if x['kind']=='order'},state=dict(settings=h,importHistory=[],deals=workflow.deals(s,c),tasks=[dict(x) for x in c.execute('select * from tasks')],catalog=s.balances_for(c,h['warehouse']),clients=[s.client_record(c,x[0]) for x in c.execute('select id from clients')],docs=[s.present(c,x) for x in rows],titles=s.TITLES,child={k:sorted(v) for k,v in s.CHILD.items()}), docs={x['id']:s.present(c,x,True) for x in rows}, xlsx={x['id']:base64.b64encode(s.workbook(s.export_rows(c,x))).decode() for x in rows})

def build(dest):
 data=json.dumps(model(),ensure_ascii=False,separators=(',',':')).replace('<','\\u003c')
 css=(ROOT/'web/app.css').read_text() + '\n#demo-banner{margin:0;padding:10px var(--pad);background:#fff3ce;color:#574003;border-bottom:1px solid #e8d99a;line-height:1.45}@media print{#demo-banner{display:none}}'
 js=(ROOT/'web/app.js').read_text()
 js=js.replace('fetch(', 'demoFetch(').replace("if(['http:','https:'].includes(location.protocol)){","{").replace('Тестовая версия · отдельная база','Демо 0.8-dev · только просмотр')
 js=js.replace('''href="/api/docs/'+d.id+'/xlsx" download''',
               '''href="data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,'+DEMO.xlsx[d.id]+'" download="eska-data.xlsx"''')
 js=js.replace('''href="/api/docs/'+d.id+'/order-xlsx" download''',
               '''href="data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,'+DEMO.forms[d.id]+'" download="eska-order-form.xlsx"''')
 js=js.replace('''href="/api/docs/'+d.id+'/invoice-xlsx" download''',
               '''href="data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,'+DEMO.invoices[d.id]+'" download="eska-invoice-form.xlsx"''')
 js=js.replace('''href="/api/docs/'+d.id+'/spec-xlsx" download''',
               '''href="data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,'+DEMO.specs[d.id]+'" download="eska-specification.xlsx"''')
 js=js.replace('''href="/api/docs/'+d.id+'/waybill-xlsx" download''',
               '''href="data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,'+DEMO.waybills[d.id]+'" download="eska-torg-12.xlsx"''')
 js=js.replace('''href="/api/docs/'+d.id+'/upd-xlsx" download''',
               '''href="data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,'+DEMO.upds[d.id]+'" download="eska-upd-draft.xlsx"''')
 js=js.replace('''href="/api/docs/'+t.source+'/contract-xlsx" download''','''href="data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,'+DEMO.contracts[t.source]+'" download="contract.xlsx"''')
 js=js.replace('''href="/api/docs/'+d.id+'/portrait-xlsx" download''','''href="data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,'+DEMO.portraits[d.id]+'" download="portrait.xlsx"''')
 js=js.replace('draggable="true"','draggable="false"')
 anchor=" (detail==='items'?lines():detail==='links'?linked():'')+"
 assert anchor in js and 'DEMO.xlsx[d.id]' in js and 'DEMO.forms[d.id]' in js and 'DEMO.invoices[d.id]' in js
 key="'<h1>'+esc(active)+'</h1><p class=\"info\">Этот раздел ещё не реализован. Действия-заглушки не меняют базу.</p>');"
 assert key in js
 js=js.replace(key,key+"""
 const readonly='[data-key], [data-p], [data-ship], [data-upd], [data-act="save"], [data-act="new"], [data-act="dir-add"], [data-act="dir-edit"], [data-act="refresh-invoice-req"], [data-act="add"], [data-act="del"], [data-act="clear-reserve"], [data-act="child"], #settings button, [data-act=inline], [data-act=change-status], [data-act=merge], [data-act=task-state], [data-act=save-print], [data-act=deal], [data-act=import-open], a[href^="/api/export/"], #task-form button';
 for(const control of main.querySelectorAll(readonly)){
  control.disabled=true;
  if(control.tagName==='A'){control.removeAttribute('href');control.setAttribute('aria-disabled','true')}
 }
 if(draft && draft.links?.length>1 && detail==='items'){
  const note=document.createElement('p');note.className='muted';
  note.textContent='Чтобы увидеть всю цепочку, откройте вкладку «Связанные документы».';
  main.querySelector('.tabs')?.after(note);
 }""")
 js=js.replace("  else if(a==='pick'){pending=true;await openPicker();}","  else if(a==='pick'){pending=true;await openPicker();$('#pick-ok').hidden=true;$('#pick-body').querySelectorAll('input').forEach(x=>x.disabled=true);}")
 js=js.replace('aria-label="Количество: '+ "'+esc(x.name)+'" + '" value=', 'aria-label="Количество: '+ "'+esc(x.name)+'" + '" disabled value=')
 api="""
async function demoFetch(path,opts={}){
 const u=new URL(path,'https://demo.invalid');
 const answer=(obj,status=200)=>new Response(JSON.stringify(obj),{status,headers:{'Content-Type':'application/json'}});
 if(opts.method&&opts.method!=='GET')return answer({error:'Демонстрация доступна только для просмотра.'},403);
 if(DEMO.grids[u.pathname.slice(10)])return answer(DEMO.grids[u.pathname.slice(10)]);
 if(u.pathname==='/api/data')return answer(DEMO.state);
 if(u.pathname==='/api/picking'){
  const warehouse=DEMO.state.settings.warehouse;
  return answer({warehouse,rows:DEMO.state.catalog});
 }
 const id=/^\\/api\\/docs\\/(\\d+)$/.exec(u.pathname)?.[1];
 if(id&&DEMO.docs[id])return answer(DEMO.docs[id]);
 return answer({error:'Не найдено.'},404);
}
"""
 html=(ROOT/'web/index.html').read_text().replace('<link rel="stylesheet" href="/app.css"><script defer src="/app.js"></script>','<style>'+css+'</style>')
 html=html.replace('<body>','<body><p id="demo-banner"><strong>ESKA Новая 0.8-dev · демонстрация.</strong> Данные вымышлены. Можно открыть документы и посмотреть их связи, остатки и настройки. Для ТОРГ‑12 откройте отгрузку № 00001, для примера НДС — заказ № 00002. Изменения не сохраняются.</p>')
 html=html.replace('</body>','<script>\nconst DEMO='+data+';\n'+api+'\n'+js+'\n</script></body>')
 dest.parent.mkdir(parents=True,exist_ok=True)
 dest.write_text(html)
if __name__=='__main__':build(Path(sys.argv[1]) if len(sys.argv)>1 else ROOT/'docs/index.html')
