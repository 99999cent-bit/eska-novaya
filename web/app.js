'use strict';
const $=s=>document.querySelector(s), main=$('#main'), toast=$('#toast');
const esc=s=>String(s??'').replace(/[&<>"']/g,x=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[x]));
const money=n=>new Intl.NumberFormat('ru-RU',{minimumFractionDigits:2,maximumFractionDigits:2}).format((n||0)/100);
const qty=n=>new Intl.NumberFormat('ru-RU',{maximumFractionDigits:3}).format((n||0)/1000);
const pad=n=>String(n||'').padStart(5,'0');
const date=v=>v?String(v).split('T')[0].split('-').reverse().join('.')+(String(v).includes('T')?' '+String(v).split('T')[1]:''):'—';
const statuses={new:'Новый',confirmed:'Подтверждён',assembled:'Собран',shipped:'Отгружен',delivered:'Доставлен',returned:'Возврат',cancel:'Отменён'};
const groups={
 'Продажи':[['order','Заказы покупателей'],['invoice','Счета покупателям'],['shipment','Отгрузки'],['return','Возвраты покупателей']],
 'Товары':[['catalog','Товары и услуги']], 'CRM':[['clients','Контрагенты'],['contracts','Договоры'],['tasks','Задачи']], 'Склад':[['receipt','Оприходования'],['writeoff','Списания'],['transfer','Перемещения'],['inventory','Инвентаризации'],['stock','Остатки'],['turnover','Обороты']],
 'Закупки':[['purchase','Заказы поставщикам'],['supplier_invoice','Счета поставщиков'],['accept','Приёмки'],['supplier_return','Возвраты поставщикам']],
 'Деньги':[['payment','Платежи'],['outgoing','Исходящие платежи'],['cash','Движение денежных средств'],['balances','Взаиморасчёты']], 'Моя компания':[['settings','Настройки компании'],['layouts','Печатные формы']]
};
const companyReq=[['inn','ИНН',12],['kpp','КПП',9],['legal_address','Юридический адрес'],['bank_name','Банк'],['bank_bik','БИК',9],['bank_corr','Корреспондентский счёт',20],['bank_account','Расчётный счёт',20],['director','Руководитель'],['accountant','Главный бухгалтер']];
const shipmentFields=[['division','Подразделение'],['carrier_notes','Транспортная накладная (номер и дата)'],['basis_override','Основание для печати'],['shipper_override','Грузоотправитель (если отличается)'],['buyer_receiver_override','Грузополучатель (если отличается)'],['seller_okpo','ОКПО поставщика'],['payer_okpo','ОКПО плательщика'],['receiver_okpo','ОКПО грузополучателя'],['released_by','Отпуск груза произвёл'],['accepted_by','Груз принял'],['received_by','Груз получил'],['authority','Доверенность'],['attachments','Приложения']];
const shipmentLineFields=[['okei','ОКЕИ'],['package','Упаковка'],['per_package','Кол-во в месте'],['packages','Мест'],['gross_mass','Брутто, кг'],['net_mass','Нетто, кг'],['slot','Ячейка']];
const reqFields=(fields,values,prefix='')=>fields.map(([id,text,max])=>'<label>'+text+' <input name="'+prefix+id+'" '+(max?'inputmode="numeric" maxlength="'+max+'"':'')+' value="'+esc(values?.[id]||'')+'"></label>').join('');
const paths={company:'M3 19V7h18v12z M8 7V4h8v3 M3 11h18',purchases:'M3 6h2l2 10h12l2-7H6 M8 20h1m8 0h1',sales:'M5 8h14l2 13H3Z M9 9V5a3 3 0 0 1 6 0v4',goods:'M3 5h18v14H3z M9 5v5h6V5 M6 16h6',people:'M7 9a3 3 0 1 0 0-6a3 3 0 0 0 0 6 M2 20v-3a5 5 0 0 1 10 0v3 M17 9a3 3 0 1 0 0-6 M14 13a5 5 0 0 1 8 4v3',stock:'M3 8l9-5 9 5v13H3z M7 21V12h10v9 M7 16h10',payment:'M2 5h20v14H2z M2 9h20 M5 15h5'};
const heads=[['Моя компания','company'],['Закупки','purchases'],['Продажи','sales'],['Товары','goods'],['CRM','people'],['Склад','stock'],['Деньги','payment'],['Розница','sales'],['Онлайн-торговля','goods'],['Производство','stock']];
let db,section='order',active='Продажи',draft=null,snapshot='',openedPage='',detail='items',filtersOn=false,query='',statusFilter='',err='',pending=false,catalogForm=false,clientForm=false;
const svg=k=>'<svg class="icon" viewBox="0 0 24 24" aria-hidden="true"><path d="'+paths[k]+'"/></svg>';
const btn=(a,t,cls='',extra='')=>'<button type="button" class="'+cls+'" data-act="'+a+'" '+extra+'>'+t+'</button>';
const opt=(arr,v)=>arr.map(([k,l])=>'<option value="'+esc(k)+'" '+(String(k)===String(v??'')?'selected':'')+'>'+esc(l)+'</option>').join('');
const label=(t,child,wide=false)=>'<label class="'+(wide?'span':'')+'"><span>'+t+'</span>'+child+'</label>';
const notice=t=>{toast.textContent=t;toast.hidden=false;clearTimeout(notice.timer);notice.timer=setTimeout(()=>toast.hidden=true,3200);};
const clientName=id=>db.clients.find(x=>x.id===id)?.name||'—';
const dayNow=()=>{const t=new Date();return new Date(+t-t.getTimezoneOffset()*60000).toISOString().slice(0,16);};
const dirty=()=>!!draft&&snapshot!==JSON.stringify(draft)||inventoryDirty();
const guard=()=>!dirty()||confirm('Есть несохранённые изменения. Закрыть без сохранения?');
const v=(p)=>p?p.replace(',','.'):p;
const cents=x=>Math.round(Number(v(String(x||0)))*100);
const vatModes=[['','Не указан'],['without','Без НДС'],['included','НДС в цене'],['added','НДС сверх цены']];
const vatRates=[['','Выберите ставку'],['without','Без НДС'],...['0','5','7','10','20','22'].map(x=>[x,x+'%'])];
const vatKinds=['purchase','supplier_invoice','accept','supplier_return','order','invoice','shipment','return'];
const rounded=(num,den)=>(2n*num+den)/(2n*den);
const lineBase=x=>{
 const a=[Math.round(Number(v(String(x.qty||0)))*1000),cents(x.price),10000-cents(x.discount)];
 return a.every(n=>Number.isSafeInteger(n)&&n>=0)?rounded(BigInt(a[0])*BigInt(a[1])*BigInt(a[2]),10000000n):0n;
};
const line=x=>{
 const base=lineBase(x), rate=Number(x.vat_rate);
 return Number(base+(draft?.vat_mode==='added'&&Number.isInteger(rate)&&rate>0?rounded(base*BigInt(rate),100n):0n));
};
const savedVat=d=>d.vat_mode??((d.invoice_snapshot?.org||d.shipment_snapshot?.org)?.invoice_vat_status==='without'?'without':'');
const taxSummary=()=>{
 if(!vatKinds.includes(draft.kind))return '';
 const m=draft.vat_mode;
 if(m==='without')return 'Без НДС';
 if(!m)return 'Режим НДС не указан';
 if(draft.items.some(x=>!x.vat_rate))return 'Укажите ставку НДС в каждой строке';
 const total=draft.items.reduce((z,x)=>{
  const r=x.vat_rate==='without'?0n:BigInt(x.vat_rate);
  return z+rounded(lineBase(x)*r,m==='included'?100n+r:100n);
 },0n);
 return 'В том числе НДС: '+money(Number(total))+' ₽';
};
const calc=()=>isPayment(draft.kind)?cents(draft.amount):draft.items.reduce((s,x)=>s+line(x),0);
async function api(url,body){
 const r=await fetch(url,body?{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(body)}:undefined);
 if(!r.ok){const e=await r.json().catch(()=>({}));throw Error(e.error||'Не удалось выполнить действие.');}
 return r.json();
}
async function refresh(){db=await api('/api/data');}
function header(){
 $('#top').innerHTML=btn('home','<b>E</b> ESKA Новая','brand')+heads.map(([x,i])=>btn('section',svg(i)+esc(x),'navbutton','data-group="'+esc(x)+'" aria-current="'+(x===active)+'"')).join('')+'<span class="cap">Тестовая версия · отдельная база</span>';
 $('#sections').innerHTML=(groups[active]||[]).map(([v,n])=>btn('list',esc(n),'','data-section="'+v+'" aria-current="'+(v===section)+'"')).join('');
}
function go(s,g){
 if(!guard())return;
 inventoryReset();
 if(s!=='layouts'){journalOrigin=null;layoutOrigin=null}
 if(s!==section){pageIndex=0;query='';criteria={};filtersOn=false;sortKey='date';sign=-1;selection.clear()}draft=null;err='';
 section=s;active=g||Object.keys(groups).find(k=>groups[k].some(x=>x[0]===s))||active;render();
}
const structuredAddressKinds=['order','invoice','shipment'];
const packingKinds=['order','shipment'];
function empty(kind,p=null){const catalog=new Map(db.catalog.map(x=>[x.id,x]));
 const used={}, localUsed={};
 const byTerms=p&&(['return','supplier_return'].includes(kind)||['added','included'].includes(savedVat(p)));
 const lineKey=i=>byTerms?[i.product,i.price,i.discount,i.vat_rate||''].join(':'):i.product;
 if(p&&['shipment','return','invoice','supplier_invoice','accept','supplier_return'].includes(kind)){
  const own=['return','supplier_return','invoice','supplier_invoice'].includes(kind);
  const root=saleChain(p).at(-1).id;
  for(const x of db.docs){
   if(x.kind!==kind||!x.posted||x.status==='cancel'||(own?x.parent!==p.id:saleChain(x).at(-1).id!==root))continue;
   for(const i of x.items){
    const key=lineKey(i);used[key]=(used[key]||0)+i.qty;
    if(x.parent===p.id)localUsed[key]=(localUsed[key]||0)+i.qty;
   }
  }
  if(!own&&p.parent){
   const caps={};
   for(const i of docsById(root).items)caps[i.product]=(caps[i.product]||0)+i.qty;
   for(const x of db.docs)if(x.kind===kind&&x.posted&&x.status!=='cancel'&&saleChain(x).at(-1).id===root)
    for(const i of x.items)caps[i.product]=(caps[i.product]||0)-i.qty;
   Object.assign(used,localUsed);
   for(const key in used)if(!localUsed[key])delete used[key];
   used.caps=caps;
  }
 }
 const source=p?.items||[], items=source.map(i=>{
   const key=lineKey(i),rest=used[key]||0, val=Math.max(0,Math.min(i.qty-rest,used.caps?.[i.product]??Infinity));used[key]=Math.max(0,rest-i.qty);if(used.caps)used.caps[i.product]-=val;
   return {product:i.product,qty:String(val/1000),price:String(i.price/100),discount:String(i.discount/100),name:catalog.get(i.product)?.name||i.name,vat_rate:i.vat_rate||''};
 }).filter(x=>Number(x.qty)>0);
 return {kind,custom_values:Object.fromEntries((db.layoutInfo?.tags?.[kind]?.custom||[]).map(f=>[String(f.id),f.default_value])),parent:p?.id||null,client:p?.client||'',organization:p?.organization||db.settings.organization,warehouse:p?.warehouse||db.settings.warehouse,
   vat_mode:vatKinds.includes(kind)?(p?savedVat(p):db.settings.vat_default??db.settings.requisites?.invoice_vat_status??''):'',
   project:p?.project||'',channel:p?.channel||'',address_note:p?.address_note||'',comment:p?.comment||'',
   address:(structuredAddressKinds.includes(kind)?p?.address_text??p?.address:p?.address)||'',
   ...(structuredAddressKinds.includes(kind)?{delivery_address:{...p?.delivery_address}}:{}),
   date:dayNow(),due:p?.due||'',posted:true,reserve:false,status:'new',items,
   amount:isPayment(kind)&&p?(Math.max(0,Math.min(...saleChain(p).map(x=>x.total-x.paid)))/100).toFixed(2):''};
}
function fromSaved(d){return {...d,address:d.address_text??d.address,vat_mode:savedVat(d),client:d.client||'',amount:isPayment(d.kind)?String(d.total/100):'',items:d.items.map(x=>({...x,qty:String(x.qty/1000),price:String(x.price/100),discount:String(x.discount/100),reserve_qty:String((x.reserve_qty||0)/1000),...Object.fromEntries(['per_package','packages','gross_mass','net_mass'].map(k=>[k,x[k]==null?'':String(x[k]/1000)]))}))};}
async function openDoc(id){
 if(!guard())return;
 inventoryReset();
 const rec=await api('/api/docs/'+Number(id));
 if(rec.kind!==section){criteria={};filtersOn=false;query='';selection.clear();sortKey='date';sign=-1}
 openedPage=section;section=rec.kind;
 active=Object.keys(groups).find(k=>groups[k].some(x=>x[0]===section))||active;
 draft=fromSaved(rec);snapshot=JSON.stringify(draft);detail='items';err='';render();
}
const payments=['payment','outgoing'],internal=['receipt','transfer','writeoff'],purchases=['purchase','supplier_invoice','accept','supplier_return'];
const isPayment=k=>payments.includes(k);
const docsById=id=>db.docs.find(x=>x.id===Number(id));
const saleChain=d=>{const out=[];while(d){out.push(d);d=docsById(d.parent)}return out};
const dealFor=d=>saleChain(d).map(x=>db.deals?.find(t=>t.source===x.id)).find(Boolean);
let criteria={}, view='list', sortKey='date', sign=-1, selection=new Set(),month='', currentStore='';
const compare=(a,b)=>typeof a==='number'?a-b:String(a||'').localeCompare(String(b||''),'ru',{numeric:true});
const today=()=>dayNow().slice(0,10);
const input=(name,title,type='text')=>label(title,'<input name="'+name+'" type="'+type+'" value="'+esc(criteria[name])+'">');
const select=(key,title,values)=>label(title,'<select name="'+key+'">'+opt([['','Все'],...values],criteria[key])+'</select>');
const opts=a=>[...new Set(a.filter(Boolean))].sort().map(x=>[x,x]);
function filters(){
 const parts=[['none','Нет'],['part','Частично'],['full','Полностью']];
 return !filtersOn?'':'<form id="filters" class="filters">'+input('start','Период с','date')+input('end','по','date')+
 select('status','Статус',Object.entries(statuses))+select('posted','Проведено',[['1','Да'],['0','Нет']])+
 select('client','Контрагент',db.clients.map(x=>[x.id,x.name]))+select('organization','Организация',opts(db.docs.map(x=>x.organization)))+
 select('warehouse','Склад',opts(db.docs.map(x=>x.warehouse)))+select('product','Товар',db.catalog.map(x=>[x.id,x.name]))+
 (['order','invoice','purchase','supplier_invoice'].includes(section)?select('paid','Оплата',parts)+select('shipped',purchases.includes(section)?'Принято':'Отгружено',parts):'')+
 (section==='order'?input('dueStart','Отгрузка с','date')+input('dueEnd','по','date')+input('address','Адрес доставки')+input('address_note','Комментарий к адресу доставки')+input('project','Проект')+input('channel','Канал продаж')+input('contract','Договор')+
   select('printed','Напечатано',[['1','Да'],['0','Нет']])+select('sent','Отправлено',[['1','Да'],['0','Нет']]):'')+
 (packingKinds.includes(section)?select('packing_checked_at','Комплектация проверена',[['1','Да'],['0','Нет']]):'')+
 '<button class="primary">Найти</button>'+btn('filter-clear','Очистить')+'</form>';
}
const contains=(str,q)=>!q||String(str||'').toLocaleLowerCase('ru').includes(q.toLocaleLowerCase('ru'));
function filtered(d){
 const f=criteria;
 const stage=k=>!f[k]||f[k]===(!d[k]?'none':d[k]<d.total?'part':'full');
 return d.kind===section&&contains([pad(d.num),d.comment,clientName(d.client)].join(' '),query)&&
 ['client','organization','warehouse','status'].every(k=>!f[k]||String(d[k])===f[k])&&
 ['address','address_note','channel','project'].every(k=>contains(d[k],f[k]))&&
 (!f.contract||contains(dealFor(d)?.number,f.contract))&&
 (!f.posted||Number(f.posted)===Number(d.posted))&&(!f.product||d.items.some(i=>i.product===Number(f.product)))&&
 ['printed','sent','packing_checked_at'].every(k=>!f[k]||Number(f[k])===Number(Boolean(d[k])))&&
 (!f.start||d.date.slice(0,10)>=f.start)&&(!f.end||d.date.slice(0,10)<=f.end)&&
 (!f.dueStart||d.due>=f.dueStart)&&(!f.dueEnd||d.due&&d.due<=f.dueEnd)&&stage('paid')&&stage('shipped');
}
const openButton=(d,t=pad(d.num))=>btn('open',esc(t),'plain','data-id="'+d.id+'"');
function cards(d){
 return '<article draggable="true" data-order="'+d.id+'"><div>'+openButton(d,'№ '+pad(d.num))+' <b>'+money(d.total)+' ₽</b></div><strong>'+esc(clientName(d.client))+'</strong><small>'+esc(date(d.due)||'Без даты')+' · '+esc(statuses[d.status])+'</small></article>';
}
function board(all){
 if(view==='board')return '<div class="board">'+Object.entries(statuses).map(([k,t])=>{
   const group=all.filter(x=>x.status===k);
   return '<section data-stage="'+k+'"><h2>'+esc(t)+' <small>'+group.length+'</small></h2><p>'+money(group.reduce((s,d)=>s+d.total,0))+' ₽</p>'+group.map(cards).join('')+'</section>';
 }).join('')+'</div>';
 if(!month)month=all.find(x=>x.due)?.due.slice(0,7)||today().slice(0,7);
 const [y,m]=month.split('-').map(Number),first=new Date(y,m-1,1);
 let days='<div class="cal"><div>'+['Пн','Вт','Ср','Чт','Пт','Сб','Вс'].map(x=>'<strong>'+x+'</strong>').join('')+'</div><div>'+'<i></i>'.repeat((first.getDay()+6)%7);
 for(let i=1;i<=new Date(y,m,0).getDate();i++){
  const day=month+'-'+String(i).padStart(2,'0');
  days+='<section data-day="'+day+'" class="'+(day===today()?'today':'')+'">'+i+all.filter(x=>x.due===day).map(cards).join('')+'</section>';
 }
 return '<div class="bar">'+btn('prev','Предыдущий')+'<strong>'+esc(first.toLocaleDateString('ru',{month:'long',year:'numeric'}))+'</strong>'+btn('next','Следующий')+btn('today','Сегодня')+'<span>По плановой дате отгрузки</span></div><div class="scroll">'+days+'</div></div></div><h2>Без даты отгрузки</h2><div class="bar unscheduled">'+all.filter(x=>!x.due).map(cards).join('')+'</div>';
}
let visible=[],pageIndex=0;
const columnBox=document.createElement('dialog');
columnBox.id='columns';
columnBox.setAttribute('aria-labelledby','column-title');
document.body.append(columnBox);
const viewSettings=()=>db.journalViews?.[section];
function columnEditor(config){
 const choices=config.columns.map(c=>'<div class="column-entry" data-key="'+c.key+'">'+
  '<label><input type="checkbox" '+(c.shown?'checked ':'')+(c.key==='num'?'disabled':'')+'>'+esc(c.title)+'</label>'+
  '<input type="number" aria-label="Ширина · '+esc(c.title)+'" required value="'+c.width+'" min="76" max="600">'+
  '<button type="button" data-step="-1" aria-label="Выше · '+esc(c.title)+'">↑</button>'+
  '<button type="button" data-step="1" aria-label="Ниже · '+esc(c.title)+'">↓</button></div>').join('');
 columnBox.innerHTML='<form><h2 id="column-title">Настроить колонки</h2><div class="column-list">'+choices+'</div>'+
  '<label>Строк на странице <select name="size">'+opt([25,50,100].map(n=>[n,n]),config.size)+'</select></label>'+
  '<label><input type="checkbox" name="pin" '+(config.pin?'checked':'')+'> Закрепить первую видимую колонку</label>'+
  '<div class="bar"><button class="primary">Применить</button><button type="button" data-reset>Сбросить</button>'+
  '<button type="button" data-close>Отмена</button></div><div role="alert"></div></form>';
 if(!columnBox.open)columnBox.showModal();
}
columnBox.addEventListener('click',e=>{
 const b=e.target.closest('button');
 if(!b)return;
 if(b.hasAttribute('data-close'))columnBox.close();
 if(b.hasAttribute('data-reset'))columnEditor({columns:viewSettings().defaults,size:50,pin:''});
 if(b.dataset.step){
  const row=b.closest('.column-entry'), before=b.dataset.step==='-1';
  const other=before?row.previousElementSibling:row.nextElementSibling;
  if(other){if(before)other.before(row);else other.after(row);b.focus()}
 }
});
async function saveColumns(config){
 const kind=section;
 const result=await api('/api/journal-view',{...config,kind});
 db.journalViews[kind]=result;
 if(kind===section){
  if(!result.columns.some(c=>c.key===sortKey&&c.shown)){sortKey='date';sign=-1}
  render();
 }
}
columnBox.addEventListener('submit',async e=>{
 e.preventDefault();if(pending)return;
 const form=e.target;
 const columns=Array.from(form.querySelectorAll('.column-entry'),row=>({
  key:row.dataset.key,shown:row.querySelector('[type=checkbox]').checked,width:Number(row.querySelector('[type=number]').value)
 }));
 pending=true;
 try{
  pageIndex=0;
  await saveColumns({rev:viewSettings().rev,columns,size:Number(form.elements.size.value),
                     pin:form.elements.pin.checked?columns.find(c=>c.shown).key:''});
  columnBox.close();
 }catch(ex){form.querySelector('[role=alert]').textContent=ex.message}
 finally{pending=false}
});
function bindColumns(){
 const table=$('#doc-table'), config=viewSettings();
 if(!table||!config)return;
 const columns=config.columns.filter(c=>c.shown);
 const mark=table.querySelector('#check-all');
 const offset=mark?1:0;
 if(mark){
  mark.indeterminate=selection.size>0&&selection.size<visible.length;
  mark.title='Выбрать все строки по фильтру';
  mark.parentElement.style.width='36px';
 }
 const heads=Array.from(table.tHead.rows[0].cells).slice(offset);
 table.classList.add('adjustable');
 const width=columns.reduce((s,c)=>s+c.width,offset*36);
 table.style.width=width+'px';
 if(config.pin)for(const row of table.rows)row.cells[offset]?.classList.add('pinned');
 async function commit(columns){
  if(pending)return;
  const left=table.parentElement.scrollLeft;
  pending=true;
  try{
   await saveColumns({...config,columns,pin:config.pin?columns.find(c=>c.shown).key:''});
   const next=$('#doc-table');if(next)next.parentElement.scrollLeft=left;
  }catch(ex){render();notice(ex.message)}finally{pending=false}
 }
 heads.forEach((head,i)=>{
  const column=columns[i];
  head.dataset.column=column.key;
  head.title=column.title;
  head.style.width=column.width+'px';
  const sort=head.querySelector('button');
  sort.draggable=true;
  sort.addEventListener('dragstart',e=>e.dataTransfer.setData('text/eska-column',column.key));
  head.addEventListener('dragover',e=>{if(e.dataTransfer.types.includes('text/eska-column'))e.preventDefault()});
  head.addEventListener('drop',e=>{
   const src=e.dataTransfer.getData('text/eska-column');
   if(!src||src===column.key||pending)return;
   e.preventDefault();
   const order=config.columns.slice(), from=order.findIndex(c=>c.key===src), to=order.indexOf(column);
   if(from<0)return;
   order.splice(to,0,order.splice(from,1)[0]);
   commit(order);
  });
  const grip=document.createElement('span');
  grip.className='column-grip';grip.title='Изменить ширину';head.append(grip);
  grip.addEventListener('pointerdown',e=>{
   if(pending||e.button!==0)return;
   e.preventDefault();grip.setPointerCapture(e.pointerId);
   let size=column.width;
   grip.onpointermove=ev=>{
    size=Math.max(76,Math.min(600,Math.round(column.width+ev.clientX-e.clientX)));
    head.style.width=size+'px';table.style.width=(width+size-column.width)+'px';
   };
   grip.onpointerup=()=>{
    grip.onpointermove=grip.onpointerup=null;
    if(size!==column.width)commit(config.columns.map(c=>c===column?{...c,width:size}:c));
   };
   grip.onpointercancel=()=>{grip.onpointermove=grip.onpointerup=null;head.style.width=column.width+'px';table.style.width=width+'px'};
  });
 });
}
async function exportJournal(print,asShown=false,layout=null){
 const menu=main.querySelector('details.menu[open]');
 if(menu)menu.open=false;
 const rows=visible.filter(d=>!selection.size||selection.has(d.id)).map(({id,rev})=>({id,rev}));
 if(!rows.length)throw Error('Нет документов для печати.');
 const payload={kind:section,rows};
 if(layout)Object.assign(payload,{layout:layout.id,layoutRev:layout.rev});
 if(asShown)payload.viewRev=viewSettings().rev;
 if(print){await printGrid(await api('/api/journal-print',payload),'journal');return}
 const response=await fetch('/api/journal-xlsx',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(payload)});
 if(!response.ok)throw Error((await response.json()).error||'Не удалось получить журнал.');
 const a=document.createElement('a');
 a.href=URL.createObjectURL(await response.blob());a.download=payload.kind+'-journal.xlsx';
 document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(a.href),30000);
}
function listDocs(){
 const title=(groups[active]||[]).find(([v])=>v===section)?.[1]||db.titles[section];
 const order=section==='order',counts=new Map();
 if(order)for(const d of db.docs)if(d.kind==='invoice'&&d.posted&&d.status!=='cancel')counts.set(d.parent,(counts.get(d.parent)||0)+d.total);
 const all=db.docs.filter(filtered).map(d=>({...d,billed:counts.get(d.id)||0,customer:clientName(d.client),state:statuses[d.status]}));
 all.sort((a,b)=>sign*compare(a[sortKey],b[sortKey]));
 visible=all;selection=new Set(all.filter(d=>selection.has(d.id)).map(d=>d.id));
 document.title=title+' · ESKA Новая';
 const journal=db.layoutInfo&&(order||section==='return');
 const config=viewSettings();
 const selectable=order||journal||config;
 const extra=config?btn('columns','⚙','column-button','aria-label="Настроить колонки" title="Настроить колонки"'):'';
 const journalTitle=order?'Список заказов':'Список возвратов';
 const standard=journal?btn('journal-export',journalTitle+' · Excel')+btn('journal-print','Распечатать список'):'';
 const projection=config?btn('as-table','Excel как в таблице')+btn('print-table','Печать как в таблице'):'';
 const journalKind='list-'+section;
 const setup=db.layoutInfo?.journals?.[journalKind]?btn('journal-setup','Настроить...')+
   '<a class="btn" href="/api/layout-example/'+journalKind+'" download>Скачать основу списка</a>':'';
 const layouts=(db.layoutInfo?.templates||[]).filter(t=>t.active&&t.kind===journalKind).map(t=>
   btn('journal-custom',esc(t.title)+' · Excel','list-layout','data-id="'+t.id+'"')+
   btn('journal-custom-print',esc(t.title)+' · Печать','list-layout','data-id="'+t.id+'"')).join('');
 const actions=all.length?standard+projection+layouts+
   '<small>'+(selection.size?'Выбрано '+selection.size:'Все строки по фильтру · '+all.length)+'</small>':'';
 const exportMenu=(journal||config)&&(actions||setup)?menu('Печать',actions+setup):'';
 const toolbar='<div class="bar"><h1>'+esc(title)+'</h1>'+(!isPayment(section)&&!['return','supplier_return'].includes(section)?btn('new','+ '+esc(db.titles[section]),'primary'):'')+
 btn('filters','Фильтр'+(Object.values(criteria).filter(Boolean).length?' •':''),filtersOn?'chosen':'')+'<input id="quick-search" placeholder="Номер или комментарий" aria-label="Номер или комментарий" value="'+esc(query)+'">'+btn('search','Найти')+'<span class="spacer"></span>'+
 (order?Object.entries({list:'Список',board:'Канбан',calendar:'Календарь'}).map(([k,v])=>btn('mode',v,view===k?'chosen':'','data-view="'+k+'"')).join(''):'')+(!order||view==='list'?exportMenu+extra:'')+'</div>'+filters();
 if(order&&view!=='list')return toolbar+board(all);
 const cols=config?Object.fromEntries(config.columns.filter(c=>c.shown).map(c=>[c.key,c.title])):{num:'Номер',date:'Дата и время',customer:'Контрагент',organization:'Организация',total:'Сумма',...(order?{billed:'Выставлено счетов',paid:'Оплачено',shipped:'Отгружено',reserved_qty:'Зарезервировано',due:'План. отгрузка'}:{}),state:'Статус',comment:'Комментарий'};
 const size=config?.size||Math.max(1,all.length);
 const pages=Math.ceil(all.length/size);
 pageIndex=Math.max(0,Math.min(pageIndex,pages-1));
 const current=all.slice(pageIndex*size,(pageIndex+1)*size);
 const pager=pages>1?'<div class="bar pager">'+btn('page-back','Назад','',pageIndex?'':'disabled')+
  '<span>Страница '+(pageIndex+1)+' из '+pages+' · строк '+all.length+'</span>'+btn('page-next','Далее','',pageIndex+1<pages?'':'disabled')+'</div>':'';
 const nums=['total','paid','shipped','billed','reserved_qty'];
 const format=(k,v)=>['posted','printed','sent','packing_checked_at'].includes(k)?(v?'Да':'Нет'):k==='reserved_qty'?qty(v):nums.includes(k)?money(v):['date','due'].includes(k)?esc(date(v)):esc(v);
 const selected=all.filter(x=>selection.has(x.id));
 const statusAction=order?'<select id="batch-status" aria-label="Новый статус">'+opt(Object.entries(statuses))+'</select>'+btn('change-status','Изменить статус')+
  '<select id="batch-mark" aria-label="Ручная отметка">'+opt([['printed:1','Напечатано · Да'],['printed:0','Напечатано · Нет'],['sent:1','Отправлено · Да'],['sent:0','Отправлено · Нет']])+'</select>'+
  btn('batch-order-mark','Применить отметку'):'';
 const batch=selectable&&selected.length?'<div class="bar batch">Выбрано '+selected.length+' из '+all.length+' · '+money(selected.reduce((n,x)=>n+x.total,0))+' ₽ '+statusAction+btn('uncheck','Снять выделение')+'</div>':'';
 return toolbar+batch+'<div class="scroll"><table id="doc-table" class="journal"><thead><tr>'+(selectable?'<th><input type="checkbox" aria-label="Выбрать все" id="check-all" '+(all.length&&selected.length===all.length?'checked':'')+'></th>':'')+Object.entries(cols).map(([k,t])=>'<th>'+btn('sort',t+(k===sortKey?(sign>0?' ▴':' ▾'):''),'sort','data-sort="'+k+'"')+'</th>').join('')+'</tr></thead><tbody>'+
 current.map(d=>'<tr data-doc="'+d.id+'" class="'+(selection.has(d.id)?'selected':'')+'">'+(selectable?'<td><input aria-label="Выбрать '+pad(d.num)+'" type="checkbox" data-mark="'+d.id+'" '+(selection.has(d.id)?'checked':'')+'></td>':'')+Object.keys(cols).map(k=>'<td class="'+(nums.includes(k)?'money':'')+'">'+(k==='num'?openButton(d):k==='state'?'<span class="tag '+d.status+'">'+esc(d.state)+'</span>':format(k,d[k]))+'</td>').join('')+'</tr>').join('')+
 '</tbody><tfoot><tr>'+(selectable?'<td></td>':'')+Object.keys(cols).map(k=>'<td class="money">'+(k==='num'?'Всего '+all.length:nums.includes(k)?format(k,all.reduce((s,d)=>s+d[k],0)):'')+'</td>').join('')+'</tr></tfoot></table></div>'+pager+(all.length?'':'<p class="empty">'+(isPayment(section)?'Создайте платёж из документа-основания.':['return','supplier_return'].includes(section)?'Создайте возврат из отгрузки или приёмки.':'Документы не найдены')+'</p>');
}
async function changeOrders(rows,values){
 await api('/api/orders',{rows:rows.map(({id,rev})=>({id,rev})),...values});await refresh();selection.clear();render();notice('Заказы обновлены');
}
async function setOrderMark(rows,key,value){
 const result=await api('/api/order-marks',{rows:rows.map(({id,rev})=>({id,rev})),marks:{[key]:value}});
 if(draft?.kind==='order'&&rows.some(x=>x.id===draft.id)){
  draft=fromSaved(await api('/api/docs/'+draft.id));snapshot=JSON.stringify(draft);
 }
 await refresh();render();notice(result.count?'Отметка сохранена':'Отметки уже соответствуют выбору');
}
function orderMarkControls(d){
 return '<details class="info"><summary>Ручные отметки</summary><p>Отметьте заказ после печати или отправки. Отметки хранятся в журнале.</p><div class="bar">'+
 [['printed','Напечатано'],['sent','Отправлено']].map(([key,title])=>
  btn('card-order-mark',title+': '+(d[key]?'да':'нет'),'','data-field="'+key+'" aria-pressed="'+Boolean(d[key])+'"')).join('')+
 '</div></details>';
}
main.addEventListener('change',e=>{
 const t=e.target;
 if(t.id==='check-all')selection=new Set(t.checked?visible.map(x=>x.id):[]);
 else if(t.dataset.mark)selection[t.checked?'add':'delete'](Number(t.dataset.mark));
 else if(t.id==='stock-store')currentStore=t.value;
 else return;
 render();
});
main.addEventListener('dragstart',e=>{const card=e.target.closest('[data-order]');if(card)e.dataTransfer.setData('text/eska-order',card.dataset.order)});
main.addEventListener('dragover',e=>{if(e.target.closest('[data-stage],[data-day]'))e.preventDefault()});
main.addEventListener('drop',async e=>{
 const zone=e.target.closest('[data-stage],[data-day]'),d=docsById(e.dataTransfer.getData('text/eska-order'));
 if(!zone||!d||pending)return;
 e.preventDefault();pending=true;
 try{await changeOrders([d],zone.dataset.stage?{status:zone.dataset.stage}:{due:zone.dataset.day})}catch(ex){notice(ex.message)}finally{pending=false}
});
main.addEventListener('click',e=>{const row=e.target.closest('[data-doc]');if(row&&!e.target.closest('button,input,a')&&!pending)openDoc(row.dataset.doc).catch(ex=>notice(ex.message))});
const taskList=(tasks,global=false)=>'<div class="scroll"><table class="journal"><thead><tr><th>Срок</th><th>Задача</th><th>Исполнитель</th><th>Документ</th><th>Состояние</th></tr></thead><tbody>'+tasks.map(t=>{
 const d=docsById(t.doc);
 return '<tr class="'+(t.done?'done':t.due<today()?'late':'')+'"><td>'+date(t.due)+'</td><td>'+esc(t.title)+'</td><td>'+esc(t.owner)+'</td><td>'+openButton(d,db.titles[d.kind]+' № '+pad(d.num))+'</td><td>'+btn('task-state',t.done?'Возобновить':'Выполнить','','data-id="'+t.id+'"')+'</td></tr>';
}).join('')+'</tbody></table></div>'+(tasks.length?'':'<p class="empty">Задач пока нет</p>');
function tasksPage(){
 const tasks=db.tasks||[],todo=tasks.filter(x=>!x.done);
 return '<div class="bar"><h1>Задачи</h1><b>На сегодня '+todo.filter(t=>t.due===today()).length+'</b> · просрочено '+todo.filter(t=>t.due<today()).length+' · выполнено '+(tasks.length-todo.length)+'</div>'+taskList(tasks,true);
}
const taskEditor=d=>'<form id="task-form" class="filters"><label>Задача<input required name="title" maxlength="300"></label><label>Исполнитель<input name="owner"></label><label>Срок<input type="date" name="due" required value="'+today()+'"></label><button class="primary">Добавить задачу</button></form>'+taskList((db.tasks||[]).filter(t=>t.doc===d.id));
const timeline=d=>'<div class="timeline">'+(d.events||[]).map(t=>'<p><b>'+date(t.stamp)+'</b> '+esc(t.action)+'</p>').join('')+'</div>';
function contracts(){
 return '<div class="bar"><h1>Договоры</h1><span>Создание из заказа или счёта покупателю</span></div><div class="scroll"><table class="journal"><thead><tr><th>Номер</th><th>Дата</th><th>Контрагент</th><th>Основание</th><th>Сумма</th><th>Срок поставки</th><th>Печать</th></tr></thead><tbody>'+(db.deals||[]).map(t=>{
  const d=docsById(t.source);
  return '<tr><td>'+btn('deal',esc(t.number),'plain','data-id="'+t.source+'"')+'</td><td>'+date(t.date)+'</td><td>'+esc(clientName(t.client))+'</td><td>'+openButton(d,db.titles[d.kind]+' № '+pad(d.num))+'</td><td class="money">'+money(t.total)+'</td><td>'+t.days+(t.unit==='work'?' раб.':' кал.')+' дн.</td><td>'+dealLink(t)+'</td></tr>';
 }).join('')+'</tbody></table></div>';
}
const dealLink=t=>'<a class="btn" href="/api/docs/'+t.source+'/contract-xlsx" download data-saved-export>Договор · Excel</a>';
const dialog=document.createElement('dialog');dialog.id='editbox';document.body.append(dialog);
function modal(title,id,body,submit='Сохранить'){
 dialog.innerHTML='<form id="'+id+'"><h2>'+esc(title)+'</h2>'+body+'<div class="bar"><button class="primary">'+esc(submit)+'</button>'+btn('dismiss','Отмена')+'</div><div role="alert"></div></form>';
 dialog.showModal();
}
const deliveryBook=client=>db.deliveryBooks?.[client]||{rev:0,rows:[]};
function addressBookRow(row,index){
 const entry=(key,title,max,value,required=false)=>label(esc(title),
  '<input data-book-key="'+key+'" maxlength="'+max+'" value="'+esc(value)+'" '+(required?'required':'')+'>');
 return '<fieldset data-book-row><legend>Адрес</legend><div class="fields">'+
  entry('name','Название',100,row.name,true)+entry('address','Полный адрес',450,row.address_text)+
  entry('address_note','Комментарий к доставке',450,row.address_note)+
  db.deliveryAddressFields.map(([key,title,max])=>entry('part-'+key,title,max,row.delivery_address?.[key])).join('')+
  '</div><div class="bar"><label><input type="radio" name="default" value="'+index+'" '+(row.default?'checked':'')+'> По умолчанию</label>'+
  btn('address-book-remove','Убрать из списка')+'</div></fieldset>';
}
function openAddressBook(client){
 const rec=db.clients.find(x=>x.id===client),book=deliveryBook(client);
 if(!rec)return;
 modal('Адреса доставки · '+rec.name,'address-book',
  '<label><input type="radio" name="default" value="" '+(book.rows.some(x=>x.default)?'':'checked')+'> Без адреса по умолчанию</label>'+
  '<div id="address-book-rows">'+book.rows.map(addressBookRow).join('')+'</div>'+btn('address-book-add','Добавить адрес'));
 Object.assign(dialog.querySelector('form').dataset,{client,rev:book.rev,next:book.rows.length});
}
function addressBookPayload(form){
 return {client:Number(form.dataset.client),rev:Number(form.dataset.rev),rows:[...form.querySelectorAll('[data-book-row]')].map(row=>{
  const field=key=>row.querySelector('[data-book-key="'+key+'"]').value;
  return {name:field('name'),address:field('address'),address_note:field('address_note'),default:row.querySelector('[name=default]').checked,
   delivery_address:Object.fromEntries(db.deliveryAddressFields.map(([key])=>[key,field('part-'+key)]))};
 })};
}
function canPriceLines(d){
 if(!d||!['order','invoice','shipment'].includes(d.kind)||d.status==='cancel')return false;
 if(d.kind==='shipment'&&d.parent)return false;
 return !d.id||!db.docs.some(x=>x.parent===d.id)&&!db.deals?.some(x=>x.source===d.id);
}
const linkedShipmentImport=d=>d?.kind==='shipment'&&d.parent&&!d.id&&d.status!=='cancel';
const canImportLines=d=>(!d?.parent&&canPriceLines(d))||linkedShipmentImport(d);
function canSaveCatalogPrices(d){
 return d?.id&&['order','invoice','shipment'].includes(d.kind)&&d.status!=='cancel'&&d.items.some(x=>x.product);
}
let catalogPricePreview;
async function openCatalogPrices(){
 if(!canSaveCatalogPrices(draft)||dirty())throw Error('Сначала сохраните документ.');
 const source=draft;
 const preview=await api('/api/catalog-price-preview',{id:source.id,rev:source.rev});
 if(draft!==source||dirty())throw Error('Документ изменился. Откройте предпросмотр заново.');
 catalogPricePreview=preview;
 const rows=preview.rows.map(row=>{
  const eligible=!row.issue&&row.current!==row.proposed;
  const name=esc(row.name)+(row.sku?' · '+esc(row.sku):'');
  return [
   eligible?'<label><input type="checkbox" name="product" value="'+row.product+'"> '+name+'</label>':name,
   row.current===null?'—':money(row.current),
   row.proposed===null?'—':money(row.proposed),
   esc(row.issue||(eligible?'':'Цена совпадает'))
  ];
 });
 modal('Сохранить цены продажи','catalog-prices',
  simpleTable(['Позиция','В справочнике, ₽','В документе, ₽','Примечание'],rows)+
  '<label><input type="checkbox" name="confirm" required> Подтверждаю обновление цен продажи в справочнике</label>',
  'Обновить справочник');
 dialog.querySelector('button.primary').disabled=!preview.rows.some(row=>!row.issue&&row.current!==row.proposed);
}
async function applyCatalogPrices(form){
 const {id,rev,rows}=catalogPricePreview;
 if(draft?.id!==id||draft.rev!==rev||dirty())throw Error('Документ изменился. Откройте предпросмотр заново.');
 const data=new FormData(form),selected=new Set(data.getAll('product').map(Number));
 if(!selected.size)throw Error('Выберите позиции для обновления.');
 const result=await api('/api/catalog-price-apply',{id,rev,confirm:data.has('confirm'),
  rows:rows.filter(row=>selected.has(row.product)).map(row=>({product:row.product,expected:row.current}))});
 await refresh();
 draft=fromSaved(await api('/api/docs/'+id));snapshot=JSON.stringify(draft);
 return result.count;
}
function openLinePrices(discount){
 if(!canPriceLines(draft))throw Error('Цены и скидки не менялись: проверьте состояние и связи документа.');
 const catalog=new Map(db.catalog.map(x=>[x.id,x]));
 const rows=draft.items.flatMap((x,i)=>{
  const product=catalog.get(Number(x.product));
  if(!product)return [];
  return [[
   '<label><input type="checkbox" name="row" value="'+i+'" checked> '+(i+1)+'. '+esc(product.name)+'</label>',
   money(cents(discount?x.discount:x.price)),
   ...(discount?[]:[money(product.price)])
  ]];
 });
 if(!rows.length)throw Error('Добавьте позиции из справочника.');
 const fields=discount?'<input type="hidden" name="mode" value="discount">':
  '<label>Источник цены<select name="mode"><option value="catalog">Цена продажи из справочника</option><option value="fixed">Единая цена за единицу</option></select></label>';
 modal(discount?'Скидка для позиций':'Расценить позиции','line-prices',fields+
  '<label id="line-price-value" '+(discount?'':'hidden')+'>'+(discount?'Скидка, %':'Цена за единицу, ₽')+
  '<input name="value" inputmode="decimal" maxlength="24" '+(discount?'required':'disabled')+'></label>'+
  '<label><input type="checkbox" data-price-all checked> Все позиции</label>'+
  simpleTable(discount?['Позиция','Текущая скидка, %']:['Позиция','Цена в документе, ₽','Цена в справочнике, ₽'],rows)+
  '<p class="muted">Проверьте итог в карточке и сохраните документ.</p>','Применить к позициям');
}
dialog.addEventListener('change',e=>{
 const form=e.target.closest('#line-prices');
 if(!form)return;
 if(e.target.name==='mode'){
  const fixed=e.target.value==='fixed';
  const value=form.elements.value;
  value.disabled=!fixed;value.required=fixed;
  form.querySelector('#line-price-value').hidden=!fixed;
  if(fixed)value.focus();
 }
 const all=form.querySelector('[data-price-all]'),checks=[...form.querySelectorAll('[name=row]')];
 if(e.target===all)checks.forEach(x=>x.checked=all.checked);
 else if(e.target.name==='row'){
  all.checked=checks.every(x=>x.checked);
  all.indeterminate=!all.checked&&checks.some(x=>x.checked);
 }
});
function applyLinePrices(form){
 if(!canPriceLines(draft))throw Error('Реквизиты документа изменились. Откройте настройки заново.');
 const data=new FormData(form),mode=data.get('mode'),selected=data.getAll('row').map(Number);
 if(!selected.length)throw Error('Выберите хотя бы одну позицию.');
 if(!['catalog','fixed','discount'].includes(mode))throw Error('Выберите способ назначения.');
 const entered=String(data.get('value')||'').trim();
 const amount=Number(entered.replace(',','.'));
 if(mode!=='catalog'&&(!/^\d+(?:[,.]\d{1,2})?$/.test(entered)||amount>(mode==='discount'?100:1e9)))
  throw Error(mode==='discount'?'Введите скидку от 0 до 100% с точностью до двух знаков.':'Введите цену от 0 до 1 000 000 000 ₽ с точностью до копеек.');
 const catalog=new Map(db.catalog.map(x=>[x.id,x])),chosen=new Set(selected);
 if(selected.some(i=>!catalog.has(Number(draft.items[i]?.product))))throw Error('Проверьте выбранные позиции.');
 const items=draft.items.map((row,i)=>{
  if(!chosen.has(i))return row;
  if(mode==='discount')return {...row,discount:String(amount)};
  const price=mode==='catalog'?catalog.get(Number(row.product)).price/100:amount;
  return {...row,price:String(price)};
 });
 if(totalLines(items)>1e15)throw Error('Итоговая сумма документа слишком велика.');
 draft.items=items;
}
const totalLines=items=>items.reduce((sum,row)=>sum+line(row),0);
function editDeal(d){
 const t=db.deals?.find(x=>x.source===d.id)||{};
 modal('Договор поставки','contract-form','<p>'+esc(db.titles[d.kind])+' № '+pad(d.num)+' · '+esc(clientName(d.client))+' · '+money(d.total)+' ₽</p>'+
 '<input name="source" type="hidden" value="'+d.id+'"><div class="pair"><label>Номер<input name="number" maxlength="80" placeholder="Автоматически" value="'+esc(t.number)+'"></label><label>Дата договора<input type="date" name="date" required value="'+(t.date||today())+'"></label>'+
 '<label>Срок поставки<input required type="number" name="days" min="1" max="3650" value="'+esc(t.days)+'"></label><label>Вид дней<select name="unit">'+opt([['work','Рабочие'],['calendar','Календарные']],t.unit)+'</select></label></div>'+
 '<label>Условия оплаты и начало срока поставки<textarea name="terms" rows="4" maxlength="3000">'+esc(t.terms)+'</textarea></label><p class="muted">Проект для согласования. Состав и реквизиты фиксируются при создании договора.</p>');
}
function createInline(type){
 modal(type==='catalog'?'Новый товар':'Новый контрагент',type,'<label>Наименование<input required name="name" maxlength="200"></label>'+(type==='catalog'?'<label>Артикул<input name="sku"></label><label>Штрихкод<input name="barcode" maxlength="100"></label><div class="pair"><label>Единица<input name="unit" value="шт"></label><label>Цена продажи<input name="price" value="0" type="number" min="0" step="0.01"></label></div>':'<label>Адрес доставки<input name="address"></label>'+reqFields(companyReq.slice(0,3),{})));
}
function mergeLines(){
 const map=new Map();
 for(const x of draft.items){
  if(!x.product||Number(x.qty)<=0||!x.qty)throw Error('Заполните товар и количество в каждой строке.');
  const key=JSON.stringify([Number(x.product),cents(x.price),cents(x.discount),x.vat_rate||'']);
  if(!map.has(key))map.set(key,{...x});
  else{
   const i=map.get(key);
   const before=line(i)+line(x);
   for(const k of ['qty','reserve_qty'])i[k]=String((Math.round(Number(i[k]||0)*1000)+Math.round(Number(x[k]||0)*1000))/1000);
   if(line(i)!==before)throw Error('Из-за округления изменится сумма. Строки оставлены отдельно.');
  }
 }
 draft.items=[...map.values()];render();notice('Совпадающие позиции объединены');
}
function balancePage(){
 const cash=section==='cash', rows=db.docs.filter(x=>x.posted&&x.status!=='cancel');
 if(cash){
  const pay=rows.filter(x=>isPayment(x.kind)),sum=k=>pay.filter(x=>x.kind===k).reduce((s,d)=>s+d.total,0);
  return '<h1>Движение денежных средств</h1><p class="info">Поступления '+money(sum('payment'))+' ₽ · Выплаты '+money(sum('outgoing'))+' ₽ · Изменение '+money(sum('payment')-sum('outgoing'))+' ₽</p>'+simpleTable(['Дата','Операция','Контрагент','Назначение','Приход','Расход'],pay.map(d=>[date(d.date),openButton(d,db.titles[d.kind]+' № '+pad(d.num)),esc(clientName(d.client)),esc(d.purpose),d.kind==='payment'?money(d.total):'',d.kind==='outgoing'?money(d.total):'']));
 }
 const sums={};
 for(const d of rows){
  const k={shipment:1,return:-1,payment:-1,accept:-1,supplier_return:1,outgoing:1}[d.kind];
  if(!k)continue;
  const s=sums[d.client]??={pos:0,neg:0};
  s[k===1?'pos':'neg']+=d.total;
 }
 return '<h1>Взаиморасчёты</h1><p class="info">По проведённым отгрузкам, приёмкам, возвратам и платежам за весь период. Общий баланс по всем организациям.</p>'+simpleTable(['Контрагент','Нам должны, ₽','Мы должны, ₽'],Object.entries(sums).map(([id,t])=>[esc(clientName(Number(id))),money(Math.max(0,t.pos-t.neg)),money(Math.max(0,t.neg-t.pos))]));
}
function simpleTable(head,rows){
 return '<div class="scroll"><table class="journal"><thead><tr>'+head.map(t=>'<th>'+esc(t)+'</th>').join('')+'</tr></thead><tbody>'+rows.map(r=>'<tr>'+r.map(v=>'<td>'+v+'</td>').join('')+'</tr>').join('')+'</tbody></table></div>';
}
let packingCheck;
function countedAmount(value){
 const text=value.trim().replace(',','.');
 if(!/^\d{1,11}(\.\d{1,3})?$/.test(text))return null;
 const [whole,fraction='']=text.split('.');
 return Number(whole)*1000+Number(fraction.padEnd(3,'0'));
}
async function openPacking(){
 if(dirty())throw Error('Сначала сохраните документ.');
 const source=draft;
 const data=await api('/api/docs/'+source.id+'/packing-check');
 if(data.rev!==source.rev||draft!==source||dirty())throw Error('Документ изменился. Откройте его заново.');
 packingCheck=data;
 const rows=data.rows.map(row=>[
  esc(row.name)+'<small class="muted"> '+esc(row.sku||'')+' · '+esc(row.unit)+'</small>',
  esc(row.barcodes.join(', ')||'—'),qty(row.expected),
  '<input data-counted="'+row.product+'" inputmode="decimal" aria-label="Факт · '+esc(row.name)+'" maxlength="15" value="0">',
  '<span data-packing-diff="'+row.product+'"></span>'
 ]);
 modal('Проверить комплектацию','packing-check',
  (data.checked_at?'<p>Эта версия уже проверена.</p>':'')+
  '<p>Сканирование прибавляет одну единицу. Дробное количество можно указать вручную.</p>'+
  '<div class="bar">'+label('Штрихкод','<input id="packing-barcode" maxlength="100" autocomplete="off">')+
  btn('packing-scan','Учесть штрихкод')+'</div><p id="packing-status" role="status"></p>'+
  simpleTable(['Товар','Штрихкод','По документу','Факт','Разница'],rows),'Сохранить проверку');
 updatePacking();$('#packing-barcode').focus();
}
function updatePacking(){
 const form=$('#packing-check'),counts={};
 for(const row of packingCheck.rows){
  const actual=countedAmount(form.querySelector('[data-counted="'+row.product+'"]').value);
  counts[row.product]=actual;
  const difference=actual===null?null:actual-row.expected;
  form.querySelector('[data-packing-diff="'+row.product+'"]').textContent=difference===null?'Проверьте число':
   difference===0?'Совпадает':(difference>0?'+':'')+qty(difference);
 }
 form.querySelector('button.primary').disabled=packingCheck.rows.some(row=>counts[row.product]!==row.expected);
 return counts;
}
function scanPacking(){
 const code=$('#packing-barcode'),found=packingCheck.rows.filter(row=>row.barcodes.includes(code.value.trim()));
 const status=$('#packing-status');
 if(found.length!==1){
  status.textContent=found.length?'Один штрихкод у нескольких товаров. Введите количество вручную.':'Штрихкод не найден в отгрузке.';
  code.select();return;
 }
 const row=found[0],input=$('[data-counted="'+row.product+'"]'),actual=countedAmount(input.value);
 if(actual===null||actual>=99999999999*1000){status.textContent='Исправьте фактическое количество.';return;}
 input.value=String((actual+1000)/1000);
 status.textContent='Учтено: '+row.name;code.value='';code.focus();updatePacking();
}
dialog.addEventListener('keydown',e=>{
 if(e.key==='Enter'&&e.target.id==='packing-barcode'){e.preventDefault();if(!pending)scanPacking();}
});
dialog.addEventListener('input',e=>{if(e.target.matches('[data-counted]'))updatePacking();});
const isService=x=>x?.item_type==='service';
const serviceLine=x=>isService(x)||isService(db.catalog.find(p=>p.id===Number(x.product)));
const hasGoods=d=>d.items.some(x=>x.product&&!serviceLine(x));
function stockPage(){
 const stores=opts([db.settings.warehouse,...db.docs.flatMap(d=>[d.warehouse,d.target])]);
 const store=currentStore||db.settings.warehouse;
 const catalog=(db.balances?.[store]||db.catalog).filter(x=>!isService(x));
 const movements=[];
 for(const d of db.docs){
  const k={shipment:-1,return:1,receipt:1,accept:1,supplier_return:-1,transfer:-1,writeoff:-1}[d.kind];
  if(!k||!d.posted||d.status==='cancel'||d.warehouse!==store&&d.target!==store)continue;
  for(const i of d.items)if(!isService(i))movements.push([date(d.date),openButton(d,db.titles[d.kind]+' № '+pad(d.num)),esc(i.name),qty((d.target===store?1:k)*i.qty),esc(i.unit)]);
 }
 return '<div class="bar"><h1>'+(section==='stock'?'Остатки':'Обороты')+'</h1><label>Склад <select id="stock-store">'+opt(stores,store)+'</select></label>'+(section==='stock'&&db.inventory?btn('inv-stock','Инвентаризация склада'):'')+'</div>'+(section==='stock'?simpleTable(['Наименование','Артикул','Ед.','Остаток','Резерв','Доступно'],catalog.map(x=>[esc(x.name),esc(x.sku),esc(x.unit),qty(x.on_hand),qty(x.reserved),qty(x.available)])):simpleTable(['Дата','Документ','Товар','Изменение','Ед.'],movements));
}
async function ensureSaved(){
 if(!draft.id||dirty()){
  const saved=await api('/api/docs',draft);
  draft=fromSaved(saved);snapshot=JSON.stringify(draft);await refresh();
 }
 return draft;
}
dialog.addEventListener('submit',async e=>{
 e.preventDefault();if(pending)return;pending=true;
 try{
  const f=e.target.id,o=Object.fromEntries(new FormData(e.target));
  if(f==='line-prices'){
   applyLinePrices(e.target);dialog.close();render();notice('Позиции изменены. Сохраните документ.');return;
  }else if(f==='packing-check'){
   const {id,rev}=packingCheck;
   if(draft?.id!==id||draft.rev!==rev||dirty())throw Error('Документ изменился. Откройте проверку заново.');
   const saved=await api('/api/packing-check',{id,rev,counts:updatePacking()});
   await refresh();
   draft=fromSaved(saved);snapshot=JSON.stringify(draft);
   dialog.close();render();notice('Комплектация проверена');return;
  }else if(f==='catalog-prices'){
   const count=await applyCatalogPrices(e.target);
   dialog.close();render();notice('Обновлено цен: '+count);return;
  }else if(f==='address-book'){
   await api('/api/address-book',addressBookPayload(e.target));await refresh();
  }else if(f==='contract-form'){
   const source=Number(o.source),d=docsById(source),old=db.deals?.find(x=>x.source===source);
   await api('/api/deals',{...o,source,id:old?.id,rev:old?.rev,source_rev:d.rev});
   await refresh();if(draft)await openDoc(draft.id);
  }else{
   const res=await api('/api/'+f,o);await refresh();
   if(f==='clients'){
    draft.client=res.id;
    if(!Object.values(draft.delivery_address||{}).some(x=>x.trim()))draft.address=o.address;
   }
   else draft.items.push({product:res.id,qty:'1',price:o.price,discount:'0'});
  }
  dialog.close();render();notice('Сохранено');
 }catch(ex){dialog.querySelector('[role=alert]').textContent=ex.message}finally{pending=false}
});
function menu(title,items){return '<details class="menu"><summary class="btn">'+title+' ▾</summary><div class="dropdown">'+items+'</div></details>';}
function inField(key,type='text',x=''){return '<input type="'+type+'" data-key="'+key+'" value="'+esc(draft[key])+'" '+x+'>'; }
function deliveryAddressFields(d){
 if(!structuredAddressKinds.includes(d.kind)||!db.deliveryAddressFields)return '';
 const address=d.delivery_address||{};
 return '<details class="formbox" id="delivery-address" '+(Object.values(address).some(Boolean)?'open':'')+
  '><summary>Адрес доставки по полям</summary>'+addressBookPicker(d)+'<p class="muted">Если строка «Адрес доставки» заполнена, она выводится как полный адрес. Очистите её, чтобы собрать адрес из полей ниже.</p><div class="fields">'+
  db.deliveryAddressFields.map(([key,title,limit])=>label(esc(title),
   '<input data-delivery-address="'+key+'" maxlength="'+limit+'" value="'+esc(address[key])+'">')).join('')+'</div></details>';
}
function addressBookPicker(d){
 const rows=deliveryBook(d.client).rows;
 return rows.length?label('Адрес контрагента','<select id="delivery-address-choice">'+
  opt([['','Выберите адрес'],...rows.map((row,i)=>[i,row.name+' · '+row.address])],'')+'</select>'):'';
}
function copyAddress(d,row){
 d.address=row.address_text??'';
 d.address_note=row.address_note??'';
 d.delivery_address={...row.delivery_address};
}
function matchesAddress(d,row){
 return d.address===(row.address_text??'')&&d.address_note===(row.address_note??'')&&
  db.deliveryAddressFields.every(([key])=>(d.delivery_address?.[key]||'')===(row.delivery_address?.[key]||''));
}
const picker={data:null,selected:new Map()};
function closePicker(){
 const box=$('#picker');
 box.close();picker.data=null;picker.selected.clear();
}
function renderPickRows(){
 const needle=$('#pick-search').value.trim().toLocaleLowerCase('ru'), tokens=needle.split(/\s+/);
 const all=picker.data.rows.filter(x=>(!internal.includes(draft.kind)||!isService(x))&&tokens.every(t=>(x.name+' '+x.sku).toLocaleLowerCase('ru').includes(t)));
 const stockValue=(x,key)=>isService(x)?'—':qty(x[key]);
 $('#pick-meta').textContent='Найдено: '+all.length+(all.length>200?' · уточните поиск (показаны первые 200)':'');
 $('#pick-body').innerHTML=all.slice(0,200).map(x=>'<tr><td>'+esc(x.name)+(isService(x)?' <small class="muted">Услуга</small>':'')+'</td><td>'+esc(x.sku)+'</td><td>'+esc(x.unit)+'</td><td class="money">'+money(x.price)+'</td><td class="money">'+stockValue(x,'on_hand')+'</td><td class="money">'+stockValue(x,'reserved')+'</td><td class="money">'+stockValue(x,'available')+'</td><td><input data-pick-id="'+x.id+'" type="number" step="0.001" min="0" max="100000000" aria-label="Количество: '+esc(x.name)+'" value="'+esc(picker.selected.get(x.id)||'')+'"></td></tr>').join('');
}
async function openPicker(){
 const wh=draft.warehouse.trim()||db.settings.warehouse, own=draft.id||draft.parent||'';
 picker.data=await api('/api/picking?'+new URLSearchParams({warehouse:wh,own}));
 picker.selected.clear();
 $('#pick-warehouse').textContent='Склад: '+picker.data.warehouse+'. Доступно = остаток минус все резервы, включая этот заказ.';
 $('#pick-search').value='';renderPickRows();$('#picker').showModal();$('#pick-search').focus();
}
function applyPicker(){
 const increments=[];const rows=new Map(picker.data.rows.map(x=>[x.id,x]));
 for(const [id,value] of picker.selected){
  const n=Number(value)*1000, x=rows.get(id);
  if(!x||!Number.isFinite(n)||n<0||n>1e11||Math.abs(n-Math.round(n))>1e-4){$('#pick-meta').textContent='Допустимо не более трёх знаков после запятой.';return;}
  if(n>0)increments.push([x,Math.round(n)]);
 }
 if(!increments.length){$('#pick-meta').textContent='Укажите количество хотя бы у одного товара.';return;}
 const items=draft.items.map(x=>({...x}));
 for(const [x,n] of increments){
  const old=items.find(r=>Number(r.product)===x.id&&cents(r.price)===x.price&&cents(r.discount)===0&&!r.vat_rate);
  const sum=n+(old?Math.round(Number(old.qty)*1000):0);
  if(sum>1e11){$('#pick-meta').textContent='Количество в строке слишком большое.';return;}
  if(old)old.qty=String(sum/1000);
  else items.push({product:x.id,qty:String(n/1000),price:String(x.price/100),discount:'0',reserve_qty:'0'});
 }
 if(items.length>500){$('#pick-meta').textContent='В документе может быть не более 500 строк.';return;}
 draft.items=items;closePicker();render();notice('Товары добавлены');
}
const pickBox=$('#picker');
pickBox.addEventListener('input',e=>{
 if(e.target.id==='pick-search')renderPickRows();
 if(e.target.hasAttribute('data-pick-id'))picker.selected.set(Number(e.target.dataset.pickId),e.target.validity.badInput?'некорректно':e.target.value);
});
pickBox.addEventListener('click',e=>{
 if(e.target.id==='pick-ok')applyPicker();
 if(e.target.id==='pick-close')closePicker();
});
function lines(){
 const prs=[['','Выберите товар или услугу'],...db.catalog.filter(t=>!internal.includes(draft.kind)||!isService(t)).map(t=>[t.id,(isService(t)?'Услуга · ':'')+(t.sku?t.sku+' · ':'')+t.name])];
 if(isPayment(draft.kind))return '<div class="fields">'+label('Сумма, ₽',inField('amount','number','min="0.01" step="0.01"'))+'</div>';
 const perLine=draft.kind==='order'&&db.settings.line_reserve, pickable=draft.kind!=='return', vat=['added','included'].includes(draft.vat_mode);
 return '<div class="bar">'+btn('add','+ Позиция')+(pickable?btn('pick','Добавить из справочника'):'')+(!draft.parent?btn('inline','+ Товар','','data-type="catalog"'):'')+(['order','invoice','purchase','supplier_invoice'].includes(draft.kind)&&draft.items.length>1?btn('merge','Объединить одинаковые'):'')+(canPriceLines(draft)&&draft.items.some(x=>x.product)?btn('line-price','Расценить')+btn('line-discount','Скидка'):'')+(canSaveCatalogPrices(draft)?btn('catalog-prices','Сохранить цены'):'')+(db.layoutInfo&&canImportLines(draft)?btn('import-open','Импорт позиций','','data-kind="document-lines"'):'')+'<span class="muted">Цена и количество редактируются в строке.</span></div><div class="scroll"><table class="lines"><thead><tr><th>№</th><th>Наименование</th><th>Количество</th>'+(perLine?'<th>Резерв</th>':'')+'<th>Ед.</th><th>Цена</th><th>Скидка, %</th>'+(vat?'<th>НДС</th>':'')+'<th class="money">Сумма</th><th></th></tr></thead><tbody>'+
 draft.items.map((x,i)=>'<tr data-line="'+i+'"><td>'+(i+1)+'</td><td><select aria-label="Товар '+(i+1)+'" data-p="product">'+opt(prs,x.product)+'</select></td><td><input data-p="qty" type="number" step="0.001" min="0.001" aria-label="Количество '+(i+1)+'" value="'+esc(x.qty)+'"></td>'+
 (perLine?(serviceLine(x)?'<td>—</td>':'<td><input aria-label="Резерв позиции '+(i+1)+'" type="number" min="0" step="0.001" data-p="reserve_qty" '+(draft.reserve?'disabled':'')+' value="'+esc(draft.reserve?x.qty:x.reserve_qty||'0')+'"></td>'):'')+
 '<td>'+esc(db.catalog.find(p=>p.id===Number(x.product))?.unit||'—')+'</td><td><input type="number" step="0.01" min="0" aria-label="Цена '+(i+1)+'" data-p="price" value="'+esc(x.price)+'"></td><td><input data-p="discount" type="number" min="0" max="100" step="0.01" aria-label="Скидка '+(i+1)+'" value="'+esc(x.discount)+'"></td>'+(vat?'<td><select aria-label="Ставка НДС '+(i+1)+'" data-p="vat_rate">'+opt(vatRates,x.vat_rate)+'</select></td>':'')+'<td class="money" data-line-sum="'+i+'">'+money(line(x))+'</td><td>'+btn('del','×','','aria-label="Убрать позицию '+(i+1)+'"')+'</td></tr>').join('')+
 '</tbody></table>'+(draft.items.length?'':'<p class="empty">Добавьте позиции из каталога</p>')+'</div>';
}
function linked(){
 const x=draft.links||[];
 return x.length<2?'<p class="empty">Связанных документов пока нет.</p>':'<div class="scroll"><table class="linked"><thead><tr><th>Документ</th><th>Номер</th><th>Дата</th><th class="money">Сумма</th></tr></thead><tbody>'+x.map(d=>'<tr><td>'+esc(db.titles[d.kind])+'</td><td>'+(d.id===draft.id?'<b>'+pad(d.num)+' · текущий</b>':btn('open',pad(d.num),'plain','data-id="'+d.id+'"'))+'</td><td>'+date(d.date)+'</td><td class="money">'+money(d.total)+'</td></tr>').join('')+'</tbody></table></div>';
}
function shipmentDetails(d){
 const box=d.shipping||{}, line=d.items||[];
 const notes=d.waybill_review||[];
 const review=notes.length?'<details class="formbox" id="waybill-review"><summary>Проверка реквизитов ТОРГ-12 · '+notes.length+'</summary><p>Замечания к сохранённой отгрузке. Печать доступна.</p><ul>'+notes.map(t=>'<li>'+esc(t)+'</li>').join('')+'</ul></details>':'';
 return review+'<details class="formbox"><summary>Реквизиты для ТОРГ-12 и сборочного листа</summary><p class="muted">Расширенные реквизиты выводятся в книжной ТОРГ-12. После сохранения программа повторно проверит данные.</p><div class="fields">'+
 (db.waybillFields||shipmentFields).map(([key,title])=>label(title,'<input data-ship="'+key+'" '+
  (key.endsWith('_date')?'type="date"':key.endsWith('_pages')?'inputmode="numeric" maxlength="5"':'maxlength="450"')+
  ' value="'+esc(box[key]||'')+'">')).join('')+
 '</div><div class="scroll"><table class="journal"><thead><tr><th>Товар</th>'+shipmentLineFields.map(([,title])=>'<th>'+title+'</th>').join('')+'</tr></thead><tbody>'+
 line.map((x,j)=>serviceLine(x)?'':'<tr data-line="'+j+'"><td>'+esc(db.catalog.find(p=>p.id===Number(x.product))?.name||'Позиция '+(j+1))+'</td>'+shipmentLineFields.map(([key,title])=>{
   const tail=key==='slot'?' maxlength="100"':['okei','package'].includes(key)?'':' type="number" step="0.001" min="0"';
   return '<td><input data-p="'+key+'" aria-label="'+title+' позиции '+(j+1)+'" value="'+esc(x[key]??'')+'"'+tail+'></td>';
 }).join('')+'</tr>').join('')+'</tbody></table></div></details>';
}
function transportDetails(d){
 const fields=db.transportFields||[];
 if(!fields.length||!hasGoods(d))return '';
 const review=d.transport_review||[];
 return '<details class="formbox" id="transport-details"><summary>Данные перевозки · проект ТН</summary>'+
 '<p class="muted">Для подготовки сведений к оформлению перевозки, не ЭТрН. Номер и дата ТН, отправитель и получатель задаются в реквизитах ТОРГ-12. Массу и места укажите для каждой позиции. Время — местное, без расчёта часовых поясов.</p>'+
 (d.id?(review.length?'<details class="info"><summary>Не заполнены основные сведения · '+review.length+'</summary><ul>'+review.map(x=>'<li>'+esc(x)+'</li>').join('')+'</ul></details>':'<p class="info">Основные сведения сохранены. Требуется проверка перевозчиком.</p>'):'')+
 '<div class="fields">'+fields.map(([key,title,type,tag,max])=>label(esc(title),
  type==='text'&&max>200?'<textarea data-transport="'+key+'" maxlength="'+max+'" rows="2">'+esc(d.transport?.[key]||'')+'</textarea>':
  '<input data-transport="'+key+'" type="'+(['date','datetime-local'].includes(type)?type:'text')+'" '+(type==='money'?'inputmode="decimal" ':'')+'maxlength="'+max+'" value="'+esc(d.transport?.[key]||'')+'">',type==='text'&&max>200)).join('')+
 '</div>'+(d.id&&d.status!=='cancel'?'<div class="bar">'+btn('save-transport','Сохранить только данные перевозки','primary')+'</div><p class="muted">Можно обновить эти сведения и после создания связанных документов. Остальные поля отгрузки не меняются.</p>':'')+'</details>';
}
function updDetails(d){
 const fields=[['handover_date','Дата передачи','date'],['acceptance_date','Дата приёмки','date'],
  ['sender_responsible','Ответственный со стороны продавца','text'],['buyer_responsible','Ответственный со стороны покупателя','text'],
  ['transfer_notes','Иные сведения о передаче','text'],['acceptance_notes','Иные сведения о приёмке','text']];
 return '<details class="formbox"><summary>Реквизиты проекта УПД</summary><p class="muted">Печатный проект со статусом 2. ЭДО, прослеживаемость и электронная подпись не поддерживаются.</p><div class="fields">'+
 fields.map(([key,title,type])=>label(title,'<input type="'+type+'" data-upd="'+key+'" value="'+esc(d.upd?.[key]||'')+'">')).join('')+'</div></details>';
}
const labelsBox=document.createElement('dialog');
labelsBox.id='label-print';
labelsBox.setAttribute('aria-labelledby','label-title');
document.body.append(labelsBox);
let labelsSource=null,labelData=null;
const catalogLabels=new Set();
function labelRows(){
 return Array.from(labelsBox.querySelectorAll('.label-choice')).filter(el=>el.querySelector('[type=checkbox]').checked)
  .map(el=>({key:Number(el.dataset.key),copies:Number(el.querySelector('[type=number]').value)}));
}
function updateLabels(){
 const form=labelsBox.querySelector('form');
 const thermal=form.elements.format.value==='thermal';
 if(!thermal)form.elements.paper.value='a4';
 form.elements.paper.disabled=!thermal;
 const rows=labelRows(),count=rows.reduce((s,r)=>s+r.copies,0);
 let invalid=!rows.length||count>labelData.limit||rows.some(r=>!Number.isInteger(r.copies)||r.copies<1);
 for(const el of labelsBox.querySelectorAll('.label-choice')){
  const row=labelData.rows.find(r=>r.key===Number(el.dataset.key)),checked=el.querySelector('[type=checkbox]').checked;
  el.querySelector('[type=number]').disabled=!checked;
  el.querySelector('.label-error').hidden=!thermal||!row.error;
  el.classList.toggle('label-invalid',thermal&&checked&&!!row.error);
  if(thermal&&checked&&row.error)invalid=true;
 }
 form.querySelector('output').textContent='Экземпляров: '+(Number.isFinite(count)?count:0)+' из '+labelData.limit;
 form.querySelector('[type=submit]').disabled=invalid||pending;
}
async function openLabels(source,format='price'){
 if(dirty())throw Error('Сначала сохраните документ.');
 const data=await api('/api/label-options',source);
 labelsSource=source;labelData=data;
 main.querySelector('details.menu[open]')?.removeAttribute('open');
 labelsBox.innerHTML='<form><header><h2 id="label-title">Печать ценников и этикеток</h2><button type="button" data-label="close" aria-label="Закрыть">×</button></header>'+
 '<div class="label-settings"><label>Вид <select name="format">'+opt([['price','Ценник 70 × 49,5 мм'],['thermal','Этикетка 58 × 40 мм']],format)+'</select></label>'+
 '<label>Бумага <select name="paper">'+opt([['a4','A4'],['roll','Термолента 58 × 40 мм']],format==='thermal'?'roll':'a4')+'</select></label></div>'+
 '<p class="muted">'+(source.doc?'Цена за единицу рассчитана из сохранённого итога строки с учётом скидки и НДС.':'Цена берётся из текущего справочника.')+'</p>'+
 '<div class="bar"><button type="button" data-label="one">По одному</button>'+
 (source.doc?'<button type="button" data-label="quantity">По количеству в документе</button>':'')+
 '<button type="button" data-label="all">Выбрать все</button><button type="button" data-label="none">Снять все</button></div>'+
 '<div class="label-scroll">'+data.rows.map(r=>'<div class="label-choice" data-key="'+r.key+'"><label><input type="checkbox" checked aria-label="Выбрать позицию '+r.key+'"><span>'+esc(r.name)+'<small>'+esc(r.sku||'')+' · '+money(r.price)+' ₽ / '+esc(r.unit)+' · '+esc(r.barcode||'Без штрихкода')+'</small><small class="label-error" hidden>'+esc(r.error)+'</small></span></label>'+
 '<input aria-label="Экземпляры позиции '+r.key+'" type="number" min="1" max="'+data.limit+'" step="1" value="1"></div>').join('')+'</div>'+
 '<footer><output aria-live="polite"></output><div role="alert"></div><div class="bar"><button type="submit" class="primary">Распечатать</button><button type="button" data-label="close">Отмена</button></div>'+
 '<p class="muted">Укажите масштаб 100 % и отключите колонтитулы в диалоге печати. Для рулонного принтера задайте размер бумаги 58 × 40 мм.</p></footer></form>';
 labelsBox.showModal();updateLabels();
}
labelsBox.addEventListener('input',updateLabels);
labelsBox.addEventListener('cancel',e=>{if(pending)e.preventDefault()});
labelsBox.addEventListener('click',e=>{
 const action=e.target.closest('[data-label]')?.dataset.label;
 if(!action||pending)return;
 if(action==='close'){labelsBox.close();return;}
 const lines=Array.from(labelsBox.querySelectorAll('.label-choice'));
 const alert=labelsBox.querySelector('[role=alert]');
 alert.textContent='';
 if(action==='quantity'&&lines.some(el=>el.querySelector('[type=checkbox]').checked&&labelData.rows.find(r=>r.key===Number(el.dataset.key)).qty%1000)){
  alert.textContent='Есть дробные количества. Задайте число экземпляров вручную.';return;
 }
 for(const el of lines){
  const check=el.querySelector('[type=checkbox]'),input=el.querySelector('[type=number]');
  if(action==='all'||action==='none')check.checked=action==='all';
  else if(action==='one')input.value=1;
  else if(action==='quantity'&&check.checked)input.value=labelData.rows.find(r=>r.key===Number(el.dataset.key)).qty/1000;
 }
 updateLabels();
});
function labelElement(row,format,company){
 const el=document.createElement('article');
 el.className='label-card '+format;
 function add(cls,value){
  const node=document.createElement('div');node.className=cls;node.textContent=value;el.append(node);return node;
 }
 if(format==='price')add('label-company',company);
 const title=add('label-name',row.name);
 if(row.name.length>110)title.classList.add('long-name');
 if(format==='price'){
  add('label-sku',row.sku?'Арт. '+row.sku:'');
  add('label-price',money(row.price)+' ₽');
  add('label-unit','за '+row.unit);
 }else{
  add('label-sku',row.sku?'Арт. '+row.sku:'');
  const code=add('printed-code','');
  code.setAttribute('aria-label',row.symbology+' '+row.barcode);
  if(row.symbology==='EAN-8')code.classList.add('ean8');
  for(const [i,v] of Array.from(row.modules).entries()){
   if(v==='1'){
    const bar=document.createElement('i');
    bar.style.left=(i*100/row.modules.length)+'%';
    bar.style.width=(100/row.modules.length)+'%';
    code.append(bar);
   }
  }
  add('label-code-text',row.barcode);
 }
 return el;
}
function printLabels(data){
 const per=data.paper==='roll'?1:data.format==='price'?10:18;
 const pages=document.createDocumentFragment();
 let count=0,page;
 for(const row of data.rows)for(let i=0;i<row.copies;i++){
  if(count++%per===0){
   page=document.createElement('section');
   page.className='label-sheet '+data.paper+' '+data.format;
   pages.append(page);
  }
  page.append(labelElement(row,data.format,data.company));
 }
 $('#paper').replaceChildren(pages);
 labelsBox.close();window.print();
}
labelsBox.addEventListener('submit',async e=>{
 e.preventDefault();if(pending)return;
 const form=e.target;
 pending=true;updateLabels();
 try{
  const result=await api('/api/label-print',{...labelsSource,token:labelData.token,format:form.elements.format.value,paper:form.elements.paper.value,rows:labelRows()});
  printLabels(result);
 }catch(ex){form.querySelector('[role=alert]').textContent=ex.message}
 finally{pending=false;updateLabels()}
});

const packetBox=document.createElement('dialog');
packetBox.id='print-packet';
packetBox.setAttribute('aria-labelledby','packet-title');
document.body.append(packetBox);
let packetRequest=null;
const packetKey=row=>row.id+':'+row.form;
function packetRows(){
 const rows=[];
 for(const line of packetBox.querySelectorAll('.packet-line')){
  const check=line.querySelector('[type=checkbox]'), input=line.querySelector('[type=number]');
  input.disabled=!check.checked;
  line.querySelector('.packet-order').textContent='';
  if(check.checked)rows.push({...line.choice,copies:Number(input.value),line});
 }
 const order=new Map((packetRequest?.order||[]).map((key,i)=>[key,i]));
 rows.sort((a,b)=>(order.get(packetKey(a))??Number.MAX_SAFE_INTEGER)-(order.get(packetKey(b))??Number.MAX_SAFE_INTEGER));
 return rows.map(({line,...row},i)=>{line.querySelector('.packet-order').textContent=String(i+1);return row});
}
function packetInvalid(rows){
 const total=rows.reduce((n,r)=>n+r.copies,0);
 return !total||total>packetRequest.limit||rows.some(r=>!Number.isInteger(r.copies)||r.copies<1)||
  (packetRequest.missing?.length&&!packetBox.querySelector('#packet-ack').checked);
}
function updatePacket(){
 if(!packetRequest||packetRequest.controller)return;
 const rows=packetRows(), total=rows.reduce((n,r)=>n+r.copies,0);
 packetBox.querySelector('output').textContent='Выбрано форм — '+rows.length+' · Экземпляров — '+total+
  (!total||total>packetRequest.limit||rows.some(r=>!Number.isInteger(r.copies)||r.copies<1)?' · Допустимо от 1 до '+packetRequest.limit+'.':'');
 for(const button of packetBox.querySelectorAll('button[type=submit]'))button.disabled=!!packetInvalid(rows);
}
function applyPacketPreset(id){
 const preset=packetRequest.presets.find(x=>String(x.id)===String(id));
 const selection=preset?.selection;
 const rows=selection?.rows||[];
 const map=new Map(rows.map(r=>[packetKey(r),r.copies]));
 packetRequest.order=rows.map(packetKey);
 packetRequest.missing=selection?.missing||[];
 for(const line of packetBox.querySelectorAll('.packet-line')){
  const count=map.get(packetKey(line.choice));
  line.querySelector('[type=checkbox]').checked=preset?count!==undefined:packetKey(line.choice)===packetRequest.first;
  line.querySelector('[type=number]').value=String(count??1);
 }
 const notice=packetBox.querySelector('.packet-missing');
 notice.hidden=!packetRequest.missing.length;
 const list=notice.querySelector('ul');list.replaceChildren();
 for(const missing of packetRequest.missing){
  const li=document.createElement('li');li.textContent=missing.label+': '+missing.reason;list.append(li);
 }
 notice.querySelector('#packet-ack').checked=false;
 updatePacket();
}
async function openPacket(){
 if(dirty())throw Error('Сначала сохраните изменения в документе.');
 const source=draft.id, rev=draft.rev;
 const data=await api('/api/docs/'+source+'/packet');
 if(data.rev!==rev||draft?.id!==source||dirty())throw Error('Документ изменился. Откройте его заново.');
 packetRequest={source,rev,limit:data.limit,presets:data.presets||[],order:[],missing:[],first:packetKey({id:source,form:data.documents[0].forms[0].form})};
 packetBox.innerHTML='<form><header><h2 id="packet-title">Комплект документов</h2><button type="button" aria-label="Закрыть комплект">✕</button></header>'+
  (packetRequest.presets.length?'<div class="packet-presets-choice"><label>Набор <select id="packet-preset">'+opt([['','Без набора'],...packetRequest.presets.map(x=>[x.id,x.name+(x.default?' · по умолчанию':'')])],packetRequest.presets.find(x=>x.default)?.id||'')+'</select></label><small>Порядок отмечен цифрами. Изменения в этом окне не меняют сохранённый набор.</small></div>':'')+
  '<div class="packet-scroll"></div><div class="packet-missing" hidden><strong>Некоторые формы недоступны</strong><ul></ul><label><input id="packet-ack" type="checkbox"> Печатать только доступные формы</label></div><footer><output aria-live="polite"></output><div class="bar">'+
  '<button type="submit" class="primary" value="'+(data.pdf?'pdf':'print')+'">Распечатать</button>'+
  (data.pdf?'<button type="submit" value="print">Печать в браузере</button>':'')+
  '<button type="submit" value="xlsx">Скачать Excel (ZIP)</button>'+
  '<button type="button">Отмена</button></div><small>'+(data.pdf?'«Распечатать» скачает общий PDF.':'Сохранить комплект в PDF можно в диалоге печати браузера.')+
  ' В браузере оформление своих макетов может отличаться.</small><div role="alert"></div></footer></form>';
 const list=packetBox.querySelector('.packet-scroll');
 for(const d of data.documents){
  const caption=db.titles[d.kind]+' № '+pad(d.num);
  const heading=document.createElement('h3');
  heading.textContent=caption+' от '+date(d.date);
  list.append(heading);
  for(const [index,entry] of d.forms.entries()){
   const line=document.createElement('div');
   line.className='packet-line';
   line.choice={id:d.id,form:entry.form,version:entry.version};
   line.innerHTML='<span class="packet-order" aria-hidden="true"></span><label><input type="checkbox" '+(d.id===source&&index===0?'checked':'')+'>'+esc(entry.title)+'</label>'+
    '<input type="number" min="1" max="'+data.limit+'" step="1" value="1" required aria-label="Экземпляры · '+esc(caption+' · '+entry.title)+'"><span>экз.</span>';
   list.append(line);
  }
 }
 applyPacketPreset(packetRequest.presets.find(x=>x.default)?.id||'');
 packetBox.showModal();
}
packetBox.addEventListener('input',e=>{if(e.target.id==='packet-preset')applyPacketPreset(e.target.value);else updatePacket()});
packetBox.addEventListener('click',e=>{if(e.target.closest('button[type=button]'))packetBox.close()});
packetBox.addEventListener('close',()=>{packetRequest?.controller?.abort();packetRequest=null});
packetBox.addEventListener('submit',async e=>{
 e.preventDefault();
 const request=packetRequest;
 if(!request||request.controller)return;
 const mode=e.submitter?.value||'print';
 const selected=packetRows();if(packetInvalid(selected))return;
 const body={source:request.source,rev:request.rev,rows:selected};
 const status=packetBox.querySelector('[role=alert]');
 request.controller=new AbortController();
 try{
  status.textContent=mode==='pdf'?'Формируем PDF…':mode==='xlsx'?'Собираем файлы Excel…':'Готовим страницы…';
  for(const control of packetBox.querySelectorAll('button[type=submit],input,select'))control.disabled=true;
  const response=await fetch('/api/packet-'+mode,{method:'POST',headers:{'Content-Type':'application/json'},
   body:JSON.stringify(body),signal:request.controller.signal});
  if(!response.ok)throw Error((await response.json()).error||'Комплект не сформирован.');
  if(mode==='pdf'||mode==='xlsx'){
   const file=await response.blob();
   if(request!==packetRequest||!packetBox.open)return;
   const a=document.createElement('a');
   a.href=URL.createObjectURL(file);a.download='Комплект-'+pad(draft.num)+(mode==='pdf'?'.pdf':'.zip');
   document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(a.href),30000);
   packetBox.close();
  }else{
   const forms=await response.json();
   if(request!==packetRequest||!packetBox.open)return;
   const pages=document.createDocumentFragment();
   resetPrintPages();
   for(const form of forms){
    for(let i=0;i<form.copies;i++){
     const group=document.createElement('section');
     group.className='packet-copy'+(!form.grid.styles&&(form.grid.landscape||form.form==='landscape')?' wide-page':'');
     group.append(...printTables(form.grid,form.form));
     pages.append(group);
    }
   }
   $('#paper').replaceChildren(pages);await printImagesReady();
   if(request!==packetRequest||!packetBox.open)return;
   packetBox.close();window.print();
  }
 }catch(ex){
  if(packetRequest===request&&ex.name!=='AbortError'){
   status.textContent=ex.message;request.controller=null;
   for(const input of packetBox.querySelectorAll('input,select'))input.disabled=false;
   updatePacket();
  }
 }
});
// Preset recipes are independent of document IDs. Rules are ordered, and
// "all linked" expands only to the eligible concrete documents in the print dialog.
const presetBox=document.createElement('dialog');
presetBox.id='packet-preset-editor';presetBox.setAttribute('aria-labelledby','preset-title');
document.body.append(presetBox);
const presetKinds=['order','invoice','shipment','return'];
let presetEditor=null;
const ruleKey=r=>[r.target,r.kind,r.form].join(':');
function presetSnapshot(){
 return JSON.stringify({name:presetEditor.name,default:presetEditor.default,rules:presetEditor.rules});
}
function readPresetEditor(){
 if(!presetEditor||!presetBox.open)return;
 presetEditor.name=presetBox.querySelector('[name=name]').value;
 presetEditor.default=presetBox.querySelector('[name=default]').checked;
 presetEditor.rules=Array.from(presetBox.querySelectorAll('.preset-rule')).map(line=>{
  const [target,kind,form]=line.querySelector('select').value.split(':');
  return {target,kind,form,copies:Number(line.querySelector('[type=number]').value)};
 });
}
function canLeavePreset(){
 readPresetEditor();
 return presetEditor.baseline===presetSnapshot()||confirm('Отменить несохранённые изменения набора?');
}
function selectPreset(id){
 const item=presetEditor.data.presets.find(x=>String(x.id)===String(id));
 const first=presetEditor.data.choices.find(x=>x.active);
 Object.assign(presetEditor,{id:item?.id??null,rev:item?.rev??0,name:item?.name??'',default:item?.default??false,
  rules:item?item.rules.map(x=>({...x})):first?[{target:first.target,kind:first.kind,form:first.form,copies:1}]:[]});
 presetEditor.baseline=presetSnapshot();renderPresetEditor();
}
function renderPresetEditor(message=''){
 const e=presetEditor, data=e.data;
 presetBox.innerHTML='<form><header><h2 id="preset-title">Наборы печати · '+esc(db.titles[e.kind])+'</h2><button type="button" data-preset-action="close" aria-label="Закрыть настройки комплектов">✕</button></header>'+
 '<div class="preset-body"><label>Сохранённый набор<select name="selected">'+opt([['','Новый набор'],...data.presets.map(x=>[x.id,x.name+(x.default?' · по умолчанию':'')])],e.id||'')+'</select></label>'+
 '<label>Название набора<input name="name" maxlength="80" required value="'+esc(e.name)+'"></label>'+
 '<label class="preset-default"><input type="checkbox" name="default" '+(e.default?'checked':'')+'> Использовать по умолчанию</label>'+
 '<p class="muted">«Этот документ» — открытая карточка. «Все связанные» — каждый действующий документ выбранного типа из той же цепочки, кроме открытого. Строки печатаются сверху вниз.</p>'+
 '<div class="preset-rules"></div><button type="button" data-preset-action="add">Добавить форму</button><output class="preset-total"></output></div>'+
 '<footer><div class="bar"><button class="primary" type="submit">Сохранить набор</button>'+
 (e.id?'<button type="button" data-preset-action="delete">Удалить набор</button>':'')+
 '<button type="button" data-preset-action="close">Закрыть</button></div><div role="alert">'+esc(message)+'</div></footer></form>';
 const list=presetBox.querySelector('.preset-rules');
 for(const [i,rule] of e.rules.entries()){
  const line=document.createElement('div');line.className='preset-rule';line.dataset.index=i;
  const selected=ruleKey(rule);
  const items=data.choices.filter(x=>x.active||x.key===selected).map(x=>[x.key,x.label]);
  if(!items.some(x=>x[0]===selected))items.push([selected,'Недоступная форма · '+rule.form]);
  line.innerHTML='<label>Форма '+(i+1)+'<select aria-label="Форма '+(i+1)+'">'+opt(items,selected)+'</select></label>'+
    '<label>Экз.<input type="number" aria-label="Экземпляры формы '+(i+1)+'" min="1" max="'+data.limit+'" step="1" required value="'+esc(rule.copies)+'"></label>'+
    '<div class="preset-move"><button type="button" data-preset-action="up" aria-label="Форма '+(i+1)+' выше" '+(i===0?'disabled':'')+'>↑</button>'+
    '<button type="button" data-preset-action="down" aria-label="Форма '+(i+1)+' ниже" '+(i===e.rules.length-1?'disabled':'')+'>↓</button>'+
    '<button type="button" data-preset-action="remove" aria-label="Убрать форму '+(i+1)+'">✕</button></div>';
  list.append(line);
 }
 updatePresetTotal();
}
function updatePresetTotal(){
 const total=Array.from(presetBox.querySelectorAll('.preset-rule input')).reduce((n,x)=>n+Number(x.value),0);
 presetBox.querySelector('.preset-total').textContent='Экземпляров до раскрытия связанных документов: '+total+' (максимум '+presetEditor.data.limit+').';
}
async function openPresetSettings(kind){
 if(!presetKinds.includes(kind))return;
 if(dirty())throw Error('Сначала сохраните изменения в документе.');
 const data=await api('/api/packet-presets/'+kind);
 presetEditor={kind,data,busy:false};
 selectPreset(data.presets[0]?.id||'');
 presetBox.showModal();
}
function lockPreset(){
 const locked=Array.from(presetBox.querySelectorAll('button,input,select')).map(el=>[el,el.disabled]);
 for(const [el] of locked)el.disabled=true;
 return ()=>{for(const [el,disabled] of locked)el.disabled=disabled};
}
presetBox.addEventListener('input',e=>{if(e.target.matches('.preset-rule input'))updatePresetTotal()});
presetBox.addEventListener('change',e=>{
 if(e.target.name!=='selected'||presetEditor.busy)return;
 const selected=e.target.value;
 if(!canLeavePreset()){e.target.value=presetEditor.id||'';return}
 selectPreset(selected);
});
presetBox.addEventListener('cancel',e=>{if(presetEditor.busy||!canLeavePreset())e.preventDefault()});
presetBox.addEventListener('close',()=>presetEditor=null);
presetBox.addEventListener('click',async e=>{
 const button=e.target.closest('[data-preset-action]');
 if(!button||!presetEditor||presetEditor.busy)return;
 const action=button.dataset.presetAction;
 if(action==='close'){if(canLeavePreset())presetBox.close();return}
 readPresetEditor();
 if(action==='delete'){
  if(!confirm('Удалить сохранённый набор? Документы и макеты не изменятся.'))return;
  presetEditor.busy=true;const unlock=lockPreset();
  try{
   await api('/api/packet-presets',{action:'delete',kind:presetEditor.kind,id:presetEditor.id,rev:presetEditor.rev});
   presetEditor.data=await api('/api/packet-presets/'+presetEditor.kind);
   selectPreset(presetEditor.data.presets[0]?.id||'');presetBox.querySelector('[role=alert]').textContent='Набор удалён';
  }catch(ex){presetBox.querySelector('[role=alert]').textContent=ex.message}
  finally{presetEditor.busy=false;unlock()}
  return;
 }
 const rules=presetEditor.rules,i=Number(button.closest('.preset-rule')?.dataset.index);
 if(action==='add'){
  const used=new Set(rules.map(ruleKey)),item=presetEditor.data.choices.find(x=>x.active&&!used.has(x.key));
  if(!item||rules.length>=presetEditor.data.limit){presetBox.querySelector('[role=alert]').textContent='Больше форм добавить нельзя.';return}
  rules.push({target:item.target,kind:item.kind,form:item.form,copies:1});
 }else if(action==='remove')rules.splice(i,1);
 else if(action==='up'||action==='down'){
  const j=i+(action==='up'?-1:1);
  if(j<0||j>=rules.length)return;
  [rules[i],rules[j]]=[rules[j],rules[i]];
 }
 renderPresetEditor();
});
presetBox.addEventListener('submit',async e=>{
 e.preventDefault();if(!presetEditor||presetEditor.busy)return;
 readPresetEditor();
 const state=presetEditor;state.busy=true;const unlock=lockPreset();
 try{
  const saved=await api('/api/packet-presets',{action:'save',kind:state.kind,id:state.id,rev:state.rev,name:state.name,default:state.default,rules:state.rules});
  state.data=await api('/api/packet-presets/'+state.kind);
  selectPreset(saved.id);presetBox.querySelector('[role=alert]').textContent='Набор сохранён';
 }catch(ex){presetBox.querySelector('[role=alert]').textContent=ex.message}
 finally{state.busy=false;unlock()}
});
async function printForm(d,type){
 const supplemental=['acceptance','service-act','service-act-art','goods-receipt','invoice-art','transport-draft'].includes(type);
 const id=d.id,rev=d.rev;
 const valid=()=>!supplemental||(draft?.id===id&&draft.rev===rev&&!dirty());
 const grid=await api('/api/docs/'+id+'/print-'+type+(supplemental?'?rev='+rev:''));
 if(!valid())throw Error('Документ изменился. Откройте его заново.');
 await printGrid(grid,type,valid);
}
// Only local, validated style data is used. CSS rules carry generated names
// and bounded numeric paper dimensions, never workbook text or raw CSS.
let printPageRules=[];
function resetPrintPages(){
 for(const [sheet,rule] of printPageRules){
  const i=Array.from(sheet.cssRules).indexOf(rule);
  if(i>=0)sheet.deleteRule(i);
 }
 printPageRules=[];
}
function printGeometry(grid){
 if(!grid.styles)return null;
 const landscape=!!grid.landscape, width=(landscape?297:210)/25.4*72;
 const height=(landscape?210:297)/25.4*72;
 const clamp=(v,d)=>Number.isFinite(v)?Math.max(0,Math.min(10,v)):d;
 let top=clamp(grid.margins?.top,.4),bottom=clamp(grid.margins?.bottom,.4),
     left=clamp(grid.margins?.left,.3),right=clamp(grid.margins?.right,.3);
 if((left+right)*72>=width){left=.3;right=.3}
 if((top+bottom)*72>=height){top=.4;bottom=.4}
 const available=width-(left+right)*72;
 const rawWidth=Number.isFinite(grid.widthPt)&&grid.widthPt>0?grid.widthPt:available;
 return {landscape,margins:[top,right,bottom,left],scale:Math.min(1,available/rawWidth),width:Math.min(available,rawWidth)};
}
function applyPrintPage(group,geometry){
 if(!geometry)return;
 try{
  const sheet=Array.from(document.styleSheets).find(s=>s.href&&new URL(s.href).origin===location.origin);
  if(!sheet)return;
  const name='eskaLayoutPage'+printPageRules.length;
  const i=sheet.insertRule('@page '+name+' { size: A4 '+(geometry.landscape?'landscape':'portrait')+'; margin: '+geometry.margins.map(x=>x.toFixed(5)+'in').join(' ')+'; }',sheet.cssRules.length);
  printPageRules.push([sheet,sheet.cssRules[i]]);
  group.style.setProperty('page',name);
 }catch(_){/* Named pages are browser-dependent; keep the A4 CSS fallback. */}
}
function applyCellVisual(td,style,scale){
 if(!style)return;
 const st=td.style;
 st.fontFamily='"'+style.font+'", Arial, sans-serif';
 st.fontSize=(style.size*scale)+'pt';st.fontWeight=style.bold?'700':'400';st.fontStyle=style.italic?'italic':'normal';
 st.textDecorationLine=style.decoration;st.textDecorationStyle=style.decorationStyle;
 st.color=style.color;st.backgroundColor=style.fill;
 if(style.gradient){
  const {angle,stops}=style.gradient;
  st.backgroundImage='linear-gradient('+angle+'deg, '+stops.map(([offset,color])=>color+' '+(offset*100)+'%').join(', ')+')';
 }else if(style.hatch){
  const {angles,foreground,background,width,period}=style.hatch;
  st.backgroundColor=background;
  // Chromium PDF preserves tiled linear gradients. A diagonal tile spans two strokes.
  st.backgroundImage=angles.map(angle=>{
   const span=angle%90===0?1:2;
   const edge=100*width/period/span;
   const stops=[foreground+' 0%',foreground+' '+edge+'%', 'transparent '+edge+'%'];
   if(span===2)stops.push('transparent 50%',foreground+' 50%',foreground+' '+(50+edge)+'%','transparent '+(50+edge)+'%');
   return 'linear-gradient('+angle+'deg, '+stops.join(', ')+')';
  }).join(', ');
  st.backgroundSize=angles.map(angle=>{
   const axis=period*scale+'pt';
   if(angle===0)return '100% '+axis;
   if(angle===90)return axis+' 100%';
   const tile=period*Math.SQRT2*scale+'pt';
   return tile+' '+tile;
  }).join(', ');
 }
 st.textAlign=({general:'left',centerContinuous:'center',distributed:'justify',fill:'left'})[style.horizontal]||style.horizontal;
 st.verticalAlign=({center:'middle',distributed:'middle',justify:'middle'})[style.vertical]||style.vertical;
 // Prefer visibility over clipping if a spreadsheet had wrapping disabled.
 // Standard word wrapping is used in that case, not forced word breaks.
 st.overflowWrap=style.wrap?'anywhere':'normal';
 st.paddingTop='0';st.paddingBottom='0';st.paddingLeft=st.paddingRight=(.75*scale)+'pt';
 const edge=st.textAlign==='right'?'paddingRight':'paddingLeft';
 st[edge]=((.75+style.indent*3)*scale)+'pt';
 for(const side of ['left','right','top','bottom']){
  const part=style.edges[side];
  st.setProperty('border-'+side,part?Math.max(.25,part[1]*scale)+'pt '+part[0]+' '+part[2]:'none');
 }
}
function printTables(grid,type){
 if(grid.pages){
  const geometry=printGeometry(grid);
  let rowNumber=0;
  const pictures=new Map((grid.images||[]).map(im=>[im.row+':'+im.col,im]));
  const coveredUntil=new Map();
  const sheets=grid.pages.map(page=>{
   const table=document.createElement('table');
   table.className='excel-paper '+(geometry?'xlsx-visual':grid.widths.length>26?'waybill':'custom');
   if(geometry){table.style.width=geometry.width+'pt';table.style.maxWidth='100%'}
   const cols=document.createElement('colgroup');
   for(const w of grid.widths){const c=document.createElement('col');c.setAttribute('width',w+'%');cols.append(c)}
   table.append(cols);
   const body=table.createTBody();
   for(const [height,cells] of page){
    rowNumber++;let column=1;
    const row=body.insertRow();
    if(geometry)row.style.height=Math.max(1,height*geometry.scale)+'pt';
    else row.setAttribute('height',Math.max(1,Math.round(height*.88)));
    for(const [style,span,value,down] of cells){
     while((coveredUntil.get(column)||0)>=rowNumber)column++;
     if(down>1)for(let j=column;j<column+span;j++)coveredUntil.set(j,rowNumber+down-1);
     const td=row.insertCell();
     if(geometry)applyCellVisual(td,grid.styles[style]||grid.styles[0],geometry.scale);
     else td.className='s'+style;
     td.colSpan=span;td.rowSpan=down;td.textContent=value;
     const picture=pictures.get(rowNumber+':'+column);
     if(picture){
      const img=document.createElement('img');img.className='invoice-art-print';
      img.alt=picture.label;img.src='data:image/png;base64,'+picture.png;
      img.style.width=(picture.width*(geometry?.scale||1))+'pt';
      img.style.height=(picture.height*(geometry?.scale||1))+'pt';
      img.style.margin=(2*(geometry?.scale||1))+'pt';
      td.append(img);
     }
     column+=span;
    }
   }
   return table;
  });
  if(type==='journal'||type.startsWith('layout-')||geometry){
   const table=sheets[0];
   const group=document.createElement('div');
   group.className=(type==='journal'?'journal-layout ':'custom-layout ')+(grid.landscape?'wide-page':'portrait-page');
   applyPrintPage(group,geometry);
   if(grid.titles){
    const [first,last]=grid.titles, rows=Array.from(table.rows);
    if(first>1&&last<=rows.length){
     const intro=table.cloneNode(false);
     intro.classList.add('print-intro');
     intro.append(table.querySelector('colgroup').cloneNode(true));
     intro.createTBody().append(...rows.slice(0,first-1));
     group.append(intro);
    }
    if(last<=rows.length){
     const head=table.createTHead();head.append(...rows.slice(first-1,last));
     for(const next of sheets.slice(1))next.append(head.cloneNode(true));
    }
   }
   for(const next of sheets.slice(1))next.classList.add('manual-page');
   group.append(...sheets);
   return [group];
  }
  return sheets;
 }
 const wrap=document.createElement('table');
 wrap.className='excel-paper '+(['movement','picking'].includes(type)?'movement':grid.widths.length>10?'narrow':'');
 const cols=document.createElement('colgroup');
 for(const w of grid.widths){const c=document.createElement('col');c.setAttribute('width',w+'%');cols.append(c)}
 wrap.append(cols);
 const head=type==='journal'?wrap.createTHead():null;
 const tbody=wrap.createTBody();
 for(const [index,cells] of grid.rows.entries()){
  if(type==='movement'&&!cells.length&&grid.rows[index-1]?.some(c=>c[0]===3))continue;
  const row=(head&&index<3?head:tbody).insertRow();
  if(!cells.length){const td=row.insertCell();td.colSpan=grid.widths.length;td.textContent=' '}
  for(const [style,span,txt] of cells){
   const td=row.insertCell();td.className='s'+style;td.colSpan=span;td.textContent=txt;
  }
 }
 return [wrap];
}
async function printImagesReady(){
 const images=Array.from($('#paper').querySelectorAll('img.invoice-art-print'));
 try{await Promise.all(images.map(img=>img.decode()))}
 catch(_){$('#paper').replaceChildren();throw Error('Не удалось загрузить изображения. Печать отменена.')}
}
async function printGrid(grid,type,valid=()=>true){
 resetPrintPages();
 $('#paper').replaceChildren(...printTables(grid,type));
 if(grid.images?.length)await printImagesReady();
 if(!valid())throw Error('Документ изменился. Откройте его заново.');
 window.print();
}

function doc(){
 const d=draft,k=d.kind,title=db.titles[k], can=(db.child[k]||[]);
 if(d.inventoryOrigin)return inventoryMovement(d);
 document.title=title+' · ESKA Новая';
 const deal=dealFor(d), allowDeal=['order','invoice'].includes(k);
 const dealAction=allowDeal&&!deal?btn('deal','Договор поставки','',''+(d.status==='cancel'?'disabled':'')):'';
 const children=dealAction+can.map(t=>btn('child',esc(db.titles[t]),'','data-kind="'+t+'" '+(d.status==='cancel'?'disabled':''))).join('');
 const orderPrint=k==='order'?'<a class="btn" href="/api/docs/'+d.id+'/order-xlsx" download data-saved-export>Заказ · Excel</a>':'';
 const invoicePrint=k==='invoice'?'<a class="btn" href="/api/docs/'+d.id+'/invoice-xlsx" download data-saved-export>Счёт на оплату · Excel</a>':'';
 const artPrint=db.invoiceArtwork&&k==='invoice'&&d.status!=='cancel'&&d.invoice_art?.director&&d.invoice_art?.stamp
  ?'<a class="btn" href="/api/docs/'+d.id+'/invoice-art-xlsx?rev='+d.rev+'" download data-saved-export>Счёт с факсимиле · Excel</a>'+btn('print-invoice-art','Счёт с факсимиле · Печать'):'';
 const specPrint=['order','invoice'].includes(k)?'<a class="btn" href="/api/docs/'+d.id+'/spec-xlsx" download data-saved-export>Спецификация · Excel</a>':'';
 const goods=hasGoods(d);
 const waybillPrint=k==='shipment'&&goods&&d.posted&&d.status!=='cancel'?'<a class="btn" href="/api/docs/'+d.id+'/waybill-xlsx" download data-saved-export>ТОРГ-12 · Excel</a><a class="btn" href="/api/docs/'+d.id+'/portrait-xlsx" download data-saved-export>ТОРГ-12 · книжная A4</a>':'';
 const updPrint=k==='shipment'&&d.posted&&d.status!=='cancel'?'<a class="btn" href="/api/docs/'+d.id+'/upd-xlsx" download data-saved-export>УПД · проект Excel</a>':'';
 const extraPrint=(deal?btn('print-deal','Печатать договор','','data-id="'+deal.source+'"'):'')+(specPrint?btn('print-spec','Печатать спецификацию'):'')+(updPrint?btn('print-upd','Печатать проект УПД'):'');
 const canPrint=!['shipment','return'].includes(k)||(d.posted&&d.status!=='cancel');
 const movement=db.layoutInfo&&canPrint&&goods&&['shipment','return'].includes(k)
  ?'<a class="btn" href="/api/docs/'+d.id+'/movement-xlsx" download data-saved-export>'+(k==='shipment'?'Расходная накладная':'Возврат покупателя')+' · Excel</a>'+(k==='shipment'?btn('print-movement','Печатать расходную накладную'):''):'';
 const picking=db.layoutInfo&&canPrint&&goods&&k==='shipment'
  ?'<a class="btn" href="/api/docs/'+d.id+'/picking-xlsx" download data-saved-export>Сборочный лист · Excel</a>'+btn('print-picking','Печатать сборочный лист'):'';
 const serviceForms=[['service-act','Акт оказанных услуг']];
 if(d.invoice_art?.director&&d.invoice_art?.stamp)serviceForms.push(['service-act-art','Акт оказанных услуг с факсимиле']);
 const supplemental=db.layoutInfo&&canPrint&&k==='shipment'
  ?[['acceptance','Акт приёма-передачи'],...(d.items.some(serviceLine)?serviceForms:[]),
    ...(goods?[['goods-receipt','Товарный чек'],['transport-draft','Транспортная накладная · проект данных']]:[])].map(([key,title])=>
   '<a class="btn" href="/api/docs/'+d.id+'/'+key+'-xlsx?rev='+d.rev+'" download data-saved-export>'+title+' · Excel</a>'+btn('print-'+key,title+' · Печать')).join(''):'';
 const packet=db.layoutInfo&&canPrint&&d.status!=='cancel'&&['order','invoice','shipment','return'].includes(k)?btn('packet','Комплект…'):'';
 const labels=db.layoutInfo&&canPrint&&d.status!=='cancel'&&['order','invoice','shipment'].includes(k)
  ?btn('print-labels','Ценники 70 × 49,5 мм','','data-format="price"')+btn('print-labels','Этикетки 58 × 40 мм','','data-format="thermal"'):'';
 const setup=packet+(db.layoutInfo&&presetKinds.includes(k)?btn('packet-presets','Настроить комплекты…','','data-kind="'+k+'"'):'')+labels+(db.layoutInfo?btn('layout-open','Настроить...')+'<a class="btn" href="/api/layout-example/'+k+'" download>Скачать основу</a>':'');
 const printMenu=(canPrint?customPrint(d):'')+movement+picking+supplemental+(deal?dealLink(deal):'')+orderPrint+updPrint+invoicePrint+artPrint+specPrint+waybillPrint+btn('print','Печатная форма')+extraPrint+'<a class="btn" href="/api/docs/'+d.id+'/xlsx" download data-saved-export>'+(['order','invoice'].includes(k)?'Скачать данные XLSX':'Скачать XLSX')+'</a>'+setup;
 return '<div class="bar draftbar">'+btn('save','Сохранить','primary')+btn('save-print','Сохранить и распечатать')+btn('close','Закрыть')+(children?menu('Создать документ',children):'')+(d.id?menu('Печать',printMenu):'')+'</div>'+
 '<div class="hline"><h1>'+esc(title)+' № '+(d.num?pad(d.num):'')+'</h1><label>от '+inField('date','datetime-local')+'</label>'+
 (k==='order'||k==='invoice'?'<span class="badge pos">'+(d.paid>0?(d.paid>=d.total?'Оплачено':'Частично оплачено'):'Не оплачено')+'</span>':'')+
 '<select data-key="status" aria-label="Статус документа" class="badge order">'+opt(Object.entries(statuses),d.status)+'</select><label><input type="checkbox" data-key="posted" '+(d.posted?'checked':'')+'> Проведено</label></div>'+
 '<div class="fields">'+label('<span class="req">*</span> Организация',inField('organization','text',d.parent?'readonly':''))+
 label(k==='transfer'?'Со склада':'Склад',inField('warehouse','text',d.parent?'readonly':''))+
 (k==='transfer'?label('На склад',inField('target')):'')+
 (deal?label('Договор',btn('deal','№ '+esc(deal.number)+' от '+date(deal.date),'plain','data-id="'+deal.source+'"')):'')+
 (isPayment(k)?label('Номер платёжного документа',inField('incoming_no'))+label('Назначение платежа',inField('purpose')):'')+
 (vatKinds.includes(k)?label('Проект',inField('project'))+label('Канал продаж',inField('channel'))+label('Комментарий к адресу',inField('address_note'))+label('Внешний код',inField('external_code')):'')+
 label('Адрес доставки',inField('address'))+
 (vatKinds.includes(k)?label('Режим НДС','<select aria-label="Режим НДС" data-key="vat_mode" '+((['return','supplier_return'].includes(k)||['shipment','accept'].includes(k)&&d.parent&&savedVat(db.docs.find(x=>x.id===d.parent)||{}))?'disabled':'')+'>'+opt(vatModes,d.vat_mode)+'</select>'):'')+
 (internal.includes(k)?'':label('<span class="req">*</span> Контрагент','<select data-key="client" aria-label="Контрагент" '+(d.parent?'disabled':'')+'>'+opt([['','Выберите контрагента'],...db.clients.map(x=>[x.id,x.name])],d.client)+'</select>'))+
 (k==='invoice'?label('Грузополучатель','<select data-key="consignee" aria-label="Грузополучатель">'+opt([['','Совпадает с плательщиком'],...db.clients.map(x=>[x.id,x.name])],d.consignee)+'</select>'):'')+
 (!internal.includes(k)&&!d.parent?btn('inline','+ Контрагент','plain','data-type="clients"'):'')+
 (['order','purchase','invoice','supplier_invoice'].includes(k)?label(k==='order'?'План. дата отгрузки':k==='purchase'?'План. дата приёмки':'Срок оплаты',inField('due','date')):'')+
 label('Комментарий','<textarea data-key="comment" aria-label="Комментарий">'+esc(d.comment)+'</textarea>',internal.includes(k))+'</div>'+deliveryAddressFields(d)+customDocumentFields(d)+
 (k==='order'?'<div class="bar"><label><input type="checkbox" data-key="reserve" '+(d.reserve?'checked':'')+'> Резерв всех товаров</label>'+((d.reserve||d.items.some(i=>Number(i.reserve_qty)>0))?btn('clear-reserve','Снять весь резерв'):'')+'<span class="muted">Резерв действует после сохранения проведённого заказа.</span></div>':'')+
 (k==='order'&&d.id?orderMarkControls(d):'')+
 (packingKinds.includes(k)&&d.id&&d.status!=='cancel'&&goods?'<div class="bar">'+btn('packing-open','Проверить комплектацию')+
   (d.packing_checked_at?'<span class="tag new">Комплектация проверена</span>':'')+'</div>':'')+
 (k==='invoice'?invoiceReqStatus(d):['order','shipment'].includes(k)?documentArtStatus(d):'')+(k==='shipment'?shipmentDetails(d)+transportDetails(d)+updDetails(d):'')+
 '<div class="tabs" role="tablist" aria-label="Документ">'+btn('detail',isPayment(k)?'Сумма оплаты':'Позиции','','data-detail="items" role="tab" aria-selected="'+(detail==='items')+'"')+
 btn('detail','Связанные документы'+(d.links?.length>1?' '+(d.links.length-1):''),'','data-detail="links" role="tab" aria-selected="'+(detail==='links')+'"')+
 (d.id?btn('detail','Задачи '+(db.tasks||[]).filter(t=>t.doc===d.id&&!t.done).length,'','data-detail="tasks" role="tab" aria-selected="'+(detail==='tasks')+'"')+btn('detail','События','','data-detail="events" role="tab" aria-selected="'+(detail==='events')+'"'):'')+'</div>'+
 (detail==='tasks'?taskEditor(d):detail==='events'?timeline(d):'' )+
 (detail==='items'?lines():detail==='links'?linked():'')+
 '<div class="totals">Общая стоимость <output id="total">'+money(calc())+' ₽</output> <span id="tax-summary" class="muted">'+esc(taxSummary())+'</span></div>';
}
function documentArtStatus(d){
 if(!d.id||!db.invoiceArtwork)return '';
 const saved=Object.keys(d.invoice_art||{}).filter(k=>invoiceArtKinds[k]).map(k=>invoiceArtKinds[k]);
 return '<p class="info">Изображения печатных форм: '+(saved.length?esc(saved.join(', ')):'не сохранены')+
  (d.status!=='cancel'&&d.organization===db.settings.organization?' '+btn('refresh-invoice-art','Обновить изображения документа'):'')+'</p>';
}
function invoiceReqStatus(d){
 const current=d.organization===db.settings.organization?db.settings.requisites||{}:{}, org=d.invoice_snapshot?.org||current;
 const missing=[['inn','ИНН'],['bank_name','банк'],['bank_bik','БИК'],['bank_account','расчётный счёт']].filter(([key])=>!org[key]).map(([,label])=>label);
 if(!d.vat_mode)missing.push('режим НДС');
 const general=missing.length?'Не заполнены: '+missing.join(', ')+'. Проверьте раздел «Моя компания → Настройки компании».':'Реквизиты для бланка заполнены.';
 const art=d.id&&db.invoiceArtwork?'<p class="info">Факсимиле: '+(d.invoice_art?.director&&d.invoice_art?.stamp?'подпись руководителя и печать сохранены в счёте.':'нет сохранённого комплекта подписи и печати.')+(d.invoice_art?.logo?' Логотип сохранён.':'')+
  ' '+(d.status!=='cancel'&&d.organization===db.settings.organization?btn('refresh-invoice-art','Обновить изображения счёта'):'')+'</p>':'';
 return '<p class="info">'+esc(general)+(d.id&&d.invoice_snapshot?' Счёт использует сохранённые реквизиты.':d.id?' Старый счёт без сохранённых реквизитов: Excel использует текущие карточки.':'')+(d.id?' '+btn('refresh-invoice-req','Обновить реквизиты из карточек'):'')+'</p>'+art;
}
function directory(){
 const isCat=section!=='clients', isStock=section==='stock', list=isCat?db.catalog:db.clients;
 const make=section==='catalog'?catalogForm:clientForm, rec=section==='clients'&&clientForm&&clientForm.id?clientForm:{};
 if(isCat)for(const id of catalogLabels)if(!list.some(x=>x.id===id))catalogLabels.delete(id);
 const pick=isCat&&db.layoutInfo?btn('catalog-labels','Ценники и этикетки ('+catalogLabels.size+')','',catalogLabels.size?'':'disabled'):'';
 const show=make&&!isStock?'<form class="formbox" id="directory">'+(rec.id?'<input type="hidden" name="id" value="'+rec.id+'">':'')+'<label>Наименование <input name="name" required value="'+esc(rec.name||'')+'"></label>'+
 (isCat?'<input type="hidden" name="item_type" value="'+(make==='service'?'service':'product')+'"><label>Артикул <input name="sku"></label><label>Штрихкод <input name="barcode" maxlength="100"></label><label>Единица <input name="unit" value="'+(make==='service'?'усл.':'шт')+'"></label><label>Цена продажи, ₽ <input name="price" type="number" min="0" step="0.01" value="0"></label>':'<label>Адрес доставки <input name="address" value="'+esc(rec.address||'')+'"></label>'+reqFields(companyReq.slice(0,3),rec))+
 '<div class="bar"><button class="primary">Сохранить</button>'+btn('dir-cancel','Отмена')+'</div></form>':'';
 return '<div class="bar"><h1>'+(isStock?'Остатки':isCat?'Товары и услуги':'Контрагенты')+'</h1>'+(isStock?'':btn('dir-add',isCat?'+ Товар':'+ Контрагент','primary')+(isCat?btn('dir-add','+ Услуга','','data-item-type="service"'):'')+btn('import-open','Импорт','','data-kind="'+section+'"')+'<a class="btn" href="/api/export/'+section+'" download>Экспорт Excel</a>'+pick+(!isCat&&db.deliveryAddressFields?btn('import-open','Импорт адресов','','data-kind="addresses"')+
  '<a class="btn" href="/api/export/addresses" download>Экспорт адресов</a>':''))+'</div>'+show+
 '<div class="scroll"><table class="journal"><thead><tr><th>Наименование</th>'+(isCat?(db.layoutInfo?'<th><input type="checkbox" id="catalog-label-all" aria-label="Выбрать все товары" '+(list.length&&list.every(x=>catalogLabels.has(x.id))?'checked':'')+'></th>':'')+'<th>Артикул</th><th>Единица</th><th class="money">Цена, ₽</th><th class="money">Остаток</th>'+(isStock?'<th class="money">Резерв</th><th class="money">Доступно</th>':''):'<th>Адрес доставки</th><th>ИНН</th><th>Действие</th>')+'</tr></thead><tbody>'+
 list.map(x=>'<tr><td>'+esc(x.name)+(isService(x)?' <small class="muted">Услуга</small>':'')+'</td>'+(isCat?(db.layoutInfo?'<td><input type="checkbox" data-label-product="'+x.id+'" aria-label="Выбрать товар '+esc(x.name)+'" '+(catalogLabels.has(x.id)?'checked':'')+'></td>':'')+'<td>'+esc(x.sku)+'</td><td>'+esc(x.unit)+'</td><td class="money">'+money(x.price)+'</td><td class="money">'+(isService(x)?'—':qty(x.on_hand))+'</td>'+(isStock?'<td class="money">'+qty(x.reserved)+'</td><td class="money">'+qty(x.available)+'</td>':''):'<td>'+esc(x.address)+'</td><td>'+esc(x.inn||'—')+'</td><td>'+btn('dir-edit','Реквизиты','','data-id="'+x.id+'"')+(db.deliveryAddressFields?btn('address-book-open','Адреса','','data-id="'+x.id+'"'):'')+'</td>')+'</tr>').join('')+'</tbody></table>'+
 (list.length?'':'<p class="empty">Справочник пока пуст.</p>')+'</div>';
}

const importBox=document.createElement('dialog');importBox.id='importbox';document.body.append(importBox);
let importState=null,importSource=null;
function openImport(kind){
 const title={catalog:'товаров',clients:'контрагентов',addresses:'адресов доставки','document-lines':'позиций'}[kind];
 if(kind==='document-lines'&&!canImportLines(draft))throw Error('Для этого документа импорт позиций недоступен.');
 importSource=kind==='document-lines'?draft:null;
 importBox.innerHTML='<form id="import-upload"><h2>Импорт '+title+' из Excel или CSV</h2><input type="hidden" name="kind" value="'+kind+'">'+
 '<p class="info">Сначала загрузите 5–10 тестовых строк и проверьте предпросмотр. Импорт выполняется одной операцией. При ошибке изменения не сохраняются.</p>'+
 '<label>Файл <input name="file" type="file" accept=".xlsx,.csv" required></label><p><a href="/api/import-example/'+kind+'" download>Скачать пример Excel</a></p>'+
 '<div class="bar"><button class="primary">Продолжить</button>'+btn('import-close','Отмена')+'</div><div role="alert"></div></form>';
 importBox.showModal();
}
const importFieldOptions=(fields,selected)=>'<option value="">Не загружать</option>'+fields.map(([key,title])=>'<option value="'+esc(key)+'" '+(key===selected?'selected':'')+'>'+esc(title)+'</option>').join('');
function importPreview(data,name){
 importState={...data,name};
 const lineImport=data.kind==='document-lines';
 const linkedShipment=lineImport&&linkedShipmentImport(importSource);
 const matchNames={auto:'Автоматически',code:'По коду',name:'По наименованию',external_code:'По внешнему коду',barcode:'По штрихкоду',sku:'По артикулу',inn:'По ИНН',
  client_code:'По коду контрагента',client_name:'По имени контрагента'};
 const mappings=data.headers.map((header,index)=>{
  const selected=Object.entries(data.mapping).find(([,at])=>at===index)?.[0]||'';
  return '<label>'+esc(header||'Колонка '+(index+1))+'<select data-column="'+index+'">'+importFieldOptions(data.fields,selected)+'</select></label>';
 }).join('');
 const preview='<div class="scroll"><table class="journal"><thead><tr>'+data.headers.map(x=>'<th>'+esc(x)+'</th>').join('')+'</tr></thead><tbody>'+data.sample.map(row=>'<tr>'+data.headers.map((_,i)=>'<td>'+esc(row[i]||'')+'</td>').join('')+'</tr>').join('')+'</tbody></table></div>';
 importBox.innerHTML='<form id="import-apply"><h2>Предпросмотр импорта</h2><p>Строк данных: <b>'+data.rows+'</b>. Сопоставьте колонки и выберите способ поиска существующих записей.</p>'+
 (data.kind==='addresses'?'<p>Адрес обновляется по названию у найденного контрагента. Адреса, отсутствующие в файле, сохраняются.</p>':'')+
 (linkedShipment?'<p>Файл заменит позиции черновика отгрузки. Пустые цена, скидка и НДС берутся из основания. Проверьте количества перед сохранением.</p>':
  lineImport?'<p>Строки добавляются в черновик в порядке файла. Повторяющиеся позиции сохраняются отдельными строками.</p>':'')+
 '<div class="import-map">'+mappings+'</div><div class="pair"><label>Искать существующие записи<select name="match">'+data.match.map(x=>'<option value="'+x+'">'+esc(matchNames[x]||x)+'</option>').join('')+'</select></label>'+
 (lineImport?'':'<label>Повторы в загружаемом файле<select name="duplicates"><option value="reject">Остановить импорт</option><option value="first">Оставить первую строку</option><option value="last">Оставить последнюю строку</option></select></label>')+'</div>'+
 (lineImport?'':'<label><input type="checkbox" name="update_only"> Обновить только существующие записи и не создавать новые</label>')+preview+
 '<div class="bar"><button class="primary">'+(linkedShipment?'Заменить позиции черновика':lineImport?'Добавить в документ':'Выполнить импорт')+'</button>'+btn('import-back','Назад')+btn('import-close','Отмена')+'</div><div role="alert"></div></form>';
}
async function fileBase64(file){
 if(!file||file.size>700000)throw Error('Выберите XLSX или CSV размером не более 700 КБ.');
 const bytes=new Uint8Array(await file.arrayBuffer());let text='';
 for(let i=0;i<bytes.length;i+=16000)text+=String.fromCharCode(...bytes.subarray(i,i+16000));
 return btoa(text);
}
async function previewImport(form){
 const data=new FormData(form),file=data.get('file');
 const result=await api('/api/import-preview',{kind:data.get('kind'),name:file.name,file:await fileBase64(file)});
 importPreview(result,file.name);
}
async function applyImport(form){
 const mapping={};
 for(const select of form.querySelectorAll('[data-column]'))if(select.value)mapping[select.value]=Number(select.dataset.column);
 const values=Object.fromEntries(new FormData(form));
 const source=importSource;
 const linkedShipment=linkedShipmentImport(source);
 if(source&&(draft!==source||!canImportLines(source)||(!linkedShipment&&source.items.length+importState.rows>500)))
  throw Error('Проверьте карточку. В документе может быть не более 500 строк.');
 const result=await api('/api/import-apply',{token:importState.token,name:importState.name,mapping,match:values.match,duplicates:values.duplicates||'reject',update_only:!!values.update_only,
  ...(linkedShipment?{shipment_basis:source.parent}:{})});
 if(source){
  if(draft!==source||!importBox.open)return;
  source.items=linkedShipment?result.items:[...source.items,...result.items];
  importBox.close();render();notice(linkedShipment?'Позиции заменены. Сохраните документ.':'Позиции добавлены. Сохраните документ.');return;
 }
 await refresh();importBox.close();render();notice('Импорт завершён: создано '+result.created+', обновлено '+result.updated+', пропущено '+result.skipped);
}
let layoutKind='order',layoutOrigin=null,journalOrigin=null;
function versionLinks(t){
 const current='<a href="/api/layouts/'+t.id+'" download>Скачать</a> · Версия '+t.version;
 const attrs='data-id="'+t.id+'" data-rev="'+t.rev+'"';
 const older=Array.from({length:t.version-1},(_,i)=>t.version-1-i).map(n=>
  '<p><a download href="/api/layouts/'+t.id+'/'+n+'">Версия '+n+'</a> '+btn('layout-restore','Восстановить','',attrs+' data-version="'+n+'"')+'</p>').join('');
 return current+'<details><summary>Версии</summary><form class="replace-layout" '+attrs+'><input required type="file" name="file" accept=".xls,.xlsx" aria-label="Новая версия">'+
  '<button>Загрузить новую версию</button></form>'+older+'</details>';
}
function layoutPosition(t,i,list){
 if(list.length<2)return '';
 const attrs=' data-pos="'+i+'" aria-label="';
 return '<span class="layout-move" draggable="true" data-layout-pos="'+i+'" title="Перетащите для изменения порядка">⠿ '+esc(t.title)+'</span> '+
  btn('layout-up','↑','',attrs+'Выше · '+esc(t.title)+'"'+(i===0?' disabled':''))+
  btn('layout-down','↓','',attrs+'Ниже · '+esc(t.title)+'"'+(i===list.length-1?' disabled':''));
}
async function moveLayout(from,to){
 if(pending||section!=='layouts')return;
 const before=db.layoutInfo.templates.filter(t=>t.kind===layoutKind).map(t=>t.id);
 if(from===to||!before[from]||!before[to])return;
 const after=before.slice();
 after.splice(to,0,after.splice(from,1)[0]);
 pending=true;
 try{
  await api('/api/layouts',{action:'reorder',kind:layoutKind,before,after});
  await refresh();render();
 }catch(ex){notice(ex.message)}finally{pending=false}
}
main.addEventListener('dragstart',e=>{
 const item=e.target.closest('[data-layout-pos]');
 if(item)e.dataTransfer.setData('text/eska-layout',item.dataset.layoutPos);
});
main.addEventListener('dragover',e=>{
 if(e.target.closest('[data-layout-pos]')&&e.dataTransfer.types.includes('text/eska-layout'))e.preventDefault();
});
main.addEventListener('drop',e=>{
 const item=e.target.closest('[data-layout-pos]');
 if(item&&e.dataTransfer.types.includes('text/eska-layout')){
  e.preventDefault();
  moveLayout(Number(e.dataTransfer.getData('text/eska-layout')),Number(item.dataset.layoutPos));
 }
});
function tagInput(type,value='',attrs=''){
 const val=esc(value);
 if(type==='boolean')return '<select '+attrs+'>'+opt([['','Не указано'],['yes','Да'],['no','Нет']],value)+'</select>';
 if(type==='text')return '<textarea maxlength="3000" '+attrs+'>'+val+'</textarea>';
 return '<input '+attrs+' type="'+(type==='date'?'date':'text')+'" '+(type==='date'?'min="1900-03-01"':type==='integer'?'inputmode="numeric" maxlength="32"':type==='decimal'?'inputmode="decimal" maxlength="32"':'maxlength="250"')+' value="'+val+'">';
}
function customDocumentFields(d){
 const fields=db.layoutInfo?.tags?.[d.kind]?.custom||[];
 if(!fields.length)return '';
 return '<details class="info" open><summary>Дополнительные поля</summary><div class="fields">'+fields.map(f=>
 label(esc(f.name),tagInput(f.type,d.custom_values?.[String(f.id)]??'', 'data-custom-tag="'+f.id+'" aria-label="'+esc(f.name)+'"'),f.type==='text')).join('')+'</div></details>';
}
function tagCode(value){
 return '<code class="tag-code">'+esc(value)+'</code> '+btn('tag-copy','Копировать','plain','data-tag="'+esc(value)+'" aria-label="Копировать '+esc(value)+'"');
}
const tagList=arr=>'<dl class="tag-list">'+arr.map(([name,value])=>'<dt>'+name+'</dt><dd>'+value+'</dd>').join('')+'</dl>';
function tagDictionary(info){
 const data=info.tags?.[layoutKind];
 if(!data)return '';
 const rows=arr=>arr.map(x=>[esc(x.label),tagCode(x.tag)]);
 return '<details class="info"><summary>Формулы ${…} для шаблонов Excel ('+(data.fixed.length+data.line.length+(data.images?.length||0))+')</summary>'+
 '<p>Поддерживаемые формулы из открытой справки МойСклад. Вставляйте как текст ячейки, без знака =. Для дат задайте формат ячейки «Дата» в Excel.</p>'+
 tagList(rows(data.fixed))+
 (data.line.length?'<p>Одна строка повторяется автоматически. Явный цикл поддерживает до 20 строк на позицию. Разместите маркеры на границах блока или в соседних пустых строках.</p>'+
 tagList([['Все позиции',tagCode('<jx:forEach items="${o.positions}" var="position">')],
          ['Только товары',tagCode('<jx:forEach items="${formatter.getGoods(o)}" var="position">')],
          ['Только услуги',tagCode('<jx:forEach items="${formatter.getServices(o)}" var="position">')],
          ['Конец цикла',tagCode('</jx:forEach>')]])+tagList(rows(data.line)):'')+
 (data.images?.length?'<p>Изображения организации в отдельной ячейке или горизонтальном объединении вне цикла. Неиспользуемые формулы удалите. При отсутствии сохранённой версии печать будет остановлена.</p>'+tagList(data.images.map(x=>[esc(x.label),tagCode(x.tag)+' '+tagCode(x.native)])):'')+
 '<p>Произвольные выражения и вложенные циклы не поддерживаются. XLS распознаётся как статический макет с разрешёнными тегами; формулы Excel выполнять нельзя.</p></details>'+
 '<details class="info" open><summary>Собственные теги ('+data.custom.length+')</summary>'+
 '<p>Создайте поле для выбранного вида документа. Значение вводится в карточке; значение по умолчанию относится только к новым документам. Имя и тип сохранённого поля не меняются, чтобы не нарушать старые макеты.</p>'+
 '<form class="filters" id="custom-tag-form"><label>Название поля<input name="name" maxlength="80" required placeholder="Срок гарантии"></label>'+
 '<label>Тип поля<select name="type">'+opt(Object.entries(info.tagTypes||{}),'string')+'</select></label>'+
 '<label>По умолчанию<span id="tag-default">'+tagInput('string','','name="default_value" aria-label="По умолчанию"')+'</span></label>'+
 '<button class="primary">Создать тег</button></form>'+
 (data.custom.length?tagList(data.custom.map(f=>[esc(f.name)+'<br><small>'+esc(info.tagTypes[f.type])+(f.default_value?' · По умолчанию: '+esc(f.type==='boolean'?({yes:'Да',no:'Нет'}[f.default_value]||''):f.default_value):'')+'</small>',tagCode(f.tag)+'<br>'+tagCode(f.formula)])):'')+'</details>';
}
function layouts(){
 const info=db.layoutInfo||{fixed:[],line:[],templates:[]};
 if(!db.layoutInfo)return '<h1>Печатные формы</h1><p>Загрузка макетов доступна в локальной сборке.</p>';
 const journal=info.journals?.[layoutKind];
 const kinds={...db.titles,...Object.fromEntries(Object.entries(info.journals||{}).map(([k,v])=>[k,v.title]))};
 const tokens=a=>a.map(x=>'<code>{{'+esc(x)+'}}</code>').join(' ');
 const hasPositions=!journal&&!isPayment(layoutKind);
 const packetSetup=presetKinds.includes(layoutKind)?btn('packet-presets','Настроить комплекты…','','data-kind="'+layoutKind+'"'):'';
 return '<div class="bar"><h1>Печатные формы</h1>'+(journalOrigin?btn('journal-return','Вернуться к списку'):layoutOrigin?btn('layout-return','Вернуться к документу'):'')+'</div>'+
 packetSetup+ '<form class="filters" id="layout-form"><label>Вид документа<select name="kind">'+opt(Object.entries(kinds),layoutKind)+'</select></label>'+
 '<a id="layout-basis" class="btn" href="/api/layout-example/'+layoutKind+'" download>Скачать основу</a>'+(!journal?'<a class="btn" href="/api/layout-example-ms/'+layoutKind+'" download>Основа с формулами ${…}</a>':'')+
 (!journal&&!isPayment(layoutKind)?'<a class="btn" href="/api/layout-example-block/'+layoutKind+'" download>Основа с блоком строк</a>':'')+
 (hasPositions?'<a class="btn" href="/api/layout-example-filter/'+layoutKind+'/goods" download>Основа только для товаров</a><a class="btn" href="/api/layout-example-filter/'+layoutKind+'/services" download>Основа только для услуг</a>':'')+
 (info.tags?.[layoutKind]?.images?.length?'<a class="btn" href="/api/layout-example-art/'+layoutKind+'" download>Основа с изображениями</a>':'')+
 (['order','invoice'].includes(layoutKind)?'<a class="btn" href="/api/layout-example/spec" download>Основа спецификации</a>':'')+
 (layoutKind==='shipment'?'<a class="btn" href="/api/layout-example/picking" download>Основа сборочного листа</a><a class="btn" href="/api/layout-example/torg12" download>Основа ТОРГ-12</a><a class="btn" href="/api/layout-example/acceptance" download>Основа акта</a><a class="btn" href="/api/layout-example/service-act" download>Основа акта услуг</a><a class="btn" href="/api/layout-example/service-act-art" download>Основа акта услуг с факсимиле</a><a class="btn" href="/api/layout-example/goods-receipt" download>Основа товарного чека</a><a class="btn" href="/api/layout-example/transport-draft" download>Основа проекта ТН</a>':'')+
 '<label>Название<input name="title" maxlength="80" required></label><label>Макет Excel<input type="file" name="file" required accept=".xls,.xlsx"></label><button class="primary">Загрузить шаблон</button></form>'+
 '<p class="muted">'+(info.legacyXls?'XLS (Excel 97–2003) при загрузке преобразуется в XLSX. Скачивание и версии используют преобразованную копию.':'Для XLS на сервере установите зависимости из requirements-xls.txt. XLSX работает без дополнительных пакетов.')+'</p>'+
 '<details class="info" open><summary>Словарь полей</summary><p>Один лист до 64 столбцов (A–BL) и 400 строк, файл до 700 КБ. Объединения по вертикали допустимы внутри блока, но не через его границу. Формулы Excel со знаком =, внешние ссылки, макросы и встроенные рисунки из исходной книги не поддерживаются.</p><div class="tags">'+tokens(journal?journal.fixed:info.fixed)+'</div>'+(journal?
 '<p>Все поля «Строка» разместите в одной строке. Она повторится для каждого выбранного документа в порядке списка. Итоги считаются по всей выборке.</p><div class="tags">'+tokens(journal.line)+'</div>':isPayment(layoutKind)?'<p>Платёж не содержит товарных позиций.</p>':'<p>Для каждой позиции повторяется одна строка либо блок с явными маркерами цикла.</p><div class="tags">'+tokens(info.line)+'</div>'+(layoutKind==='shipment'?'<p>Дополнительные поля ТОРГ-12</p><div class="tags">'+tokens(info.waybill||[])+'</div><p>Поля подготовки транспортной накладной ЭСКА</p><div class="tags">'+tokens(info.transport||[])+'</div>':''))+'</details>'+tagDictionary(info)+
 (hasPositions?'<details class="info"><summary>Итоги по отобранным позициям</summary><p>Обычные поля итогов содержат суммы всего документа. Эти теги считают только позиции, попавшие в цикл.</p><div class="tags">'+tokens(info.selectionFields||[])+'</div></details>':'')+
 simpleTable(['Вид документа','Наименование','Макет Excel','Видимость в меню печати'],info.templates.filter(t=>t.kind===layoutKind).map((t,i,list)=>[esc(kinds[t.kind])+({goods:' · Только товары',services:' · Только услуги'}[t.scope]||''),layoutPosition(t,i,list)||esc(t.title),versionLinks(t),btn('layout-toggle',t.active?'Скрыть':'Показать','','data-id="'+t.id+'" data-rev="'+t.rev+'"')]));
}
const customPrint=d=>(db.layoutInfo?.templates||[]).filter(t=>t.active&&t.kind===d.kind&&
 (t.scope==='goods'?hasGoods(d):t.scope==='services'?d.items.some(serviceLine):true))
 .map(t=>'<a class="btn" href="/api/docs/'+d.id+'/layout-'+t.id+'?rev='+d.rev+'&layoutRev='+t.rev+'" download data-saved-export>'+esc(t.title)+' · Excel</a>'+btn('print-layout',esc(t.title)+' · Печать','','data-id="'+t.id+'" data-rev="'+t.rev+'"')).join('');
async function uploadLayout(form){
 const obj=Object.fromEntries(new FormData(form));
 if(form.classList.contains('replace-layout'))Object.assign(obj,{action:'replace',id:form.dataset.id,rev:form.dataset.rev});
 if(obj.file.size>700000)throw Error('Размер шаблона превышает 700 КБ');
 const bytes=new Uint8Array(await obj.file.arrayBuffer());let str='';
 for(let i=0;i<bytes.length;i+=16000)str+=String.fromCharCode(...bytes.subarray(i,i+16000));
 const legacy=bytes[0]===0xd0&&bytes[1]===0xcf&&bytes[2]===0x11&&bytes[3]===0xe0;
 await api('/api/layouts',{...obj,file:btoa(str)});await refresh();render();notice(legacy?'XLS преобразован и сохранён как XLSX':obj.id?'Новая версия сохранена':'Шаблон добавлен в меню печати');
}

const invoiceArtKinds={director:'Подпись руководителя',accountant:'Подпись бухгалтера',stamp:'Печать организации',logo:'Логотип организации'};
function invoiceArtSettings(){
 const art=db.invoiceArtwork;if(!art)return '';
 const heading='<h2>Изображения печатных форм</h2><p class="info">Изображения хранятся в локальной базе. Выбирайте факсимильный бланк только при наличии права на использование. Это не электронная подпись. Замена или удаление текущего изображения не меняет сохранённые заказы, счета и отгрузки: в них остаются прежние версии до явного обновления. Изображения используются только выбранными для печати формами.</p>';
 return heading+(art.available?'':'<p class="info">Для загрузки установите зависимости requirements-print.txt. Сохранённые изображения остаются доступны.</p>')+
  Object.entries(invoiceArtKinds).map(([kind,title])=>{
   const id=art.current[kind]||0;
   return '<form class="formbox invoice-art-form" data-kind="'+kind+'"><h3>'+title+'</h3>'+
    (id?'<img class="invoice-art-preview" alt="'+title+'" src="/api/invoice-art-current/'+kind+'?version='+id+'"><p>Сохранено, версия '+id+(art.eligible[kind]?'':' · ФИО подписанта изменилось; загрузите подходящий файл')+'</p>':'<p>Не загружено</p>')+
    (art.available?'<label>Файл '+title+'<input type="file" name="file" accept="image/png,image/jpeg"></label><label><span><input type="checkbox" name="confirm"> Подтверждаю право использовать это изображение</span></label><button name="action" value="replace" class="primary">Загрузить или заменить</button>':'')+
    (id?'<button name="action" value="remove">Убрать из новых документов</button>':'')+'</form>';
  }).join('');
}
function settings(){
 const h=db.settings;
 return '<h1>Настройки компании</h1><p class="info">В этой сборке реализованы только перечисленные настройки. Старые базы ESKA не используются.</p><form class="formbox" id="settings"><label>Название организации<input required name="organization" value="'+esc(h.organization)+'"></label><label>Основной склад<input required name="warehouse" value="'+esc(h.warehouse)+'"></label><label><span><input type="checkbox" name="allow_negative" '+(h.allow_negative?'checked':'')+'> Разрешить отрицательные остатки</span></label><label><span><input type="checkbox" name="protect_reserve" '+(h.protect_reserve?'checked':'')+'> Запретить отгрузку резервов других заказов</span></label><label><span><input type="checkbox" name="line_reserve" '+(h.line_reserve?'checked':'')+'> Резерв на отдельные позиции</span></label><h2>Реквизиты для счёта</h2>'+reqFields(companyReq,h.requisites,'req_')+'<label>Режим НДС для новых продаж<select name="vat_default">'+opt(vatModes,h.vat_default??h.requisites?.invoice_vat_status)+'</select></label><p class="muted">Ставка выбирается отдельно в каждой строке. Старые документы не пересчитываются.</p><button class="primary">Сохранить настройки</button></form>'+invoiceArtSettings();
}
let invEdit=null,invBase='',invPool=[],invQuery='',invRowQuery='',invRecount=false;
const inventoryStates={draft:'Черновик',applied:'Проведена',reversed:'Сторнирована'};
function inventoryDirty(){return !!invEdit&&JSON.stringify(invEdit)!==invBase}
function inventoryReset(){invEdit=null;invBase='';invPool=[];invQuery='';invRowQuery='';invRecount=false}
function inventoryWarehouses(){
 return opts([db.settings.warehouse,...Object.keys(db.balances||{}),...db.docs.flatMap(d=>[d.warehouse,d.target])]);
}
function fromCount(d){
 return {...d,rows:d.rows.map(x=>({...x,actual:x.actual===null?'':String(x.actual/1000)}))};
}
function inventorySet(d){invEdit=fromCount(d);invBase=JSON.stringify(invEdit);invRecount=false}
async function inventoryOpen(id){
 if(!guard())return;
 draft=null;section='inventory';active='Склад';inventoryReset();
 inventorySet(await api('/api/inventory/'+id));
 if(invEdit.state==='draft'){
  invPool=(await api('/api/inventory-snapshot',{warehouse:invEdit.warehouse})).rows;
 }
 err='';render();
}
async function inventoryNew(){
 inventoryReset();
 const wh=currentStore||db.settings.warehouse;
 const warehouseList=inventoryWarehouses().map(([k])=>k);
 invEdit={warehouse:warehouseList.includes(wh)?wh:db.settings.warehouse,comment:'',rows:[],state:'draft',events:[],movements:[]};
 invPool=(await api('/api/inventory-snapshot',{warehouse:invEdit.warehouse})).rows;
 invBase=JSON.stringify(invEdit);err='';render();
}
function inventoryList(){
 const list=(db.inventory||[]).filter(x=>contains([pad(x.id),x.warehouse,x.comment].join(' '),invQuery));
 return '<div class="bar"><h1>Инвентаризации</h1>'+btn('inv-new','+ Инвентаризация','primary')+
 '<input id="inv-search" placeholder="Поиск по номеру, складу, комментарию" aria-label="Поиск инвентаризации" value="'+esc(invQuery)+'">'+btn('inv-search','Найти')+'</div>'+
 simpleTable(['Номер','Дата','Склад','Позиций','Состояние','Комментарий'],list.map(x=>[btn('inv-open',pad(x.id),'plain','data-id="'+x.id+'"'),date(x.date),esc(x.warehouse),x.rows.length,esc(inventoryStates[x.state]),esc(x.comment)]))+
 (list.length?'':'<p class="empty">Инвентаризации не найдены.</p>');
}
function inventoryDifference(x){
 if(x.actual==='')return null;
 const n=Number(String(x.actual).replace(',','.'))*1000;
 return Number.isFinite(n)&&n>=0?Math.round(n)-x.expected:null;
}
function inventoryDiffCell(x){
 const n=inventoryDifference(x);
 return n===null?'—':(n>0?'+':'')+qty(n);
}
function inventoryStats(){
 const rows=invEdit.rows, pending=rows.filter(x=>x.actual==='').length;
 const diffs=rows.map(inventoryDifference);
 return 'Позиций '+rows.length+' · Не подсчитано '+pending+' · Излишки '+diffs.filter(n=>n>0).length+' · Недостачи '+diffs.filter(n=>n<0).length;
}
function inventoryPage(){
 if(!db.inventory)return '<h1>Инвентаризации</h1><p>Доступны в локальной сборке.</p>';
 if(!invEdit)return inventoryList();
 const d=invEdit,editable=d.state==='draft',attrs=editable?'':'disabled';
 const exists=new Set(d.rows.map(x=>x.product));
 const products=invPool.filter(x=>!exists.has(x.product));
 return '<div class="bar draftbar">'+(editable?btn('inv-save','Сохранить','primary')+btn('inv-apply','Провести расхождения','',''+(d.id?'':'disabled')):'')+
 (d.state==='applied'?btn('inv-reverse','Сторнировать движения'):'')+btn('inv-close','Закрыть')+
 (d.id?menu('Печать','<a class="btn" href="/api/inventory/'+d.id+'/xlsx" download data-inv-export>Ведомость · Excel</a>'+btn('inv-print','Печатная ведомость')):'')+'</div>'+
 '<div class="hline"><h1>Инвентаризация '+(d.id?'№ '+pad(d.id):'')+'</h1><span class="tag '+(d.state==='draft'?'new':d.state==='applied'?'delivered':'cancel')+'">'+esc(inventoryStates[d.state])+'</span>'+(d.date?'<span class="muted">'+date(d.date)+'</span>':'')+'</div>'+
 '<div class="fields">'+label('Склад','<select id="inv-warehouse" '+(d.id?'disabled':'')+'>'+opt(inventoryWarehouses(),d.warehouse)+'</select>')+
 label('Комментарий','<textarea id="inv-comment" '+attrs+'>'+esc(d.comment)+'</textarea>',true)+'</div>'+
 (editable?'<div class="bar">'+btn('inv-fill','Дополнить из остатков')+btn('inv-recount','Обновить учётные остатки')+btn('inv-match','Установить факт равным учёту')+'</div>'+
 '<div class="bar"><select id="inv-product" aria-label="Товар для инвентаризации">'+opt([['','Выберите товар'],...products.map(x=>[x.product,x.name+' · '+x.sku])])+'</select>'+btn('inv-add','Добавить')+
 '<input id="inv-scan" aria-label="Штрихкод для подсчёта" placeholder="Штрихкод / сканер">'+btn('inv-scan','+1 по штрихкоду')+'</div>':'')+
 '<div class="bar"><input id="inv-row-search" placeholder="Поиск в позициях" aria-label="Поиск в позициях инвентаризации" value="'+esc(invRowQuery)+'"></div>'+
 '<p class="muted" id="inv-stats">'+esc(inventoryStats())+'</p>'+
 '<div class="scroll"><table class="journal inventory-table"><thead><tr><th>Товар</th><th>Ед.</th><th>Учёт</th><th>Факт</th><th>Разница</th><th>Цена справочника</th>'+(editable?'<th></th>':'')+'</tr></thead><tbody>'+
 d.rows.map((x,i)=>'<tr data-inv-row="'+i+'" '+(contains([x.name,x.sku,x.barcode].join(' '),invRowQuery)?'':'hidden')+'><td>'+esc(x.name)+'<small class="muted inventory-sku">'+esc(x.sku||x.barcode||'')+'</small></td><td>'+esc(x.unit)+'</td><td>'+qty(x.expected)+'</td><td>'+
 (editable?'<input type="number" step="0.001" min="0" data-inv-actual="'+i+'" aria-label="Факт '+esc(x.name)+'" value="'+esc(x.actual)+'">':x.actual===''?'—':qty(Number(x.actual)*1000))+
 '</td><td data-inv-diff="'+i+'" class="money">'+inventoryDiffCell(x)+'</td><td>'+money(x.price)+'</td>'+
 (editable?'<td>'+btn('inv-remove','×','','data-index="'+i+'" aria-label="Убрать '+esc(x.name)+'"')+'</td>':'')+'</tr>').join('')+'</tbody></table></div>'+
 (d.movements.length?'<h2>Связанные движения</h2>'+simpleTable(['Документ','Этап','Сумма, ₽'],d.movements.map(x=>[btn('open',esc(db.titles[x.kind])+' № '+pad(x.num),'plain','data-id="'+x.id+'"'),x.phase==='apply'?'Корректировка':'Сторно',money(x.total)])):'')+
 (d.events.length?'<details><summary>История операций</summary>'+simpleTable(['Дата','Действие'],d.events.map(x=>[date(x.date),esc(x.action)]))+'</details>':'')+
 '<p class="muted">Сохранение черновика не меняет остатки. Проведение создаёт оприходование излишков и списание недостач одной операцией. Цена справочника используется для оценки движения, учёт фактической себестоимости в этой сборке отсутствует.</p>';
}
function inventoryAdd(items){
 const have=new Set(invEdit.rows.map(x=>x.product));
 const extra=items.filter(x=>!have.has(x.product));
 if(invEdit.rows.length+extra.length>500)throw Error('Максимум 500 позиций. Разделите подсчёт на несколько документов.');
 invEdit.rows.push(...extra.map(x=>({...x,actual:''})));
}
async function inventorySave(){
 if(invEdit.state!=='draft')throw Error('Документ закрыт.');
 const {id,rev,warehouse,comment,rows}=invEdit;
 const saved=await api('/api/inventory',{id,rev,warehouse,comment,recount:invRecount,rows:rows.map(({product,expected,actual})=>({product,expected,actual}))});
 inventorySet(saved);await refresh();err='';render();
}
async function inventoryScan(){
 const field=$('#inv-scan'),code=field.value.trim();
 if(!code)throw Error('Введите штрихкод.');
 const found=invPool.filter(x=>x.barcode===code);
 if(found.length!==1)throw Error(found.length?'Этот штрихкод присвоен нескольким товарам. Выберите товар вручную.':'Товар с таким штрихкодом не найден.');
 inventoryAdd(found);
 const row=invEdit.rows.find(x=>x.product===found[0].product);
 row.actual=String(Number(row.actual||0)+1);
 render();$('#inv-scan').focus();
}
async function inventoryAction(a,b){
 if(a==='inv-stock'){go('inventory','Склад');await inventoryNew()}
 else if(a==='inv-new')await inventoryNew();
 else if(a==='inv-search'){invQuery=$('#inv-search').value.trim();render()}
 else if(a==='inv-open')await inventoryOpen(b.dataset.id);
 else if(a==='inv-close'){if(guard()){inventoryReset();err='';render()}}
 else if(!invEdit||invEdit.state!=='draft'&&!['inv-print','inv-reverse'].includes(a))return;
 else if(a==='inv-add'){const id=Number($('#inv-product').value);if(!id)throw Error('Выберите товар.');inventoryAdd(invPool.filter(x=>x.product===id));render()}
 else if(a==='inv-remove'){invEdit.rows.splice(Number(b.dataset.index),1);render()}
 else if(a==='inv-fill'){inventoryAdd(invPool.filter(x=>x.expected!==0));render()}
 else if(a==='inv-match'){
  if(!confirm('Установить фактическое количество по учётному остатку для всех позиций?'))return;
  invEdit.rows.forEach(x=>x.actual=x.expected>=0?String(x.expected/1000):'');render();
 }
 else if(a==='inv-recount'){
  if(!confirm('Обновить учётные остатки? Для товаров с изменившимся остатком фактический подсчёт потребуется повторить.'))return;
  invPool=(await api('/api/inventory-snapshot',{warehouse:invEdit.warehouse})).rows;
  const byid=new Map(invPool.map(x=>[x.product,x]));
  invEdit.rows=invEdit.rows.map(x=>{
   const fresh=byid.get(x.product);
   if(!fresh)throw Error('Товар отсутствует в справочнике.');
   return {...fresh,actual:x.expected===fresh.expected?x.actual:''};
  });
  invRecount=true;
  if(invEdit.id)await inventorySave();else render();
 }
 else if(a==='inv-scan')await inventoryScan();
 else if(a==='inv-save'){await inventorySave();notice('Черновик сохранён')}
 else if(a==='inv-apply'){
  if(inventoryDirty())await inventorySave();
  if(!confirm('Провести излишки и недостачи по сохранённой инвентаризации?'))return;
  inventorySet(await api('/api/inventory-apply',{id:invEdit.id,rev:invEdit.rev}));await refresh();render();notice('Расхождения проведены');
 }else if(a==='inv-reverse'){
  if(!confirm('Создать обратные движения по инвентаризации? Исходные операции останутся в истории.'))return;
  inventorySet(await api('/api/inventory-reverse',{id:invEdit.id,rev:invEdit.rev}));await refresh();render();notice('Созданы обратные движения');
 }else if(a==='inv-print'){
  if(inventoryDirty())throw Error('Сначала сохраните инвентаризацию.');
  await printGrid(await api('/api/inventory/'+invEdit.id+'/print'),'journal');
 }
}
function inventoryMovement(d){
 const origin=d.inventoryOrigin;
 return '<div class="bar">'+btn('close','Закрыть')+btn('inv-open','Вернуться к инвентаризации','','data-id="'+origin.inventory+'"')+
 '<a class="btn" href="/api/docs/'+d.id+'/xlsx" download>Скачать XLSX</a></div>'+
 '<h1>'+esc(db.titles[d.kind])+' № '+pad(d.num)+'</h1>'+
 '<p class="info">Движение '+(origin.phase==='reverse'?'сторно':'корректировки')+' создано инвентаризацией № '+pad(origin.inventory)+'. Для отмены используйте сторно из инвентаризации.</p>'+
 '<p>'+esc(d.organization)+' · '+esc(d.warehouse)+' · '+date(d.date)+'</p>'+
 simpleTable(['Товар','Количество','Цена, ₽','Сумма, ₽'],d.items.map(x=>[esc(x.name),qty(Number(x.qty)*1000),money(Number(x.price)*100),money(x.total)]))+
 '<div class="totals">Итого <output>'+money(d.total)+' ₽</output></div>';
}

function render(){
 header();
 main.innerHTML=(err?'<div class="error" role="alert">'+esc(err)+'</div>':'')+(draft?doc():section==='inventory'?inventoryPage():db.titles[section]?listDocs():['stock','turnover'].includes(section)?stockPage():section==='contracts'?contracts():section==='tasks'?tasksPage():['cash','balances'].includes(section)?balancePage():['catalog','clients'].includes(section)?directory():section==='layouts'?layouts():section==='settings'?settings():'<h1>'+esc(active)+'</h1><p class="info">Этот раздел ещё не реализован. Действия-заглушки не меняют базу.</p>');
 if(!draft&&db.titles[section])bindColumns();
}
function onInput(e){
 const subject=e.target;
 if(invEdit&&section==='inventory'){
  if(subject.id==='inv-row-search'){
   invRowQuery=subject.value;
   main.querySelectorAll('[data-inv-row]').forEach(el=>{
    const row=invEdit.rows[Number(el.dataset.invRow)];
    el.hidden=!contains([row.name,row.sku,row.barcode].join(' '),invRowQuery);
   });return;
  }
  if(subject.id==='inv-comment'){invEdit.comment=subject.value;return}
  if(subject.hasAttribute('data-inv-actual')){
   const i=Number(subject.dataset.invActual),row=invEdit.rows[i];
   row.actual=subject.value;
   main.querySelector('[data-inv-diff="'+i+'"]').textContent=inventoryDiffCell(row);
   $('#inv-stats').textContent=inventoryStats();return;
  }
 }
 if(subject.matches('#catalog-label-all,[data-label-product]')){
  if(subject.id==='catalog-label-all'){catalogLabels.clear();if(subject.checked)db.catalog.forEach(x=>catalogLabels.add(x.id))}
  else if(subject.checked)catalogLabels.add(Number(subject.dataset.labelProduct));
  else catalogLabels.delete(Number(subject.dataset.labelProduct));
  render();return;
 }
 const t=e.target, key=t.dataset.key, prop=t.dataset.p;
 if(t.matches('#layout-form select[name=kind]')){layoutKind=t.value;render();return;}
 if(t.matches('#custom-tag-form select[name=type]')){$('#tag-default').innerHTML=tagInput(t.value,'','name="default_value" aria-label="По умолчанию"');return;}
 if(draft&&t.id==='delivery-address-choice'&&t.value!==''){
  const row=deliveryBook(draft.client).rows[Number(t.value)];
  if(row){copyAddress(draft,row);render();$('#delivery-address').open=true;$('#delivery-address-choice').focus();}
  return;
 }
 if(draft&&t.dataset.customTag){(draft.custom_values??={})[t.dataset.customTag]=t.value;return;}
 if(draft&&t.dataset.deliveryAddress){(draft.delivery_address??={})[t.dataset.deliveryAddress]=t.value;return;}
 if(draft?.kind==='shipment'&&t.dataset.transport){(draft.transport??={})[t.dataset.transport]=t.value;return;}
 if(draft?.kind==='shipment'&&t.dataset.upd){(draft.upd??={})[t.dataset.upd]=t.value;return;}
 if(draft?.kind==='shipment'&&t.dataset.ship){(draft.shipping??={})[t.dataset.ship]=t.value;return;}
 if(!draft||(!key&&!prop))return;
 if(key){
  const previousClient=draft.client;
  const previousClientAddress=key==='client'?db.clients.find(x=>x.id===Number(draft.client))?.address:'';
  draft[key]=t.type==='checkbox'?t.checked:t.value;
  if(key==='vat_mode'){render();$('[data-key=vat_mode]').focus();return;}
  if(key==='reserve'){render();$('[data-key=reserve]').focus();return;}
  if(key==='client'&&structuredAddressKinds.includes(draft.kind)){
   const canReplace=matchesAddress(draft,{address_text:draft.address?previousClientAddress:''})||
    deliveryBook(previousClient).rows.some(row=>matchesAddress(draft,row));
   if(canReplace){
    const saved=deliveryBook(draft.client).rows.find(row=>row.default);
    copyAddress(draft,saved||{address_text:db.clients.find(x=>x.id===Number(t.value))?.address});
   }
   render();$('[data-key=client]').focus();return;
  }
  if(key==='client'&&(!draft.address||draft.address===previousClientAddress))
   draft.address=db.clients.find(x=>x.id===Number(t.value))?.address||'';
  if(key==='client'&&$('input[data-key="address"]'))$('input[data-key="address"]').value=draft.address;
 }else{
  const i=Number(t.closest('[data-line]').dataset.line), item=draft.items[i];
  item[prop]=t.value;
  if(prop==='product'){
   const p=db.catalog.find(x=>x.id===Number(t.value));
   if(p){item.price=String(p.price/100);item.vat_rate='';item.slot='';item.reserve_qty='0';item.item_type=p.item_type;}
   render();return;
  }
  const cell=$('[data-line-sum="'+i+'"]');if(cell)cell.textContent=money(line(item));
 }
 const total=$('#total');if(total)total.textContent=money(calc())+' ₽';
 const tax=$('#tax-summary');if(tax)tax.textContent=taxSummary();
}
main.addEventListener('input',onInput);
main.addEventListener('change',async e=>{
 if(e.target.id!=='inv-warehouse'||!invEdit||pending)return;
 const chosen=e.target.value;
 if(invEdit.rows.length&&!confirm('При смене склада текущий список подсчёта будет очищен.')){e.target.value=invEdit.warehouse;return}
 pending=true;
 try{
  invPool=(await api('/api/inventory-snapshot',{warehouse:chosen})).rows;
  invEdit.warehouse=chosen;invEdit.rows=[];render();
 }catch(ex){notice(ex.message);render()}finally{pending=false}
});
main.addEventListener('keydown',e=>{
 if(e.key==='Enter'&&e.target.id==='inv-search'){e.preventDefault();inventoryAction('inv-search');return}
 if(e.key==='Enter'&&e.target.id==='inv-scan'&&!pending){e.preventDefault();inventoryScan().catch(ex=>notice(ex.message));return}
 if(e.key==='Enter'&&e.target.id==='quick-search'){pageIndex=0;query=e.target.value.trim();render();}});
document.addEventListener('click',async e=>{
 if(e.target.closest('[data-inv-export]')&&inventoryDirty()){e.preventDefault();notice('Сначала сохраните инвентаризацию.');return}
 if(e.target.closest('[data-saved-export]')&&dirty()){e.preventDefault();notice('Сначала сохрани изменения.');return;}
 const b=e.target.closest('button[data-act]');if(!b||pending||!db)return;
 const a=b.dataset.act;
 try{
  if(a.startsWith('inv-')){pending=true;await inventoryAction(a,b)}
  else if(a==='home')go('order','Продажи');
  else if(a==='section'){const g=b.dataset.group;go(groups[g]?.[0]?.[0]||'pending',g);}
  else if(a==='list')go(b.dataset.section);
  else if(a==='new'){openedPage=section;draft=empty(section);snapshot=JSON.stringify(draft);detail='items';err='';render();}
  else if(a==='open')await openDoc(b.dataset.id);
  else if(a==='close')go(draft?.kind||openedPage||section);
  else if(a==='print-labels'||a==='catalog-labels'){
   pending=true;
   try{await openLabels(a==='print-labels'?{doc:draft.id,rev:draft.rev}:{products:[...catalogLabels]},b.dataset.format)}
   finally{pending=false;if(labelsBox.open)updateLabels()}
  }
  else if(a==='packet'){pending=true;await openPacket()}
  else if(a==='packet-presets'){pending=true;await openPresetSettings(b.dataset.kind)}
  else if(a==='journal-setup'){
   journalOrigin={section,active,pageIndex,query,criteria,filtersOn,sortKey,sign,selection:new Set(selection)};
   layoutKind='list-'+section;layoutOrigin=null;go('layouts','Моя компания');
  }
  else if(a==='journal-return'&&journalOrigin){
   ({section,active,pageIndex,query,criteria,filtersOn,sortKey,sign,selection}=journalOrigin);
   journalOrigin=null;render();
  }
  else if(a==='journal-custom'||a==='journal-custom-print'){
   pending=true;
   const layout=db.layoutInfo.templates.find(t=>t.id===Number(b.dataset.id)&&t.kind==='list-'+section&&t.active);
   if(!layout)throw Error('Обновите список печатных форм.');
   await exportJournal(a==='journal-custom-print',false,layout);
  }
  else if(a==='layout-open'){
   if(dirty()){notice('Сначала сохрани изменения.');return}
   layoutKind=draft.kind;layoutOrigin=draft.id;go('layouts','Моя компания');
  }
  else if(a==='tag-copy'){
   const value=b.dataset.tag;
   try{await navigator.clipboard.writeText(value);notice('Тег скопирован')}
   catch{const selection=window.getSelection(), range=document.createRange();range.selectNodeContents(b.previousElementSibling);selection.removeAllRanges();selection.addRange(range);notice('Тег выделен для копирования')}
  }
  else if(a==='layout-return'){const id=layoutOrigin;await openDoc(id);layoutOrigin=null}
  else if(a==='layout-up'||a==='layout-down'){
   const i=Number(b.dataset.pos);await moveLayout(i,i+(a==='layout-up'?-1:1));
  }
  else if(a==='layout-restore'){
   pending=true;await api('/api/layouts',{action:'restore',id:b.dataset.id,rev:b.dataset.rev,version:b.dataset.version});
   await refresh();render();notice('Версия восстановлена. Предыдущий макет сохранён.');
  }
  else if(a==='layout-toggle'){pending=true;await api('/api/layouts',{id:b.dataset.id,rev:b.dataset.rev});await refresh();render()}
  else if(a==='mode'){view=b.dataset.view;render()}
  else if(a==='columns')columnEditor(viewSettings())
  else if(a==='as-table'||a==='print-table'){pending=true;await exportJournal(a==='print-table',true)}
  else if(a==='page-back'||a==='page-next'){pageIndex+=a==='page-next'?1:-1;render()}
  else if(a==='sort'){pageIndex=0;sign=sortKey===b.dataset.sort?-sign:1;sortKey=b.dataset.sort;render()}
  else if(a==='uncheck'){selection.clear();render()}
  else if(a==='journal-export'||a==='journal-print'){pending=true;await exportJournal(a==='journal-print')}
  else if(a==='change-status'){pending=true;await changeOrders(visible.filter(d=>selection.has(d.id)),{status:$('#batch-status').value})}
  else if(a==='batch-order-mark'){
   pending=true;
   const [key,value]=$('#batch-mark').value.split(':');
   await setOrderMark(visible.filter(d=>selection.has(d.id)),key,value==='1');
  }
  else if(a==='card-order-mark'){
   if(dirty()){notice('Сначала сохрани изменения.');return;}
   pending=true;const key=b.dataset.field;
   await setOrderMark([draft],key,!draft[key]);
  }
  else if(['today','prev','next'].includes(a)){
   const [y,m]=month.split('-').map(Number);
   month=a==='today'?today().slice(0,7):new Date(Date.UTC(y,m-1+(a==='next'?1:-1),1)).toISOString().slice(0,7);render()
  }
  else if(a==='dismiss')dialog.close()
  else if(a==='deal'){pending=true;if(draft)await ensureSaved();const x=b.dataset.id?docsById(b.dataset.id):draft;render();editDeal(x)}
  else if(a==='inline'){createInline(b.dataset.type)}
  else if(a==='import-open')openImport(b.dataset.kind)
  else if(a==='import-close')importBox.close()
  else if(a==='import-back')openImport(importState.kind)
  else if(a==='merge')mergeLines()
  else if(a==='task-state'){
   const t=db.tasks.find(x=>x.id===Number(b.dataset.id));pending=true;
   await api('/api/tasks',{id:t.id,doc:t.doc,rev:t.rev,done:!t.done});await refresh();
   if(draft){draft.events=(await api('/api/docs/'+draft.id)).events;snapshot=JSON.stringify({...JSON.parse(snapshot),events:draft.events})}
   render();
  }
  else if(a==='filters'){filtersOn=!filtersOn;render();}
  else if(a==='filter-clear'){pageIndex=0;query='';criteria={};render();}
  else if(a==='search'){pageIndex=0;query=$('#quick-search').value.trim();render();}
  else if(a==='detail'){detail=b.dataset.detail;render();}
  else if(a==='pick'){pending=true;await openPicker();}
  else if(a==='line-price'||a==='line-discount')openLinePrices(a==='line-discount');
  else if(a==='catalog-prices'){pending=true;await openCatalogPrices();}
  else if(a==='clear-reserve'){draft.reserve=false;draft.items.forEach(x=>x.reserve_qty='0');render();}
  else if(a==='add'){draft.items.push({product:'',qty:'1',price:'0',discount:'0'});render();}
  else if(a==='del'){draft.items.splice(Number(b.closest('[data-line]').dataset.line),1);render();}
  else if(a==='child'){pending=true;await ensureSaved(); const basis=await api('/api/docs/'+draft.id);section=b.dataset.kind;criteria={};filtersOn=false;query='';selection.clear();active=Object.keys(groups).find(k=>groups[k].some(x=>x[0]===section))||active;draft=empty(section,basis);snapshot=JSON.stringify(draft);detail='items';err='';render();}
  else if(a==='refresh-invoice-art'){
   if(dirty()){notice('Сначала сохраните изменения в документе.');return;}
   if(!confirm('Привязать текущие изображения для сохранённых реквизитов и подписантов документа? Прежние версии в этом документе будут заменены.'))return;
   pending=true;err='';
   const x=await api('/api/invoice-art-refresh',{id:draft.id,rev:draft.rev});await refresh();
   draft=fromSaved(x);snapshot=JSON.stringify(draft);render();notice('Изображения документа обновлены');
  }
  else if(a==='refresh-invoice-req'){
   if(dirty()){notice('Сначала сохрани изменения в счёте.');return;}
   if(!confirm('Заменить сохранённые реквизиты в счёте на текущие из карточек? Суммы и позиции не изменятся.'))return;
   pending=true;err='';
   const x=await api('/api/invoice-requisites',{id:draft.id,rev:draft.rev});await refresh();
   draft=fromSaved(x);snapshot=JSON.stringify(draft);render();notice('Реквизиты обновлены');
  }
  else if(a==='save-transport'){
   if(!draft?.id||draft.kind!=='shipment')return;
   const withoutTransport=x=>JSON.stringify({...x,transport:undefined});
   if(withoutTransport(draft)!==withoutTransport(JSON.parse(snapshot))){
    notice('Изменены и другие поля отгрузки. Сначала сохраните или отмените эти изменения.');return;
   }
   pending=true;err='';
   const saved=await api('/api/transport-data',{id:draft.id,rev:draft.rev,transport:draft.transport||{}});
   draft=fromSaved(saved);snapshot=JSON.stringify(draft);await refresh();render();
   $('#transport-details').open=true;notice('Данные перевозки сохранены');
  }
  else if(a==='save'){
   pending=true;err='';b.disabled=true;await ensureSaved();notice('Документ сохранён');render();
  }
  else if(a==='print-layout'){
   if(dirty()){notice('Сначала сохрани изменения.');return}
   const id=draft.id,rev=draft.rev,layout=b.dataset.id;
   pending=true;
   const grid=await api('/api/docs/'+id+'/print-layout-'+layout+'?rev='+rev+'&layoutRev='+b.dataset.rev);
   if(draft?.id!==id||draft.rev!==rev||dirty())throw Error('Документ изменился. Откройте его заново.');
   await printGrid(grid,'layout-'+layout);
  }
  else if(['print','save-print','print-deal','print-spec','print-upd','print-movement','print-picking','print-acceptance','print-service-act','print-service-act-art','print-goods-receipt','print-invoice-art','print-transport-draft'].includes(a)){
   if(a==='save-print'){pending=true;await ensureSaved();render()}
   if(dirty()){notice('Сначала сохрани изменения.');return;}
   const d=draft;
   const name=({'print-transport-draft':'transport-draft','print-invoice-art':'invoice-art','print-acceptance':'acceptance','print-service-act':'service-act','print-service-act-art':'service-act-art','print-goods-receipt':'goods-receipt','print-picking':'picking','print-movement':'movement','print-deal':'contract','print-spec':'spec','print-upd':'upd'})[a]||({return:db.layoutInfo&&hasGoods(d)&&d.posted&&d.status!=='cancel'?'movement':'',order:'order',invoice:'invoice',shipment:d.posted&&d.status!=='cancel'?(hasGoods(d)?'waybill':'service-act'):''})[d.kind];
   if(name){pending=true;await printForm(a==='print-deal'?docsById(b.dataset.id):d,name);return}
   $('#paper').innerHTML='<h1>'+esc(db.titles[d.kind])+' № '+pad(d.num)+' от '+esc(date(d.date))+'</h1><p>Организация: '+esc(d.organization)+'</p><p>Контрагент: '+esc(clientName(d.client))+'</p>'+
    '<table><thead><tr><th>Наименование</th><th>Количество</th><th>Цена</th><th>Сумма</th></tr></thead><tbody>'+d.items.map(x=>'<tr><td>'+esc(x.name)+'</td><td>'+esc(x.qty)+'</td><td>'+money(cents(x.price))+'</td><td>'+money(x.total)+'</td></tr>').join('')+'</tbody></table><h2>Итого '+money(d.total)+' ₽</h2>';window.print();
  }
  else if(a==='packing-open'){pending=true;await openPacking();}
  else if(a==='packing-scan')scanPacking();
  else if(a==='dir-edit'){clientForm=db.clients.find(x=>x.id===Number(b.dataset.id))||false;render();}
  else if(a==='address-book-open')openAddressBook(Number(b.dataset.id));
  else if(a==='address-book-add'){
   const form=b.form,rows=form.querySelector('#address-book-rows');
   if(rows.childElementCount>=20){form.querySelector('[role=alert]').textContent='Можно сохранить до 20 адресов.';return;}
   rows.insertAdjacentHTML('beforeend',addressBookRow({},Number(form.dataset.next++)));
   rows.lastElementChild.querySelector('[data-book-key=name]').focus();
  }
  else if(a==='address-book-remove'){
   const row=b.closest('[data-book-row]');
   if(row.querySelector('[name=default]').checked)b.form.querySelector('[name=default][value=""]').checked=true;
   row.remove();
  }
  else if(a==='dir-add'||a==='dir-cancel'){if(section==='catalog')catalogForm=a==='dir-add'?(b.dataset.itemType||'product'):false;else clientForm=a==='dir-add';render();}
 }catch(ex){err=ex.message;render();}finally{pending=false;}
});
main.addEventListener('submit',async e=>{
 const formId=e.target.getAttribute('id');
 if(e.target.classList.contains('invoice-art-form')){
  e.preventDefault();if(pending)return;
  const form=e.target,kind=form.dataset.kind,action=e.submitter?.value;
  const data={kind,action,organization:db.settings.organization,expected:db.invoiceArtwork.current[kind]||0,
   signer:['stamp','logo'].includes(kind)?db.settings.organization:(db.settings.requisites?.[kind]||'')};
  if(action==='remove'&&!confirm('Убрать изображение для будущих документов? Сохранённые документы сохранят прежнюю версию.'))return;
  pending=true;
  try{
   if(action==='replace'){
    const file=form.elements.file.files[0];
    if(!file||file.size<1||file.size>db.invoiceArtwork.maxBytes)throw Error('Выберите PNG или JPEG размером до 400 КБ.');
    if(!form.elements.confirm.checked)throw Error('Подтвердите право использовать это изображение.');
    const bytes=new Uint8Array(await file.arrayBuffer());let str='';
    for(let i=0;i<bytes.length;i+=8192)str+=String.fromCharCode(...bytes.subarray(i,i+8192));
    data.file=btoa(str);data.confirmed=true;
   }
   await api('/api/invoice-art',data);await refresh();render();notice('Изображения обновлены');
  }catch(ex){notice(ex.message)}finally{pending=false}
  return;
 }

 if(formId==='custom-tag-form'){
  e.preventDefault();if(pending)return;pending=true;
  const values=Object.fromEntries(new FormData(e.target));
  try{await api('/api/template-tags',{kind:layoutKind,...values});await refresh();render();notice('Тег создан')}
  catch(ex){notice(ex.message)}finally{pending=false}
  return;
 }
 if(formId==='layout-form'||e.target.classList.contains('replace-layout')){
  e.preventDefault();if(pending)return;pending=true;
  try{await uploadLayout(e.target)}catch(ex){notice(ex.message)}finally{pending=false}
  return;
 }
 if(['task-form','filters'].includes(formId)){
  e.preventDefault();if(pending)return;
  const data=Object.fromEntries(new FormData(e.target));
  if(formId==='filters'){pageIndex=0;criteria=data;query=$('#quick-search').value.trim();render();return}
  pending=true;
  try{
   await api('/api/tasks',{...data,doc:draft.id});await refresh();
   const events=(await api('/api/docs/'+draft.id)).events;
   draft.events=events;snapshot=JSON.stringify({...JSON.parse(snapshot),events});render();
  }catch(ex){notice(ex.message)}finally{pending=false}
  return;
 }
 if(!['directory','settings'].includes(formId))return;
 e.preventDefault();
 if(pending)return;
 pending=true;
 const o=Object.fromEntries(new FormData(e.target));
 const s=formId==='settings'?'settings':section;
 if(s==='settings'){
  for(const k of ['allow_negative','protect_reserve','line_reserve'])o[k]=!!o[k];
  o.requisites={};
  for(const k of Object.keys(o))if(k.startsWith('req_')){o.requisites[k.slice(4)]=o[k];delete o[k];}
 }
 try{await api('/api/'+s,o);await refresh();err='';clientForm=catalogForm=false;render();notice('Сохранено');}
 catch(ex){err=ex.message;const error=document.createElement('div');error.className='error';error.setAttribute('role','alert');error.textContent=err;main.querySelector('.error')?.remove();main.prepend(error);}
 finally{pending=false;}
});
importBox.addEventListener('submit',async e=>{
 e.preventDefault();if(pending)return;pending=true;
 const alert=e.target.querySelector('[role=alert]');
 try{
  if(e.target.id==='import-upload')await previewImport(e.target);
  else if(e.target.id==='import-apply')await applyImport(e.target);
 }catch(ex){if(alert)alert.textContent=ex.message;else notice(ex.message)}finally{pending=false}
});
window.addEventListener('beforeunload',e=>{if(dirty()){e.preventDefault();e.returnValue='';}});
if(['http:','https:'].includes(location.protocol)){
 const startupText=main.querySelector('#startup p');
 let timer;
 const ctrl=new AbortController();
 startupText.textContent='Подключение к локальному серверу…';
 timer=setTimeout(()=>ctrl.abort(),8000);
 (async()=>{
  try{
   const r=await fetch('/api/data',{signal:ctrl.signal});
   if(!r.ok||!r.headers.get('Content-Type')?.includes('application/json'))throw Error();
   const data=await r.json();
   if(!Array.isArray(data.docs)||!Array.isArray(data.catalog)||!Array.isArray(data.clients)||!data.settings)throw Error();
   db=data;render();
  }catch{
   const startup=main.querySelector('#startup');
   startup.setAttribute('role','alert');
   startup.querySelector('h1').textContent='Не удалось подключиться к ESKA';
   startupText.textContent='Проверьте, что окно запуска на Windows или Termux на Android ещё открыто. Запустите сервер и нажмите «Повторить».';
   const retry=document.createElement('button');retry.type='button';retry.textContent='Повторить';retry.onclick=()=>location.reload();startup.append(retry);
  }finally{clearTimeout(timer);}
 })();
}
