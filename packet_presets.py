"""Reusable, local print-set recipes; no document IDs or generated files are stored."""
import json
import unicodedata

import print_packet
import invoice_art
import templates

MAX_PRESETS=20
SCHEMA="""
create table if not exists packet_presets(
 id integer primary key autoincrement, kind text not null, name text not null,
 name_key text not null, rev integer not null default 1,
 is_default integer not null check(is_default in (0,1)), rules text not null,
 unique(kind,name_key));
create unique index if not exists packet_presets_one_default
 on packet_presets(kind) where is_default=1;
"""

def valid_kind(s,kind):
    if not isinstance(kind,str) or kind not in print_packet.FORMS:
        raise s.Bad('Комплекты доступны для заказа, счёта, отгрузки и возврата.')
    return kind

def key(rule):
    return ':'.join((rule['target'],rule['kind'],rule['form']))

def choices(s,c,kind):
    """Include hidden layouts only to make existing invalid rules visible."""
    valid_kind(s,kind)
    layouts=templates.listing(c)
    result=[]
    for target in ('source','linked'):
        for doc_kind,standard in print_packet.FORMS.items():
            if target=='source' and doc_kind!=kind:continue
            menu=[(form,title,True) for form,title in standard]
            if doc_kind=='invoice':menu.append((invoice_art.FORM,invoice_art.TITLE,True))
            if doc_kind in ('order','invoice'):menu.append(('contract','Договор',True))
            menu.extend(('layout-'+str(t['id']),t['title'],bool(t['active']))
                        for t in layouts if t['kind']==doc_kind)
            for form,title,active in menu:
                prefix='Этот документ' if target=='source' else 'Все связанные'
                choice=dict(target=target,kind=doc_kind,form=form,active=active,
                            label=f'{prefix} · {s.TITLES[doc_kind]} · {title}'+(' (скрыт)' if not active else ''))
                result.append(dict(choice,key=key(choice)))
    return result

def listing(c,kind):
    return [dict(id=r['id'],kind=r['kind'],name=r['name'],rev=r['rev'],
                 default=bool(r['is_default']),rules=json.loads(r['rules']))
            for r in c.execute('select * from packet_presets where kind=? order by is_default desc,name_key,id',(kind,))]

def editor(s,c,kind):
    return dict(kind=valid_kind(s,kind),presets=listing(c,kind),choices=choices(s,c,kind),
                limit=print_packet.LIMIT,maxPresets=MAX_PRESETS)

def save(s,c,p):
    kind=valid_kind(s,p.get('kind'))
    action=p.get('action')
    old=None
    ident=p.get('id')
    if ident is not None:
        ident=s.parse_id(ident)
        old=c.execute('select * from packet_presets where id=? and kind=?',(ident,kind)).fetchone()
        if not old or type(p.get('rev')) is not int or old['rev']!=p['rev']:
            raise s.Bad('Набор изменился. Откройте настройки заново.')
    elif type(p.get('rev')) is not int or p['rev']!=0:
        raise s.Bad('Некорректная версия нового набора.')
    if action=='delete':
        if not old:raise s.Bad('Выберите сохранённый набор.')
        c.execute('delete from packet_presets where id=?',(ident,))
        return dict(ok=True)
    if action!='save':raise s.Bad('Неизвестное действие с набором.')
    name=p.get('name')
    if not isinstance(name,str):raise s.Bad('Укажите название набора.')
    name=unicodedata.normalize('NFC',name.strip())
    if not name or len(name)>80 or any(unicodedata.category(ch).startswith('C') for ch in name):
        raise s.Bad('Введите название от 1 до 80 символов.')
    default=p.get('default')
    if type(default) is not bool:raise s.Bad('Проверьте настройку набора по умолчанию.')
    incoming=p.get('rules')
    if not isinstance(incoming,list) or not 1<=len(incoming)<=print_packet.LIMIT:
        raise s.Bad('Добавьте хотя бы одну форму в набор, не более 50.')
    allowed={key(x) for x in choices(s,c,kind) if x['active']}
    seen=set();rules=[];total=0
    for r in incoming:
        if not isinstance(r,dict) or not all(isinstance(r.get(k),str) for k in ('target','kind','form')):
            raise s.Bad('Проверьте состав набора.')
        k=key(r);count=r.get('copies')
        if k not in allowed:raise s.Bad('Форма недоступна для этого набора. Уберите скрытый макет или обновите список.')
        if k in seen:raise s.Bad('Одна и та же форма для одного типа документов уже добавлена.')
        if type(count) is not int or count<1 or total+count>print_packet.LIMIT:
            raise s.Bad('В наборе должно быть от 1 до 50 экземпляров до раскрытия связанных документов.')
        seen.add(k);total+=count
        rules.append(dict(target=r['target'],kind=r['kind'],form=r['form'],copies=count))
    name_key=name.casefold()
    if any(x[0]!=ident for x in c.execute('select id from packet_presets where kind=? and name_key=?',(kind,name_key))):
        raise s.Bad('Набор с таким названием уже есть.')
    if not old and c.execute('select count(*) from packet_presets where kind=?',(kind,)).fetchone()[0]>=MAX_PRESETS:
        raise s.Bad(f'Для одного типа документа доступно до {MAX_PRESETS} наборов.')
    if default:
        # Revision changes on displaced default too, so another editor cannot overwrite it.
        c.execute('update packet_presets set is_default=0,rev=rev+1 where kind=? and is_default=1 and id<>?',
                  (kind,ident or 0))
    if old:
        c.execute('update packet_presets set name=?,name_key=?,rules=?,is_default=?,rev=rev+1 where id=?',
                  (name,name_key,s.dump(rules),int(default),ident))
    else:
        ident=c.execute('insert into packet_presets(kind,name,name_key,rules,is_default) values(?,?,?,?,?)',
                        (kind,name,name_key,s.dump(rules),int(default))).lastrowid
    return next(x for x in listing(c,kind) if x['id']==ident)

def selection(s,source,documents,preset,labels):
    """Resolve ordered rules only against the eligible documents returned by print_packet.options."""
    rows=[];missing=[]
    for rule in preset['rules']:
        label=labels.get(key(rule),'Недоступная форма · '+s.TITLES[rule['kind']])
        matches=[d for d in documents if d['kind']==rule['kind']
                 and (d['id']==source['id'])==(rule['target']=='source')]
        if not matches:
            missing.append(dict(label=label,reason='Нет подходящего действующего документа.'))
            continue
        for d in matches:
            item=next((x for x in d['forms'] if x['form']==rule['form']),None)
            if item is None:
                missing.append(dict(label=label,reason=f'Документ № {d["num"]:05}: форма недоступна.'))
            else:
                rows.append(dict(id=d['id'],form=item['form'],version=item['version'],copies=rule['copies']))
    return dict(rows=rows,missing=missing,total=sum(r['copies'] for r in rows))

def packet(s,c,source):
    documents=print_packet.options(s,c,source)
    labels={x['key']:x['label'] for x in choices(s,c,source['kind'])}
    presets=[dict(id=p['id'],name=p['name'],rev=p['rev'],default=p['default'],
                  selection=selection(s,source,documents,p,labels)) for p in listing(c,source['kind'])]
    return dict(rev=source['rev'],documents=documents,presets=presets,
                pdf=print_packet.available(),limit=print_packet.LIMIT)
