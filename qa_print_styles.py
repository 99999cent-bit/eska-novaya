"""Synthetic theme, colors, styles, number masks and physical browser margins."""
import base64, io, json, os, subprocess, sys, tempfile
from pathlib import Path
from urllib.request import Request, urlopen
from xml.etree import ElementTree as ET
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, GradientFill, Border, Side, Alignment, Color
from openpyxl.styles.fills import Stop
from openpyxl.writer.theme import theme_xml
from playwright.sync_api import sync_playwright, expect
import fitz
from compare_exports import xlsx, compare
import print_styles

ROOT=Path(__file__).parent.resolve()

def sample(wide=False):
    w=Workbook();s=w.active
    root=ET.fromstring(theme_xml)
    for key,value in [('accent1','112233'),('accent2','204060')]:
        root.find('.//'+print_styles.DRAW+key+'/'+print_styles.DRAW+'srgbClr').set('val',value)
    root.find('.//'+print_styles.DRAW+'majorFont/'+print_styles.DRAW+'latin').set('typeface','DejaVu Serif')
    w.loaded_theme=ET.tostring(root,encoding='utf-8',xml_declaration=True)
    colors=list(w._colors);colors[32]='FFAA00CC';w._colors=tuple(colors)
    s['A1']='СТИЛЬ ${o.name}' if not wide else 'ШИРОКИЙ ${o.name}'
    s.merge_cells('A1:D1');s['A1'].font=Font(name='Calibri',scheme='major',size=16,bold=True,italic=True,underline='double',strike=True,color=Color(theme=4))
    s['A1'].fill=PatternFill('solid',fgColor=Color(theme=5,tint=.5));s['A1'].alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
    s['A1'].border=Border(bottom=Side(style='double',color='FF224466'))
    s['A2']='Код';s['B2']=42;s['B2'].number_format='00000';s['C2']=.125;s['C2'].number_format='0.0%';s['D2']=1234.5;s['D2'].number_format='#,##0.00'
    s['A2'].font=Font(name='DejaVu Sans',size=11,color=Color(indexed=32));s['A2'].fill=PatternFill('solid',fgColor='FFFFDD00')
    s['A2'].border=Border(left=Side(style='mediumDashed',color='FF009944'));s['A2'].alignment=Alignment(horizontal='left',vertical='top',indent=1)
    s['B2'].alignment=Alignment(horizontal='right',vertical='bottom');s['B2'].border=Border(top=Side(style='dotted',color='FFFF0000'))
    s['A3']='Товар';s['B3']='Кол-во';s['C3']='Сумма';s['D3']='Время'
    s['B3'].fill=GradientFill(stop=[Stop(Color(theme=4),0),Stop(Color(indexed=32),.25),Stop(Color(rgb='FFFF2200'),1)])
    s['A4']='${position.good.name}';s['B4']='${position.quantity}';s['B4'].number_format='0.###';s['C4']='{{Сумма}}';s['C4'].number_format='0.00';s['D4']=.5;s['D4'].number_format='hh:mm:ss'
    s['B4'].fill=PatternFill('lightTrellis',fgColor=Color(indexed=32),bgColor=Color(theme=5,tint=.5))
    s['A4'].font=Font(name='DejaVu Sans',size=12,color='FF004488');s['A4'].alignment=Alignment(wrap_text=True)
    s['A5']='Итого';s['B5']='{{Итого}}';s['B5'].number_format='#,##0.00';s['C5']=True;s['D5']='=НЕ ФОРМУЛА';s['D5'].data_type='s'
    # Deliberately awkward font name, accepted as workbook data but not CSS.
    s['D5'].font=Font(name='Bad";color:red',size=10)
    for row in range(1,6):s.row_dimensions[row].height=32 if row==1 else 24
    for col,val in zip('ABCD',(46,36,36,42) if wide else (22,14,14,20)):s.column_dimensions[col].width=val
    s.page_setup.orientation='landscape' if wide else 'portrait';s.page_setup.paperSize=9
    s.page_margins.left=1.1 if wide else .5;s.page_margins.right=.85 if wide else .8
    s.page_margins.top=.85 if wide else .65;s.page_margins.bottom=.6 if wide else .7
    s.print_title_rows='3:3'
    return w

def encoded(w):
    out=io.BytesIO();w.save(out);return out.getvalue()

def test(td):
    proc=subprocess.Popen([sys.executable,str(ROOT/'server.py'),'--port','0','--no-browser','--db',str(td/'db.sqlite')],stdout=subprocess.PIPE,text=True)
    url=proc.stdout.readline().strip().split()[1]
    def api(path,obj=None):
        with urlopen(Request(url+'api/'+path,data=json.dumps(obj).encode() if obj is not None else None,headers={'Content-Type':'application/json'}),timeout=60) as res:
            return json.load(res) if 'json' in res.headers.get('Content-Type','') else res.read()
    def upload(raw,title):return api('layouts',dict(kind='order',title=title,file=base64.b64encode(raw).decode()))['id']
    def filled(ident):return api(f'docs/{d["id"]}/layout-{ident}')
    def grid(ident):return api(f'docs/{d["id"]}/print-layout-{ident}?rev={d["rev"]}&layoutRev=1')
    try:
        c=api('clients',dict(name='Учебный клиент'))['id'];p1=api('catalog',dict(name='=Товар P001',sku='00001'))['id'];p2=api('catalog',dict(name='Товар P002',sku='00002'))['id']
        d=api('docs',dict(kind='order',client=c,posted=True,vat_mode='without',items=[dict(product=p,qty='2.5',price='8.24') for p in (p1,p2)]))
        raw=encoded(sample());wide_raw=encoded(sample(True))
        first=upload(raw,'Портретный стиль');second=upload(wide_raw,'Альбомный стиль')
        journal=Workbook();j=journal.active
        j.append(['Учебный журнал']);j.append(['{{Строка.№}}','{{Строка.Контрагент}}'])
        j['A1'].fill=GradientFill(degree=90,stop=('FF0011FF','FFFF2200'))
        j['A1'].alignment=Alignment(vertical='center')
        j['B1']='Учебная штриховка'
        j['B1'].fill=PatternFill('darkHorizontal',fgColor='FF440077',bgColor='FFFFEE99')
        j['B1'].alignment=Alignment(vertical='center')
        j.column_dimensions['A'].width=24
        j.column_dimensions['B'].width=26
        j.row_dimensions[1].height=32
        api('layouts',dict(kind='list-order',title='Градиент списка',file=base64.b64encode(encoded(journal)).decode()))
        assert api(f'layouts/{first}')==raw
        x=load_workbook(io.BytesIO(filled(first)));s=x.active
        assert s['A1'].font.name=='DejaVu Serif' and s['A1'].font.scheme is None
        assert s['A1'].font.color.rgb=='FF112233' and s['A1'].fill.fgColor.rgb=='FF709FCF'
        assert s['A1'].border.bottom.color.rgb=='FF224466' and s['A1'].border.bottom.style=='double'
        assert s['A2'].font.color.indexed==32 and x._colors[32]=='FFAA00CC'
        assert [(stop.position,stop.color.type,stop.color.value) for stop in s['B3'].fill.stop]==[
            (0,'rgb','FF112233'),(.25,'indexed',32),(1,'rgb','FFFF2200')]
        assert s['B4'].fill.patternType==s['B5'].fill.patternType=='lightTrellis'
        assert s['B4'].fill.fgColor.indexed==32 and s['B4'].fill.bgColor.rgb=='FF709FCF'
        assert s['A4'].value=='=Товар P001' and s['A4'].data_type=='s'
        assert s['A5'].value=='Товар P002' and s['B6'].value==41.2 and s['C6'].value is True
        assert s['D6'].value=='=НЕ ФОРМУЛА' and s['D6'].data_type=='s'
        assert s.page_margins.left==.5 and s.page_margins.top==.65
        ref=load_workbook(io.BytesIO(raw));a,b=dict(xlsx(ref)),dict(xlsx(x))
        props=('font','font_color','font_decoration','fill','border','border_color','alignment','wrap')
        for addr in ('A1','A2','B2','B3','A4','B4'):
            for feat in props:assert a[(1,feat,addr)]==b[(1,feat,addr)],(addr,feat,a[(1,feat,addr)],b[(1,feat,addr)])
        # Compare detects independent visual changes without logging values.
        changed=load_workbook(io.BytesIO(filled(first)));t=changed.active
        t['A1'].font=Font(name='DejaVu Serif',size=16,bold=True,italic=True,underline='double',strike=True,color='FF334455')
        t['A2'].fill=PatternFill('solid',fgColor='FF00AA00')
        t['B2'].border=Border(top=Side(style='dotted',color='FF00AA00'))
        diffs=set(compare((x.sheetnames,b),(changed.sheetnames,dict(xlsx(changed)))))
        assert {(1,'font_color','A1'),(1,'fill','A2'),(1,'border_color','B2')}<=diffs
        g=grid(first);assert g['margins']==dict(left=.5,right=.8,top=.65,bottom=.7)
        values={cell[2]:g['styles'][str(cell[0])] for page in g['pages'] for _,cells in page for cell in cells}
        f=values['СТИЛЬ 00001'];assert (f['font'],f['size'],f['color'],f['fill'])==('DejaVu Serif',16,'#112233','#709FCF')
        assert f['bold'] and f['italic'] and f['decoration']=='underline line-through' and f['decorationStyle']=='double'
        assert f['edges']['bottom']==['double',2,'#224466']
        for value in ('00042','12,5%','1 234,50','2,5','20,60','12:00:00','41,20','ИСТИНА','=НЕ ФОРМУЛА'):assert value in values,value
        assert values['2,5']['horizontal']=='right' and values['ИСТИНА']['horizontal']=='center'
        assert values['Код']['color']=='#AA00CC' and values['=НЕ ФОРМУЛА']['font']=='Arial'
        assert values['Кол-во']['gradient']=={'angle':90,'stops':[[0,'#112233'],[.25,'#AA00CC'],[1,'#FF2200']]}
        assert values['2,5']['hatch']==dict(angles=[225,135],foreground='#AA00CC',background='#709FCF',
                                         width=.75,period=4.25)
        ns=print_styles.NS
        unsupported=ET.Element(ns+'fill');ET.SubElement(unsupported,ns+'gradientFill',type='path')
        assert print_styles.linear_gradient(unsupported,print_styles.PALETTE) is None
        assert print_styles.hatch_pattern(ET.Element(ns+'patternFill',patternType='gray125'),print_styles.PALETTE) is None
        assert print_styles.hatch_pattern(ET.Element(ns+'patternFill',patternType='lightGrid'),print_styles.PALETTE)=={
            'angles':(0,90),'foreground':'#000000','background':'#FFFFFF','width':.75,'period':6}
        assert print_styles.format_number('-1.225',print_styles.number_spec('0.00'))=='-1,23'
        assert print_styles.format_number('1e999999999',print_styles.number_spec('dd.mm.yyyy'))=='1e999999999'
        assert print_styles.format_number('1e999999999',print_styles.number_spec('0.00%'))=='1e999999999'
        print('PASS: theme colors and theme font frozen in XLSX, indexed palette, style comparison, number masks, safe text and font name.')
        with sync_playwright() as pw:
            br=pw.chromium.launch(executable_path=os.environ.get('CHROMIUM') or None,args=['--no-sandbox'])
            page=br.new_page(locale='ru-RU',viewport={'width':430,'height':920},is_mobile=True,has_touch=True)
            page.set_default_timeout(7000);page.goto(url)
            errors=[];page.on('pageerror',lambda e:errors.append(str(e)))
            page.evaluate("() => {window.print=()=>document.body.dataset.printed='yes';}")
            def click(name):page.get_by_role('button',name=name,exact=True).click()
            def menu():
                if not page.locator('details[open] summary').filter(has_text='Печать').count():page.locator('summary').filter(has_text='Печать').click()
            click('00001');menu();click('Портретный стиль · Печать');expect(page.locator('body')).to_have_attribute('data-printed','yes')
            page.emulate_media(media='print')
            paper=page.locator('#paper');heading=paper.get_by_text('СТИЛЬ 00001',exact=True)
            st=heading.evaluate('(el)=>{const s=getComputedStyle(el);return [s.fontFamily,s.fontSize,s.fontWeight,s.fontStyle,s.color,s.backgroundColor,s.textAlign,s.verticalAlign,s.textDecorationLine,s.textDecorationStyle,s.borderBottomStyle]}')
            assert 'DejaVu Serif' in st[0] and abs(float(st[1].removesuffix('px'))-16*4/3)<.03,st
            assert st[2:]==['700','italic','rgb(17, 34, 51)','rgb(112, 159, 207)','center','middle','underline line-through','double','double'],st
            code=paper.get_by_text('Код',exact=True)
            assert code.evaluate('(el)=>getComputedStyle(el).color')=='rgb(170, 0, 204)'
            assert code.evaluate('(el)=>getComputedStyle(el).borderLeftStyle')=='dashed'
            css=paper.get_by_text('Кол-во',exact=True).evaluate('(el)=>getComputedStyle(el).backgroundImage')
            assert css=='linear-gradient(90deg, rgb(17, 34, 51) 0%, rgb(170, 0, 204) 25%, rgb(255, 34, 0) 100%)'
            css=paper.get_by_text('2,5',exact=True).first.evaluate(
                '(el)=>{const s=getComputedStyle(el);return [s.backgroundColor,s.backgroundImage]}')
            assert css[0]=='rgb(112, 159, 207)' and css[1].count('linear-gradient')==2 and 'rgb(170, 0, 204)' in css[1]
            assert paper.get_by_text('00042',exact=True).evaluate('(el)=>getComputedStyle(el).textAlign')=='right'
            assert paper.get_by_text('ИСТИНА',exact=True).evaluate('(el)=>getComputedStyle(el).textAlign')=='center'
            assert paper.get_by_text('=НЕ ФОРМУЛА',exact=True).evaluate('(el)=>getComputedStyle(el).fontFamily').startswith('Arial')
            # PDF contains actual style and nominal physical margins, not only
            # an HTML check. The first filled heading rectangle uses the theme.
            pdf=td/'portrait.pdf';page.pdf(path=str(pdf),prefer_css_page_size=True,print_background=True)
            with fitz.open(pdf) as f:
                assert len(f)==1 and abs(f[0].rect.width-595.28)<2 and abs(f[0].rect.height-841.89)<2
                spans=[sp for block in f[0].get_text('dict')['blocks'] if 'lines' in block for line in block['lines'] for sp in line['spans']]
                sp=next(sp for sp in spans if 'СТИЛЬ' in sp['text']);assert abs(sp['size']-16)<.5 and sp['color']==0x112233,sp
                matches=[x for x in f[0].get_drawings() if x['fill'] and all(abs(a-b/255)<.01 for a,b in zip(x['fill'],(112,159,207))) ]
                assert matches,matches
                rect=matches[0]['rect'];assert abs(rect.x0-36)<2 and abs(rect.y0-46.8)<2,rect
                assert 'P001' in f[0].get_text() and 'P002' in f[0].get_text()
            page.emulate_media(media='screen');menu();page.evaluate("delete document.body.dataset.printed");click('Альбомный стиль · Печать');expect(page.locator('body')).to_have_attribute('data-printed','yes')
            page.emulate_media(media='print')
            g2=grid(second);expected=16*min(1,(297/25.4*72-(1.1+.85)*72)/g2['widthPt'])*4/3
            actual=paper.get_by_text('ШИРОКИЙ 00001',exact=True).evaluate('(el)=>parseFloat(getComputedStyle(el).fontSize)')
            assert abs(actual-expected)<.04 and actual<16*4/3,(actual,expected)
            pdf=td/'wide.pdf';page.pdf(path=str(pdf),prefer_css_page_size=True,print_background=True)
            with fitz.open(pdf) as f:
                assert len(f)==1 and abs(f[0].rect.width-841.89)<2 and abs(f[0].rect.height-595.28)<2
                matches=[x for x in f[0].get_drawings() if x['fill'] and all(abs(a-b/255)<.01 for a,b in zip(x['fill'],(112,159,207)))]
                assert matches and abs(matches[0]['rect'].x0-79.2)<2 and abs(matches[0]['rect'].y0-61.2)<2
            page.emulate_media(media='screen');menu();click('Комплект…');box=page.locator('#print-packet')
            box.get_by_role('checkbox',name='Заказ покупателя',exact=True).uncheck()
            box.get_by_role('checkbox',name='Портретный стиль',exact=True).check();box.get_by_role('checkbox',name='Альбомный стиль',exact=True).check()
            page.evaluate("delete document.body.dataset.printed")
            click('Печать в браузере' if box.get_by_role('button',name='Печать в браузере',exact=True).count() else 'Распечатать')
            expect(page.locator('body')).to_have_attribute('data-printed','yes')
            page.emulate_media(media='print');pdf=td/'packet.pdf';page.pdf(path=str(pdf),prefer_css_page_size=True,print_background=True)
            with fitz.open(pdf) as f:
                assert len(f)==2,[(p.rect,p.get_text()[:100]) for p in f]
                by_name={('wide' if 'ШИРОКИЙ' in p.get_text() else 'portrait'):p for p in f}
                assert abs(by_name['wide'].rect.width-841.89)<2 and abs(by_name['portrait'].rect.width-595.28)<2
            # Repeated print only retains the active named page rules.
            rules=page.evaluate("Array.from(document.styleSheets[0].cssRules).filter(r=>r.cssText.startsWith('@page eskaLayoutPage')).length")
            assert rules==2,rules
            page.emulate_media(media='screen');click('Закрыть');menu()
            page.evaluate("delete document.body.dataset.printed")
            click('Градиент списка · Печать')
            expect(page.locator('body')).to_have_attribute('data-printed','yes')
            heading=paper.get_by_text('Учебный журнал',exact=True)
            gradient=heading.evaluate('(el)=>getComputedStyle(el).backgroundImage')
            assert gradient in ('linear-gradient(180deg, rgb(0, 17, 255) 0%, rgb(255, 34, 0) 100%)',
                                'linear-gradient(rgb(0, 17, 255) 0%, rgb(255, 34, 0) 100%)'),gradient
            hatch_style=paper.get_by_text('Учебная штриховка',exact=True).evaluate(
                '(el)=>getComputedStyle(el).backgroundImage')
            assert 'linear-gradient' in hatch_style,hatch_style
            page.emulate_media(media='print');pdf=td/'journal-gradient.pdf'
            page.pdf(path=str(pdf),prefer_css_page_size=True,print_background=True)
            with fitz.open(pdf) as f:
                page_pdf=f[0];text=page_pdf.search_for('Учебный журнал')[0]
                # Sample the gradient to the right of the title at the top and bottom of the cell.
                x_coord=text.x1+5
                pixels=page_pdf.get_pixmap()
                top=pixels.pixel(round(x_coord),round(text.y0+2))
                bottom=pixels.pixel(round(x_coord),round(text.y1+5))
                assert top[2]>top[0] and bottom[0]>bottom[2],(top,bottom,text)
                hatch=page_pdf.search_for('Учебная штриховка')[0]
                stripe_pixels=[pixels.pixel(round(hatch.x1+5),y) for y in range(round(hatch.y0),round(hatch.y1+5))]
                assert any(r<100 and g<40 and b>r for r,g,b in stripe_pixels),stripe_pixels
                assert any(r>240 and g>200 and b<200 for r,g,b in stripe_pixels),stripe_pixels
            assert not errors,errors
            br.close()
        print('PASS: computed CSS, physical portrait/landscape margins, font size/color, PDF colors, scale-to-width, mixed-orientation packet and rule cleanup.')
    finally:proc.terminate();proc.wait()

if __name__=='__main__':
    with tempfile.TemporaryDirectory() as td:test(Path(td))
