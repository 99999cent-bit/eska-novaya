"""Bounded SpreadsheetML visual styles for local document printing.

No HTML/CSS from the workbook is passed through. The returned data contains
only validated numbers, normalized RGB colors, font names and small enums.
"""
import colorsys
import datetime as dt
import math
import re
from decimal import Decimal, DecimalException, ROUND_HALF_UP, localcontext
from xml.etree import ElementTree as ET

NS='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
DRAW='{http://schemas.openxmlformats.org/drawingml/2006/main}'
THEME_KEYS=('lt1','dk1','lt2','dk2','accent1','accent2','accent3','accent4','accent5','accent6','hlink','folHlink')
DEFAULT_THEME=('FFFFFF','000000','EEECE1','1F497D','4F81BD','C0504D','9BBB59','8064A2','4BACC6','F79646','0000FF','800080')
# Standard Excel indexed palette (0–63); 64/65 are automatic system colors.
PALETTE=tuple('000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF '
              '000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF '
              '800000 008000 000080 808000 800080 008080 C0C0C0 808080 '
              '9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF '
              '000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF '
              '00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99 '
              '3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 '
              '003366 339966 003300 333300 993300 993366 333399 333333'.split())

def rgb(value):
    return value[-6:].upper() if isinstance(value,str) and re.fullmatch(r'(?:[0-9a-fA-F]{2})?[0-9a-fA-F]{6}',value) else None

def number(value,default,low,high):
    try:r=float(value)
    except (ValueError,TypeError,OverflowError):return default
    return min(high,max(low,r)) if math.isfinite(r) else default

def enum(value,allowed,default):return value if value in allowed else default

def name_ok(value):
    return value if isinstance(value,str) and re.fullmatch(r'[\w .-]{1,80}',value) and value.strip() else None

def theme_info(theme=None):
    colors=list(DEFAULT_THEME);fonts={}
    if theme is not None:
        scheme=theme.find('.//'+DRAW+'clrScheme')
        if scheme is not None:
            for i,key in enumerate(THEME_KEYS):
                slot=scheme.find(DRAW+key)
                if slot is not None and len(slot):
                    node=slot[0];value=rgb(node.get('lastClr') or node.get('val'))
                    if value:colors[i]=value
        for key in ('major','minor'):
            latin=theme.find('.//'+DRAW+key+'Font/'+DRAW+'latin')
            if latin is not None and name_ok(latin.get('typeface')):fonts[key]=latin.get('typeface')
    return tuple(colors),fonts

def indexed_palette(styles):
    colors=styles.find(NS+'colors/'+NS+'indexedColors')
    return tuple(rgb(x.get('rgb')) for x in colors) if colors is not None else PALETTE

def color(node,palette=PALETTE,theme=DEFAULT_THEME,default=None):
    if node is None:return default
    v=rgb(node.get('rgb'))
    if not v:
        try:
            if 'theme' in node.attrib:
                i=int(node.get('theme'));v=theme[i] if 0<=i<len(theme) else None
            elif 'indexed' in node.attrib:
                i=int(node.get('indexed'));v=palette[i] if 0<=i<len(palette) and i<64 else None
        except (ValueError,TypeError):pass
    if not v:return default
    tint=number(node.get('tint'),0,-1,1)
    if tint:
        h,l,s=colorsys.rgb_to_hls(*(int(v[i:i+2],16)/255 for i in (0,2,4)))
        l=l*(1+tint) if tint<0 else l+(1-l)*tint
        v=''.join(f'{round(x*255):02X}' for x in colorsys.hls_to_rgb(h,l,s))
    return '#'+v

def freeze_theme(styles,theme):
    """The regenerated XLSX has no copy of the user's theme package. Resolve
    the basic theme colors/font names into ordinary styles instead. Do not copy
    custom theme parts, relationships or resources to the new workbook.
    """
    palette=indexed_palette(styles);colors,fonts=theme_info(theme)
    for node in styles.iter():
        if node.tag in {NS+k for k in ('color','fgColor','bgColor')} and ('theme' in node.attrib or 'tint' in node.attrib):
            value=color(node,palette,colors)
            if value:
                node.attrib.clear();node.set('rgb','FF'+value[1:])
    for font in styles.iter(NS+'font'):
        scheme=font.find(NS+'scheme')
        if scheme is not None and scheme.get('val') in fonts:
            name=font.find(NS+'name')
            if name is None:name=ET.SubElement(font,NS+'name')
            name.set('val',fonts[scheme.get('val')]);font.remove(scheme)


def number_spec(code):
    """Small allowlist of numeric masks. The original code stays in the XLSX."""
    if not code:return ('number',)
    clean=re.sub(r'"[^"]*"|\\.|\[[^]]*\]','',code.casefold()).split(';')[0]
    if not re.search('[0#?]',clean):
        date=bool(re.search('[dyдг]',clean));time=bool(re.search('[hsчс]',clean))
        if date:return ('datetime' if time else 'date',)
        if time:return ('time',bool(re.search('[sс]',clean)))
    # Do not silently drop unsupported positive/negative/text sections.
    if ';' in code:return ('number',)
    m=re.fullmatch(r'(#,##0|0+|#)(?:\.([0#]{1,8}))?(%)?',code)
    if m:
        whole,frac,pct=m.groups();frac=frac or ''
        if re.fullmatch(r'0*#*',frac):return ('decimal',whole.startswith('#,') ,len(whole) if whole.startswith('0') else 1,frac.count('0'),len(frac),bool(pct))
    return ('number',)


def format_number(value,spec):
    try:
        val=Decimal(value)
        if not val.is_finite():return value
        typ=spec[0]
        if typ in ('date','datetime','time'):
            if abs(val)>3000000:return value.replace('.',',')
            seconds=int((val*86400).quantize(Decimal(1),rounding=ROUND_HALF_UP))
            if typ=='time':
                h,rest=divmod(seconds%86400,3600);m,s=divmod(rest,60)
                return f'{h:02}:{m:02}'+(f':{s:02}' if spec[1] else '')
            stamp=dt.datetime(1899,12,30)+dt.timedelta(seconds=seconds)
            return stamp.strftime('%d.%m.%Y %H:%M' if typ=='datetime' else '%d.%m.%Y')
        if typ=='decimal':
            _,group,whole,minimum,maximum,pct=spec
            # Bound expensive formatting even for malformed imported values.
            if abs(val)>=Decimal('1e98'):return value.replace('.',',')
            if pct:val*=100
            with localcontext() as ctx:
                ctx.prec=120
                val=val.quantize(Decimal(1).scaleb(-maximum),rounding=ROUND_HALF_UP)
                sign='-' if val<0 else ''
                intpart,_,fraction=format(abs(val),'f').partition('.')
            intpart=intpart.zfill(whole)
            if group:intpart=' '.join(re.findall(r'.{1,3}',intpart[::-1]))[::-1]
            while len(fraction)>minimum and fraction.endswith('0'):fraction=fraction[:-1]
            return sign+intpart+(','+fraction if fraction else '')+('%' if pct else '')
    except (ValueError,OverflowError,DecimalException):pass
    return value.replace('.',',')


BORDER={"hair":('solid',.25),'thin':('solid',.5),'medium':('solid',1),'thick':('solid',1.5),
        'double':('double',2),'dashed':('dashed',.5),'dotted':('dotted',.5),'dashDot':('dashed',.5),
        'dashDotDot':('dashed',.5),'slantDashDot':('dashed',.75),'mediumDashed':('dashed',1),
        'mediumDashDot':('dashed',1),'mediumDashDotDot':('dashed',1)}
BUILTIN={'1':'0','2':'0.00','3':'#,##0','4':'#,##0.00','9':'0%','10':'0.00%',
         '14':'mm-dd-yy','15':'d-mmm-yy','16':'d-mmm','17':'mmm-yy','18':'h:mm AM/PM','19':'h:mm:ss AM/PM','20':'h:mm','21':'h:mm:ss','22':'m/d/yy h:mm'}


def linear_gradient(fill,palette):
    gradient=fill.find(NS+'gradientFill')
    if gradient is None or gradient.get('type','linear')!='linear':
        return None
    entries=gradient.findall(NS+'stop')
    if not 2<=len(entries)<=16:
        return None
    stops=[]
    for stop in entries:
        position=number(stop.get('position'),None,-1,2)
        shade=color(stop.find(NS+'color'),palette)
        if position is None or not 0<=position<=1 or not shade:
            return None
        stops.append((position,shade))
    angle=number(gradient.get('degree'),0,-1.7e308,1.7e308)
    return {'angle':(angle%360+90)%360,'stops':sorted(stops,key=lambda stop:stop[0])}


HATCH_ANGLES={'Horizontal':(0,),'Vertical':(90,),'Down':(225,),'Up':(135,),
              'Grid':(0,90),'Trellis':(225,135)}
HATCHES={prefix+name:(angles,width,4.25 if name in ('Down','Up','Trellis') else 6)
         for prefix,width in (('light',.75),('dark',1.5)) for name,angles in HATCH_ANGLES.items()}


def hatch_pattern(pattern,palette):
    if pattern is None:
        return None
    style=HATCHES.get(pattern.get('patternType'))
    if not style:
        return None
    angles,width,period=style
    return {'angles':angles,'foreground':color(pattern.find(NS+'fgColor'),palette,default='#000000'),
            'background':color(pattern.find(NS+'bgColor'),palette,default='#FFFFFF'),
            'width':width,'period':period}


def visual_styles(styles):
    """Canonical style IDs agree with the existing grid. Values are safe data,
    never workbook-generated CSS. Return numeric masks separately.
    """
    palette=indexed_palette(styles);num=dict(BUILTIN)
    num.update((el.get('numFmtId'),el.get('formatCode')) for el in styles.iter(NS+'numFmt'))
    def elements(k):
        node=styles.find(NS+k)
        return list(node) if node is not None else []
    fonts,fills,borders,bases=map(elements,('fonts','fills','borders','cellStyleXfs'))
    empty=ET.Element('empty')
    def entry(seq,index):
        try:j=int(index or '0')
        except (ValueError,TypeError):return empty
        return seq[j] if 0<=j<len(seq) else empty
    def flag(el,key):
        x=el.find(NS+key);return x is not None and x.get('val','1') not in ('0','false','False')
    def val(el,key,default=None):
        node=el.find(NS+key);return node.get('val',default) if node is not None else default
    seen={};formats=[];visual={}
    for i,xf in enumerate(elements('cellXfs')):
        base=entry(bases,xf.get('xfId'))
        def attr(key):return xf.get(key,base.get(key,'0'))
        ids=tuple(attr(k) for k in ('numFmtId','borderId','fillId','fontId'))
        align=xf.find(NS+'alignment')
        if align is None:align=base.find(NS+'alignment')
        if align is None:align=empty
        signature=(ids,tuple(sorted(align.attrib.items())))
        key=seen.setdefault(signature,i)
        formats.append((key,number_spec(num.get(ids[0]))))
        if key in visual:continue
        f=entry(fonts,ids[3]);bg=entry(fills,ids[2]);border=entry(borders,ids[1]);pattern=bg.find(NS+'patternFill')
        decoration=[]
        if val(f,'u','none')!='none' or f.find(NS+'u') is not None and f.find(NS+'u').get('val') is None:decoration.append('underline')
        if flag(f,'strike'):decoration.append('line-through')
        edge={}
        for side in ('left','right','top','bottom'):
            b=border.find(NS+side)
            if b is not None and b.get('style') in BORDER:
                kind,width=BORDER[b.get('style')];edge[side]=[kind,width,color(b.find(NS+'color'),palette,default='#000000')]
        visual[key]=dict(font=name_ok(val(f,'name')) or 'Arial',size=number(val(f,'sz'),10,1,144),bold=flag(f,'b'),italic=flag(f,'i'),
                         decoration=' '.join(decoration) or 'none',decorationStyle='double' if val(f,'u') in ('double','doubleAccounting') else 'solid',
                         color=color(f.find(NS+'color'),palette,default='#000000'),
                         fill=color(pattern.find(NS+'fgColor'),palette,default='#FFFFFF') if pattern is not None and pattern.get('patternType')=='solid' else '#FFFFFF',
                         edges=edge,horizontal=enum(align.get('horizontal'),('left','right','center','justify','distributed','centerContinuous','general','fill'),'general'),
                         vertical=enum(align.get('vertical'),('top','center','bottom','justify','distributed'),'bottom'),
                         wrap=align.get('wrapText') in ('1','true'),indent=number(align.get('indent'),0,0,15))
        gradient=linear_gradient(bg,palette)
        if gradient:visual[key]['gradient']=gradient
        hatch=hatch_pattern(pattern,palette)
        if hatch:visual[key]['hatch']=hatch
    return formats,visual
