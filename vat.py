"""Line-level VAT arithmetic. All output amounts are integer kopecks."""
MODES = ('', 'without', 'included', 'added')
RATES = ('without', '0', '5', '7', '10', '20', '22')
KINDS = ('purchase','supplier_invoice','accept','supplier_return','order', 'invoice', 'shipment', 'return')

def round_ratio(num, den):
    return (2*num + den)//(2*den)

def line_amount(qty, price, discount, mode, rate):
    base = round_ratio(qty * price * (10000-discount), 10000000)
    if mode == 'without' or (mode and rate == 'without'):
        return base, 0, base
    if mode not in ('included', 'added') or rate not in RATES:
        return None, None, base
    rate = int(rate)
    vat = round_ratio(base*rate, 100+rate if mode=='included' else 100)
    return (base-vat, vat, base) if mode=='included' else (base, vat, base+vat)

def vat_mode(d, org=None):
    if 'vat_mode' in d:
        return d['vat_mode']
    return 'without' if (org or {}).get('invoice_vat_status')=='without' else ''

def printable_line(d, x, org=None):
    mode=vat_mode(d, org)
    if mode=='without':
        return x['total'], 'Без НДС', 0
    if mode and x.get('vat_rate') in RATES and x.get('vat') is not None:
        rate=x['vat_rate']
        return x['net'], 'Без НДС' if rate=='without' else rate+'%', x['vat']
    return None, '', None

def printable_totals(d, org=None):
    rows=[printable_line(d, x, org) for x in d['items']]
    if not rows or any(tax is None for _, _, tax in rows):
        return None, None, ''
    return sum(x[0] for x in rows), sum(x[2] for x in rows), ('Без НДС' if all(x[1]=='Без НДС' for x in rows) else 'НДС в том числе')
