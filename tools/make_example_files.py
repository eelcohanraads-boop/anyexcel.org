#!/usr/bin/env python3
# Generator for the anyexcel.org example file set (example-files/).
#
# How to run (Python 3.9+, needs openpyxl, and Pillow for the logo in case 25):
#
#   python3 -m venv .venv
#   .venv/bin/pip install openpyxl Pillow
#   .venv/bin/python tools/make_example_files.py           # delete and regenerate example-files/
#   .venv/bin/python tools/make_example_files.py --check   # reopen every generated file and verify it
#
# Design: every case has canonical rows in target form. The expected file is
# those rows written into the target template. Every source file is derived
# from the same canonical rows by transformations (renamed and reordered
# columns, other units, other date and number formats, split or merged
# fields, extra columns, dropped columns). All data is fictional.
#
# The output is deterministic: fixed random seeds, no use of today's date,
# fixed workbook timestamps and fixed zip entry timestamps.

import csv
import datetime as dt
import os
import random
import re
import shutil
import sys
import zipfile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, 'example-files')
D = dt.date
FIXED = dt.datetime(2025, 1, 1, 0, 0, 0)
EPOCH = D(1899, 12, 30)
THIN = Border(*(Side(style='thin', color='999999'),) * 4)

# ---------------------------------------------------------------- pools

FIRST = ['Anna', 'Bram', 'Carla', 'Daan', 'Eva', 'Finn', 'Greta', 'Hugo', 'Iris', 'Jonas', 'Karin', 'Lars',
         'Mila', 'Niels', 'Olga', 'Pieter', 'Rosa', 'Sven', 'Tessa', 'Ute', 'Victor', 'Wendy', 'Yara', 'Lukas',
         'Marie', 'Felix', 'Sophie', 'Jan', 'Lotte', 'Ruben', 'Nora', 'Emil', 'Hanna', 'Oskar', 'Lena', 'Timo']
LAST = ['Aalbers', 'Brandt', 'Claes', 'Dekker', 'Eriksen', 'Fischer', 'Groen', 'Hartmann', 'Ivens', 'Jansen',
        'Keller', 'Lindqvist', 'Maes', 'Neumann', 'Oosterhuis', 'Peeters', 'Quist', 'Richter', 'Smits',
        'Thijssen', 'Ulrich', 'Vermeer', 'Wagner', 'Zijlstra', 'de Boer', 'van Dam', 'van der Linden', 'Schulz',
        'Hofman', 'Kramer']
STREETS = {'NL': ['Molenweg', 'Kerkstraat', 'Dorpsstraat', 'Industrieweg', 'Havenkade', 'Lindenlaan', 'Parkweg',
                  'Nieuwstraat'],
           'DE': ['Bergstraße', 'Hauptstraße', 'Gartenweg', 'Bahnhofstraße', 'Lindenallee', 'Schulstraße',
                  'Mühlenweg'],
           'BE': ['Stationsstraat', 'Kerkplein', 'Veldstraat', 'Brugstraat', 'Nieuwpoortlaan']}
CITIES = {'NL': ['Utrecht', 'Zwolle', 'Breda', 'Arnhem', 'Leiden', 'Deventer', 'Amersfoort'],
          'DE': [('Dresden', '01'), ('Leipzig', '04'), ('Halle', '06'), ('Kassel', '34'), ('Bremen', '28'),
                 ('Erfurt', '99')],
          'BE': ['Gent', 'Leuven', 'Hasselt', 'Mechelen']}
AREA = {'NL': ['20', '30', '38', '76'], 'DE': ['30', '351', '341', '40'], 'BE': ['2', '9', '16']}
# alpha-2: (alpha-3, English, Dutch, German, dialling code)
CTRY = {'NL': ('NLD', 'Netherlands', 'Nederland', 'Niederlande', '31'),
        'DE': ('DEU', 'Germany', 'Duitsland', 'Deutschland', '49'),
        'BE': ('BEL', 'Belgium', 'België', 'Belgien', '32'),
        'TR': ('TUR', 'Turkey', 'Turkije', 'Türkei', '90'),
        'IN': ('IND', 'India', 'India', 'Indien', '91'),
        'BR': ('BRA', 'Brazil', 'Brazilië', 'Brasilien', '55'),
        'CO': ('COL', 'Colombia', 'Colombia', 'Kolumbien', '57'),
        'VN': ('VNM', 'Vietnam', 'Vietnam', 'Vietnam', '84'),
        'US': ('USA', 'United States', 'Verenigde Staten', 'USA', '1'),
        'CN': ('CHN', 'China', 'China', 'China', '86'),
        'PT': ('PRT', 'Portugal', 'Portugal', 'Portugal', '351')}
MONTHS_EN = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October',
             'November', 'December']
MONTHS_NL = ['januari', 'februari', 'maart', 'april', 'mei', 'juni', 'juli', 'augustus', 'september', 'oktober',
             'november', 'december']
DAYS = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun']

# ---------------------------------------------------------------- small helpers


def eu(v, d=2):
    """1234.5 -> '1.234,50' (European text number)."""
    return ('{:,.%df}' % d).format(v).replace(',', 'X').replace('.', ',').replace('X', '.')


def us(v, d=2):
    return ('{:,.%df}' % d).format(v)


def dc(v, d=2):
    """Decimal comma, no thousands separator."""
    return (('%.' + str(d) + 'f') % v).replace('.', ',')


def serial(d):
    return (d - EPOCH).days


def ampm(t, sec=False):
    h = t.hour % 12 or 12
    ap = 'AM' if t.hour < 12 else 'PM'
    return '%02d:%02d:%02d %s' % (h, t.minute, t.second, ap) if sec else '%d:%02d %s' % (h, t.minute, ap)


def isoweek(d):
    y, w, _ = d.isocalendar()
    return '%d-W%02d' % (y, w)


def ean13(n):
    body = '20' + '%010d' % n
    s = sum(int(ch) * (3 if i % 2 else 1) for i, ch in enumerate(body))
    return body + str((10 - s % 10) % 10)


def slug(s):
    return re.sub('[^a-z0-9]+', '-', s.lower()).strip('-')


def email(first, last, domain):
    return ('%s.%s@%s' % (first, last.replace(' ', ''), domain)).lower()


def address(rng, cc):
    street = rng.choice(STREETS[cc])
    no = str(rng.randint(1, 180)) + rng.choice(['', '', '', '', 'a', 'b'])
    city = rng.choice(CITIES[cc])
    if cc == 'NL':
        pc = '%d %s' % (rng.randint(1011, 9999), ''.join(rng.choice('ABCDEGHJKLMNPRSTVXZ') for _ in range(2)))
    elif cc == 'DE':
        city, pre = city
        pc = pre + '%03d' % rng.randint(1, 999)
    else:
        pc = str(rng.randint(1000, 9990))
    return dict(street=street, no=no, pc=pc, city=city, cc=cc)


def phone(rng, cc):
    """Fictional numbers: every subscriber part starts with 555 01."""
    area = rng.choice(AREA[cc])
    rest = '555 01%02d' % rng.randint(0, 99)
    dial = CTRY[cc][4]
    return dict(nat='0%s %s' % (area, rest), intl='+%s %s %s' % (dial, area, rest),
                e164='+%s%s%s' % (dial, area, rest.replace(' ', '')))


def fake_iban(rng, cc):
    """Check digits 00 and bank code FAKE: not a valid IBAN on purpose."""
    return '%s00FAKE%010d' % (cc, rng.randint(1, 9999999999))


def spaced(iban):
    return ' '.join(iban[i:i + 4] for i in range(0, len(iban), 4))


# ---------------------------------------------------------------- target templates


class TC(object):
    """One target column."""

    def __init__(self, key, header, fmt='General', width=14, dv=None, formula=None, group=None):
        self.key, self.header, self.fmt, self.width = key, header, fmt, width
        self.dv, self.formula, self.group = dv, formula, group


class Target(object):
    def __init__(self, cols, sheet='Data', header_row=1, title=(), lists=None, instructions=None, hidden=None,
                 color='DDEBF7', fmt_rows=100, kind='xlsx', delim=',', instr_first=False, logo=None, textbox=None):
        self.cols, self.sheet, self.header_row, self.title = cols, sheet, header_row, list(title)
        self.lists, self.instructions, self.hidden = lists or {}, instructions, hidden
        self.color, self.fmt_rows, self.kind, self.delim = color, fmt_rows, kind, delim
        self.instr_first = instr_first
        self.logo, self.textbox = logo, textbox      # logo: (text, cell); textbox: (text, from cell, to cell)

    def features(self):
        f = set()
        if self.kind == 'csv':
            return {'csv_target'}
        if any(c.dv for c in self.cols):
            f.add('dv')
        if self.instructions:
            f.add('instr')
        if self.hidden:
            f.add('hidden')
        if self.title:
            f.add('title')
        if any(c.group for c in self.cols):
            f.add('tworow')
        if any(c.formula for c in self.cols):
            f.add('formula')
        if self.logo or self.textbox:
            f.add('pic')
        return f


def new_wb():
    wb = Workbook()
    wb.properties.creator = 'anyexcel example generator'
    wb.properties.created = FIXED
    wb.properties.modified = FIXED
    return wb


def save_wb(wb, path):
    """Save and then rewrite the zip so that two runs give byte-identical files."""
    wb.save(path)
    with zipfile.ZipFile(path) as z:
        items = [(i.filename, z.read(i.filename)) for i in z.infolist()]
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        for name, data in items:
            if name == 'docProps/core.xml':
                data = re.sub(br'(<dcterms:(created|modified)[^>]*>)[^<]*<', br'\g<1>2025-01-01T00:00:00Z<', data)
            info = zipfile.ZipInfo(name, date_time=(2025, 1, 1, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o644 << 16
            z.writestr(info, data)


def logo_png(text):
    """A small company logo as PNG bytes, drawn the same way on every run."""
    import io
    from PIL import Image as PILImage, ImageDraw, ImageFont
    img = PILImage.new('RGB', (260, 64), 'white')
    d = ImageDraw.Draw(img)
    d.rounded_rectangle([0, 0, 259, 63], radius=12, fill=(16, 62, 40))
    d.ellipse([14, 14, 50, 50], fill=(120, 200, 150))
    d.text((62, 17), text, fill='white', font=ImageFont.load_default(size=26))
    buf = io.BytesIO()
    img.save(buf, 'PNG')
    buf.seek(0)
    return buf


def textbox_xml(text, start, end):
    """A plain Excel text box anchored from cell `start` to cell `end` (0-based col, row)."""
    (c1, r1), (c2, r2) = start, end
    return ('<twoCellAnchor><from><col>%d</col><colOff>0</colOff><row>%d</row><rowOff>0</rowOff></from>'
            '<to><col>%d</col><colOff>0</colOff><row>%d</row><rowOff>0</rowOff></to>'
            '<sp macro="" textlink=""><nvSpPr><cNvPr id="3" name="TextBox 2"/><cNvSpPr txBox="1"/></nvSpPr>'
            '<spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2400000" cy="380000"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FFF2CC"/></a:solidFill>'
            '<a:ln w="9525"><a:solidFill><a:srgbClr val="B7791F"/></a:solidFill></a:ln></spPr>'
            '<txBody><a:bodyPr wrap="square" rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:r>'
            '<a:rPr lang="en-GB" sz="1100" b="1"/><a:t>%s</a:t></a:r></a:p></txBody></sp><clientData/>'
            '</twoCellAnchor>' % (c1, r1, c2, r2, text))


def add_textbox(path, xml):
    """Add a text box to the drawing of the first sheet (openpyxl cannot write one)."""
    with zipfile.ZipFile(path) as z:
        items = [(i, z.read(i.filename)) for i in z.infolist()]
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        for info, data in items:
            if info.filename == 'xl/drawings/drawing1.xml':
                data = data.replace(b'</wsDr>', xml.encode('utf-8') + b'</wsDr>')
            z.writestr(info, data)


def style_header(c, color):
    c.font = Font(bold=True)
    c.fill = PatternFill('solid', fgColor=color)
    c.alignment = Alignment(wrap_text=True, vertical='center')
    c.border = THIN


def write_target(path, t, rows):
    """Write the template (rows == []) or the template filled with rows."""
    if t.kind == 'csv':
        with open(path, 'w', newline='', encoding='utf-8') as f:
            w = csv.writer(f, delimiter=t.delim, lineterminator='\n')
            w.writerow([c.header for c in t.cols])
            for r in rows:
                w.writerow(['' if r.get(c.key) is None else r[c.key] for c in t.cols])
        return
    wb = new_wb()
    ws = wb.active
    ws.title = t.sheet
    hr, n = t.header_row, len(t.cols)
    for i, line in enumerate(t.title):
        ws.cell(i + 1, 1, line).font = Font(bold=True, size=14) if i == 0 else Font(italic=i > 1)
    for j, col in enumerate(t.cols, 1):
        style_header(ws.cell(hr, j, col.header), t.color)
        ws.column_dimensions[L(j)].width = col.width
    ws.row_dimensions[hr].height = 32
    if any(c.group for c in t.cols):
        j = 1
        while j <= n:
            k = j
            while k < n and t.cols[k].group == t.cols[j - 1].group:
                k += 1
            c = ws.cell(hr - 1, j, t.cols[j - 1].group)
            style_header(c, 'BFBFBF')
            c.alignment = Alignment(horizontal='center', vertical='center')
            for jj in range(j + 1, k + 1):
                ws.cell(hr - 1, jj).border = THIN
            if k > j:
                ws.merge_cells(start_row=hr - 1, start_column=j, end_row=hr - 1, end_column=k)
            j = k + 1
    ws.freeze_panes = ws.cell(hr + 1, 2)
    for i in range(max(t.fmt_rows, len(rows))):
        for j, col in enumerate(t.cols, 1):
            c = ws.cell(hr + 1 + i, j)
            c.number_format = col.fmt
            if col.formula:
                c.value = col.formula.replace('{r}', str(hr + 1 + i))
            elif i < len(rows) and rows[i].get(col.key) is not None:
                c.value = rows[i][col.key]
    if t.lists:
        wl = wb.create_sheet('Lists')
        ref = {}
        for j, (name, vals) in enumerate(t.lists.items(), 1):
            wl.cell(1, j, name).font = Font(bold=True)
            for i, v in enumerate(vals):
                wl.cell(i + 2, j, v)
            wl.column_dimensions[L(j)].width = max(len(name), max(len(str(v)) for v in vals)) + 3
            ref[name] = '=Lists!$%s$2:$%s$%d' % (L(j), L(j), len(vals) + 1)
        for j, col in enumerate(t.cols, 1):
            if col.dv:
                dv = DataValidation(type='list', formula1=ref[col.dv], allow_blank=True)
                dv.error = 'Choose a value from the list'
                dv.errorTitle = 'Invalid value'
                ws.add_data_validation(dv)
                dv.add('%s%d:%s%d' % (L(j), hr + 1, L(j), hr + 5000))
    if t.instructions:
        wi = wb.create_sheet('Instructions', 0 if t.instr_first else None)
        wi.column_dimensions['A'].width = 110
        for i, line in enumerate(t.instructions):
            wi.cell(i + 1, 1, line).font = Font(bold=(i == 0), size=14 if i == 0 else 11)
        wb.active = wb.index(ws)
    if t.hidden:
        wh = wb.create_sheet(t.hidden['name'])
        for row in t.hidden['rows']:
            wh.append(row)
        wh.sheet_state = 'hidden'
    if t.logo:
        from openpyxl.drawing.image import Image as XLImage
        pic = XLImage(logo_png(t.logo[0]))
        pic.width, pic.height = 195, 48
        ws.add_image(pic, t.logo[1])
    save_wb(wb, path)
    if t.textbox:
        add_textbox(path, textbox_xml(*t.textbox))


# ---------------------------------------------------------------- source files


def X(name, cols, **kw):
    """Source file spec. cols: list of (header, fn(row) -> value[, number format]).
    Options: sheet, title (lines above the header), before/after (extra sheets as (name, rows)),
    footer (rows below the data), delim, deccomma, bom."""
    d = dict(name=name, cols=cols)
    d.update(kw)
    return d


def csv_value(v, deccomma):
    if v is None:
        return ''
    if isinstance(v, bool):
        return 'TRUE' if v else 'FALSE'
    if isinstance(v, float):
        s = repr(v)
        s = s[:-2] if s.endswith('.0') else s
        return s.replace('.', ',') if deccomma else s
    if isinstance(v, (dt.datetime, dt.date, dt.time)):
        return v.isoformat()
    return str(v)


def write_source(path, s, rows):
    cols = s['cols']
    data = [[c[1](r) for c in cols] for r in rows]
    if path.endswith('.csv'):
        euro = s.get('delim', ',') == ';'
        # European style exports: BOM, CRLF line ends, decimal comma. Others: plain UTF-8, LF.
        with open(path, 'w', newline='', encoding='utf-8-sig' if euro else 'utf-8') as f:
            w = csv.writer(f, delimiter=s.get('delim', ','), lineterminator='\r\n' if euro else '\n')
            w.writerow([c[0] for c in cols])
            for row in data:
                w.writerow([csv_value(v, s.get('deccomma', euro)) for v in row])
        return
    wb = new_wb()
    ws = wb.active
    ws.title = s.get('sheet', 'Sheet1')
    for name, xrows in s.get('before', []):
        w2 = wb.create_sheet(name, wb.index(ws))
        for row in xrows:
            w2.append(row)
    title = s.get('title', [])
    for i, line in enumerate(title):
        ws.cell(i + 1, 1, line).font = Font(bold=True, size=12 if i == 0 else 11)
    hr = len(title) + 2 if title else 1
    for j, c in enumerate(cols, 1):
        ws.cell(hr, j, c[0]).font = Font(bold=True)
        ws.column_dimensions[L(j)].width = max(10, min(40, len(c[0]) + 4))
    for i, row in enumerate(data):
        for j, v in enumerate(row, 1):
            if v is None:
                continue
            cell = ws.cell(hr + 1 + i, j, v)
            if len(cols[j - 1]) > 2:
                cell.number_format = cols[j - 1][2]
    for i, row in enumerate(s.get('footer', [])):
        for j, v in enumerate(row, 1):
            if v is not None:
                ws.cell(hr + 1 + len(data) + i, j, v).font = Font(bold=True)
    for name, xrows in s.get('after', []):
        w2 = wb.create_sheet(name)
        for row in xrows:
            w2.append(row)
    wb.active = wb.index(ws)
    save_wb(wb, path)


YES = ['Yes', 'No']

# ---------------------------------------------------------------- cases 01-08


def case_01():
    rng = random.Random(101)
    nl_carrier = {'Electricity': 'Elektriciteit', 'Natural gas': 'Aardgas'}
    rows = []
    for site, cc, area, meter in (('Bakkerij Zwolle', 'NL', 1850, 'E-0042117'), ('Bakkerij Gent', 'BE', 1240, 'E-0077301')):
        for m in range(1, 7):
            kwh = rng.randrange(38000, 52000, 10)
            gj = round(rng.uniform(180, 420) * (1.3 if m <= 3 else 0.8), 1)
            for carrier, val, unit in (('Electricity', kwh, 'kWh'), ('Natural gas', gj, 'GJ')):
                est = m == 6 and carrier == 'Natural gas' and cc == 'BE'
                rows.append(dict(
                    site=site, country=cc, month=D(2025, m, 1), carrier=carrier,
                    mwh=round(val / 1000.0, 3) if unit == 'kWh' else round(val / 3.6, 3),
                    share=(0.85 if cc == 'NL' else 0.4) if carrier == 'Electricity' else 0,
                    area=area, quality='Estimated' if est else 'Measured',
                    comment='Gasmeter vervangen op 12 juni, juni geschat' if est else None,
                    _val=val, _unit=unit, _meter=meter))
    t = Target(
        [TC('site', 'Site name', width=22), TC('country', 'Country (ISO 2-letter)', width=12),
         TC('month', 'Reporting month', 'mmm yyyy', 14), TC('carrier', 'Energy carrier', width=16, dv='Energy carrier'),
         TC('mwh', 'Consumption (MWh)', '#,##0.000', 16), TC('share', 'Renewable share', '0%', 12),
         TC('area', 'Floor area (m2)', '#,##0', 12), TC('quality', 'Data quality', width=13, dv='Data quality'),
         TC('comment', 'Comment', width=40)],
        sheet='Energy data', header_row=6, color='C6E0B4',
        title=['Brightwater Stores Group', 'Supplier energy data request, reporting year 2025',
               'One row per site, month and energy carrier. Do not change the column headers.',
               'Return to: sustainability@brightwater.example'],
        lists={'Energy carrier': ['Electricity', 'Natural gas', 'District heat', 'Diesel'],
               'Data quality': ['Measured', 'Estimated']},
        instructions=['Instructions', 'Consumption is reported in MWh with three decimals.',
                      'Renewable share is a percentage of the consumption in that row.',
                      'Reporting month is a date cell (first day of the month).',
                      'Country is the ISO 3166 two-letter code of the site.'])
    a = X('source_a_tollens_energieverbruik.xlsx', [
        ('Vestiging', lambda r: r['site']), ('Land', lambda r: CTRY[r['country']][2]),
        ('Maand', lambda r: '%s %d' % (MONTHS_NL[r['month'].month - 1], r['month'].year)),
        ('Meternummer', lambda r: r['_meter'] if r['carrier'] == 'Electricity' else 'G' + r['_meter'][1:]),
        ('Energiedrager', lambda r: nl_carrier[r['carrier']]), ('Verbruik', lambda r: r['_val'], '#,##0.0'),
        ('Eenheid', lambda r: r['_unit']), ('Aandeel hernieuwbaar', lambda r: int(r['share'] * 100)),
        ('Vloeroppervlak (m2)', lambda r: r['area']),
        ('Gemeten/geschat', lambda r: 'Geschat' if r['quality'] == 'Estimated' else 'Gemeten'),
        ('Opmerking', lambda r: r['comment'])],
        sheet='Energieverbruik 2025')
    b = X('source_b_tollens_utility_export.csv', [
        ('site', lambda r: r['site']), ('country_code', lambda r: CTRY[r['country']][0]),
        ('year', lambda r: r['month'].year), ('month', lambda r: r['month'].month),
        ('carrier', lambda r: r['carrier'].lower()), ('kwh', lambda r: int(round(r['mwh'] * 1000))),
        ('renewable_pct', lambda r: '%d%%' % (r['share'] * 100)),
        ('area_sqft', lambda r: int(round(r['area'] / 0.092903))), ('quality', lambda r: r['quality'][0])])
    return dict(
        no=1, slug='esg-energy-request', title='ESG energy request', receiver='Brightwater Stores Group',
        sender='Tollens Bakkerijen', target_name='target_brightwater_energy_request.xlsx', target=t, rows=rows,
        sources=[a, b],
        scenario='Retailer Brightwater Stores Group asks supplier Tollens Bakkerijen for monthly energy use per '
                 'site for January to June 2025. The template has a title block; the header is on row 6.',
        src_desc=['A (xlsx, Dutch headers): one row per site, month and carrier; value with a unit column '
                  '(kWh for electricity, GJ for gas); month as Dutch text.',
                  'B (csv, comma): year and month in two columns, everything in kWh, share as "85%" text, '
                  'floor area in square feet, country as 3-letter code.'],
        mapping=[('Site name', 'Vestiging', 'copy'),
                 ('Country (ISO 2-letter)', 'Land', 'Dutch country name to alpha-2 (Nederland = NL, België = BE)'),
                 ('Reporting month', 'Maand', '"januari 2025" to date 2025-01-01, shown as mmm yyyy'),
                 ('Energy carrier', 'Energiedrager', 'Elektriciteit = Electricity, Aardgas = Natural gas'),
                 ('Consumption (MWh)', 'Verbruik + Eenheid', 'kWh / 1000; GJ / 3.6; round to 3 decimals'),
                 ('Renewable share', 'Aandeel hernieuwbaar', '85 to 0.85 (cell is formatted as %)'),
                 ('Floor area (m2)', 'Vloeroppervlak (m2)', 'copy'),
                 ('Data quality', 'Gemeten/geschat', 'Gemeten = Measured, Geschat = Estimated'),
                 ('Comment', 'Opmerking', 'copy (text stays Dutch)')],
        traps=['The unit differs per row in source A; converting every row as kWh gives wrong gas values.',
               'Writing 85 into a % cell shows 8500%.',
               'The month must be a real date, not the text "januari 2025".',
               'Meternummer is not asked for and must be left out.'],
        notes=['Judgement call: the free-text comment is copied in Dutch, not translated.'],
        feat='d_month d_text u_energy u_area u_unitcol u_mixed p_pct k_country k_cat l_nl extra',
        diff='title block, month name + year, unit per row (kWh, GJ), % as number, sq ft to m2, Dutch headers')


def case_02():
    rng = random.Random(102)
    routes = ['Recycling', 'Incineration with energy recovery', 'Landfill']
    bases = ['Invoice', 'Weighbridge', 'Meter', 'Estimate']
    sites = {'a': 'Marwick Textiles Tilburg', 'b': 'Marwick Textiles Greenville', 'c': 'Marwick Textiles Chemnitz'}
    rows = []
    for part in 'abc':
        for m in range(1, 13):
            r = dict(_part=part, site=sites[part], month=D(2025, m, 1), route=rng.choice(routes[:2] * 3 + routes),
                     basis=rng.choice(bases))
            if part == 'a':
                r['_w'] = rng.randrange(8000, 14000, 5)
                r['_r'] = int(r['_w'] * rng.uniform(0.55, 0.8))
                r['_h'] = rng.randint(40, 180)
                r['_wi'] = rng.randrange(900000, 1600000, 100)
                r['_wo'] = int(r['_wi'] * 0.85) // 100 * 100
                r.update(waste=r['_w'] / 1000.0, rec=r['_r'] / 1000.0, haz=float(r['_h']),
                         water=round(r['_wi'] / 1000.0, 1), disch=round(r['_wo'] / 1000.0, 1))
            elif part == 'b':
                r['_w'] = rng.randrange(15000, 30000, 10)
                r['_r'] = int(r['_w'] * rng.uniform(0.35, 0.6))
                r['_h'] = rng.randint(80, 400)
                r['_wi'] = rng.randrange(200000, 400000, 100)
                r['_wo'] = int(r['_wi'] * 0.9) // 100 * 100
                r.update(waste=round(r['_w'] * 0.00045359237, 3), rec=round(r['_r'] * 0.00045359237, 3),
                         haz=round(r['_h'] * 0.45359237, 1), water=round(r['_wi'] * 3.785411784 / 1000, 1),
                         disch=round(r['_wo'] * 3.785411784 / 1000, 1))
            else:
                w = round(rng.uniform(5, 11), 3)
                r.update(waste=w, rec=round(w * rng.uniform(0.6, 0.9), 3), haz=float(rng.randint(20, 90)),
                         water=round(rng.uniform(600, 1100), 1))
                r['disch'] = round(r['water'] * 0.8, 1)
            r['rate'] = round(r['rec'] / r['waste'], 4)
            rows.append(r)
    t = Target(
        [TC('site', 'Site', width=28), TC('month', 'Month', 'mmm yyyy', 12), TC('waste', 'Total waste (t)', '0.000', 13),
         TC('rec', 'Waste recycled (t)', '0.000', 13), TC('rate', 'Recycling rate', '0.0%', 11),
         TC('haz', 'Hazardous waste (kg)', '#,##0.0', 13), TC('water', 'Water withdrawn (m3)', '#,##0.0', 14),
         TC('disch', 'Water discharged (m3)', '#,##0.0', 14), TC('route', 'Main treatment route', width=32, dv='Treatment route'),
         TC('basis', 'Data source', width=13, dv='Data source')],
        sheet='Waste and water', color='BDD7EE', lists={'Treatment route': routes, 'Data source': bases},
        hidden={'name': '_codes', 'rows': [['Code', 'Treatment route'], ['R', routes[0]], ['I', routes[1]],
                                           ['L', routes[2]], ['Template version', '2025.2']]})
    a = X('source_a_marwick_tilburg_2025.xlsx', [
        ('Site', lambda r: r['site']), ('Period', lambda r: r['month'].strftime('%Y-%m')),
        ('Waste total (kg)', lambda r: r['_w'], '#,##0'), ('Recycled (kg)', lambda r: r['_r'], '#,##0'),
        ('Hazardous (kg)', lambda r: r['_h']), ('Water intake (litres)', lambda r: r['_wi'], '#,##0'),
        ('Effluent (litres)', lambda r: r['_wo'], '#,##0'), ('Treatment', lambda r: r['route']),
        ('Basis', lambda r: r['basis']), ('Waste contractor', lambda r: 'Renova Afvalbeheer')], sheet='Tilburg 2025')
    b = X('source_b_marwick_greenville_2025.csv', [
        ('facility', lambda r: r['site']), ('period', lambda r: r['month'].strftime('%b-%y')),
        ('waste_lb', lambda r: r['_w']), ('recycled_lb', lambda r: r['_r']), ('hazardous_lb', lambda r: r['_h']),
        ('water_gal', lambda r: r['_wi']), ('discharge_gal', lambda r: r['_wo']),
        ('treatment', lambda r: r['route'].lower()), ('basis', lambda r: r['basis'].lower()),
        ('hauler', lambda r: 'Piedmont Hauling Co')])
    c = X('source_c_marwick_chemnitz_2025.xlsx', [
        ('Month', lambda r: r['month'], 'mm/yyyy'), ('Waste (t)', lambda r: r['waste'], '0.000'),
        ('Recycled (t)', lambda r: r['rec'], '0.000'), ('Recycling rate', lambda r: '%.1f%%' % (r['rate'] * 100)),
        ('Hazardous (kg)', lambda r: r['haz']), ('Water (m3)', lambda r: r['water'], '0.0'),
        ('Discharge (m3)', lambda r: r['disch'], '0.0'), ('Treatment', lambda r: r['route']),
        ('Basis', lambda r: r['basis'])], sheet='Report',
        title=['Marwick Textiles Chemnitz', 'Environmental report 2025'])
    return dict(
        no=2, slug='esg-waste-water', title='ESG waste and water', receiver='Kestrel Outdoor Brands',
        sender='Marwick Textiles', target_name='target_kestrel_waste_water.xlsx', target=t, rows=rows,
        sources=[a, b, c], stack=True,
        scenario='Kestrel Outdoor Brands asks supplier Marwick Textiles for monthly waste and water data for 2025. '
                 'Each of the three sites keeps its own file; the files must be stacked into one target (36 rows).',
        src_desc=['A (xlsx, Tilburg): kg and litres, period as text "2025-01".',
                  'B (csv, comma, Greenville): pounds and US gallons, period as "Jan-25", lower-case list values.',
                  'C (xlsx, Chemnitz): already in t and m3, month as a date; the site name is only in the title '
                  'block above the header, there is no site column.'],
        mapping=[('Site', 'Site', 'copy'), ('Month', 'Period', 'text "2025-01" to date 2025-01-01'),
                 ('Total waste (t)', 'Waste total (kg)', '/ 1000'), ('Waste recycled (t)', 'Recycled (kg)', '/ 1000'),
                 ('Recycling rate', 'Recycled (kg), Waste total (kg)', 'calculated: recycled / total, 4 decimals'),
                 ('Hazardous waste (kg)', 'Hazardous (kg)', 'copy'),
                 ('Water withdrawn (m3)', 'Water intake (litres)', '/ 1000, 1 decimal'),
                 ('Water discharged (m3)', 'Effluent (litres)', '/ 1000, 1 decimal'),
                 ('Main treatment route, Data source', 'Treatment, Basis', 'copy; must match the dropdown lists')],
        traps=['Source B: 1 lb = 0.45359237 kg and 1 US gallon = 3.785411784 litres; values rounded to the target decimals.',
               'Source C has no site column; the site must be taken from the title block or file name.',
               'The recycling rate is a fraction in a % cell (0.6512, not 65.12).',
               'The hidden sheet _codes must stay in the output, still hidden.'],
        notes=['Judgement call: for source C the rate is recalculated from the two tonnages, the "62.5%" text is not copied.'],
        feat='d_month d_text u_mass u_vol p_pct calc k_cat extra',
        diff='stacking 3 sites, kg/lb/t, litres/gallons/m3, calculated rate, hidden sheet, site only in title (C)')


def case_03():
    rng = random.Random(103)
    goods = [('73181500', 'Steel bolts M8 to M16, galvanised', 'TR'), ('73181600', 'Steel nuts M8 to M16', 'TR'),
             ('73182200', 'Steel washers', 'TR'), ('72142000', 'Reinforcing bar 12 mm', 'TR'),
             ('73089098', 'Steel brackets, welded', 'TR'), ('76042100', 'Aluminium hollow profiles', 'IN'),
             ('73181500', 'Steel bolts M20, black', 'TR'), ('72142000', 'Reinforcing bar 16 mm', 'TR'),
             ('76042100', 'Aluminium hollow profiles, anodised', 'IN'), ('73182200', 'Steel spring washers', 'TR')]
    rows = []
    for i, (code, desc, cc) in enumerate(goods):
        q = 1 if i < 5 else 2
        kg = rng.randrange(4000, 60000, 50)
        s1 = int(kg * rng.uniform(1.4, 2.1))
        s2 = int(kg * rng.uniform(0.2, 0.5))
        kwh = int(s2 / 0.45)
        r = dict(code=code, desc=desc, origin=cc, mass=kg / 1000.0, direct=round(s1 / 1000.0, 3),
                 indirect=round(s2 / 1000.0, 3), mwh=round(kwh / 1000.0, 3),
                 start=D(2025, 3 * q - 2, 1), end=D(2025, 3, 31) if q == 1 else D(2025, 6, 30),
                 _kg=kg, _s1=s1, _s2=s2, _kwh=kwh, _q=q, _po='VM-PO-%d' % (88120 + i * 7))
        r['spec'] = round((r['direct'] + r['indirect']) / r['mass'], 3)
        rows.append(r)
    g = ['Goods', 'Quantity', 'Embedded emissions', 'Energy', 'Reporting period']
    t = Target(
        [TC('code', 'Commodity code', '@', 13, group=g[0]), TC('desc', 'Goods description', width=34, group=g[0]),
         TC('origin', 'Country of origin', width=10, group=g[0]), TC('inst', 'Installation ID', '@', 14, group=g[0]),
         TC('mass', 'Net mass (t)', '#,##0.000', 12, group=g[1]),
         TC('direct', 'Direct (tCO2e)', '#,##0.000', 12, group=g[2]),
         TC('indirect', 'Indirect (tCO2e)', '#,##0.000', 12, group=g[2]),
         TC('spec', 'Specific (tCO2e per t)', '0.000', 12, group=g[2]),
         TC('mwh', 'Electricity used (MWh)', '#,##0.000', 13, group=g[3]),
         TC('start', 'Start date', 'dd/mm/yyyy', 12, group=g[4]), TC('end', 'End date', 'dd/mm/yyyy', 12, group=g[4])],
        sheet='Emissions', header_row=2, color='F8CBAD',
        instructions=['Instructions', 'Invented template for a carbon-border style declaration. It does not follow any official form.',
                      'Country of origin: ISO 3166 alpha-2. Installation ID is required and is assigned by the importer.',
                      'Specific emissions = (direct + indirect) / net mass, three decimals.'])
    a = X('source_a_demirkaya_shipments.xlsx', [
        ('Customer PO', lambda r: r['_po']), ('Product', lambda r: r['desc']), ('HS code', lambda r: r['code'], '@'),
        ('Origin', lambda r: CTRY[r['origin']][1]), ('Shipped (kg)', lambda r: r['_kg'], '#,##0'),
        ('Scope 1 (kg CO2e)', lambda r: r['_s1'], '#,##0'), ('Scope 2 (kg CO2e)', lambda r: r['_s2'], '#,##0'),
        ('Electricity (kWh)', lambda r: r['_kwh'], '#,##0'), ('Quarter', lambda r: 'Q%d 2025' % r['_q']),
        ('Furnace line', lambda r: 'Line %d' % (1 + r['_kg'] % 3))], sheet='Shipments')
    b = X('source_b_demirkaya_emissions.csv', [
        ('cn_code', lambda r: r['code']), ('description', lambda r: r['desc']),
        ('origin_iso3', lambda r: CTRY[r['origin']][0]), ('net_mass_t', lambda r: r['mass']),
        ('direct_tco2e', lambda r: r['direct']), ('indirect_tco2e', lambda r: r['indirect']),
        ('electricity_gj', lambda r: round(r['mwh'] * 3.6, 3)),
        ('period_from', lambda r: r['start'].strftime('%d.%m.%Y')),
        ('period_to', lambda r: r['end'].strftime('%d.%m.%Y'))], delim=';')
    return dict(
        no=3, slug='carbon-border-emissions', title='Carbon-border style emissions declaration',
        receiver='Vltava Metals Trading', sender='Demirkaya Fasteners',
        target_name='target_vltava_embedded_emissions.xlsx', target=t, rows=rows, sources=[a, b],
        scenario='Importer Vltava Metals Trading needs embedded emissions per product from supplier Demirkaya '
                 'Fasteners. The template is invented and has a two-row header: merged group names on row 1, '
                 'column names on row 2.',
        src_desc=['A (xlsx): kg and kWh, country as English name, period as "Q1 2025".',
                  'B (csv, semicolon, decimal comma): tonnes, electricity in GJ, country as alpha-3, dates as dd.mm.yyyy text.'],
        mapping=[('Commodity code', 'HS code', 'copy as text'), ('Goods description', 'Product', 'copy'),
                 ('Country of origin', 'Origin', 'country name to alpha-2 (Turkey = TR, India = IN)'),
                 ('Installation ID', '(not in source)', 'leave empty'), ('Net mass (t)', 'Shipped (kg)', '/ 1000'),
                 ('Direct (tCO2e)', 'Scope 1 (kg CO2e)', '/ 1000'), ('Indirect (tCO2e)', 'Scope 2 (kg CO2e)', '/ 1000'),
                 ('Specific (tCO2e per t)', 'Scope 1, Scope 2, Shipped', 'calculated: (direct + indirect) / mass, 3 decimals'),
                 ('Electricity used (MWh)', 'Electricity (kWh)', '/ 1000'),
                 ('Start date, End date', 'Quarter', '"Q1 2025" to 01/01/2025 and 31/03/2025')],
        traps=['The real column names are on row 2; row 1 holds merged group labels.',
               'One source column (Quarter) fills two target columns.',
               'Source B gives GJ: MWh = GJ / 3.6.'],
        notes=['Required column not in any source: Installation ID. The expected file leaves it empty; a tool should flag it.'],
        feat='d_dmy d_text u_mass u_energy k_country calc missing extra',
        diff='two-row merged header, kg to t, kWh/GJ to MWh, calculated specific emissions, quarter to two dates, required column missing')


def case_04():
    rng = random.Random(104)
    stems = ['Brenner', 'Haldorf', 'Wessling', 'Tarnow', 'Ostkamp', 'Velden', 'Rijkers', 'Moorland', 'Lindhout',
             'Steenbeek', 'Kollwitz', 'Draaijer', 'Meerhof', 'Zandberg']
    sect = {'DE': ['Verpackung', 'Logistik', 'Metallbau', 'Druck', 'Kunststoffe'],
            'NL': ['Verpakkingen', 'Transport', 'Metaal', 'Drukwerk', 'Kunststoffen'],
            'BE': ['Verpakkingen', 'Transport', 'Metaal', 'Drukwerk', 'Kunststoffen']}
    form = {'DE': 'GmbH', 'NL': 'BV', 'BE': 'NV'}
    rows = []
    for i, stem in enumerate(stems):
        cc = ['DE', 'NL', 'DE', 'BE', 'NL', 'DE', 'NL'][i % 7]
        ad, ph = address(rng, cc), phone(rng, cc)
        fn, ln = rng.choice(FIRST), rng.choice(LAST)
        s = rng.choice(sect[cc])
        dom = '%s-%s.example' % (slug(stem), slug(s))
        iban = fake_iban(rng, cc)
        rows.append(dict(
            name='%s %s %s' % (stem, s, form[cc]), form=form[cc], street=ad['street'], no=ad['no'], pc=ad['pc'],
            city=ad['city'], country=cc, vat='%s999%06d' % (cc, rng.randint(0, 999999)), iban=iban, first=fn,
            last=ln, email=email(fn, ln, dom), phone=ph['e164'], terms=rng.choice([14, 30, 30, 45, 60]),
            iso='Yes' if rng.random() < 0.6 else 'No', date=D(2025, rng.randint(1, 6), rng.randint(1, 28)),
            _nat=ph['nat'], _intl=ph['intl'], _mail='%s.%s@%s' % (fn, ln.replace(' ', ''), dom.title()),
            _kred='%06d' % (70000 + i * 13)))
    t = Target(
        [TC('name', 'Supplier name', width=30), TC('form', 'Legal form', width=10, dv='Legal form'),
         TC('street', 'Street', width=18), TC('no', 'House number', '@', 9), TC('pc', 'Postcode', '@', 10),
         TC('city', 'City', width=14), TC('country', 'Country', width=9), TC('vat', 'VAT number', '@', 15),
         TC('iban', 'IBAN', '@', 24), TC('first', 'Contact first name', width=13), TC('last', 'Contact last name', width=16),
         TC('email', 'Email', width=38), TC('phone', 'Phone', '@', 16), TC('terms', 'Payment terms (days)', '0', 10),
         TC('iso', 'ISO 9001 certified', width=10, dv='Yes or No'), TC('date', 'Onboarding date', 'yyyy-mm-dd', 12)],
        sheet='Suppliers', color='FFE699', instr_first=True, lists={'Legal form': ['BV', 'GmbH', 'NV', 'Ltd', 'Other'], 'Yes or No': YES},
        instructions=['Supplier onboarding form: instructions', 'Country: ISO 3166 alpha-2 code.',
                      'IBAN: upper case, no spaces. Email: lower case.',
                      'Phone: international format without spaces, for example +31205550100.',
                      'Postcode and house number are text cells; keep leading zeros.'])
    de_yes = {'Yes': 'Ja', 'No': 'Nein'}
    a = X('source_a_lieferantenstamm.xlsx', [
        ('Kreditorennr', lambda r: r['_kred'], '@'), ('Lieferant', lambda r: r['name']), ('Rechtsform', lambda r: r['form']),
        ('Anschrift', lambda r: '%s %s, %s %s' % (r['street'], r['no'], r['pc'], r['city'])),
        ('Land', lambda r: CTRY[r['country']][3]), ('USt-IdNr', lambda r: r['vat']), ('IBAN', lambda r: spaced(r['iban'])),
        ('Ansprechpartner', lambda r: '%s, %s' % (r['last'], r['first'])), ('E-Mail', lambda r: r['_mail']),
        ('Telefon', lambda r: r['_nat']), ('Zahlungsziel', lambda r: '%d Tage netto' % r['terms']),
        ('ISO 9001', lambda r: de_yes[r['iso']]), ('Angelegt am', lambda r: r['date'].strftime('%d.%m.%Y')),
        ('Sachbearbeiter', lambda r: 'M. Hoffmann')], sheet='Lieferanten')
    b = X('source_b_vendor_master.csv', [
        ('name', lambda r: r['name']), ('legal_form', lambda r: r['form']), ('street', lambda r: r['street']),
        ('house_no', lambda r: r['no']), ('zip', lambda r: r['pc']), ('city', lambda r: r['city']),
        ('country_iso3', lambda r: CTRY[r['country']][0]), ('vat', lambda r: r['vat']), ('iban', lambda r: r['iban'].lower()),
        ('contact_first', lambda r: r['first']), ('contact_last', lambda r: r['last']), ('email', lambda r: r['email']),
        ('phone', lambda r: r['_intl']), ('terms_days', lambda r: r['terms']), ('iso9001', lambda r: r['iso'] == 'Yes'),
        ('created', lambda r: r['date'].strftime('%m/%d/%Y'))])
    return dict(
        no=4, slug='supplier-onboarding', title='Supplier onboarding form', receiver='Corvane Buying Group',
        sender='a member company (German ERP export)', target_name='target_corvane_supplier_onboarding.xlsx',
        target=t, rows=rows, sources=[a, b],
        scenario='Corvane Buying Group wants the supplier master data of a new member in its onboarding form. '
                 'The form has an Instructions sheet in front and dropdowns fed from a Lists sheet.',
        src_desc=['A (xlsx, German headers): address in one field, contact as "Last, First", national phone numbers, '
                  'IBAN with spaces, dates as dd.mm.yyyy text.',
                  'B (csv, comma): split fields, alpha-3 country, lower-case IBAN, TRUE/FALSE, dates as mm/dd/yyyy text.'],
        mapping=[('Supplier name, Legal form, VAT number', 'Lieferant, Rechtsform, USt-IdNr', 'copy'),
                 ('Street, House number, Postcode, City', 'Anschrift', 'split "Street No, Postcode City"'),
                 ('Country', 'Land', 'German name to alpha-2 (Deutschland = DE, Niederlande = NL, Belgien = BE)'),
                 ('IBAN', 'IBAN', 'remove spaces'),
                 ('Contact first name, Contact last name', 'Ansprechpartner', 'split "Last, First"'),
                 ('Email', 'E-Mail', 'lower case'),
                 ('Phone', 'Telefon', 'national to international using the country: "0351 555 0142" to +493515550142'),
                 ('Payment terms (days)', 'Zahlungsziel', 'number from "30 Tage netto"'),
                 ('ISO 9001 certified', 'ISO 9001', 'Ja = Yes, Nein = No'),
                 ('Onboarding date', 'Angelegt am', 'text dd.mm.yyyy to date')],
        traps=['German postcodes such as 01067 lose the leading zero if treated as numbers.',
               'House numbers can have a letter (12a); last names can have several words (van der Linden).',
               'The phone conversion needs the country of the row; the leading 0 is dropped.',
               'Kreditorennr and Sachbearbeiter are not asked for.'],
        notes=['IBANs and VAT numbers are fake on purpose (check digits 00, bank code FAKE, VAT numbers starting with 999).'],
        feat='d_iso d_text x_phone x_iban x_case x_zero s_name s_addr k_country k_bool k_cat l_de extra',
        diff='address split, name split, phone to international, IBAN, country codes, Ja/Nein, German headers, Instructions sheet')


def case_05():
    rng = random.Random(105)
    cats = {'Cookware': 'Cookware', 'Knives': 'Knives and cutlery', 'Utensils': 'Kitchen utensils',
            'Bakeware': 'Bakeware', 'Textiles': 'Kitchen textiles', 'Storage': 'Food storage'}
    items = [('Frying pan 24 cm', 'Cookware'), ('Frying pan 28 cm', 'Cookware'), ('Saucepan 16 cm', 'Cookware'),
             ('Saucepan 20 cm', 'Cookware'), ('Stockpot 5 l', 'Cookware'), ('Chef knife 20 cm', 'Knives'),
             ('Bread knife 21 cm', 'Knives'), ('Paring knife 9 cm', 'Knives'), ('Cutting board bamboo', 'Utensils'),
             ('Whisk stainless steel', 'Utensils'), ('Spatula silicone', 'Utensils'), ('Measuring jug 1 l', 'Utensils'),
             ('Mixing bowl 3 l', 'Bakeware'), ('Baking tray 40 cm', 'Bakeware'), ('Cake tin 26 cm', 'Bakeware'),
             ('Oven glove pair', 'Textiles'), ('Tea towel set of 3', 'Textiles'), ('Storage jar 1 l', 'Storage')]
    rows = []
    for i, (name, grp) in enumerate(items):
        g = rng.randrange(80, 2400, 10)
        mm = (rng.randrange(120, 480, 5), rng.randrange(60, 300, 5), rng.randrange(20, 160, 5))
        cc = rng.choice(['CN', 'DE', 'PT', 'TR', 'IN'])
        rows.append(dict(
            gtin=ean13(4410000 + i * 37), art='%06d' % (4500 + i * 12), name=name,
            brand='Pirelund Pro' if grp in ('Cookware', 'Knives') else 'Pirelund', cat=cats[grp], g=g,
            l=mm[0] / 10.0, w=mm[1] / 10.0, h=mm[2] / 10.0, pack=rng.choice([4, 6, 6, 12, 24]), origin=cc,
            launch=D(2025, rng.randint(2, 9), rng.choice([1, 15])), rrp=rng.choice([4.95, 7.5, 9.95, 12.95, 19.95, 24.95, 34.5, 49.95]),
            _grp=grp, _mm=mm))
    t = Target(
        [TC('gtin', 'GTIN', '@', 16), TC('art', 'Supplier article no.', '@', 12), TC('name', 'Product name', width=26),
         TC('brand', 'Brand', width=13), TC('cat', 'Category', width=20, dv='Category'), TC('g', 'Net weight (g)', '#,##0', 10),
         TC('l', 'Length (cm)', '0.0', 9), TC('w', 'Width (cm)', '0.0', 9), TC('h', 'Height (cm)', '0.0', 9),
         TC('pack', 'Units per case', '0', 9), TC('origin', 'Country of origin', width=10),
         TC('launch', 'Launch date', 'dd/mm/yyyy', 12), TC('rrp', 'RRP (EUR)', '€ #,##0.00', 11)],
        sheet='Product data', header_row=5, color='D9E1F2',
        title=['Hollin & Marsh Department Stores', 'New product data sheet, version 3.1',
               'Supplier: fill in one row per consumer unit. Grey sheets are for internal use.'],
        lists={'Category': list(cats.values())},
        hidden={'name': '_validation', 'rows': [['Group code', 'Category']] + [[k[:4].upper(), v] for k, v in cats.items()]})
    a = X('source_a_pirelund_item_master.xlsx', [
        ('EAN', lambda r: int(r['gtin'])), ('Item', lambda r: r['art'], '@'), ('Description', lambda r: r['name']),
        ('Brand', lambda r: r['brand']), ('Product group', lambda r: r['_grp']), ('Weight (kg)', lambda r: r['g'] / 1000.0, '0.000'),
        ('Dimensions LxWxH (mm)', lambda r: '%dx%dx%d' % r['_mm']), ('Case qty', lambda r: r['pack']),
        ('Made in', lambda r: CTRY[r['origin']][1]), ('Launch', lambda r: r['launch'], 'd-mmm-yy'),
        ('RRP', lambda r: r['rrp'], '0.00'), ('Purchase price', lambda r: round(r['rrp'] * 0.42, 2), '0.00'),
        ('Buyer', lambda r: 'K. Lindqvist')], sheet='Items')
    b = X('source_b_pirelund_webshop_export.csv', [
        ('gtin', lambda r: r['gtin']), ('sku', lambda r: r['art']), ('title', lambda r: '%s %s' % (r['brand'], r['name'])),
        ('category', lambda r: r['cat'].upper()), ('weight_lb', lambda r: round(r['g'] / 453.59237, 3)),
        ('length_in', lambda r: round(r['l'] / 2.54, 2)), ('width_in', lambda r: round(r['w'] / 2.54, 2)),
        ('height_in', lambda r: round(r['h'] / 2.54, 2)), ('case_pack', lambda r: r['pack']),
        ('origin', lambda r: r['origin']), ('launch', lambda r: r['launch'].strftime('%d.%m.%Y')),
        ('price', lambda r: '€ ' + dc(r['rrp']))], delim=';')
    return dict(
        no=5, slug='retailer-product-data', title='Retailer product data sheet',
        receiver='Hollin & Marsh Department Stores', sender='Pirelund Kitchenware',
        target_name='target_hollin_marsh_product_data.xlsx', target=t, rows=rows, sources=[a, b],
        scenario='Hollin & Marsh Department Stores requires new products in its product data sheet. Title block on '
                 'rows 1 to 3, header on row 5, a Category dropdown and a hidden sheet with group codes.',
        src_desc=['A (xlsx, item master): EAN stored as a number, weight in kg, dimensions in one text field in mm, '
                  'country as name.',
                  'B (csv, semicolon, decimal comma): pounds and inches, price as "€ 24,95" text, brand merged into the title.'],
        mapping=[('GTIN', 'EAN', 'number to 13-digit text'), ('Supplier article no.', 'Item', 'copy as text (leading zeros)'),
                 ('Product name, Brand, Units per case', 'Description, Brand, Case qty', 'copy'),
                 ('Category', 'Product group', 'Cookware = Cookware, Knives = Knives and cutlery, Utensils = Kitchen '
                  'utensils, Bakeware = Bakeware, Textiles = Kitchen textiles, Storage = Food storage'),
                 ('Net weight (g)', 'Weight (kg)', 'x 1000'),
                 ('Length, Width, Height (cm)', 'Dimensions LxWxH (mm)', 'split on "x", / 10'),
                 ('Country of origin', 'Made in', 'country name to alpha-2'),
                 ('Launch date', 'Launch', 'copy date; target format dd/mm/yyyy'), ('RRP (EUR)', 'RRP', 'copy')],
        traps=['A 13-digit EAN stored as a number shows as 2.00004E+12; it must be written as text with all digits.',
               'Article numbers such as 004500 must keep their leading zeros.',
               'Category values must be exactly those of the dropdown list.',
               'The hidden sheet _validation must stay hidden; Purchase price and Buyer must not be copied.'],
        feat='d_dmy d_text x_ean x_zero u_mass u_len c_eur c_text k_country k_cat extra',
        diff='title block, hidden sheet, EAN as number, kg/lb to g, mm/inch to cm, split dimensions, category mapping')


def case_06():
    rng = random.Random(106)
    types = [('Front light', 'Lights'), ('Rear light', 'Lights'), ('Cable lock', 'Locks'), ('Chain lock', 'Locks'),
             ('Saddle bag', 'Bags'), ('Pannier', 'Bags'), ('Bottle cage', 'Accessories'), ('Bell', 'Accessories'),
             ('Mini pump', 'Tools'), ('Multitool', 'Tools')]
    rows = []
    for i, (typ, cat) in enumerate(types):
        for j, var in enumerate(['Basic', 'Plus', 'Pro']):
            n = 1001 + i * 3 + j
            price = rng.choice([6.95, 9.95, 12.5, 14.95, 19.95, 24.95, 29.5, 39.95, 54.95])
            g = rng.randrange(40, 1400, 5)
            active = rng.random() < 0.85
            brand = rng.choice(['Veloria', 'Korbin', 'Fietshoek'])
            rows.append(dict(
                sku='FH-%d' % n, ean=ean13(7730000 + n * 11), title='%s %s %s' % (brand, typ, var), brand=brand,
                category=cat, price_eur='%.2f' % price, vat_rate='21', stock_qty=str(rng.randint(0, 240)),
                active='TRUE' if active else 'FALSE', weight_g=str(g),
                image_url='https://img.fietshoek.example/fh-%d.jpg' % n, _p=price, _g=g, _a=active))
    t = Target([TC(k, k) for k in ['sku', 'ean', 'title', 'brand', 'category', 'price_eur', 'vat_rate', 'stock_qty',
                                   'active', 'weight_g', 'image_url']], kind='csv')
    a = X('source_a_fietshoek_webshop_products.xlsx', [
        ('Product code', lambda r: r['sku'].lower()), ('Barcode', lambda r: int(r['ean'])), ('Name', lambda r: r['title']),
        ('Brand', lambda r: r['brand']), ('Category', lambda r: r['category']),
        ('Price incl. VAT', lambda r: r['_p'], '€ #,##0.00'), ('VAT', lambda r: 0.21, '0%'),
        ('In stock', lambda r: int(r['stock_qty'])), ('Published', lambda r: 'Yes' if r['_a'] else 'No'),
        ('Weight (kg)', lambda r: r['_g'] / 1000.0, '0.000'), ('Image', lambda r: r['image_url']),
        ('Cost price', lambda r: round(r['_p'] * 0.48, 2), '€ #,##0.00'), ('Supplier', lambda r: 'Tramontane Import')],
        sheet='Products')
    b = X('source_b_fietshoek_till_export.csv', [
        ('item', lambda r: r['sku']), ('ean', lambda r: r['ean']), ('description', lambda r: r['title'].upper()),
        ('brand', lambda r: r['brand']), ('group', lambda r: r['category']), ('price', lambda r: '€ ' + dc(r['_p'])),
        ('vat', lambda r: '21%'), ('stock', lambda r: int(r['stock_qty'])), ('active', lambda r: 'J' if r['_a'] else 'N'),
        ('weight_g', lambda r: r['_g']), ('image', lambda r: r['image_url'])], delim=';')
    return dict(
        no=6, slug='marketplace-bulk-upload', title='Marketplace bulk product upload', receiver='Kopla Marketplace (invented)',
        sender='Fietshoek Outdoor', target_name='target_kopla_bulk_upload.csv', target=t, rows=rows, sources=[a, b],
        scenario='Bike shop Fietshoek Outdoor wants to list 30 products on the invented Kopla Marketplace. The '
                 'target is a comma-separated CSV with a fixed header row; all values are plain text.',
        src_desc=['A (xlsx, webshop export): lower-case product codes, barcode as a number, price with a € cell '
                  'format, VAT as 0.21 shown as 21%, weight in kg, Yes/No.',
                  'B (csv, semicolon, decimal comma): price as "€ 24,95" text, VAT as "21%" text, J/N, upper-case descriptions.'],
        mapping=[('sku', 'Product code', 'upper case (fh-1001 to FH-1001)'), ('ean', 'Barcode', '13 digits as text'),
                 ('title, brand, category, image_url', 'Name, Brand, Category, Image', 'copy'),
                 ('price_eur', 'Price incl. VAT', 'decimal point, 2 decimals, no symbol (24.95)'),
                 ('vat_rate', 'VAT', '0.21 to 21 (whole number)'), ('stock_qty', 'In stock', 'copy'),
                 ('active', 'Published', 'Yes = TRUE, No = FALSE'), ('weight_g', 'Weight (kg)', 'x 1000, whole number')],
        traps=['The cell shows "€ 24,95" or "21%" but the stored values are 24.95 and 0.21.',
               'The barcode must not become 2.00009E+12 in the CSV.',
               'Cost price and Supplier are confidential and must not end up in the upload.',
               'CSV has no cell formats: every format rule has to be applied in the text itself.'],
        feat='x_ean x_case c_eur c_text p_pct k_bool u_mass extra',
        diff='CSV target, upper-case SKU, EAN, price and VAT text rules, Yes/No and J/N to TRUE/FALSE, kg to g')


def case_07():
    rng = random.Random(107)
    items = [('Olive oil extra virgin 500 ml', 6, 0), ('Balsamic vinegar 250 ml', 6, 0), ('Sea salt flakes 250 g', 12, 0),
             ('Black pepper mill 50 g', 12, 0), ('Tomato passata 690 g', 12, 0), ('Pesto genovese 190 g', 12, 0),
             ('Artichoke hearts 280 g', 6, 0), ('Dried porcini 40 g', 10, 0), ('Arborio rice 1 kg', 10, 0),
             ('Tagliatelle egg pasta 500 g', 12, 0), ('Amaretti biscuits 200 g', 8, 20), ('Dark chocolate 70% 100 g', 24, 20),
             ('Gift hamper small', 4, 20), ('Wooden gift box', 6, 20), ('Linen tote bag', 20, 20), ('Honey acacia 350 g', 6, 0)]
    rows = []
    for i, (desc, pack, vat) in enumerate(items):
        unit = rng.randrange(95, 1450, 5) / 100.0
        moq = rng.choice([1, 2, 2, 5])
        rows.append(dict(code='CF-%04d' % (101 + i * 3), desc=desc, pack=pack, price=round(unit * pack, 2), cur='GBP',
                         vat=vat / 100.0, vfrom=D(2025, 1, 1), vto=D(2025, 12, 31) if i % 5 else D(2025, 6, 30), moq=moq,
                         _unit=unit, _vat=vat))
    t = Target(
        [TC('code', 'Supplier item code', '@', 13), TC('desc', 'Description', width=32), TC('pack', 'Pack size (units per case)', '0', 12),
         TC('price', 'Price per case', '£#,##0.00', 12), TC('cur', 'Currency', width=9, dv='Currency'),
         TC('vat', 'VAT rate', '0%', 9), TC('vfrom', 'Valid from', 'dd/mm/yyyy', 12), TC('vto', 'Valid to', 'dd/mm/yyyy', 12),
         TC('moq', 'Minimum order (cases)', '0', 12)],
        sheet='Price list', color='E2EFDA', lists={'Currency': ['GBP', 'EUR', 'USD']},
        instructions=['Instructions', 'Prices are per case, excluding VAT, in the currency of the Currency column.',
                      'VAT rate is a percentage cell. Dates are date cells.'])
    a = X('source_a_castellane_price_list_2025.xlsx', [
        ('Art. no.', lambda r: r['code']), ('Product', lambda r: r['desc']), ('Unit price', lambda r: '£%.2f' % r['_unit']),
        ('Pcs per box', lambda r: r['pack']), ('VAT %', lambda r: r['_vat']),
        ('Valid from', lambda r: r['vfrom'].strftime('%d-%m-%Y')), ('Valid until', lambda r: r['vto'].strftime('%d-%m-%Y')),
        ('MOQ (pcs)', lambda r: r['moq'] * r['pack']), ('Shelf life (days)', lambda r: 180 + 30 * (r['pack'] % 7)),
        ('Origin', lambda r: 'Italy')], sheet='Prices 2025')
    b = X('source_b_castellane_erp_prices.csv', [
        ('item_code', lambda r: r['code']), ('description', lambda r: r['desc']), ('case_size', lambda r: r['pack']),
        ('case_price', lambda r: '%.2f' % r['price']), ('currency', lambda r: 'GBP'), ('vat', lambda r: '%d%%' % r['_vat']),
        ('valid_from', lambda r: r['vfrom'].isoformat()), ('valid_to', lambda r: r['vto'].isoformat()),
        ('min_cases', lambda r: r['moq'])])
    return dict(
        no=7, slug='wholesale-price-list', title='Price list for a wholesaler', receiver='Dunmore Wholesale Ltd',
        sender='Castellane Fine Foods', target_name='target_dunmore_price_list.xlsx', target=t, rows=rows, sources=[a, b],
        scenario='Wholesaler Dunmore Wholesale Ltd wants the 2025 price list of Castellane Fine Foods per case, '
                 'with a separate currency column. The supplier keeps prices per piece.',
        src_desc=['A (xlsx): price per piece as text with a symbol ("£2.45"), pieces per box, VAT as a plain number '
                  '(20), dates as dd-mm-yyyy text, minimum order in pieces.',
                  'B (csv, comma): price per case as a plain number, currency column, VAT as "20%" text, ISO dates.'],
        mapping=[('Supplier item code', 'Art. no.', 'copy'), ('Description', 'Product', 'copy'),
                 ('Pack size (units per case)', 'Pcs per box', 'copy'),
                 ('Price per case', 'Unit price, Pcs per box', 'strip "£", unit price x pieces per box, 2 decimals'),
                 ('Currency', 'Unit price', 'symbol £ means GBP'), ('VAT rate', 'VAT %', '20 to 0.20 (cell is a %)'),
                 ('Valid from', 'Valid from', 'text dd-mm-yyyy to date'), ('Valid to', 'Valid until', 'text dd-mm-yyyy to date'),
                 ('Minimum order (cases)', 'MOQ (pcs), Pcs per box', 'pieces / pieces per box')],
        traps=['The target price is per case; copying the unit price gives prices that are too low.',
               'The currency is only visible as a symbol inside a text value in source A.',
               'VAT 0 must become 0%, not an empty cell.',
               'Shelf life and Origin are not asked for.'],
        feat='d_dmy d_text c_gbp c_text c_code p_pct u_pack k_cat extra',
        diff='pieces vs cases with pack size, amount as text with symbol, currency code column, % as number, dates as text')


def case_08():
    rng = random.Random(108)
    items = [('LN-2001', 'Bath towel white 70x140', 'PC', 6.8), ('LN-2002', 'Hand towel white 50x100', 'PC', 3.4),
             ('LN-2010', 'Bath mat 50x80', 'PC', 4.15), ('LN-3001', 'Duvet cover double', 'PC', 18.9),
             ('LN-3002', 'Pillowcase 50x75', 'PC', 3.95), ('LN-3105', 'Fitted sheet king', 'PC', 14.5),
             ('LN-4001', 'Bathrobe waffle L', 'PC', 21.0), ('AM-1001', 'Guest soap 20 g, box of 500', 'BX', 62.0),
             ('AM-1002', 'Shampoo 30 ml, box of 300', 'BX', 74.5), ('AM-2001', 'Slippers closed toe, box of 100', 'BX', 55.0),
             ('TB-5001', 'Table linen set 8 covers', 'SET', 48.0), ('TB-5002', 'Napkins white, set of 12', 'SET', 16.2)]
    uom = {'PC': 'EA', 'BX': 'BOX', 'SET': 'SET'}
    rows = []
    for p in range(3):
        po = '45000123%02d' % (11 + p * 4)
        od = D(2025, 3 + p, rng.randint(3, 24))
        site = ['Hotel Altamira Harbour', 'Hotel Altamira Old Town', 'Hotel Altamira Harbour'][p]
        for n, it in enumerate(rng.sample(items, 6 + p)):
            qty = rng.choice([4, 10, 12, 20, 24, 40, 60, 120])
            rows.append(dict(po=po, line=(n + 1) * 10, odate=od, ddate=od + dt.timedelta(days=rng.choice([14, 21, 28])),
                             item=it[0], desc=it[1], qty=qty, unit=uom[it[2]], price=it[3], site=site,
                             notes='Deliver before 10:00' if n == 0 else None, _u=it[2]))
    t = Target(
        [TC('po', 'PO number', '@', 13), TC('line', 'Line', '0', 6), TC('odate', 'Order date', 'dd/mm/yyyy', 12),
         TC('ddate', 'Requested delivery date', 'dd/mm/yyyy', 13), TC('item', 'Item code', '@', 11),
         TC('desc', 'Description', width=32), TC('qty', 'Quantity', '#,##0', 9), TC('unit', 'Unit', width=7, dv='Unit'),
         TC('price', 'Unit price', '$#,##0.00', 11),
         TC('total', 'Line total', '$#,##0.00', 12, formula='=IF(G{r}="","",G{r}*I{r})'),
         TC('site', 'Ship-to site', width=24), TC('notes', 'Notes', width=24)],
        sheet='Order lines', color='FCE4D6', lists={'Unit': ['EA', 'BOX', 'SET']})
    a = X('source_a_altamira_po_export.xlsx', [
        ('PO', lambda r: r['po'], '@'), ('Pos', lambda r: r['line']), ('Created', lambda r: serial(r['odate']), 'General'),
        ('Need by', lambda r: serial(r['ddate']), 'General'), ('Material', lambda r: r['item']),
        ('Short text', lambda r: r['desc']), ('Qty', lambda r: r['qty']), ('UoM', lambda r: r['_u']),
        ('Net price', lambda r: r['price'], '0.00'), ('Net value', lambda r: round(r['qty'] * r['price'], 2), '#,##0.00'),
        ('Deliver to', lambda r: r['site']), ('Item text', lambda r: r['notes']), ('Buyer', lambda r: 'R. Thijssen')],
        sheet='PO lines')
    b = X('source_b_altamira_orders.csv', [
        ('po_number', lambda r: r['po']), ('line_no', lambda r: r['line']), ('order_date', lambda r: r['odate'].strftime('%m/%d/%Y')),
        ('delivery_date', lambda r: r['ddate'].strftime('%m/%d/%Y')), ('sku', lambda r: r['item']),
        ('description', lambda r: r['desc']), ('quantity', lambda r: r['qty']), ('unit', lambda r: r['unit'].lower()),
        ('unit_price', lambda r: '$%.2f' % r['price']), ('ship_to', lambda r: r['site']), ('comment', lambda r: r['notes'])])
    return dict(
        no=8, slug='purchase-order-lines', title='Purchase order lines', receiver='Sandwell Linen Supply',
        sender='Altamira Hotels', target_name='target_sandwell_order_lines.xlsx', target=t, rows=rows, sources=[a, b],
        scenario='Supplier Sandwell Linen Supply accepts orders only in its order line template. Altamira Hotels '
                 'exports purchase order lines from its own system. The Line total column of the template is a formula.',
        src_desc=['A (xlsx, ERP export): dates as Excel serial numbers in General cells (45730), units as PC/BX/SET, '
                  'its own Net value column.',
                  'B (csv, comma): dates as mm/dd/yyyy text, price as "$6.80" text, lower-case units.'],
        mapping=[('PO number', 'PO', 'copy as text'), ('Line', 'Pos', 'copy'),
                 ('Order date', 'Created', 'serial number (days since 1899-12-30) to date'),
                 ('Requested delivery date', 'Need by', 'serial number to date'),
                 ('Item code, Description, Quantity', 'Material, Short text, Qty', 'copy'),
                 ('Unit', 'UoM', 'PC = EA, BX = BOX, SET = SET'), ('Unit price', 'Net price', 'copy'),
                 ('Line total', '(formula in template)', 'do not write; the formula Quantity x Unit price stays'),
                 ('Ship-to site', 'Deliver to', 'copy'), ('Notes', 'Item text', 'copy')],
        traps=['Net value from the source must not overwrite the Line total formula.',
               'A serial number such as 45730 is a date, not a quantity.',
               'Unit codes must match the dropdown (EA, BOX, SET).',
               'The xlsx files are written without cached formula results; open in Excel to see the totals.'],
        feat='d_dmy d_serial d_text c_usd c_text k_cat extra',
        diff='formula column, dates as serial numbers, unit code mapping, USD format, amount as text (B)')


# ---------------------------------------------------------------- cases 09-16


def case_09():
    rng = random.Random(109)
    prods = [('Business cards 500 pcs', 21), ('Flyers A5, 2,500 pcs', 21), ('Posters A2, 100 pcs', 21),
             ('Brochure 16 pages, 1,000 pcs', 21), ('Roll-up banner 85x200', 21), ('Envelopes C5 printed, 1,000 pcs', 21),
             ('Annual report, 250 copies', 9), ('Magazine issue, 4,000 copies', 9), ('Book printing, 300 copies', 9),
             ('Design work, hours', 21), ('Delivery costs', 21)]
    custs = [('%06d' % (101 + i * 7), 'EUR' if i % 9 else ('GBP' if i % 2 else 'USD')) for i in range(40)]
    reps = ['Daan', 'Iris', 'Sven']
    rows, day, inv = [], D(2025, 1, 6), 0
    while len(rows) < 500:
        inv += 1
        day += dt.timedelta(days=rng.choice([0, 0, 1, 1, 2, 3]))
        code, cur = rng.choice(custs)
        rep = rng.choice(reps)
        for _ in range(rng.choice([1, 2, 2, 3, 4])):
            desc, pct = rng.choice(prods)
            pct = 0 if cur != 'EUR' else pct
            net = rng.randrange(2500, 480000, 25)
            vat = (net * pct + 50) // 100
            rows.append(dict(
                invoice_no='INV-2025-%04d' % inv, invoice_date=day.isoformat(),
                due_date=(day + dt.timedelta(days=30)).isoformat(), customer_code=code, description=desc,
                net_amount='%.2f' % (net / 100.0), vat_code={21: 'H21', 9: 'L9', 0: 'Z0'}[pct],
                vat_amount='%.2f' % (vat / 100.0), gross_amount='%.2f' % ((net + vat) / 100.0), currency=cur,
                gl_account={21: '8000', 9: '8010', 0: '8100'}[pct],
                _d=day, _net=net / 100.0, _vat=vat / 100.0, _pct=pct, _rep=rep))
    rows = rows[:500]
    t = Target([TC(k, k) for k in ['invoice_no', 'invoice_date', 'due_date', 'customer_code', 'description', 'net_amount',
                                   'vat_code', 'vat_amount', 'gross_amount', 'currency', 'gl_account']], kind='csv')
    due = lambda r: r['_d'] + dt.timedelta(days=30)
    a = X('source_a_vanessen_invoice_lines.csv', [
        ('Invoice', lambda r: r['invoice_no']), ('Date', lambda r: r['_d'].strftime('%d-%m-%Y')),
        ('Due date', lambda r: due(r).strftime('%d-%m-%Y')), ('Debtor', lambda r: r['customer_code']),
        ('Text', lambda r: r['description']), ('Net', lambda r: eu(r['_net'])), ('VAT %', lambda r: r['_pct']),
        ('VAT', lambda r: eu(r['_vat'])), ('Gross', lambda r: eu(r['_net'] + r['_vat'])), ('Cur', lambda r: r['currency']),
        ('Ledger', lambda r: r['gl_account']), ('Sales rep', lambda r: r['_rep']),
        ('Paid', lambda r: 'J' if r['_d'] < D(2025, 9, 1) else 'N')], delim=';')
    b = X('source_b_vanessen_sales_ledger.xlsx', [
        ('Invoice no', lambda r: r['invoice_no']), ('Customer', lambda r: int(r['customer_code'])),
        ('Invoice date', lambda r: r['_d'], 'dd/mm/yyyy'), ('Due', lambda r: due(r), 'dd/mm/yyyy'),
        ('Description', lambda r: r['description']), ('Currency', lambda r: r['currency']),
        ('Net amount', lambda r: r['_net'], '#,##0.00'), ('VAT rate', lambda r: r['_pct'] / 100.0, '0%'),
        ('VAT amount', lambda r: r['_vat'], '#,##0.00'), ('Total', lambda r: round(r['_net'] + r['_vat'], 2), '#,##0.00'),
        ('GL', lambda r: int(r['gl_account']))], sheet='Sales ledger')
    return dict(
        no=9, slug='invoice-accounting-import', title='Invoice lines into an accounting import',
        receiver='Numera accounting package (invented)', sender='Drukkerij Van Essen',
        target_name='target_numera_invoice_import.csv', target=t, rows=rows, sources=[a, b],
        scenario='Printing company Drukkerij Van Essen moves 500 invoice lines of 2025 into the invented Numera '
                 'accounting package, which imports a comma-separated CSV with fixed column names.',
        src_desc=['A (csv, semicolon, BOM): European text numbers ("1.234,56"), dates as dd-mm-yyyy, VAT as a '
                  'percentage number, extra columns Sales rep and Paid.',
                  'B (xlsx): real dates and numbers, customer code stored as a number (leading zeros lost), VAT rate as 0.21.'],
        mapping=[('invoice_no', 'Invoice', 'copy'), ('invoice_date', 'Date', 'dd-mm-yyyy to yyyy-mm-dd'),
                 ('due_date', 'Due date', 'dd-mm-yyyy to yyyy-mm-dd'), ('customer_code', 'Debtor', 'copy, keep 6 digits'),
                 ('description', 'Text', 'copy (may contain commas, so the CSV field is quoted)'),
                 ('net_amount, vat_amount, gross_amount', 'Net, VAT, Gross', '"1.234,56" to 1234.56'),
                 ('vat_code', 'VAT %', '21 = H21, 9 = L9, 0 = Z0'), ('currency', 'Cur', 'copy'),
                 ('gl_account', 'Ledger', 'copy')],
        traps=['"1.234,56" read with a decimal point becomes 1.234; "2.500,00" becomes 2.5.',
               '03-04-2025 is 3 April, not 4 March.',
               'Descriptions contain commas ("Flyers A5, 2,500 pcs"); the output must quote them.',
               'Customer code 000101 must keep its zeros (source B has 101).'],
        feat='d_text c_eutext c_code p_pct x_zero n500 extra',
        diff='CSV target, 500 rows, European text numbers, dd-mm-yyyy text dates, VAT code mapping, leading zeros')


def case_10():
    rng = random.Random(110)
    own = 'NL00FAKE0123456789'
    kinds = ['Transfer', 'Direct debit', 'Card payment', 'Interest', 'Fee']
    nl = dict(zip(kinds, ['Overschrijving', 'Incasso', 'Betaalautomaat', 'Rente', 'Kosten']))
    code = dict(zip(kinds, ['TRF', 'DD', 'POS', 'INT', 'FEE']))
    stems = ['Belmar', 'Corven', 'Dalhof', 'Fenwick', 'Garstra', 'Halberg', 'Kelmont', 'Lomkamp', 'Marling', 'Norven',
             'Ostberg', 'Pelmar', 'Rinhof', 'Solkamp', 'Tarwick', 'Valmont', 'Wesling', 'Zanberg', 'Brinkhof', 'Eldor']
    parties = [('%s %s' % (s, k), fake_iban(rng, rng.choice(['NL', 'NL', 'DE', 'BE'])))
               for s in stems for k in ('Handel BV', 'Services', 'Vastgoed')]
    shops = ['Bouwmarkt Zuid', 'Tankstation A12', 'Kantoorhal', 'Lunchroom De Brug', 'Parkeergarage Centrum']
    days = sorted(D(2025, 1, 2) + dt.timedelta(days=rng.randint(0, 362)) for _ in range(3000))
    rows, bal = [], 2500000
    for i, d in enumerate(days):
        k = rng.choices(kinds, [55, 20, 20, 1, 4])[0]
        name, iban = rng.choice(parties)
        if k == 'Transfer':
            credit = rng.random() < 0.45
            cents = rng.randrange(4000, 950000 if credit else 600000, 5)
            desc = ('Invoice %d' if credit else 'Payment invoice %d') % rng.randint(20250001, 20259999)
        elif k == 'Direct debit':
            credit, cents = False, rng.randrange(1500, 240000, 5)
            desc = rng.choice(['Lease instalment', 'Insurance premium', 'Energy advance', 'Telecom subscription', 'Rent office'])
        elif k == 'Card payment':
            credit, cents, name, iban = False, rng.randrange(350, 28000), rng.choice(shops), None
            desc = 'Card 0412 terminal %05d' % rng.randint(1, 99999)
        elif k == 'Interest':
            credit, cents, name, iban, desc = True, rng.randrange(100, 4000), None, None, 'Credit interest'
        else:
            credit, cents, name, iban, desc = False, rng.choice([495, 995, 1250]), None, None, 'Account fee'
        bal += cents if credit else -cents
        rows.append(dict(bdate=d, vdate=d + dt.timedelta(days=1 if k == 'Direct debit' else 0), acct=own, cname=name,
                         ciban=iban, desc=desc, amount=(cents if credit else -cents) / 100.0, cur='EUR', kind=k,
                         ref='TRX%08d' % (41000 + i), _c=cents / 100.0, _cr=credit, _bal=bal / 100.0))
    t = Target(
        [TC('bdate', 'Booking date', 'yyyy-mm-dd', 12), TC('vdate', 'Value date', 'yyyy-mm-dd', 12),
         TC('acct', 'Account IBAN', '@', 22), TC('cname', 'Counterparty name', width=26),
         TC('ciban', 'Counterparty IBAN', '@', 22), TC('desc', 'Description', width=30),
         TC('amount', 'Amount', '#,##0.00;[Red]-#,##0.00', 13), TC('cur', 'Currency', width=9),
         TC('kind', 'Transaction type', width=15, dv='Transaction type'), TC('ref', 'Reference', '@', 14)],
        sheet='Bank transactions', color='D0CECE', lists={'Transaction type': kinds})
    a = X('source_a_bank_export_2025.csv', [
        ('Boekdatum', lambda r: r['bdate'].strftime('%Y%m%d')), ('Valutadatum', lambda r: r['vdate'].strftime('%Y%m%d')),
        ('Rekening', lambda r: r['acct']), ('Tegenrekening', lambda r: r['ciban']), ('Naam tegenpartij', lambda r: r['cname']),
        ('Omschrijving', lambda r: r['desc']), ('Bedrag', lambda r: dc(r['_c'])), ('Af Bij', lambda r: 'Bij' if r['_cr'] else 'Af'),
        ('Munt', lambda r: 'EUR'), ('Mutatiesoort', lambda r: nl[r['kind']]), ('Kenmerk', lambda r: r['ref']),
        ('Saldo na mutatie', lambda r: dc(r['_bal']))], delim=';')
    b = X('source_b_bank_statement_2025.xlsx', [
        ('Date', lambda r: r['bdate'], 'dd-mm-yyyy'), ('Value date', lambda r: r['vdate'], 'dd-mm-yyyy'),
        ('Own account', lambda r: spaced(r['acct'])), ('Counterparty', lambda r: r['cname']),
        ('Counterparty account', lambda r: spaced(r['ciban']) if r['ciban'] else None), ('Details', lambda r: r['desc']),
        ('Debit', lambda r: None if r['_cr'] else r['_c'], '#,##0.00'), ('Credit', lambda r: r['_c'] if r['_cr'] else None, '#,##0.00'),
        ('Ccy', lambda r: 'EUR'), ('Code', lambda r: code[r['kind']]), ('Ref', lambda r: r['ref']),
        ('Balance', lambda r: r['_bal'], '#,##0.00')], sheet='Statement')
    return dict(
        no=10, slug='bank-transactions-bookkeeping', title='Bank transactions into bookkeeping',
        receiver='Fennick Books bookkeeping import (invented)', sender='a small company with one bank account',
        target_name='target_fennick_bank_import.xlsx', target=t, rows=rows, sources=[a, b],
        scenario='A company loads its 2025 bank transactions (3,000 rows) into the import template of the invented '
                 'bookkeeping package Fennick Books. The target wants one signed amount per row.',
        src_desc=['A (csv, semicolon, Dutch headers, bank download): dates as yyyymmdd text, positive amount with '
                  'decimal comma plus an Af/Bij column, Dutch transaction types, running balance.',
                  'B (xlsx, statement): real dates, separate Debit and Credit columns, IBANs with spaces, type codes.'],
        mapping=[('Booking date', 'Boekdatum', 'text yyyymmdd to date'), ('Value date', 'Valutadatum', 'text yyyymmdd to date'),
                 ('Account IBAN', 'Rekening', 'copy'), ('Counterparty name', 'Naam tegenpartij', 'copy'),
                 ('Counterparty IBAN', 'Tegenrekening', 'copy (empty for card, interest, fee)'),
                 ('Description', 'Omschrijving', 'copy'),
                 ('Amount', 'Bedrag, Af Bij', 'decimal comma to number; Af = negative, Bij = positive'),
                 ('Currency', 'Munt', 'copy'),
                 ('Transaction type', 'Mutatiesoort', 'Overschrijving = Transfer, Incasso = Direct debit, '
                  'Betaalautomaat = Card payment, Rente = Interest, Kosten = Fee'),
                 ('Reference', 'Kenmerk', 'copy')],
        traps=['20250307 is a date, not the number twenty million.',
               'The sign is in a separate column; ignoring it makes every payment a receipt.',
               'Saldo na mutatie is not asked for.',
               'Volume: 3,000 rows; the template only has 100 pre-formatted rows.'],
        notes=['All IBANs are fake on purpose (check digits 00, bank code FAKE).'],
        feat='d_iso d_text x_iban c_code k_cat l_nl n3000 extra',
        diff='3,000 rows, yyyymmdd text dates, decimal comma, debit/credit to signed amount, Dutch type names, IBAN')


def case_11():
    rng = random.Random(111)
    teams = {'a': ('Team Noord', '4100', D(2025, 3, 10)), 'b': ('Team Zuid', '4200', D(2025, 3, 10)),
             'c': ('Team Oost', '4300', D(2025, 3, 17))}
    rows, emp = [], 412
    for part in 'abc':
        team, cc, monday = teams[part]
        for _ in range(4):
            emp += rng.randint(1, 9)
            name = '%s %s' % (rng.choice(FIRST), rng.choice(LAST))
            for dno in range(5):
                sm = rng.choice([360, 420, 450, 480, 510])
                gross = rng.choice([270, 360, 510, 510, 510, 540, 570])
                br = 0 if gross < 360 else (45 if gross > 540 else 30)
                st, en = dt.time(sm // 60, sm % 60), dt.time((sm + gross) // 60, (sm + gross) % 60)
                d = monday + dt.timedelta(days=dno)
                rows.append(dict(_part=part, emp='%05d' % emp, name=name, date=d, week=isoweek(d), start=st, end=en,
                                 brk=br, hours=(gross - br) / 1440.0, htype='Overtime' if gross - br > 480 else 'Normal',
                                 cc=cc, _min=gross - br, _team=team))
    t = Target(
        [TC('emp', 'Employee no.', '@', 12), TC('name', 'Employee name', width=24), TC('date', 'Work date', 'dd/mm/yyyy', 12),
         TC('week', 'ISO week', '@', 10), TC('start', 'Start time', 'hh:mm', 9), TC('end', 'End time', 'hh:mm', 9),
         TC('brk', 'Break (min)', '0', 8), TC('hours', 'Hours worked', '[h]:mm', 9),
         TC('htype', 'Hour type', width=11, dv='Hour type'), TC('cc', 'Cost centre', '@', 10)],
        sheet='Timesheet lines', color='DDEBF7', lists={'Hour type': ['Normal', 'Overtime', 'Night']},
        instructions=['Instructions', 'One row per employee per day. Start and End are time cells (hh:mm).',
                      'Hours worked is a duration cell ([h]:mm) = End minus Start minus Break.',
                      'ISO week is text in the form 2025-W11. Employee number has 5 digits with leading zeros.'])
    a = X('source_a_groenveld_team_noord_wk11.xlsx', [
        ('Emp', lambda r: r['emp'], '@'), ('Name', lambda r: r['name']), ('Date', lambda r: r['date'], 'dd-mm-yy'),
        ('In', lambda r: r['start'], 'hh:mm'), ('Out', lambda r: r['end'], 'hh:mm'), ('Break min', lambda r: r['brk']),
        ('Type', lambda r: r['htype']), ('CC', lambda r: r['cc'], '@'), ('Approved by', lambda r: 'T. Smits')],
        sheet='Week 11')
    b = X('source_b_groenveld_team_zuid_wk11.csv', [
        ('emp_id', lambda r: r['emp']), ('name', lambda r: r['name']), ('date', lambda r: r['date'].isoformat()),
        ('start', lambda r: ampm(r['start'])), ('end', lambda r: ampm(r['end'])),
        ('break', lambda r: '0:%02d' % r['brk']), ('hours', lambda r: '%.2f' % (r['_min'] / 60.0)),
        ('type', lambda r: r['htype'][0]), ('cost_centre', lambda r: r['cc'])])
    c = X('source_c_groenveld_team_oost_wk12.xlsx', [
        ('Week', lambda r: r['week']), ('Day', lambda r: DAYS[r['date'].weekday()]), ('Employee no', lambda r: int(r['emp'])),
        ('Name', lambda r: r['name']), ('Start', lambda r: r['start'], 'hh:mm:ss'), ('Finish', lambda r: r['end'], 'hh:mm:ss'),
        ('Break (h)', lambda r: r['brk'] / 60.0, '0.00'), ('Duration', lambda r: r['hours'], '[h]:mm'),
        ('Type', lambda r: r['htype']), ('Cost centre', lambda r: int(r['cc']))], sheet='Team Oost')
    return dict(
        no=11, slug='timesheets-payroll', title='Timesheets into payroll', receiver='Lindholm Payroll Services',
        sender='Groenveld Cleaning', target_name='target_lindholm_timesheet_import.xlsx', target=t, rows=rows,
        sources=[a, b, c], stack=True,
        scenario='Groenveld Cleaning sends weekly hours to Lindholm Payroll Services. Each of the three teams keeps '
                 'its own timesheet in its own layout; they are stacked into one payroll import (60 rows).',
        src_desc=['A (xlsx, Team Noord): date cell, In and Out as time cells, break in minutes, no hours column.',
                  'B (csv, comma, Team Zuid): ISO dates, times as "7:30 AM" text, break as "0:30", hours as decimal (8.00), type as N or O.',
                  'C (xlsx, Team Oost): year-week plus weekday name in place of a date, times as hh:mm:ss, break in '
                  'decimal hours, duration as [h]:mm, employee number as a number.'],
        mapping=[('Employee no.', 'Emp', 'copy as text'), ('Employee name', 'Name', 'copy'),
                 ('Work date', 'Date', 'copy date; target format dd/mm/yyyy'), ('ISO week', 'Date', 'derive: 2025-03-10 is 2025-W11'),
                 ('Start time, End time', 'In, Out', 'copy time'), ('Break (min)', 'Break min', 'copy'),
                 ('Hours worked', 'In, Out, Break min', 'calculated: Out - In - break, as a duration (fraction of a day)'),
                 ('Hour type', 'Type', 'copy'), ('Cost centre', 'CC', 'copy as text')],
        traps=['Hours worked is a duration: 8:00 is stored as 0.3333, not 8.',
               'Source B: "4:00 PM" is 16:00; decimal 8.50 hours is 8:30.',
               'Source C: the date must be built from "2025-W12" plus "Wed"; employee 417 must become 00417.',
               'Source A has no hours column; source B and C have one that should agree with the calculation.'],
        feat='d_dmy d_week t_hm t_hms t_ampm t_dur t_dech t_min x_zero calc extra',
        diff='stacking 3 teams, time cells, AM/PM text, durations, decimal hours, year+week+weekday to date, calculated hours')


def case_12():
    rng = random.Random(112)
    deps = {'Uitvoering': 'Site operations', 'Kantoor': 'Office', 'Werkvoorbereiding': 'Planning', 'Magazijn': 'Warehouse'}
    jobs = {'Uitvoering': ['Timmerman', 'Metselaar', 'Uitvoerder', 'Leerling timmerman'], 'Kantoor': ['Administratief medewerker', 'Boekhouder'],
            'Werkvoorbereiding': ['Werkvoorbereider', 'Calculator'], 'Magazijn': ['Magazijnmedewerker']}
    rows, used = [], set()
    for i in range(25):
        while True:
            fn, ln = rng.choice(FIRST), rng.choice(LAST)
            if (fn, ln) not in used:
                used.add((fn, ln))
                break
        dep = rng.choice(['Uitvoering'] * 5 + ['Kantoor', 'Kantoor', 'Werkvoorbereiding', 'Magazijn'])
        fte = rng.choice([100, 100, 100, 80, 80, 60, 50])
        perm = rng.random() < 0.7
        rows.append(dict(
            id='%06d' % (412 + i * 17), first=fn, last=ln, dob=D(rng.randint(1964, 2004), rng.randint(1, 12), rng.randint(1, 28)),
            start=D(rng.randint(2008, 2025), rng.randint(1, 12), 1), dep=deps[dep], job=rng.choice(jobs[dep]), fte=fte / 100.0,
            contract='Permanent' if perm else 'Fixed-term', salary=float(rng.randrange(2300, 5200, 50)) * fte / 100,
            car='Yes' if dep == 'Uitvoering' and rng.random() < 0.5 else 'No', email=email(fn, ln, 'terhorst-bouw.example'),
            _dep=dep, _fte=fte, _ext=100 + i))
    t = Target(
        [TC('id', 'Employee ID', '@', 11), TC('first', 'First name', width=12), TC('last', 'Last name', width=16),
         TC('dob', 'Date of birth', 'yyyy-mm-dd', 12), TC('start', 'Start date', 'yyyy-mm-dd', 12),
         TC('dep', 'Department', width=16, dv='Department'), TC('job', 'Job title', width=26), TC('fte', 'FTE', '0%', 7),
         TC('contract', 'Contract type', width=13, dv='Contract type'), TC('salary', 'Gross monthly salary', '€ #,##0.00', 14),
         TC('car', 'Company car', width=9, dv='Yes or No'), TC('email', 'Work email', width=40)],
        sheet='Employees', color='E4DFEC',
        lists={'Department': list(deps.values()), 'Contract type': ['Permanent', 'Fixed-term'], 'Yes or No': YES},
        instructions=['Instructions', 'Employee ID: 6 digits, text, leading zeros.', 'FTE: percentage cell (80% = 0.8).',
                      'Dates are date cells shown as yyyy-mm-dd.'])
    a = X('source_a_terhorst_personeel.xlsx', [
        ('Personeelsnr', lambda r: int(r['id'])), ('Naam', lambda r: '%s %s' % (r['first'], r['last'])),
        ('Geboortedatum', lambda r: r['dob'].strftime('%d-%m-%Y')), ('In dienst', lambda r: r['start'].strftime('%d-%m-%Y')),
        ('Afdeling', lambda r: r['_dep']), ('Functie', lambda r: r['job']), ('Deeltijd %', lambda r: r['_fte']),
        ('Contract', lambda r: 'Vast' if r['contract'] == 'Permanent' else 'Tijdelijk'),
        ('Bruto maandloon', lambda r: r['salary'], '#,##0.00'), ('Auto v/d zaak', lambda r: 'J' if r['car'] == 'Yes' else 'N'),
        ('E-mail', lambda r: r['email']), ('Toestel', lambda r: r['_ext'])], sheet='Personeel')
    b = X('source_b_terhorst_payroll_extract.csv', [
        ('emp_id', lambda r: r['id']), ('last_name', lambda r: r['last']), ('first_name', lambda r: r['first']),
        ('dob', lambda r: r['dob'].isoformat()), ('hired', lambda r: r['start'].isoformat()), ('department', lambda r: r['dep'].upper()),
        ('title', lambda r: r['job']), ('fte', lambda r: '%d%%' % r['_fte']), ('contract', lambda r: r['contract'][0]),
        ('monthly_gross', lambda r: '%.2f' % r['salary']), ('car', lambda r: r['car'] == 'Yes'), ('email', lambda r: r['email'])])
    return dict(
        no=12, slug='employee-roster-hr', title='Employee roster into an HR system', receiver='Staffora HR system (invented)',
        sender='Bouwbedrijf Ter Horst', target_name='target_staffora_employee_import.xlsx', target=t, rows=rows, sources=[a, b],
        scenario='Construction firm Bouwbedrijf Ter Horst moves its 25 employees into the invented HR system Staffora, '
                 'which supplies an import template with dropdowns.',
        src_desc=['A (xlsx, Dutch headers): staff number as a number, full name in one cell, dates as dd-mm-yyyy '
                  'text, part-time percentage as a plain number, J/N, Dutch department names.',
                  'B (csv, comma): split names, ISO dates, FTE as "80%" text, TRUE/FALSE, upper-case departments, contract as P or F.'],
        mapping=[('Employee ID', 'Personeelsnr', 'pad to 6 digits, text (412 to 000412)'),
                 ('First name, Last name', 'Naam', 'split: first word is the first name, the rest is the last name'),
                 ('Date of birth', 'Geboortedatum', 'text dd-mm-yyyy to date'), ('Start date', 'In dienst', 'text dd-mm-yyyy to date'),
                 ('Department', 'Afdeling', 'Uitvoering = Site operations, Kantoor = Office, Werkvoorbereiding = Planning, Magazijn = Warehouse'),
                 ('Job title', 'Functie', 'copy (stays Dutch)'), ('FTE', 'Deeltijd %', '80 to 0.8'),
                 ('Contract type', 'Contract', 'Vast = Permanent, Tijdelijk = Fixed-term'),
                 ('Gross monthly salary', 'Bruto maandloon', 'copy'), ('Company car', 'Auto v/d zaak', 'J = Yes, N = No'),
                 ('Work email', 'E-mail', 'copy')],
        traps=['"Anna van der Linden": last name is "van der Linden", not "Linden".',
               'FTE 80 written into a % cell shows 8000%.',
               '05-03-1988 is 5 March 1988.',
               'Toestel (phone extension) is not asked for.'],
        notes=['Judgement call: job titles are free text and are copied in Dutch, not translated.'],
        feat='d_iso d_text s_name x_zero p_pct k_bool k_cat c_eur l_nl extra',
        diff='name split with prefixes, leading zeros, dates as text, % as number, J/N, Dutch headers and list values')


def case_13():
    rng = random.Random(113)
    s1 = ['Bel', 'Cor', 'Dal', 'Fen', 'Gar', 'Hal', 'Kel', 'Lom', 'Mar', 'Nor', 'Ost', 'Pel', 'Rin', 'Sol', 'Tar', 'Val', 'Wes', 'Zan']
    s2 = ['dor', 'ven', 'mar', 'ling', 'berg', 'hof', 'stra', 'kamp', 'wick', 'mont']
    kinds = ['Bakery', 'Hotel', 'Garden Centre', 'Bookshop', 'Cycles', 'Catering', 'Pharmacy', 'Dental Practice',
             'Print Shop', 'Florist', 'Opticians', 'Fitness']
    names = rng.sample(['%s%s %s' % (a, b, k) for a in s1 for b in s2 for k in kinds], 500)
    segs = ['Retail', 'Hospitality', 'Wholesale', 'Public sector']
    rows = []
    for i, comp in enumerate(names):
        cc = rng.choices(['NL', 'DE', 'BE'], [60, 25, 15])[0]
        ad, ph = address(rng, cc), phone(rng, cc)
        fn, ln = rng.choice(FIRST), rng.choice(LAST)
        since = D(rng.randint(2015, 2024), rng.randint(1, 12), rng.randint(1, 28))
        news = rng.random() < 0.55
        mail = email(fn, ln, slug(comp) + '.example')
        rows.append(dict(
            external_id='C-%05d' % (i + 1), company=comp, first_name=fn, last_name=ln, email=mail, phone=ph['e164'],
            street=ad['street'], house_number=ad['no'], postcode=ad['pc'], city=ad['city'], country_code=cc,
            newsletter='true' if news else 'false', customer_since=since.isoformat(), segment=rng.choice(segs),
            _nat=ph['nat'], _intl=ph['intl'], _since=since, _news=news,
            _mail=mail if i % 3 else '%s.%s@%s' % (fn, ln.replace(' ', ''), slug(comp).title() + '.example'),
            _rev=rng.randrange(800, 96000, 50)))
    t = Target([TC(k, k) for k in ['external_id', 'company', 'first_name', 'last_name', 'email', 'phone', 'street',
                                   'house_number', 'postcode', 'city', 'country_code', 'newsletter', 'customer_since',
                                   'segment']], kind='csv')
    a = X('source_a_customer_list.xlsx', [
        ('Customer no', lambda r: r['external_id']), ('Company', lambda r: r['company']),
        ('Contact', lambda r: '%s %s' % (r['first_name'], r['last_name'])), ('Email', lambda r: r['_mail']),
        ('Phone', lambda r: r['_nat']), ('Address', lambda r: '%s %s' % (r['street'], r['house_number'])),
        ('Postcode', lambda r: r['postcode']), ('City', lambda r: r['city']), ('Country', lambda r: CTRY[r['country_code']][1]),
        ('Newsletter', lambda r: 'Yes' if r['_news'] else 'No'), ('Customer since', lambda r: r['_since'], 'dd/mm/yyyy'),
        ('Segment', lambda r: r['segment']), ('Revenue 2024', lambda r: r['_rev'], '€ #,##0'),
        ('Account manager', lambda r: ['Mila', 'Hugo', 'Nora'][r['_rev'] % 3])], sheet='Customers')
    b = X('source_b_newsletter_tool_export.csv', [
        ('id', lambda r: r['external_id']), ('company', lambda r: r['company']), ('surname', lambda r: r['last_name']),
        ('given_name', lambda r: r['first_name']), ('email', lambda r: r['email']), ('tel', lambda r: r['_intl']),
        ('address', lambda r: '%s %s, %s %s, %s' % (r['street'], r['house_number'], r['postcode'], r['city'], r['country_code'])),
        ('opt_in', lambda r: 1 if r['_news'] else 0), ('since', lambda r: r['_since'].strftime('%d.%m.%Y')),
        ('segment', lambda r: r['segment'].upper())], delim=';')
    return dict(
        no=13, slug='customer-list-crm', title='Customer list into a CRM import', receiver='Relato CRM (invented)',
        sender='a business supplies company', target_name='target_relato_contact_import.csv', target=t, rows=rows, sources=[a, b],
        scenario='A company imports 500 customers into the invented Relato CRM. The import is a comma-separated CSV '
                 'with fixed lower-case column names and strict text rules.',
        src_desc=['A (xlsx): contact as full name, national phone numbers, street and number in one field, country '
                  'as English name, Yes/No, date cells, some emails in mixed case.',
                  'B (csv, semicolon): whole address in one field, international phone with spaces, opt-in as 1/0, '
                  'dates as dd.mm.yyyy, upper-case segment.'],
        mapping=[('external_id, company, postcode, city, segment', 'Customer no, Company, Postcode, City, Segment', 'copy'),
                 ('first_name, last_name', 'Contact', 'split: first word is the first name, the rest is the last name'),
                 ('email', 'Email', 'lower case'),
                 ('phone', 'Phone, Country', 'national to international without spaces: "020 555 0123" in NL to +31205550123'),
                 ('street, house_number', 'Address', 'split: last token is the house number (may end in a letter)'),
                 ('country_code', 'Country', 'Netherlands = NL, Germany = DE, Belgium = BE'),
                 ('newsletter', 'Newsletter', 'Yes = true, No = false (lower case)'),
                 ('customer_since', 'Customer since', 'date to yyyy-mm-dd text')],
        traps=['German postcodes with a leading zero (01067) and Dutch postcodes with a space (3511 AB) must survive as text.',
               'The dialling code depends on the country of the row (+31, +49, +32).',
               'Revenue 2024 and Account manager must not be imported.',
               'Volume: 500 rows.'],
        feat='d_text x_phone x_case x_zero s_name s_addr k_country k_bool n500 extra',
        diff='CSV target, 500 rows, name split, address split, phone to international, country codes, lower-case rules')


def case_14():
    rng = random.Random(114)
    tick = {'Full': 'F', 'Day 1': 'D1', 'Day 2': 'D2', 'Speaker': 'S'}
    diets = ['None', 'None', 'None', 'Vegetarian', 'Vegan', 'Gluten-free']
    orgs = ['Quillfeather Software', 'Harrowgate Analytics', 'Mosswood Consulting', 'Tindale Systems', 'Pennant Data', 'Orrin Labs']
    rows, used = [], set()
    for i in range(30):
        while True:
            fn, ln = rng.choice(FIRST), rng.choice(LAST)
            if (fn, ln) not in used:
                used.add((fn, ln))
                break
        cc = rng.choice(['NL', 'NL', 'DE', 'BE'])
        ph, org = phone(rng, cc), rng.choice(orgs)
        ticket = rng.choice(['Full'] * 4 + ['Day 1', 'Day 2', 'Speaker'])
        day = 19 if ticket == 'Day 2' else rng.choice([17, 18, 18])
        mins = rng.randrange(450, 1080, 15)
        rows.append(dict(
            first=fn, last=ln, company=org, email=email(fn, ln, slug(org) + '.example'), phone=ph['e164'], ticket=ticket,
            adate=D(2025, 9, day), atime=dt.time(mins // 60, mins % 60), diet=rng.choice(diets),
            parking='Yes' if rng.random() < 0.4 else 'No', badge=('%s %s' % (fn, ln)).upper(),
            _nat=ph['nat'], _intl=ph['intl'], _cc=cc, _reg=D(2025, rng.randint(5, 8), rng.randint(1, 28)), _inv='R-%04d' % (2301 + i)))
    t = Target(
        [TC('first', 'First name', width=12), TC('last', 'Last name', width=16), TC('company', 'Company', width=24),
         TC('email', 'Email', width=40), TC('phone', 'Phone', '@', 16), TC('ticket', 'Ticket type', width=11, dv='Ticket type'),
         TC('adate', 'Arrival date', 'mm/dd/yyyy', 12), TC('atime', 'Arrival time', 'h:mm AM/PM', 11),
         TC('diet', 'Dietary requirement', width=14, dv='Dietary requirement'), TC('parking', 'Needs parking', width=9, dv='Yes or No'),
         TC('badge', 'Badge name', width=24)],
        sheet='Attendees', color='FFF2CC',
        lists={'Ticket type': list(tick), 'Dietary requirement': ['None', 'Vegetarian', 'Vegan', 'Gluten-free'], 'Yes or No': YES},
        instructions=['Instructions', 'Arrival date and Arrival time are two separate cells (date, time).',
                      'Phone in international format without spaces. Badge name in upper case.'])
    a = X('source_a_registration_export.xlsx', [
        ('Name', lambda r: '%s %s' % (r['first'], r['last'])), ('Organisation', lambda r: r['company']), ('E-mail', lambda r: r['email']),
        ('Phone', lambda r: r['_nat']), ('Country', lambda r: CTRY[r['_cc']][1]), ('Ticket', lambda r: r['ticket']),
        ('Arrival', lambda r: dt.datetime.combine(r['adate'], r['atime']), 'dd/mm/yyyy hh:mm'),
        ('Diet', lambda r: '-' if r['diet'] == 'None' else r['diet'].lower()), ('Parking', lambda r: r['parking'] == 'Yes'),
        ('Registered on', lambda r: r['_reg'], 'dd/mm/yyyy'), ('Invoice no', lambda r: r['_inv'])], sheet='Registrations')
    b = X('source_b_ticketing_export.csv', [
        ('first_name', lambda r: r['first']), ('last_name', lambda r: r['last']), ('company', lambda r: r['company']),
        ('email', lambda r: r['email']), ('phone', lambda r: r['_intl']), ('ticket', lambda r: tick[r['ticket']]),
        ('arrival_date', lambda r: r['adate'].isoformat()), ('arrival_time', lambda r: ampm(r['atime'])),
        ('diet', lambda r: r['diet']), ('parking', lambda r: r['parking'][0])])
    return dict(
        no=14, slug='event-attendee-list', title='Event attendee list', receiver='Harbourline Conference Centre',
        sender='Quillfeather Software (event organiser)', target_name='target_harbourline_attendee_list.xlsx', target=t,
        rows=rows, sources=[a, b],
        scenario='Harbourline Conference Centre wants the attendee list of a two-day event (18 and 19 September '
                 '2025) in its own template, with US-style dates and AM/PM times.',
        src_desc=['A (xlsx, registration tool): full name in one cell, arrival as date and time in one cell '
                  '(dd/mm/yyyy hh:mm), national phone numbers, parking as TRUE/FALSE, diet in lower case with "-" for none.',
                  'B (csv, comma): split names, ISO date and "2:30 PM" text time in two columns, ticket codes, parking as Y/N.'],
        mapping=[('First name, Last name', 'Name', 'split: first word is the first name, the rest is the last name'),
                 ('Company', 'Organisation', 'copy'), ('Email', 'E-mail', 'copy'),
                 ('Phone', 'Phone, Country', 'national to international without spaces'),
                 ('Ticket type', 'Ticket', 'copy; must match the list'),
                 ('Arrival date', 'Arrival', 'date part; target format mm/dd/yyyy'),
                 ('Arrival time', 'Arrival', 'time part; target format h:mm AM/PM'),
                 ('Dietary requirement', 'Diet', '"-" = None; otherwise capitalise (vegan to Vegan)'),
                 ('Needs parking', 'Parking', 'TRUE = Yes, FALSE = No'), ('Badge name', 'Name', 'upper case')],
        traps=['One source cell (date and time) fills two target cells.',
               'The target shows mm/dd/yyyy; the stored value must be a real date (17 September 2025), not text.',
               '"-" means no dietary requirement and must become the list value None.',
               'Registered on and Invoice no are not asked for.'],
        feat='d_mdy t_hm t_ampm t_dt x_phone x_case s_name k_bool k_cat extra',
        diff='date+time in one cell vs two, AM/PM, mm/dd/yyyy, name split, phone, TRUE/FALSE and Y/N to Yes/No, upper case')


def case_15():
    rng = random.Random(115)
    items = [('BD-1001', 'Farmhouse cheddar 200 g', 38), ('BD-1002', 'Farmhouse cheddar 1 kg', 38), ('BD-1010', 'Blue cheese wedge 150 g', 38),
             ('BD-1020', 'Clotted cream 113 g', 36), ('BD-1030', 'Salted butter 250 g', 36), ('BD-2001', 'Smoked mackerel pate 115 g', 36),
             ('BD-2010', 'Pork pie 140 g', 38), ('BD-3001', 'Vanilla ice cream 500 ml', 0), ('BD-3002', 'Raspberry sorbet 500 ml', 0),
             ('BD-3010', 'Frozen scones, 12 pack', 0), ('BD-4001', 'Oat crackers 150 g', 64), ('BD-4002', 'Apple chutney 300 g', 64),
             ('BD-4010', 'Sea salt fudge 120 g', 64), ('BD-9001', 'Dry ice pellets, 10 kg box', 0)]
    rows = []
    for i, (code, desc, tf) in enumerate(items):
        cartons, pack = rng.randint(4, 60), rng.choice([6, 6, 12, 12, 24])
        lb = rng.randrange(40, 420) / 10.0
        dims = (rng.choice([12, 14, 16, 18, 20]), rng.choice([8, 10, 12, 14]), rng.choice([4, 6, 8, 10]))
        rows.append(dict(ship='SHP-25-0613', pallet=1 + i // 4, code=code, desc=desc, cartons=cartons, pack=pack,
                         kg=round(lb * 0.45359237, 2), l=round(dims[0] * 2.54, 1), w=round(dims[1] * 2.54, 1),
                         h=round(dims[2] * 2.54, 1), temp=round((tf - 32) * 5 / 9.0, 1), dg='Yes' if code == 'BD-9001' else 'No',
                         _lb=lb, _dims=dims, _tf=tf, _lot='L%05d' % rng.randint(1000, 99999),
                         _bb=D(2025, 7, 1) + dt.timedelta(days=rng.randint(10, 200))))
    g = ['Shipment', 'Goods', 'Weights and dimensions', 'Handling']
    t = Target(
        [TC('ship', 'Shipment ref', width=13, group=g[0]), TC('pallet', 'Pallet no.', '0', 8, group=g[0]),
         TC('code', 'Item code', '@', 10, group=g[1]), TC('desc', 'Description', width=30, group=g[1]),
         TC('cartons', 'Cartons', '0', 8, group=g[1]), TC('pack', 'Units per carton', '0', 8, group=g[1]),
         TC('units', 'Total units', '#,##0', 9, group=g[1], formula='=IF(E{r}="","",E{r}*F{r})'),
         TC('kg', 'Gross weight per carton (kg)', '0.00', 12, group=g[2]),
         TC('tkg', 'Total gross weight (kg)', '#,##0.00', 12, group=g[2], formula='=IF(E{r}="","",E{r}*H{r})'),
         TC('l', 'Length (cm)', '0.0', 8, group=g[2]), TC('w', 'Width (cm)', '0.0', 8, group=g[2]), TC('h', 'Height (cm)', '0.0', 8, group=g[2]),
         TC('temp', 'Temperature set point (°C)', '0.0', 11, group=g[3]), TC('dg', 'Dangerous goods', width=10, dv='Yes or No', group=g[3])],
        sheet='Manifest', header_row=2, color='DDEBF7', lists={'Yes or No': YES})
    a = X('source_a_brixham_packing_list.xlsx', [
        ('Shipment', lambda r: r['ship']), ('Pallet', lambda r: r['pallet']), ('SKU', lambda r: r['code']), ('Product', lambda r: r['desc']),
        ('Qty (pcs)', lambda r: r['cartons'] * r['pack']), ('Pcs/ctn', lambda r: r['pack']), ('Ctn weight (lb)', lambda r: r['_lb'], '0.0'),
        ('Carton size (in)', lambda r: '%d x %d x %d' % r['_dims']), ('Temp (°F)', lambda r: r['_tf']), ('Hazmat', lambda r: r['dg'][0]),
        ('Lot no', lambda r: r['_lot']), ('Best before', lambda r: r['_bb'], 'dd/mm/yyyy')], sheet='Packing list')
    b = X('source_b_brixham_wms_export.csv', [
        ('shipment', lambda r: r['ship']), ('pallet', lambda r: r['pallet']), ('item', lambda r: r['code']), ('description', lambda r: r['desc']),
        ('cartons', lambda r: r['cartons']), ('units_per_carton', lambda r: r['pack']), ('carton_kg', lambda r: r['kg']),
        ('length_mm', lambda r: int(round(r['l'] * 10))), ('width_mm', lambda r: int(round(r['w'] * 10))),
        ('height_mm', lambda r: int(round(r['h'] * 10))), ('temp_c', lambda r: r['temp']), ('dg', lambda r: str(r['dg'] == 'Yes').lower())],
        delim=';')
    return dict(
        no=15, slug='shipping-manifest', title='Shipping manifest / packing list', receiver='Tidewater Freight Forwarding',
        sender='Brixham Dairy & Deli', target_name='target_tidewater_manifest.xlsx', target=t, rows=rows, sources=[a, b],
        scenario='Forwarder Tidewater Freight Forwarding needs a manifest for a chilled and frozen shipment of Brixham '
                 'Dairy & Deli. The template has a two-row header (merged groups on row 1) and two formula columns.',
        src_desc=['A (xlsx, packing list): total pieces and pieces per carton, weight in lb, carton size in inches in '
                  'one text field, temperature in °F, hazmat as Y/N.',
                  'B (csv, semicolon, decimal comma): cartons, kg, three mm columns, °C, dangerous goods as true/false.'],
        mapping=[('Shipment ref, Pallet no., Item code, Description', 'Shipment, Pallet, SKU, Product', 'copy'),
                 ('Cartons', 'Qty (pcs), Pcs/ctn', 'pieces / pieces per carton'), ('Units per carton', 'Pcs/ctn', 'copy'),
                 ('Total units, Total gross weight (kg)', '(formulas in template)', 'do not write'),
                 ('Gross weight per carton (kg)', 'Ctn weight (lb)', 'x 0.45359237, 2 decimals'),
                 ('Length, Width, Height (cm)', 'Carton size (in)', 'split "16 x 12 x 10", x 2.54, 1 decimal'),
                 ('Temperature set point (°C)', 'Temp (°F)', '(F - 32) x 5 / 9, 1 decimal'),
                 ('Dangerous goods', 'Hazmat', 'Y = Yes, N = No')],
        traps=['Qty (pcs) is pieces, the target asks for cartons.',
               '0 °F is -17.8 °C; a tool that skips zero values loses the frozen lines.',
               'Two template columns are formulas and must stay formulas.',
               'Lot no and Best before are not asked for.'],
        feat='u_mass u_len u_temp u_pack k_bool extra',
        diff='two-row merged header, formula columns, pieces to cartons, lb to kg, inch/mm to cm, °F to °C')


def case_16():
    rng = random.Random(116)
    goods = [('09012100', 'Roasted coffee beans, 1 kg bags', 'BR', 'FOB Santos'), ('09012100', 'Roasted coffee beans, organic', 'CO', 'FOB Cartagena'),
             ('09024000', 'Black tea, bulk', 'IN', 'CIF Rotterdam'), ('08062010', 'Sultanas, dried', 'TR', 'CIF Rotterdam'),
             ('08021290', 'Almonds, shelled', 'US', 'FOB Oakland'), ('04090000', 'Natural honey, 300 g jars', 'TR', 'DAP Venlo'),
             ('15092000', 'Extra virgin olive oil, 5 l tins', 'TR', 'DAP Venlo'), ('20081110', 'Peanut butter, 350 g jars', 'US', 'FOB Savannah'),
             ('09041100', 'Black pepper, whole', 'VN', 'CIF Rotterdam'), ('10063098', 'Basmati rice, 5 kg bags', 'IN', 'CIF Rotterdam'),
             ('21011100', 'Instant coffee extract', 'VN', 'FOB Haiphong'), ('18063210', 'Chocolate bars, filled', 'TR', 'EXW Izmir')]
    # One invoice date per invoice, and the euro reference rate of the European Central Bank that applies to it
    # (US dollars for one euro). 31 May 2025 is a Saturday without a rate: the rate of Friday 30 May applies.
    invoice_dates = [D(2025, 5, 27), D(2025, 5, 30), D(2025, 5, 31), D(2025, 6, 2)]
    ecb_usd = {D(2025, 5, 27): 1.1356, D(2025, 5, 30): 1.1339, D(2025, 5, 31): 1.1339, D(2025, 6, 2): 1.1419}
    rows = []
    for i, (code, desc, cc, terms) in enumerate(goods):
        kg = rng.randrange(12000, 950000, 50) / 100.0
        usd = round(kg * rng.uniform(2.2, 9.5), 2)
        idate = invoice_dates[i // 3]
        rows.append(dict(line=i + 1, inv='AFF-25-%04d' % (318 + i // 3), code=code, desc=desc, origin=CTRY[cc][0], kg=kg,
                         pkgs=max(2, int(kg / rng.choice([12, 20, 25]))), value=usd, cur='USD', stat=round(usd / ecb_usd[idate], 2), inco=terms[:3],
                         _cc=cc, _terms=terms, _pos=i % 3 + 1, _idate=idate))
    t = Target(
        [TC('line', 'Line no.', '0', 7), TC('inv', 'Invoice number', '@', 14), TC('code', 'Commodity code', '@', 12),
         TC('desc', 'Goods description', width=32), TC('origin', 'Country of origin (ISO 3-letter)', width=12),
         TC('kg', 'Net mass (kg)', '#,##0.00', 12), TC('pkgs', 'Number of packages', '0', 10),
         TC('value', 'Invoice value', '#,##0.00', 13), TC('cur', 'Invoice currency', width=9),
         TC('stat', 'Statistical value (EUR)', '€ #,##0.00', 14), TC('inco', 'Incoterm', width=9, dv='Incoterm'),
         TC('pref', 'Preference code', '@', 11)],
        sheet='Declaration lines', color='F4B084', lists={'Incoterm': ['EXW', 'FOB', 'CIF', 'DAP']},
        instructions=['Instructions', 'Invented broker template; it does not follow any official customs form.',
                      'Commodity code: 8 digits as text, with leading zeros. Country of origin: ISO 3166 alpha-3.',
                      'Statistical value in EUR: invoice value converted at the euro reference rate of the European Central Bank',
                      'of the invoice date. When that day has no rate (weekend, holiday), the rate of the last working day before it.',
                      'Preference code is required for every line.'])
    a = X('source_a_aldermoor_commercial_invoices.xlsx', [
        ('Invoice', lambda r: r['inv']), ('Invoice date', lambda r: r['_idate'], 'dd-mm-yyyy'), ('Pos', lambda r: r['_pos']),
        ('HS code', lambda r: int(r['code'])),
        ('Description', lambda r: r['desc']), ('Origin', lambda r: CTRY[r['_cc']][1]), ('Net weight (kg)', lambda r: r['kg'], '#,##0.00'),
        ('Pkgs', lambda r: r['pkgs']), ('Amount (USD)', lambda r: r['value'], '$#,##0.00'), ('Terms', lambda r: r['_terms']),
        ('Supplier ref', lambda r: 'S-%d' % (7000 + r['line'] * 13))], sheet='Invoice lines')
    b = X('source_b_aldermoor_shipment_lines.csv', [
        ('invoice', lambda r: r['inv']), ('invoice_date', lambda r: r['_idate'].isoformat()), ('line', lambda r: r['line']), ('hs', lambda r: '%s.%s.%s' % (r['code'][:4], r['code'][4:6], r['code'][6:])),
        ('goods', lambda r: r['desc']), ('origin', lambda r: r['_cc']), ('net_lb', lambda r: round(r['kg'] / 0.45359237, 2)),
        ('packages', lambda r: r['pkgs']), ('amount', lambda r: 'USD ' + us(r['value'])), ('incoterm', lambda r: r['inco'])])
    return dict(
        no=16, slug='customs-declaration-lines', title='Customs declaration lines', receiver='Portside Customs Brokers',
        sender='Aldermoor Fine Foods', target_name='target_portside_declaration_lines.xlsx', target=t, rows=rows, sources=[a, b],
        scenario='Importer Aldermoor Fine Foods gives its broker Portside Customs Brokers the lines for an import '
                 'declaration. Invoices are in USD; the template also wants a statistical value in EUR, converted at the '
                 'official rate of the invoice date.',
        src_desc=['A (xlsx, invoice lines): HS code stored as a number (leading zero lost), origin as country name, '
                  'amount in a $ formatted cell, invoice date as a date cell, delivery terms as "FOB Santos".',
                  'B (csv, comma): HS code with dots (0901.21.00), alpha-2 origin, weight in lb, amount as "USD 1,234.50" text, ISO invoice date.'],
        mapping=[('Line no.', '(row order)', 'number the lines 1 to 12 in file order; Pos restarts per invoice'),
                 ('Invoice number', 'Invoice', 'copy'), ('Commodity code', 'HS code', 'pad to 8 digits, text (9012100 to 09012100)'),
                 ('Goods description', 'Description', 'copy'), ('Country of origin (ISO 3-letter)', 'Origin', 'country name to alpha-3 (Brazil = BRA)'),
                 ('Net mass (kg), Number of packages', 'Net weight (kg), Pkgs', 'copy'), ('Invoice value', 'Amount (USD)', 'copy'),
                 ('Invoice currency', 'Amount (USD) header', 'USD'), ('Statistical value (EUR)', 'Amount (USD), Invoice date', 'divide by the ECB reference rate of the invoice date, 2 decimals'),
                 ('Incoterm', 'Terms', 'first three letters ("FOB Santos" to FOB)'), ('Preference code', '(not in source)', 'leave empty')],
        traps=['Commodity codes for food start with 0; as numbers they have 7 digits.',
               'The currency is only in the column header of source A.',
               'Statistical value needs a conversion; Invoice value stays in USD.',
               'The rate differs per invoice date; one invoice is dated on a Saturday, and the date is not a target column.'],
        notes=['Rates used, the euro foreign exchange reference rates of the European Central Bank (US dollars for one euro): '
               '27 May 2025 1.1356, 30 May 2025 1.1339, 2 June 2025 1.1419. The invoice of Saturday 31 May 2025 takes the rate of 30 May. '
               'Required column not in any source: Preference code (left empty).'],
        feat='c_usd c_eur c_conv c_code c_text x_zero k_country u_mass k_cat missing extra',
        diff='currency conversion at the ECB rate of the invoice date, leading zeros in codes, country name to alpha-3, Incoterm from text, required column missing')


# ---------------------------------------------------------------- cases 17-24


def case_17():
    rng = random.Random(117)
    items = ['Potting compost 40 l', 'Potting compost 20 l', 'Bark chips 50 l', 'Lawn seed 1 kg', 'Lawn feed 2.5 kg',
             'Terracotta pot 20 cm', 'Terracotta pot 30 cm', 'Plant saucer 25 cm', 'Watering can 10 l', 'Garden hose 25 m',
             'Hand trowel', 'Hand fork', 'Secateurs bypass', 'Garden gloves M', 'Garden gloves L', 'Bird seed 2 kg',
             'Fat balls, tub of 50', 'Bird feeder steel', 'Tomato feed 1 l', 'Rose feed 1 kg', 'Slug pellets 500 g',
             'Plant labels, pack of 25', 'Bamboo canes 120 cm, 10 pack', 'Garden twine 100 m', 'Grow bag', 'Seed tray',
             'Propagator lid', 'Hanging basket 35 cm', 'Basket liner 35 cm', 'Solar light stake', 'Citronella candle',
             'Charcoal 5 kg', 'Firelighters, box of 24', 'Kneeler pad', 'Wheelbarrow 85 l']
    locs = {'Shop floor': 'SF', 'Stockroom': 'SR', 'Outdoor': 'OUT'}
    cd = D(2025, 6, 26)
    rows = []
    for i, name in enumerate(items):
        pack = rng.choice([1, 6, 6, 10, 12, 24])
        boxes = 0 if pack == 1 else rng.randint(0, 14)
        loose = rng.randint(0, 30 if pack == 1 else pack - 1)
        rows.append(dict(store='0042', week=isoweek(cd), date=cd, ean=ean13(5120000 + i * 53), item=name,
                         loc=rng.choice(list(locs)), qty=boxes * pack + loose, by=rng.choice(['MD', 'KJ', 'RS']),
                         rem='Damaged packaging: 2' if i in (4, 19) else ('Recount requested' if i == 27 else None),
                         _pack=pack, _boxes=boxes, _loose=loose))
    t = Target(
        [TC('store', 'Store code', '@', 9), TC('week', 'Count week', '@', 11), TC('date', 'Count date', 'dd/mm/yyyy', 12),
         TC('ean', 'EAN', '@', 16), TC('item', 'Item description', width=30), TC('loc', 'Location', width=12, dv='Location'),
         TC('qty', 'Counted quantity (pieces)', '#,##0', 12), TC('by', 'Counted by', width=10), TC('rem', 'Remarks', width=28)],
        sheet='Stock count', color='C6E0B4', lists={'Location': list(locs)},
        instructions=['Instructions', 'Quantities are in single pieces, not boxes.', 'Store code: 4 digits as text. Count week: 2025-W26.',
                      'EAN: 13 digits as text.'])
    old = [['Store', 'EAN', 'Article', 'Loc', 'Boxes', 'Loose pcs', 'Pack size', 'Date', 'Counter', 'Note']] + [
        [42, int(r['ean']), r['item'], locs[r['loc']], r['_boxes'] + 1, r['_loose'], r['_pack'], serial(D(2024, 12, 30)), 'KJ', None]
        for r in rows[:20]]
    a = X('source_a_store_0042_count_sheet.xlsx', [
        ('Store', lambda r: int(r['store'])), ('EAN', lambda r: int(r['ean'])), ('Article', lambda r: r['item']),
        ('Loc', lambda r: locs[r['loc']]), ('Boxes', lambda r: r['_boxes']), ('Loose pcs', lambda r: r['_loose']),
        ('Pack size', lambda r: r['_pack']), ('Date', lambda r: serial(r['date']), 'General'), ('Counter', lambda r: r['by']),
        ('Note', lambda r: r['rem'])], sheet='Count',
        before=[('Info', [['Tamsin Garden Centres, store 0042'], ['Half-year stock count, week 26 of 2025'],
                          ['Loc codes: SF = Shop floor, SR = Stockroom, OUT = Outdoor'], ['Count sheet: tab "Count"']])],
        after=[('Count 2024', old)])
    b = X('source_b_store_0042_scanner_export.csv', [
        ('store', lambda r: r['store']), ('week', lambda r: '%s/%s' % (r['week'][-2:], r['week'][:4])),
        ('date', lambda r: r['date'].strftime('%d.%m.%Y')), ('ean', lambda r: r['ean']), ('item', lambda r: r['item']),
        ('location', lambda r: r['loc']), ('qty_pcs', lambda r: r['qty']), ('counted_by', lambda r: r['by']),
        ('remark', lambda r: r['rem'])], delim=';')
    return dict(
        no=17, slug='stock-count', title='Stock count', receiver='Tamsin Garden Centres (head office)', sender='store 0042',
        target_name='target_tamsin_stock_count.xlsx', target=t, rows=rows, sources=[a, b],
        scenario='Head office of Tamsin Garden Centres collects the half-year stock count of each store in one '
                 'template. Store 0042 counted in boxes and loose pieces on its own sheet.',
        src_desc=['A (xlsx, three sheets: Info, Count, Count 2024): only "Count" is relevant. Boxes, loose pieces and '
                  'pack size; EAN and store code as numbers; date as an Excel serial number in a General cell.',
                  'B (csv, semicolon, scanner): pieces already totalled, week as "26/2025", date as dd.mm.yyyy.'],
        mapping=[('Store code', 'Store', 'pad to 4 digits, text (42 to 0042)'), ('Count week', 'Date', 'derive ISO week: 2025-W26'),
                 ('Count date', 'Date', 'serial number 45834 to date 26/06/2025'), ('EAN', 'EAN', 'number to 13-digit text'),
                 ('Item description', 'Article', 'copy'), ('Location', 'Loc', 'SF = Shop floor, SR = Stockroom, OUT = Outdoor'),
                 ('Counted quantity (pieces)', 'Boxes, Pack size, Loose pcs', 'boxes x pack size + loose pieces'),
                 ('Counted by', 'Counter', 'copy'), ('Remarks', 'Note', 'copy')],
        traps=['The sheet "Count 2024" has the same layout but is last year; it must not be used or stacked.',
               'Boxes are not pieces; a row with 3 boxes of 12 and 5 loose is 41 pieces.',
               'The location codes are explained only on the Info sheet.',
               'A count of 0 is a valid value and must not be left empty.'],
        feat='d_dmy d_week d_serial d_text x_ean x_zero u_pack k_cat multisheet extra',
        diff='source with 3 sheets, boxes + loose to pieces, serial date, year+week, EAN and store code as numbers')


def case_18():
    rng = random.Random(118)
    cats = ['Hot food', 'Cold food', 'Hot drinks', 'Cold drinks', 'Bakery', 'Merchandise']
    rows = []
    for part, m in zip('abc', (1, 2, 3)):
        for cat in cats:
            gross = rng.randrange(90000, 2400000, 5) if cat != 'Merchandise' else rng.randrange(8000, 60000, 5)
            net = int(round(gross / 1.2))
            disc = rng.choice([0, 2.5, 5, 5, 7.5, 10])
            rows.append(dict(_part=part, outlet='CP-017', month=D(2025, m, 1), cat=cat, units=gross // rng.randint(280, 520),
                             net=net / 100.0, vat=(gross - net) / 100.0, gross=gross / 100.0, disc=disc / 100.0,
                             _disc=disc, _tx=gross // rng.randint(700, 1100)))
    t = Target(
        [TC('outlet', 'Outlet code', '@', 10), TC('month', 'Month', 'mmmm yyyy', 15), TC('cat', 'Product category', width=15, dv='Product category'),
         TC('units', 'Units sold', '#,##0', 10), TC('net', 'Net sales', '£#,##0.00', 13), TC('vat', 'VAT', '£#,##0.00', 12),
         TC('gross', 'Gross sales', '£#,##0.00', 13), TC('disc', 'Discount rate', '0.0%', 10)],
        sheet='Monthly sales', color='F8CBAD', lists={'Product category': cats},
        instructions=['Instructions', 'One row per month and product category. Month is a date cell (first day of the month).',
                      'Amounts in GBP. Discount rate is a percentage cell.'])
    pm = lambda r: '%s %d' % (MONTHS_EN[r['month'].month - 1], r['month'].year)
    a = X('source_a_copperpot_harrogate_2025_01.xlsx', [
        ('Outlet', lambda r: r['outlet']), ('Period', pm), ('Category', lambda r: r['cat']), ('Qty', lambda r: r['units'], '#,##0'),
        ('Net', lambda r: r['net'], '£#,##0.00'), ('VAT', lambda r: r['vat'], '£#,##0.00'), ('Gross', lambda r: r['gross'], '£#,##0.00'),
        ('Disc %', lambda r: r['_disc']), ('Transactions', lambda r: r['_tx'])], sheet='Summary',
        title=['Copperpot Harrogate (CP-017)', 'Sales summary January 2025'])
    b = X('source_b_copperpot_harrogate_2025_02.csv', [
        ('outlet', lambda r: r['outlet']), ('period', lambda r: r['month'].strftime('%Y-%m')), ('category', lambda r: r['cat']),
        ('units', lambda r: r['units']), ('net', lambda r: '£' + us(r['net'])), ('vat', lambda r: '£' + us(r['vat'])),
        ('gross', lambda r: '£' + us(r['gross'])), ('discount', lambda r: '%s%%' % ('%g' % r['_disc'])), ('transactions', lambda r: r['_tx'])])
    c = X('source_c_copperpot_harrogate_2025_03.xlsx', [
        ('Outlet code', lambda r: r['outlet']), ('Month', lambda r: r['month'], 'dd/mm/yyyy'), ('Category', lambda r: r['cat'].lower()),
        ('Units', lambda r: r['units']), ('Gross', lambda r: r['gross'], '#,##0.00'), ('VAT', lambda r: r['vat'], '#,##0.00'),
        ('Discount', lambda r: r['disc'], '0.0%')], sheet='March')
    return dict(
        no=18, slug='franchise-monthly-sales', title='Monthly sales report to a franchisor', receiver='Copperpot Kitchens Franchising',
        sender='Copperpot Harrogate (franchisee)', target_name='target_copperpot_monthly_sales.xlsx', target=t, rows=rows,
        sources=[a, b, c], stack=True,
        scenario='Franchisee Copperpot Harrogate reports quarterly to Copperpot Kitchens Franchising. Its till system '
                 'gives one file per month, each in a different layout; the three months are stacked (18 rows).',
        src_desc=['A (xlsx, January): title block above the header, period as text "January 2025", amounts in £ cells, discount as plain number 7.5.',
                  'B (csv, comma, February): period as "2025-02", amounts as "£1,234.50" text, discount as "7.5%" text.',
                  'C (xlsx, March): month as a date, lower-case categories, discount as 0.075 in a % cell, no Net column.'],
        mapping=[('Outlet code', 'Outlet', 'copy'), ('Month', 'Period', '"January 2025" to date 2025-01-01, shown as mmmm yyyy'),
                 ('Product category', 'Category', 'copy; must match the list'), ('Units sold', 'Qty', 'copy'),
                 ('Net sales, VAT, Gross sales', 'Net, VAT, Gross', 'copy numbers'), ('Discount rate', 'Disc %', '7.5 to 0.075')],
        traps=['Source A has two title rows and an empty row above its header.',
               'Source B amounts are text with a symbol and a thousands comma.',
               'Source C lacks Net sales: Net = Gross - VAT. Its categories need the capitalisation of the list.',
               'Three notations of the same discount: 7.5, "7.5%" and 0.075.'],
        feat='d_month d_text c_gbp c_text p_pct k_cat extra',
        diff='stacking 3 months, month name + year, GBP, amounts as text, three % notations, dropped column (C)')


def case_19():
    rng = random.Random(119)
    params = [('pH', 'pH-Wert', 'pH units', '-', 9.5, (6.6, 8.2), 'M-101'), ('Conductivity', 'Leitfähigkeit', 'µS/cm', 'µS/cm', 2500, (310, 890), 'M-104'),
              ('Nitrate', 'Nitrat', 'mg/l', 'mg/l', 50, (4, 58), 'M-212'), ('Temperature', 'Temperatur', '°C', '°C', 25, (9, 16), 'M-001'),
              ('Total plate count', 'Gesamtkeimzahl', 'CFU/ml', 'KBE/ml', 100, (2, 130), 'M-330')]
    rows = []
    for s in range(5):
        when = dt.datetime(2025, 3, 10 + s * 2, rng.randint(7, 15), rng.randint(0, 59), rng.randint(0, 59))
        an = rng.choice(['S. Keller', 'U. Brandt'])
        for en, de, unit, deunit, lim, (lo, hi), meth in params:
            v = round(rng.uniform(lo, hi), 0 if en == 'Total plate count' else (1 if en in ('Temperature', 'Conductivity') else 2))
            inc = rng.choice([2880, 4320]) if en == 'Total plate count' else None
            rows.append(dict(sample='W-2025-%04d' % (311 + s), date=when.date(), time=when.time(), param=en, result=float(v), unit=unit,
                             limit=float(lim), verdict='Pass' if v <= lim else 'Fail', inc=inc / 1440.0 if inc else None, analyst=an, method=meth,
                             _when=when, _de=de, _deunit=deunit, _inc=inc))
    t = Target(
        [TC('sample', 'Sample ID', '@', 13), TC('date', 'Sampling date', 'd mmm yyyy', 13), TC('time', 'Sampling time', 'hh:mm:ss', 11),
         TC('param', 'Parameter', width=17, dv='Parameter'), TC('result', 'Result', '0.00', 10), TC('unit', 'Unit', width=10, dv='Unit'),
         TC('limit', 'Limit', '0.00', 10), TC('verdict', 'Assessment', width=11, dv='Assessment'), TC('inc', 'Incubation time', '[h]:mm', 10),
         TC('analyst', 'Analyst', width=12), TC('method', 'Method', width=9)],
        sheet='Results', color='D9E1F2',
        lists={'Parameter': [p[0] for p in params], 'Unit': [p[2] for p in params], 'Assessment': ['Pass', 'Fail']},
        instructions=['Instructions', 'One row per sample and parameter. Sampling date and time are separate cells.',
                      'Temperature in °C. Incubation time is a duration cell ([h]:mm); leave empty if not applicable.'])
    f = lambda c: round(c * 9 / 5.0 + 32, 2)
    a = X('source_a_steinbach_pruefbericht.xlsx', [
        ('Probennr', lambda r: r['sample']), ('Probenahme', lambda r: r['_when'], 'dd.mm.yyyy hh:mm:ss'), ('Parameter', lambda r: r['_de']),
        ('Messwert', lambda r: r['result']), ('Einheit', lambda r: r['_deunit']), ('Grenzwert', lambda r: r['limit']),
        ('Bewertung', lambda r: 'i.O.' if r['verdict'] == 'Pass' else 'n.i.O.'), ('Inkubationszeit (min)', lambda r: r['_inc']),
        ('Prüfer', lambda r: r['analyst']), ('Verfahren', lambda r: r['method']), ('Gerät', lambda r: 'G-%02d' % (int(r['method'][-1]) + 3))],
        sheet='Prüfbericht')
    b = X('source_b_lab_results_us_format.csv', [
        ('sample_id', lambda r: r['sample']), ('date', lambda r: r['date'].strftime('%m/%d/%Y')), ('time', lambda r: ampm(r['time'], True)),
        ('analyte', lambda r: r['param']), ('value', lambda r: f(r['result']) if r['unit'] == '°C' else r['result']),
        ('unit', lambda r: 'degF' if r['unit'] == '°C' else r['unit'].replace('µ', 'u')),
        ('limit', lambda r: f(r['limit']) if r['unit'] == '°C' else r['limit']), ('result', lambda r: r['verdict'].upper()),
        ('incubation_h', lambda r: '%.1f' % (r['_inc'] / 60.0) if r['_inc'] else None), ('analyst', lambda r: r['analyst']),
        ('method', lambda r: r['method'])])
    return dict(
        no=19, slug='lab-test-results', title='Lab test results', receiver='Aquila Beverages quality portal', sender='Labor Steinbach',
        target_name='target_aquila_lab_results.xlsx', target=t, rows=rows, sources=[a, b],
        scenario='Aquila Beverages wants water test results from its contract lab Labor Steinbach in a fixed upload '
                 'template with dropdowns for parameter, unit and assessment.',
        src_desc=['A (xlsx, German headers): date and time in one cell, German parameter names, unit per row, '
                  'assessment as i.O. / n.i.O., incubation in whole minutes.',
                  'B (csv, comma, US format): mm/dd/yyyy and "02:15:30 PM" in two columns, temperature in °F, '
                  'incubation in decimal hours, PASS/FAIL.'],
        mapping=[('Sample ID', 'Probennr', 'copy'), ('Sampling date', 'Probenahme', 'date part; target format d mmm yyyy'),
                 ('Sampling time', 'Probenahme', 'time part; target format hh:mm:ss'),
                 ('Parameter', 'Parameter', 'pH-Wert = pH, Leitfähigkeit = Conductivity, Nitrat = Nitrate, Temperatur = Temperature, Gesamtkeimzahl = Total plate count'),
                 ('Result, Limit', 'Messwert, Grenzwert', 'copy'), ('Unit', 'Einheit', '"-" = pH units, KBE/ml = CFU/ml, others copy'),
                 ('Assessment', 'Bewertung', 'i.O. = Pass, n.i.O. = Fail'),
                 ('Incubation time', 'Inkubationszeit (min)', 'minutes / 1440 as a duration (2880 min shows as 48:00)'),
                 ('Analyst, Method', 'Prüfer, Verfahren', 'copy')],
        traps=['The unit differs per row; only temperature rows need a conversion in source B ((F - 32) x 5 / 9), value and limit both.',
               '48 hours must be the duration 48:00 (stored as 2.0), not the time 00:00.',
               'Incubation is empty for most parameters and must stay empty.',
               'Gerät (instrument) is not asked for.'],
        feat='d_dmon d_text t_hms t_ampm t_dur t_dech t_min t_dt u_temp u_unitcol u_mixed k_cat l_de extra',
        diff='date+time split, hh:mm:ss, durations over 24 h, unit per row, °F to °C, German headers and list values')


def case_20():
    rng = random.Random(120)
    vehicles = [(101, 'HPH-101', 'Diesel', 'Victor Maes', 47712), (102, 'HPH-102', 'Diesel', 'Rosa Quist', 47713),
                (103, 'HPH-103', 'Petrol', 'Emil Wagner', 47720), (104, 'HPH-104', 'Diesel', 'Tessa Groen', 47731),
                (105, 'HPH-105', 'Petrol', 'Oskar Ivens', 47744)]
    rows = []
    for unit, plate, fuel, driver, card in vehicles:
        odo, d = rng.randint(18000, 96000), D(2025, 3, rng.randint(1, 6))
        for _ in range(6):
            d += dt.timedelta(days=rng.randint(5, 11))
            odo += rng.randint(240, 520)
            gal = rng.randrange(9000, 24000, 5) / 1000.0
            cost = round(gal * rng.uniform(3.1, 4.2), 2)
            mins = rng.randrange(360, 1140, 5)
            rows.append(dict(plate=plate, date=d, km=int(round(odo * 1.609344)), litres=round(gal * 3.785411784, 2), fuel=fuel,
                             cost=cost, driver=driver, card='%07d' % card, _unit=unit, _mi=odo, _gal=gal,
                             _time=dt.time(mins // 60, mins % 60), _stn='Station %d' % rng.randint(1, 9)))
    rows.sort(key=lambda r: (r['date'], r['plate']))
    t = Target(
        [TC('plate', 'Vehicle registration', width=13), TC('date', 'Fill date', 'mm/dd/yyyy', 12), TC('km', 'Odometer (km)', '#,##0', 11),
         TC('litres', 'Fuel volume (l)', '0.00', 10), TC('fuel', 'Fuel type', width=10, dv='Fuel type'), TC('cost', 'Fuel cost', '$#,##0.00', 11),
         TC('driver', 'Driver', width=18), TC('card', 'Fuel card number', '@', 12)],
        sheet='Fuel log', color='E2EFDA', lists={'Fuel type': ['Diesel', 'Petrol', 'HVO']})
    a = X('source_a_hadley_fleet_workbook.xlsx', [
        ('Unit #', lambda r: r['_unit']), ('Plate', lambda r: r['plate']), ('Date', lambda r: r['date'], 'm/d/yy'),
        ('Time', lambda r: ampm(r['_time'])), ('Odometer (mi)', lambda r: r['_mi'], '#,##0'), ('Gallons', lambda r: r['_gal'], '0.000'),
        ('Total $', lambda r: r['cost'], '$#,##0.00'), ('Fuel', lambda r: 'DSL' if r['fuel'] == 'Diesel' else 'UNL'),
        ('Driver', lambda r: r['driver']), ('Card #', lambda r: int(r['card'])), ('Station', lambda r: r['_stn'])], sheet='Fuel log',
        before=[('Vehicles', [['Unit #', 'Plate', 'Make', 'Year', 'Driver']] + [[v[0], v[1], 'Panel van', 2021 + v[0] % 3, v[3]] for v in vehicles])],
        after=[('Service', [['Unit #', 'Date', 'Work done', 'Cost'], [101, D(2025, 2, 11), 'Oil change', 129.0],
                            [103, D(2025, 4, 2), 'Brake pads front', 310.5], [104, D(2025, 4, 22), 'Tyres', 642.0]])])
    b = X('source_b_hadley_fuel_card_statement.csv', [
        ('card', lambda r: r['card']), ('plate', lambda r: r['plate']), ('date', lambda r: r['date'].isoformat()),
        ('odometer_km', lambda r: r['km']), ('litres', lambda r: '%.2f' % r['litres']), ('product', lambda r: r['fuel'].upper()),
        ('cost_usd', lambda r: '%.2f' % r['cost']), ('driver', lambda r: r['driver'])])
    return dict(
        no=20, slug='fleet-fuel-mileage', title='Fleet fuel and mileage', receiver='Ravenmoor Fleet Leasing', sender='Hadley Plumbing & Heating',
        target_name='target_ravenmoor_fuel_log.xlsx', target=t, rows=rows, sources=[a, b],
        scenario='Leasing company Ravenmoor Fleet Leasing asks customer Hadley Plumbing & Heating for its fuel log in '
                 'metric units, with US-style dates and USD amounts. Hadley keeps a workbook in miles and gallons.',
        src_desc=['A (xlsx, three sheets: Vehicles, Fuel log, Service): only "Fuel log" is relevant. Miles, US gallons, '
                  'fuel codes DSL/UNL, card number as a number, time as "7:45 AM" text.',
                  'B (csv, comma, fuel card statement): already km and litres, ISO dates, upper-case product names.'],
        mapping=[('Vehicle registration', 'Plate', 'copy'), ('Fill date', 'Date', 'copy date; target format mm/dd/yyyy'),
                 ('Odometer (km)', 'Odometer (mi)', 'x 1.609344, whole number'), ('Fuel volume (l)', 'Gallons', 'x 3.785411784 (US gallon), 2 decimals'),
                 ('Fuel type', 'Fuel', 'DSL = Diesel, UNL = Petrol'), ('Fuel cost', 'Total $', 'copy'), ('Driver', 'Driver', 'copy'),
                 ('Fuel card number', 'Card #', 'pad to 7 digits, text (47712 to 0047712)')],
        traps=['The workbook has three sheets with overlapping column names (Unit #, Date, Driver, Cost).',
               'US gallons, not imperial gallons (4.54609 l).',
               'Time, Unit # and Station are not asked for.',
               'Fuel type values must match the dropdown; UNL has no literal match.'],
        feat='d_mdy t_ampm u_vol c_usd x_zero k_cat multisheet extra',
        diff='source with 3 sheets, miles to km, gallons to litres, mm/dd/yyyy, USD, fuel code mapping, leading zeros')


def case_21():
    rng = random.Random(121)
    types = {'Apartment': 'apartment', 'Terraced house': 'terraced', 'Semi-detached house': 'semi-detached', 'Detached house': 'detached'}
    rows = []
    for i in range(15):
        ad = address(rng, 'NL')
        typ = rng.choice(list(types))
        living = rng.randint(48, 95) if typ == 'Apartment' else rng.randint(90, 220)
        plot = None if typ == 'Apartment' else rng.randrange(110, 640, 5)
        rows.append(dict(ref='HR-%05d' % (20411 + i * 3), street=ad['street'], no=ad['no'], pc=ad['pc'], city=ad['city'], typ=typ,
                         living=living, plot=plot, beds=max(1, living // 32), built=rng.randint(1905, 2019), label=rng.choice('AABBCCDEFG'),
                         price=rng.randrange(189000, 785000, 5000), avail=D(2025, rng.randint(6, 11), rng.choice([1, 15])),
                         garden='No' if typ == 'Apartment' else rng.choice(['Yes', 'Yes', 'No']),
                         status=rng.choice(['Available', 'Available', 'Under offer']), _view=rng.randint(0, 14)))
    t = Target(
        [TC('ref', 'Listing ref', '@', 11), TC('street', 'Street', width=16), TC('no', 'House number', '@', 8), TC('pc', 'Postcode', '@', 9),
         TC('city', 'City', width=13), TC('typ', 'Property type', width=19, dv='Property type'), TC('living', 'Living area (m2)', '#,##0', 9),
         TC('plot', 'Plot area (m2)', '#,##0', 9), TC('beds', 'Bedrooms', '0', 9), TC('built', 'Year built', '0', 8),
         TC('label', 'Energy label', width=8, dv='Energy label'), TC('price', 'Asking price', '€ #,##0', 13),
         TC('avail', 'Available from', 'dd/mm/yyyy', 12), TC('garden', 'Garden', width=8, dv='Yes or No'), TC('status', 'Status', width=12, dv='Status')],
        sheet='Listings', color='FFE699',
        lists={'Property type': list(types), 'Energy label': list('ABCDEFG'), 'Yes or No': YES, 'Status': ['Available', 'Under offer']},
        instructions=['Instructions', 'One row per property. Areas in m2 as whole numbers. Year built is a 4-digit year, not a date.',
                      'Asking price in EUR as a number; the cell format adds the symbol.'])
    a = X('source_a_roosenboom_aanbod.xlsx', [
        ('Ref', lambda r: r['ref']), ('Address', lambda r: '%s %s, %s %s' % (r['street'], r['no'], r['pc'], r['city'])),
        ('Type', lambda r: types[r['typ']]), ('Living area', lambda r: '%d m²' % r['living']), ('Plot', lambda r: '%d m²' % r['plot'] if r['plot'] else '-'),
        ('Beds', lambda r: r['beds']), ('Built', lambda r: D(r['built'], 1, 1), 'dd-mm-yyyy'), ('Label', lambda r: r['label']),
        ('Price', lambda r: '€ %s k.k.' % eu(r['price'], 0)), ('Available', lambda r: r['avail'].strftime('%d-%m-%Y')),
        ('Garden', lambda r: 'ja' if r['garden'] == 'Yes' else 'nee'), ('Status', lambda r: r['status'].lower()),
        ('Agent', lambda r: 'L. Roosenboom'), ('Viewings', lambda r: r['_view'])], sheet='Aanbod')
    b = X('source_b_roosenboom_feed.csv', [
        ('ref', lambda r: r['ref']), ('street', lambda r: r['street']), ('number', lambda r: r['no']), ('postcode', lambda r: r['pc']),
        ('city', lambda r: r['city'].upper()), ('type', lambda r: r['typ']), ('living_sqft', lambda r: int(round(r['living'] / 0.092903))),
        ('plot_sqft', lambda r: int(round(r['plot'] / 0.092903)) if r['plot'] else None), ('bedrooms', lambda r: r['beds']),
        ('year_built', lambda r: r['built']), ('energy_label', lambda r: r['label']), ('price', lambda r: 'EUR ' + us(r['price'], 0)),
        ('available_from', lambda r: r['avail'].isoformat()), ('garden', lambda r: r['garden'] == 'Yes'), ('status', lambda r: r['status'])])
    return dict(
        no=21, slug='property-listings', title='Property listings', receiver='Havenstad Property Portal (invented)',
        sender='Makelaardij Roosenboom', target_name='target_havenstad_listings.xlsx', target=t, rows=rows, sources=[a, b],
        scenario='Estate agent Makelaardij Roosenboom uploads 15 listings to the invented Havenstad Property Portal, '
                 'which has a template with five dropdown columns.',
        src_desc=['A (xlsx): address in one field, areas as text with unit ("85 m²"), price as text ("€ 349.000 k.k."), '
                  'build year as a date (01-01-1987), garden as ja/nee, lower-case list values.',
                  'B (csv, comma): split address, areas in square feet, price as "EUR 349,000" text, year as a number, TRUE/FALSE.'],
        mapping=[('Listing ref, Bedrooms, Energy label', 'Ref, Beds, Label', 'copy'),
                 ('Street, House number, Postcode, City', 'Address', 'split "Street No, 1234 AB City"'),
                 ('Property type', 'Type', 'apartment = Apartment, terraced = Terraced house, semi-detached = Semi-detached house, detached = Detached house'),
                 ('Living area (m2)', 'Living area', 'number from "85 m²"'), ('Plot area (m2)', 'Plot', 'number from text; "-" stays empty'),
                 ('Year built', 'Built', 'year of the date (01-01-1987 to 1987)'),
                 ('Asking price', 'Price', '"€ 349.000 k.k." to 349000 (the dot is a thousands separator)'),
                 ('Available from', 'Available', 'text dd-mm-yyyy to date'), ('Garden', 'Garden', 'ja = Yes, nee = No'),
                 ('Status', 'Status', 'capitalise to match the list')],
        traps=['"€ 349.000" read with a decimal point becomes 349.',
               'Year built must be the number 1987, not a date and not a serial number.',
               'A Dutch postcode has a space inside ("3811 CV"); the city follows it.',
               'Agent and Viewings are not asked for.'],
        feat='d_year d_dmy d_text u_area c_eur c_text s_addr x_case k_bool k_cat extra',
        diff='address split, areas as text or sq ft, price as European text, year from a date, ja/nee, five dropdowns')


def case_22():
    rng = random.Random(122)
    lv = ['Beginner', 'Intermediate', 'Advanced']
    sex = {'F': ('female', 'w'), 'M': ('male', 'm'), 'X': ('diverse', 'd')}
    rows, used = [], set()
    for i in range(20):
        while True:
            fn, ln = rng.choice(FIRST), rng.choice(LAST[:24])
            if (fn, ln) not in used:
                used.add((fn, ln))
                break
        ad = address(rng, 'DE')
        gf = rng.choice(FIRST)
        rows.append(dict(first=fn, last=ln, dob=D(rng.randint(2009, 2017), rng.randint(1, 12), rng.randint(1, 28)),
                         gender='X' if i == 7 else rng.choice(['F', 'M']), pc=ad['pc'], city=ad['city'],
                         course=rng.choice(['Piano', 'Violin', 'Guitar', 'Drums', 'Voice']), level=rng.choice(lv),
                         start=D(2025, 9, 1) if i % 4 else D(2025, 10, 6), gname='%s %s' % (gf, ln),
                         gmail=email(gf, ln, rng.choice(['mail.example', 'post.example', 'familie.example'])),
                         consent=rng.choice(['Yes', 'Yes', 'No']), _paid=rng.choice(['yes', 'yes', 'no'])))
    t = Target(
        [TC('first', 'First name', width=12), TC('last', 'Last name', width=14), TC('dob', 'Date of birth', 'd mmm yyyy', 13),
         TC('gender', 'Gender', width=8, dv='Gender'), TC('pc', 'Postcode', '@', 9), TC('city', 'City', width=12),
         TC('course', 'Course', width=10, dv='Course'), TC('level', 'Level', width=13, dv='Level'), TC('start', 'Start date', 'd mmm yyyy', 13),
         TC('gname', 'Guardian name', width=20), TC('gmail', 'Guardian email', width=32), TC('emerg', 'Emergency phone', '@', 16),
         TC('consent', 'Photo consent', width=9, dv='Yes or No')],
        sheet='Enrolments', color='E4DFEC',
        lists={'Gender': ['F', 'M', 'X'], 'Course': ['Piano', 'Violin', 'Guitar', 'Drums', 'Voice'], 'Level': lv, 'Yes or No': YES},
        instructions=['Instructions', 'All columns are required, including Emergency phone.', 'Postcode is a text cell (German postcodes can start with 0).'])
    a = X('source_a_partner_school_registrations.xlsx', [
        ('Student', lambda r: '%s, %s' % (r['last'], r['first'])), ('Born', lambda r: r['dob'].strftime('%d.%m.%Y')),
        ('Sex', lambda r: sex[r['gender']][0]), ('ZIP', lambda r: int(r['pc'])), ('Town', lambda r: r['city']),
        ('Instrument', lambda r: r['course']), ('Level', lambda r: lv.index(r['level']) + 1), ('Start', lambda r: r['start'], 'dd.mm.yyyy'),
        ('Parent', lambda r: r['gname']), ('Parent e-mail', lambda r: r['gmail']), ('Photos OK', lambda r: r['consent'].lower()),
        ('Fee paid', lambda r: r['_paid'])], sheet='Registrations')
    b = X('source_b_partner_school_form_responses.csv', [
        ('first_name', lambda r: r['first']), ('last_name', lambda r: r['last']), ('dob', lambda r: r['dob'].isoformat()),
        ('gender', lambda r: sex[r['gender']][1]), ('zip', lambda r: r['pc']), ('city', lambda r: r['city']), ('course', lambda r: r['course'].lower()),
        ('level', lambda r: r['level']), ('start', lambda r: r['start'].strftime('%d.%m.%Y')), ('guardian', lambda r: r['gname']),
        ('guardian_email', lambda r: r['gmail']), ('photo_consent', lambda r: 1 if r['consent'] == 'Yes' else 0)], delim=';')
    return dict(
        no=22, slug='student-enrolment-import', title='Student enrolment import', receiver='Rhine Valley Music Academy',
        sender='a partner school', target_name='target_rhinevalley_enrolment_import.xlsx', target=t, rows=rows, sources=[a, b],
        scenario='Rhine Valley Music Academy enrols 20 pupils of a partner school. Its student system only takes the '
                 'academy template, in which every column is required.',
        src_desc=['A (xlsx): name as "Last, First", date of birth as dd.mm.yyyy text, ZIP as a number, level as 1/2/3, sex in words.',
                  'B (csv, semicolon, form responses): split names, ISO date of birth, w/m/d, consent as 1/0, lower-case course.'],
        mapping=[('First name, Last name', 'Student', 'split "Last, First" on the comma'), ('Date of birth', 'Born', 'text dd.mm.yyyy to date, shown as d mmm yyyy'),
                 ('Gender', 'Sex', 'female = F, male = M, diverse = X'), ('Postcode', 'ZIP', 'pad to 5 digits, text (1067 to 01067)'),
                 ('City', 'Town', 'copy'), ('Course', 'Instrument', 'copy; must match the list'),
                 ('Level', 'Level', '1 = Beginner, 2 = Intermediate, 3 = Advanced'), ('Start date', 'Start', 'copy date; target format d mmm yyyy'),
                 ('Guardian name, Guardian email', 'Parent, Parent e-mail', 'copy'), ('Emergency phone', '(not in source)', 'leave empty'),
                 ('Photo consent', 'Photos OK', 'yes = Yes, no = No')],
        traps=['Postcodes of Dresden, Leipzig and Halle start with 0 and have 4 digits in source A.',
               'The level numbers have no literal match in the dropdown.',
               'Fee paid looks like a yes/no consent column but is not asked for.'],
        notes=['Required column not in any source: Emergency phone. The expected file leaves it empty; a tool should flag it.'],
        feat='d_dmon d_text s_name x_zero k_cat k_bool missing extra',
        diff='"Last, First" split, date of birth as text, postcode leading zeros, level number to list value, required column missing')


def case_23():
    rng = random.Random(123)
    cats = {'PERS': 'Personnel', 'TRAV': 'Travel', 'EQUI': 'Equipment', 'MATE': 'Materials', 'SUBC': 'Subcontracting', 'OVER': 'Overheads'}
    lines = [('PERS', 'Project coordinator, 0.4 FTE'), ('PERS', 'Workshop leaders, freelance hours'), ('PERS', 'Technician, 120 hours'),
             ('TRAV', 'Travel for visiting companies'), ('TRAV', 'Local transport for school groups'), ('EQUI', 'LED stage lighting set'),
             ('EQUI', 'Wireless microphones'), ('MATE', 'Set and costume materials'), ('MATE', 'Printed programmes and posters'),
             ('SUBC', 'Video registration'), ('SUBC', 'Accessibility audit'), ('OVER', 'Overheads, flat rate')]
    rows = []
    for code, line in lines:
        budget = rng.randrange(1500, 32000, 250) * 100
        actual = int(budget * rng.uniform(0.62, 1.08))
        share = rng.choice([0, 25, 25, 40, 50])
        rows.append(dict(year=2025, cat=cats[code], line=line, budget=budget / 100.0, actual=actual / 100.0, share=share / 100.0,
                         last=D(2025, rng.randint(8, 11), rng.randint(1, 28)), notes='Overspend approved by e-mail of 3 October' if actual > budget * 1.04 else None,
                         _code=code, _share=share))
    t = Target(
        [TC('year', 'Budget year', '0', 8), TC('cat', 'Cost category', width=15, dv='Cost category'), TC('line', 'Budget line', width=34),
         TC('budget', 'Approved budget', '€ #,##0.00', 14), TC('actual', 'Actual spend', '€ #,##0.00', 14),
         TC('var', 'Variance', '€ #,##0.00', 13, formula='=IF(D{r}="","",D{r}-E{r})'),
         TC('pct', 'Spent %', '0.0%', 9, formula='=IF(OR(D{r}="",D{r}=0),"",E{r}/D{r})'), TC('share', 'Co-funding share', '0%', 10),
         TC('last', 'Last invoice date', 'd mmm yyyy', 13), TC('notes', 'Notes', width=36)],
        sheet='Budget report', header_row=7, color='BDD7EE',
        title=['Meridian Arts Foundation', 'Financial report: project grants 2025', 'Grant reference: MAF-2025-0188',
               'Grantee: Stichting Buurttheater De Kade', 'Fill in the white columns only. Variance and Spent % are calculated.'],
        lists={'Cost category': list(cats.values())})
    a = X('source_a_dekade_project_ledger.csv', [
        ('Year', lambda r: r['year']), ('Cat', lambda r: r['_code']), ('Line', lambda r: r['line']), ('Budget', lambda r: eu(r['budget'])),
        ('Actual', lambda r: eu(r['actual'])), ('Remaining', lambda r: eu(r['budget'] - r['actual'])), ('Own share %', lambda r: r['_share']),
        ('Last booking', lambda r: r['last'].strftime('%d-%m-%Y')), ('Cost centre', lambda r: '2025-OP'), ('Remark', lambda r: r['notes'])], delim=';')
    b = X('source_b_dekade_budget_overview.xlsx', [
        ('Period', lambda r: 'FY2025'), ('Category', lambda r: r['cat']), ('Description', lambda r: r['line']),
        ('Budget', lambda r: r['budget'], '#,##0.00'), ('Spent', lambda r: r['actual'], '#,##0.00'), ('Co-funding', lambda r: '%d%%' % r['_share']),
        ('Last invoice', lambda r: r['last'], 'dd/mm/yyyy'), ('Remark', lambda r: r['notes'])], sheet='Overview',
        title=['Buurttheater De Kade', 'Project ledger Open Podium 2025'],
        footer=[['Total', None, None, round(sum(r['budget'] for r in rows), 2), round(sum(r['actual'] for r in rows), 2)]])
    return dict(
        no=23, slug='grant-budget-report', title='Grant budget report', receiver='Meridian Arts Foundation',
        sender='Stichting Buurttheater De Kade', target_name='target_meridian_budget_report.xlsx', target=t, rows=rows, sources=[a, b],
        scenario='Funder Meridian Arts Foundation wants the financial report of a 2025 project grant in its template. '
                 'Title block on rows 1 to 5, header on row 7, two formula columns.',
        src_desc=['A (csv, semicolon, ledger export): European text numbers ("12.500,00"), category codes, own share as '
                  'a plain number, dates as dd-mm-yyyy, its own Remaining column.',
                  'B (xlsx): title block, period as "FY2025", category names, share as "25%" text, and a Total row below the data.'],
        mapping=[('Budget year', 'Year', 'copy (a year, not a date)'),
                 ('Cost category', 'Cat', 'PERS = Personnel, TRAV = Travel, EQUI = Equipment, MATE = Materials, SUBC = Subcontracting, OVER = Overheads'),
                 ('Budget line', 'Line', 'copy'), ('Approved budget', 'Budget', '"12.500,00" to 12500.00'), ('Actual spend', 'Actual', '"11.234,56" to 11234.56'),
                 ('Variance, Spent %', '(formulas in template)', 'do not write; Remaining is not copied'),
                 ('Co-funding share', 'Own share %', '25 to 0.25'), ('Last invoice date', 'Last booking', 'text dd-mm-yyyy to date, shown as d mmm yyyy'),
                 ('Notes', 'Remark', 'copy')],
        traps=['The source has its own Remaining column; the template calculates Variance itself.',
               'Source B ends with a Total row that is not a budget line.',
               '"FY2025" must become the number 2025.',
               'Rows with a 0% share must show 0%, not stay empty.'],
        feat='d_year d_dmon d_text c_eur c_eutext p_pct k_cat extra',
        diff='title block, formula columns, European text numbers, year only, category codes, total row in source B')


def case_24():
    rng = random.Random(124)
    meters = [('E-100234', 'Electricity', 'kWh', 'MWh', True), ('H-200871', 'Heat', 'GJ', 'MWh', True),
              ('G-300415', 'Gas', 'm3', 'm3', False), ('W-400962', 'Water', 'l', 'm3', False)]
    switch = D(2025, 3, 30)
    rows = []
    for mid, typ, sunit, tunit, utc in meters:
        cum = {'kWh': 1482300, 'GJ': 9120.5, 'm3': 48211.317, 'l': 7310450}[sunit]
        for i in range(10):
            d = D(2025, 3, 15) + dt.timedelta(days=3 * i)
            off = 2 if d >= switch else 1
            cum += {'kWh': rng.randint(900, 1600), 'GJ': round(rng.uniform(18, 44), 2), 'm3': round(rng.uniform(120, 310), 3), 'l': rng.randint(9000, 21000)}[sunit]
            cum = round(cum, 3)
            # UTC loggers read at 05:00:00 UTC; local loggers read at 06:00:00 local time (CET or CEST).
            ts = dt.datetime(d.year, d.month, d.day, 5 if utc else 6 - off)
            val = {'kWh': cum / 1000.0, 'GJ': round(cum / 3.6, 3), 'm3': cum, 'l': cum / 1000.0}[sunit]
            est = typ == 'Water' and i == 4
            rows.append(dict(meter=mid, building='Stadhuys Offices, block %s' % ('A' if typ in ('Electricity', 'Gas') else 'B'), typ=typ, ts=ts,
                             value=val, unit=tunit, read='Estimated' if est else 'Actual', _cum=cum, _sunit=sunit, _utc=utc, _off=off,
                             _local=dt.datetime(d.year, d.month, d.day, 5 + off if utc else 6)))
    rows.sort(key=lambda r: (r['ts'].date(), r['meter']))
    t = Target(
        [TC('meter', 'Meter ID', '@', 12), TC('building', 'Building', width=26), TC('typ', 'Meter type', width=12, dv='Meter type'),
         TC('ts', 'Reading timestamp (UTC)', 'yyyy-mm-dd hh:mm:ss', 21), TC('value', 'Reading value', '#,##0.000', 14),
         TC('unit', 'Unit', width=7, dv='Unit'), TC('read', 'Read type', width=11, dv='Read type')],
        sheet='Readings', color='C6E0B4',
        lists={'Meter type': ['Electricity', 'Heat', 'Gas', 'Water'], 'Unit': ['MWh', 'm3'], 'Read type': ['Actual', 'Estimated']},
        instructions=['Instructions', 'Timestamps in UTC, date and time in one cell.', 'Electricity and heat in MWh; gas and water in m3. Three decimals.'])
    a = X('source_a_stadhuys_logger_export.xlsx', [
        ('Meter', lambda r: r['meter']), ('Building', lambda r: r['building']), ('Type', lambda r: r['typ']),
        ('Date', lambda r: (r['ts'] if r['_utc'] else r['_local']).date(), 'dd-mm-yyyy'),
        ('Time', lambda r: (r['ts'] if r['_utc'] else r['_local']).time(), 'hh:mm:ss'),
        ('TZ', lambda r: 'UTC' if r['_utc'] else ('CEST' if r['_off'] == 2 else 'CET')), ('Reading', lambda r: r['_cum']),
        ('Unit', lambda r: r['_sunit']), ('Quality', lambda r: r['read'][0]), ('Logger serial', lambda r: 'LG-' + r['meter'][2:])],
        sheet='Export')
    b = X('source_b_stadhuys_portal_download.csv', [
        ('meter_id', lambda r: r['meter']), ('building', lambda r: r['building']), ('type', lambda r: r['typ'].lower()),
        ('timestamp', lambda r: r['_local'].isoformat() + '+0%d:00' % r['_off']), ('value', lambda r: '%.3f' % r['value']),
        ('unit', lambda r: r['unit']), ('estimated', lambda r: 1 if r['read'] == 'Estimated' else 0)])
    return dict(
        no=24, slug='meter-readings', title='Meter readings', receiver='Calder Energy Monitoring', sender='Stadhuys Offices (building manager)',
        target_name='target_calder_meter_readings.xlsx', target=t, rows=rows, sources=[a, b],
        scenario='Calder Energy Monitoring collects meter readings of Stadhuys Offices from 15 March to 11 April 2025. '
                 'The template wants one UTC timestamp per reading. The period includes the switch to summer time on 30 March.',
        src_desc=['A (xlsx, logger export): date and time in two cells plus a TZ column; two loggers record in UTC, two '
                  'in local time (CET or CEST). Units per row: kWh, GJ, m3, l.',
                  'B (csv, comma, portal download): ISO 8601 local timestamps with offset (2025-03-15T06:00:00+01:00), values already in target units.'],
        mapping=[('Meter ID', 'Meter', 'copy'), ('Building', 'Building', 'copy'), ('Meter type', 'Type', 'copy'),
                 ('Reading timestamp (UTC)', 'Date, Time, TZ', 'combine date and time; UTC as is, CET minus 1 hour, CEST minus 2 hours'),
                 ('Reading value', 'Reading, Unit', 'kWh / 1000; GJ / 3.6; l / 1000; m3 as is; 3 decimals'),
                 ('Unit', 'Unit', 'kWh and GJ = MWh; l and m3 = m3'), ('Read type', 'Quality', 'A = Actual, E = Estimated')],
        traps=['Rows marked UTC must not be shifted; local rows must be, and the offset changes on 30 March.',
               'Two source cells (date, time) fill one target cell.',
               'The unit, and so the conversion factor, differs per row.',
               'Logger serial is not asked for.'],
        feat='d_iso t_hms t_dt t_tz u_energy u_vol u_unitcol u_mixed k_cat extra',
        diff='time zone per row (UTC, CET, CEST), date+time merge, unit per row (kWh, GJ, l, m3), ISO timestamps (B)')


def case_25():
    c = case_01()
    t = c['target']
    t.logo = ('Brightwater', 'F1')
    t.textbox = ('Deadline: return this file by 31 January 2026', (5, 3), (8, 5))
    c.update(
        no=25, slug='template-with-logo-and-text-box', title='Template with a logo and a text box',
        target_name='target_brightwater_energy_request_with_logo.xlsx',
        scenario='The same energy data request as case 01, but Brightwater\'s template carries the company logo at the '
                 'top right and a yellow text box with the return deadline. The data, sources and mapping are those of '
                 'case 01; this case tests what happens to pictures and drawings in the template.',
        traps=case_01()['traps'][:2] + [
            'The filled file must still show the logo. openpyxl keeps pictures only when Pillow is installed.',
            'openpyxl always drops text boxes and shapes. anyexcel keeps the logo, loses the text box, and warns '
            'about that as soon as the template is added.'],
        notes=['The expected file keeps both the logo and the text box, as a filled template ideally would. Scoring '
               'compares cell values only, so a result without the text box still scores as correct.'],
        diff='logo picture and text box in the template, otherwise as case 01')
    c['feat'] += ' pic'
    return c


CASES = [case_01, case_02, case_03, case_04, case_05, case_06, case_07, case_08, case_09, case_10, case_11, case_12,
         case_13, case_14, case_15, case_16, case_17, case_18, case_19, case_20, case_21, case_22, case_23, case_24,
         case_25]

# ---------------------------------------------------------------- README and case.md

# (key, label in the coverage matrix, minimum number of cases)
FEATURES = [
    ('d_iso', 'Date cells shown as yyyy-mm-dd', 2), ('d_dmy', 'Date cells shown as dd/mm/yyyy', 2),
    ('d_mdy', 'Date cells shown as mm/dd/yyyy', 2), ('d_dmon', 'Date cells shown as d mmm yyyy', 2),
    ('d_text', 'Dates stored as text in a source', 2), ('d_year', 'Year only', 2), ('d_week', 'Year + week number', 2),
    ('d_month', 'Month name + year', 2), ('d_serial', 'Excel serial numbers in General cells', 2),
    ('t_hm', 'Times as hh:mm', 2), ('t_hms', 'Times as hh:mm:ss', 2), ('t_ampm', 'Times with AM/PM', 2),
    ('t_dur', 'Durations as [h]:mm', 2), ('t_dech', 'Decimal hours', 2), ('t_min', 'Minutes as whole numbers', 2),
    ('t_dt', 'Date + time in one cell vs two', 2), ('t_tz', 'Time zone (UTC vs local, with a TZ column)', 1),
    ('c_eur', 'EUR currency format', 2), ('c_usd', 'USD currency format', 2), ('c_gbp', 'GBP currency format', 2),
    ('c_text', 'Amounts as text with a symbol', 2), ('c_eutext', 'European text numbers such as 1.234,56', 2),
    ('c_code', 'Separate currency-code column', 2), ('c_conv', 'Currency conversion at a dated official rate', 1),
    ('p_pct', 'Percentages: 0.85 in a % cell vs 85 vs "85%" text', 2),
    ('u_mass', 'Mass: kg / t / lb / g', 2), ('u_vol', 'Volume: l / m3 / gallon', 2), ('u_energy', 'Energy: kWh / MWh / GJ', 2),
    ('u_len', 'Length: cm / mm / inch', 2), ('u_area', 'Area: m2 (and sq ft)', 2), ('u_temp', 'Temperature: °C / °F', 2),
    ('u_pack', 'Pieces vs boxes with a pack size', 2), ('u_unitcol', 'Unit in a separate column', 2),
    ('u_mixed', 'Unit differs per row', 2),
    ('x_phone', 'Phone numbers national vs international', 2), ('x_zero', 'Codes with leading zeros (text)', 2),
    ('x_ean', 'EAN/GTIN 13-digit codes', 2), ('x_iban', 'IBAN-like codes (fake)', 2), ('x_case', 'Upper/lower case rules', 2),
    ('s_name', 'Full name vs first and last name', 2), ('s_addr', 'One address field vs split fields', 2),
    ('k_country', 'Country name vs alpha-2 vs alpha-3', 2), ('k_bool', 'Yes/No vs TRUE/FALSE vs J/N', 2),
    ('k_cat', 'Values that must match a list', 2),
    ('dv', 'Dropdown lists (data validation) from a Lists sheet', 2), ('instr', 'Instructions sheet', 2),
    ('hidden', 'Hidden sheet', 2), ('title', 'Header not on row 1 (title block)', 3), ('tworow', 'Two-row merged header', 2),
    ('formula', 'Formula columns to leave alone', 3), ('missing', 'Required column not in any source', 3),
    ('extra', 'Source columns the target does not ask for', 13), ('multisheet', 'Source with several sheets, one relevant', 2),
    ('stack', 'Stacking: sources combined into one target', 3), ('calc', 'Calculated target column', 3),
    ('csv_target', 'CSV target', 3), ('n500', 'About 500 rows', 2), ('n3000', 'About 3,000 rows', 1),
    ('l_nl', 'Dutch source headers', 2), ('l_de', 'German source headers', 2),
    ('csv_semi', 'CSV source with ; and decimal comma', 2), ('csv_comma', 'CSV source with ,', 2),
    ('pic', 'Picture (logo) and text box in the template', 1)]


def case_features(c):
    f = set(c['feat'].split()) | c['target'].features()
    if c.get('stack'):
        f.add('stack')
    for s in c['sources']:
        if s['name'].endswith('.csv'):
            f.add('csv_semi' if s.get('delim') == ';' else 'csv_comma')
    unknown = f - set(k for k, _, _ in FEATURES)
    assert not unknown, unknown
    return f


def folder_name(c):
    return '%02d-%s' % (c['no'], c['slug'])


def case_md(c):
    out = ['# %02d %s' % (c['no'], c['title']), '', c['scenario'], '', 'Sources:', '']
    out += ['- ' + s for s in c['src_desc']]
    out += ['', 'Mapping for source A:', '', '| Target column | Source A column | Conversion |', '|---|---|---|']
    out += ['| %s | %s | %s |' % m for m in c['mapping']]
    out += ['', 'Traps:', ''] + ['- ' + s for s in c['traps']]
    if c.get('notes'):
        out += [''] + c['notes']
    return '\n'.join(out) + '\n'


def source_summary(c):
    parts = []
    for s in c['sources']:
        letter = s['name'].split('_')[1].upper()
        kind = 'xlsx' if s['name'].endswith('.xlsx') else 'csv (%s)' % s.get('delim', ',')
        parts.append('%s %s' % (letter, kind))
    return ', '.join(parts)


def readme(cases):
    n_files = sum(len(os.listdir(os.path.join(OUT, folder_name(c)))) for c in cases)
    out = ['# Example files for anyexcel.org', '',
           'This folder holds %d test cases. Each case has an empty target template, two or three source files with '
           'the same kind of data in other layouts, the expected result, and a short description.' % len(cases),
           'Real-life files are not available yet; this set stands in for them.',
           'Everything is fictional: companies, people, addresses, phone numbers, emails, IBANs, VAT numbers and IDs. '
           'No template imitates the form of a real company, marketplace or authority.', '',
           'The files are generated by `tools/make_example_files.py`. Do not edit them by hand; change the script and '
           'run it again. The script deletes this folder and writes it again, with the same result every time.', '',
           'Total: %d case folders, %d files in them, plus this README.' % (len(cases), n_files), '',
           '## Files in a case folder', '',
           '- `target_<receiver>_<what>.xlsx` or `.csv`: the empty template of the receiver.',
           '- `source_a_...`, `source_b_...`, sometimes `source_c_...`: the data of the sender, each in a different layout.',
           '- `expected_from_source_a.xlsx` or `.csv`: the target template filled correctly from source A.',
           '- `expected_from_all_sources.xlsx`: only in the three stacking cases; sources A, B and C appended in that order.',
           '- `case.md`: scenario, sources, column mapping for source A, and traps.', '',
           '## Conventions', '',
           '- In all non-stacking cases every source holds the same records. Source B is meant to give the same target '
           'values as source A for the columns it contains; where it uses another unit, its values are rounded finely '
           'enough for that. Only the result for source A is supplied as a file.',
           '- Postcodes, phone area codes and cities are combined at random; they do not match real geography.',
           '- xlsx templates have 100 pre-formatted data rows (number formats, formulas). Dropdowns cover 5,000 rows. '
           'Expected files extend the formats to all data rows.',
           '- Formula cells are written without cached results. They show values after opening in a spreadsheet program.',
           '- Durations are stored as a fraction of a day (8 hours = 0.3333) with the format `[h]:mm`.',
           '- Rounding is always stated in `case.md`. Values are rounded half to even on the binary value, as Python does.',
           '- CSV targets and comma-separated sources: UTF-8, LF line ends, decimal point. Semicolon-separated sources: '
           'UTF-8 with BOM, CRLF line ends, decimal comma, as exported by European software.',
           '- Units are in the column header in most files ("Weight (kg)"); the matrix marks the cases where the unit '
           'is in its own column or differs per row.',
           '- Required target columns that no source can fill are left empty in the expected file and are named in `case.md`.', '',
           '## Index', '', '| No | Use case | Receiver | Target | Rows | Sources | Difficulties |', '|---|---|---|---|---|---|---|']
    for c in cases:
        rows = '%d' % len(c['rows'])
        if c.get('stack'):
            rows = '%d (A: %d)' % (len(c['rows']), sum(1 for r in c['rows'] if r['_part'] == 'a'))
        out.append('| %02d | %s | %s | %s | %s | %s | %s |' % (
            c['no'], c['title'], c['receiver'], c['target'].kind, rows, source_summary(c), c['diff']))
    out += ['', '## Coverage matrix', '', 'x = the case covers this format or feature, in the target, in a source, or in the conversion between them.', '',
            '| Format or feature | ' + ' | '.join('%02d' % c['no'] for c in cases) + ' |', '|---|' + '---|' * len(cases)]
    feats = [case_features(c) for c in cases]
    for key, label, _ in FEATURES:
        out.append('| %s | ' % label + ' | '.join('x' if key in f else ' ' for f in feats) + ' |')
    return '\n'.join(out) + '\n'


# ---------------------------------------------------------------- generate


def part_rows(c, letter):
    return [r for r in c['rows'] if r['_part'] == letter] if c.get('stack') else c['rows']


def generate():
    if os.path.isdir(OUT):
        shutil.rmtree(OUT)
    cases = [f() for f in CASES]
    for c in cases:
        folder = os.path.join(OUT, folder_name(c))
        os.makedirs(folder)
        t = c['target']
        ext = '.' + t.kind
        write_target(os.path.join(folder, c['target_name']), t, [])
        for s in c['sources']:
            write_source(os.path.join(folder, s['name']), s, part_rows(c, s['name'].split('_')[1]))
        write_target(os.path.join(folder, 'expected_from_source_a' + ext), t, part_rows(c, 'a'))
        if c.get('stack'):
            write_target(os.path.join(folder, 'expected_from_all_sources' + ext), t, c['rows'])
        with open(os.path.join(folder, 'case.md'), 'w', encoding='utf-8') as f:
            f.write(case_md(c))
    with open(os.path.join(OUT, 'README.md'), 'w', encoding='utf-8') as f:
        f.write(readme(cases))
    print('wrote %d cases to %s' % (len(cases), OUT))


# ---------------------------------------------------------------- check


def matrix_from_readme():
    """Read the coverage matrix back from README.md: label -> set of case numbers."""
    m = {}
    with open(os.path.join(OUT, 'README.md'), encoding='utf-8') as f:
        lines = f.read().split('\n')
    start = lines.index('## Coverage matrix')
    for line in lines[start:]:
        cells = [x.strip() for x in line.strip().strip('|').split('|')]
        if len(cells) == len(CASES) + 1 and cells[0] not in ('Format or feature', '---'):
            m[cells[0]] = set(i + 1 for i, x in enumerate(cells[1:]) if x == 'x')
    return m


def compare_xlsx(tp, ep, t, nrows):
    wt, we = load_workbook(tp), load_workbook(ep)
    assert wt.sheetnames == we.sheetnames, 'sheet names differ'
    hr = t.header_row
    for name in wt.sheetnames:
        a, b = wt[name], we[name]
        assert a.sheet_state == b.sheet_state, 'sheet state'
        assert a.freeze_panes == b.freeze_panes, 'freeze panes'
        assert sorted(str(x) for x in a.merged_cells.ranges) == sorted(str(x) for x in b.merged_cells.ranges), 'merged cells'
        dva = sorted((str(d.sqref), d.formula1) for d in a.data_validations.dataValidation)
        dvb = sorted((str(d.sqref), d.formula1) for d in b.data_validations.dataValidation)
        assert dva == dvb, 'data validation'
        assert dict((k, v.width) for k, v in a.column_dimensions.items()) == dict((k, v.width) for k, v in b.column_dimensions.items()), 'widths'
        data = name == t.sheet
        last = hr if data else max(a.max_row, b.max_row)
        ncol = max(a.max_column, b.max_column)
        for r in range(1, last + 1):
            for col in range(1, ncol + 1):
                ca, cb = a.cell(r, col), b.cell(r, col)
                assert ca.value == cb.value, '%s!%s value' % (name, ca.coordinate)
                assert ca.number_format == cb.number_format, '%s!%s number format' % (name, ca.coordinate)
        if data:
            assert [a.cell(hr, j + 1).value for j in range(len(t.cols))] == [c.header for c in t.cols], 'header row'
            for r in range(hr + 1, a.max_row + 1):
                for j, col in enumerate(t.cols, 1):
                    ca, cb = a.cell(r, j), b.cell(r, j)
                    assert ca.number_format == cb.number_format == col.fmt, '%s!%s data cell format' % (name, ca.coordinate)
                    if col.formula:
                        assert ca.value == cb.value and str(ca.value).startswith('='), 'formula changed at ' + ca.coordinate
                    else:
                        assert ca.value is None, 'template not empty at ' + ca.coordinate
            plain = [j for j, col in enumerate(t.cols, 1) if not col.formula]
            filled = sum(1 for r in range(hr + 1, b.max_row + 1) if any(b.cell(r, j).value is not None for j in plain))
            assert filled == nrows, 'expected %d data rows, found %d' % (nrows, filled)
            for j, col in enumerate(t.cols, 1):
                if col.formula:
                    for r in range(hr + 1, hr + 1 + nrows):
                        assert str(b.cell(r, j).value).startswith('='), 'formula missing at row %d' % r
                else:
                    for r in range(hr + 1, hr + 1 + nrows):
                        assert b.cell(r, j).number_format == col.fmt, 'format at row %d' % r


def read_csv(path, delim=','):
    with open(path, newline='', encoding='utf-8-sig') as f:
        return list(csv.reader(f, delimiter=delim))


def check():
    cases = [f() for f in CASES]
    folders = sorted(d for d in os.listdir(OUT) if os.path.isdir(os.path.join(OUT, d)))
    assert len(folders) == len(CASES) == len(cases), 'need %d case folders, found %d' % (len(CASES), len(folders))
    assert folders == [folder_name(c) for c in cases], 'folder names'
    assert sorted(os.listdir(OUT)) == sorted(folders + ['README.md']), 'unexpected entries in example-files/'
    matrix = matrix_from_readme()
    label = dict((k, lab) for k, lab, _ in FEATURES)
    total_files, csv_sources, md_lines = 1, 0, []
    for c in cases:
        no, t = c['no'], c['target']
        folder = os.path.join(OUT, folder_name(c))
        files = sorted(os.listdir(folder))
        total_files += len(files)
        targets = [f for f in files if f.startswith('target_')]
        sources = [f for f in files if re.match(r'source_[abc]_', f)]
        expected = [f for f in files if f.startswith('expected_')]
        stack = no in matrix[label['stack']]
        ext = '.' + t.kind
        assert re.match(r'^\d\d-[a-z0-9-]+$', folder_name(c))
        assert len(targets) == 1 and targets[0].endswith(ext), 'exactly one target'
        assert 2 <= len(sources) <= 3 and [s.split('_')[1] for s in sources] == list('abc')[:len(sources)], 'sources'
        want = ['expected_from_all_sources' + ext] * stack + ['expected_from_source_a' + ext]
        assert expected == want, 'expected files %s' % expected
        assert stack == bool(c.get('stack')) and (not stack or len(sources) == 3), 'stacking'
        assert sorted(files) == sorted(targets + sources + expected + ['case.md']), 'unexpected file'
        tp = os.path.join(folder, targets[0])
        for e in expected:
            nrows = len(c['rows']) if 'all_sources' in e else len(part_rows(c, 'a'))
            if t.kind == 'csv':
                tr, er = read_csv(tp), read_csv(os.path.join(folder, e))
                assert len(tr) == 1 and er[0] == tr[0], 'csv header'
                assert len(er) == nrows + 1 and all(len(r) == len(tr[0]) for r in er), 'csv rows'
            else:
                compare_xlsx(tp, os.path.join(folder, e), t, nrows)
        # template features against the README matrix
        if t.kind == 'xlsx':
            wb = load_workbook(tp)
            ws = wb[t.sheet]
            dvs = [d for d in ws.data_validations.dataValidation if d.type == 'list' and d.formula1.startswith('=Lists!')]
            found = {'dv': bool(dvs) and 'Lists' in wb.sheetnames,
                     'hidden': any(s.sheet_state == 'hidden' for s in wb.worksheets),
                     'instr': 'Instructions' in wb.sheetnames,
                     'title': t.header_row > 1 and not ws.merged_cells.ranges and ws.cell(1, 1).value is not None,
                     'tworow': bool(ws.merged_cells.ranges) and t.header_row == 2,
                     'formula': any(str(x.value).startswith('=') for x in ws[t.header_row + 1]),
                     'csv_target': False}
            with zipfile.ZipFile(tp) as z:
                names = z.namelist()
                drawn = b''.join(z.read(n) for n in names if n.startswith('xl/drawings/drawing'))
            found['pic'] = any(n.startswith('xl/media/') for n in names) and b'txBox="1"' in drawn
            assert ws.freeze_panes == 'B%d' % (t.header_row + 1), 'freeze panes'
            assert all(ws.column_dimensions[L(j)].width for j in range(1, len(t.cols) + 1)), 'column widths'
            if found['dv']:
                wl = wb['Lists']
                for d in dvs:  # every dropdown must point at a filled range on the Lists sheet
                    rng_ = d.formula1.split('!')[1].replace('$', '')
                    assert all(cell.value is not None for row in wl[rng_] for cell in row), 'empty list range'
        else:
            found = dict((k, False) for k in ('dv', 'hidden', 'instr', 'title', 'tworow', 'formula', 'pic'))
            found['csv_target'] = True
        for k, v in found.items():
            assert v == (no in matrix[label[k]]), 'case %02d: feature "%s" is %s but README says otherwise' % (no, label[k], v)
        # sources open and have data
        n_semi = n_comma = 0
        for s in c['sources']:
            p = os.path.join(folder, s['name'])
            n = len(part_rows(c, s['name'].split('_')[1]))
            if p.endswith('.csv'):
                csv_sources += 1
                rows = read_csv(p, s.get('delim', ','))
                assert len(rows) == n + 1 and rows[0] == [x[0] for x in s['cols']], 'source csv ' + s['name']
            else:
                wb = load_workbook(p)
                ws = wb[s.get('sheet', 'Sheet1')]
                hr = len(s.get('title', [])) + 2 if s.get('title') else 1
                assert [ws.cell(hr, j + 1).value for j in range(len(s['cols']))] == [x[0] for x in s['cols']], 'source header ' + s['name']
                assert ws.max_row == hr + n + len(s.get('footer', [])), 'source rows ' + s['name']
                assert (len(wb.sheetnames) > 1) == bool(s.get('before') or s.get('after'))
        with open(os.path.join(folder, 'case.md'), encoding='utf-8') as f:
            md = f.read()
        nb = [x for x in md.split('\n') if x.strip()]
        md_lines.append(len(nb))
        assert 10 <= len(nb) <= 25, 'case.md has %d non-blank lines' % len(nb)
        assert '—' not in md and '| Target column |' in md and 'Traps:' in md, 'case.md content'
        print('ok  %-34s target=%-4s sources=%d expected=%d rows=%-4d case.md=%d lines' % (
            folder_name(c), t.kind, len(sources), len(expected), len(c['rows']), len(nb)))
    with open(os.path.join(OUT, 'README.md'), encoding='utf-8') as f:
        assert '—' not in f.read()
    for key, lab, minimum in FEATURES:
        assert len(matrix[lab]) >= minimum, 'feature "%s" only in %d cases' % (lab, len(matrix[lab]))
        assert matrix[lab] == set(c['no'] for c in cases if key in case_features(c)), 'matrix row ' + lab
    assert len(matrix[label['l_nl']] | matrix[label['l_de']]) >= 4
    assert len(matrix[label['hidden']]) == 2 and len(matrix[label['tworow']]) == 2 and len(matrix[label['csv_target']]) == 3
    sizes = sorted(len(c['rows']) for c in cases)
    assert sizes[-1] == 3000 and sizes[-2] == sizes[-3] == 500 and sizes[-4] <= 60 and sizes[0] >= 8, sizes
    assert csv_sources >= 8
    print('%d case folders, %d files in total (including example-files/README.md)' % (len(cases), total_files))
    print('%d CSV sources, %d xlsx sources' % (csv_sources, sum(len(c['sources']) for c in cases) - csv_sources))
    print('case.md non-blank lines: min %d, max %d' % (min(md_lines), max(md_lines)))
    print('coverage matrix: %d rows, every row meets its minimum number of cases' % len(matrix))
    print('ALL CHECKS PASSED')


if __name__ == '__main__':
    if '--check' in sys.argv:
        check()
    else:
        generate()
