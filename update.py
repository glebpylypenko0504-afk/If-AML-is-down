"""Rebuilds index.html from the Google Sheet. Usage: python update.py [downloaded.xlsx]"""
import sys, re, io, json, datetime, urllib.request, openpyxl

SHEET_ID = '1eferVs1dVRbRWJs22XRE7Hq5jl_Xi4TASiEr0uwgUFM'
PAGE = 'index.html'
FLAGS = ['True Max Mode', 'Self Imposed', 'Pre-Patch', 'Uncapped AI', 'Buff Mod', 'Eternal Mode', 'Bonus Mode']
SKILLS = ['Aim', 'Greenrun', 'Speed', 'Keyboard', 'Brain', 'Endurance']

if len(sys.argv) > 1:
    raw = open(sys.argv[1], 'rb').read()
else:
    url = f'https://docs.google.com/spreadsheets/d/{SHEET_ID}/export?format=xlsx'
    raw = urllib.request.urlopen(url, timeout=120).read()
values = openpyxl.load_workbook(io.BytesIO(raw), data_only=True)
formulas = openpyxl.load_workbook(io.BytesIO(raw))

def find_list():
    for ws in values:
        for row in ws.iter_rows(max_row=10):
            head = {str(c.value).strip(): c.column - 1 for c in row if c.value is not None}
            if {'Position', 'Name', 'Game', 'Developer(s)', 'Skill', 'RNG'} <= head.keys():
                return ws, row[0].row, head
    sys.exit('List tab or its column names not found')

def link(cell):
    h = cell.hyperlink
    if h and h.target:
        return h.target + ('#' + h.location if h.location else '')
    f = str(formulas[cell.parent.title][cell.coordinate].value)
    m = re.match(r'=HYPERLINK\("([^"]+)"', f, re.I)
    return m[1] if m else ''

def number(v):
    try:
        return int(float(str(v).replace(',', '')))
    except ValueError:
        return 0

ws, header_row, head = find_list()
rows, skipped = [], []
print('tabs:', values.sheetnames, '| reading:', ws.title, '| sheet rows:', ws.max_row)
for r in ws.iter_rows(min_row=header_row + 1):
    cell = lambda k: r[head[k]]
    text = lambda k: str(cell(k).value or '').strip()
    pos = re.search(r'\d+', text('Position'))
    if not text('Name'):
        if pos:
            skipped.append((r[0].row, text('Position')))
        continue
    if not pos:
        print(f'no rank number, row {r[0].row}: {text("Position")!r} {text("Name")!r}')
    rank = int(pos[0]) if pos else (rows[-1][0] + 1 if rows else 1)
    notes = [c.comment.text.strip() for c in r if c.comment]
    skill_note = ' '.join(n for n in notes if 'Skillsets' in n[:60])
    desc = '\n'.join(n for n in notes if 'Skillsets' not in n[:60] and n != 'None')
    sk = dict(re.findall(r'(%s)[A-Za-z ]*:\s*(\d+)%%' % '|'.join(SKILLS), skill_note))
    rows.append([rank, text('Name'), text('Game'), text('Developer(s)'),
                 number(cell('Skill').value), number(cell('RNG').value),
                 [f for f in FLAGS if f in head and cell(f).value in (True, 'TRUE')],
                 [int(sk.get(s, 0)) for s in SKILLS], desc,
                 link(cell('Name')), link(cell('Game'))])

print(f'rows without a name: {len(skipped)} {skipped[:10]}')
page = open(PAGE, encoding='utf-8').read()
block = re.compile(r'(id="data">)(.*?)(</script>)', re.S)
old = json.loads(block.search(page)[2])
# Refuse to overwrite if the sheet layout changed and data went missing
for label, ok in [('modes', lambda m: True), ('descriptions', lambda m: m[8]),
                  ('skillsets', lambda m: any(m[7])), ('tags', lambda m: m[6]),
                  ('videos', lambda m: m[9]), ('game links', lambda m: m[10])]:
    new_n, old_n = sum(1 for m in rows if ok(m)), sum(1 for m in old if ok(m))
    print(f'{label}: {old_n} -> {new_n}')
    if new_n < old_n * 0.9:
        sys.exit(f'Too many {label} missing, {PAGE} left unchanged')

data = json.dumps(rows, ensure_ascii=False, separators=(',', ':')).replace('<', '\\u003c')
page = block.sub(lambda m: m[1] + data + m[3], page)
now = datetime.datetime.now(datetime.timezone.utc)
page = re.sub(r'(<h1>Mode browser</h1>)(<small>Updated[^<]*</small>)?',
              lambda m: f'{m[1]}<small>Updated {now:%d %b %Y, %H:%M} UTC</small>', page)
open(PAGE, 'w', encoding='utf-8').write(page)
