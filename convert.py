import openpyxl, json, os

SRC = '/mnt/user-data/uploads/BASE-01-04-26.xlsx'
OUT = '/home/claude/data'
os.makedirs(OUT, exist_ok=True)

wb = openpyxl.load_workbook(SRC, data_only=True)

def clean(v):
    if v is None:
        return None
    if isinstance(v, float):
        if v.is_integer():
            return int(v)
        return round(v, 2)
    return v

# ---------- Parámetros ----------
ws = wb['Parámetros']
parametros = {"label": ws['A1'].value, "mes_base": ws['A2'].value}
json.dump(parametros, open(f'{OUT}/parametros.json', 'w', encoding='utf-8'), ensure_ascii=False, indent=2)

# ---------- Materiales ----------
ws = wb['Materiales']
headers = [c.value for c in ws[1] if c.value is not None]
materiales = []
for row in ws.iter_rows(min_row=2, values_only=True):
    if row[0] is None:
        continue
    item = {}
    for h, v in zip(headers, row):
        item[h] = clean(v)
    # tags como lista, no string
    if item.get('Tags'):
        item['Tags'] = [t.strip() for t in str(item['Tags']).split(',') if t.strip()]
    materiales.append(item)
json.dump(materiales, open(f'{OUT}/materiales.json', 'w', encoding='utf-8'), ensure_ascii=False, indent=2)

# ---------- Mano de Obra ----------
ws = wb['Mano de Obra']
headers = [c.value for c in ws[1] if c.value is not None]
mano_de_obra = []
for row in ws.iter_rows(min_row=2, values_only=True):
    if row[0] is None:
        continue
    item = {h: clean(v) for h, v in zip(headers, row)}
    mano_de_obra.append(item)
json.dump(mano_de_obra, open(f'{OUT}/mano_de_obra.json', 'w', encoding='utf-8'), ensure_ascii=False, indent=2)

# ---------- IPC (serie: id -> {mes: valor}) ----------
def sheet_to_series(sheet_name):
    ws = wb[sheet_name]
    headers = [c.value for c in ws[1]]  # ['ID', 'dic-16', 'ene-17', ...]
    months = headers[1:]
    series = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] is None:
            continue
        rid = row[0]
        values = {}
        for m, v in zip(months, row[1:]):
            values[m] = clean(v)
        series[rid] = values
    return {"meses": months, "series": series}

ipc = sheet_to_series('IPC')
json.dump(ipc, open(f'{OUT}/ipc.json', 'w', encoding='utf-8'), ensure_ascii=False, indent=2)

uocra = sheet_to_series('Uocra')
json.dump(uocra, open(f'{OUT}/uocra.json', 'w', encoding='utf-8'), ensure_ascii=False, indent=2)

print("Materiales:", len(materiales))
print("Mano de obra:", len(mano_de_obra))
print("IPC series:", list(ipc['series'].keys()))
print("IPC meses:", ipc['meses'][:3], '...', ipc['meses'][-3:], '(total', len(ipc['meses']), ')')
print("UOCRA series:", list(uocra['series'].keys()))
