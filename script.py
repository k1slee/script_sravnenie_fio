import json
import pandas as pd

EXCEL_FILE = '1.xls'
JSON_FILE  = '2.json'
OUT_FILE   = 'различия.txt'

# ---------- нормализация ----------
def norm_id(x):
    """'  342   ', '0000342', 342 -> '342';  пусто -> None"""
    if x is None or (isinstance(x, float) and pd.isna(x)):
        return None
    s = str(x).strip()
    if not s:
        return None
    if s.isdigit():
        s = str(int(s))      # убираем ведущие нули
    return s

def norm_fio(x):
    """Для сравнения: регистр + лишние пробелы не важны."""
    if x is None or (isinstance(x, float) and pd.isna(x)):
        return ''
    return ' '.join(str(x).split()).strip().lower()

# ---------- 1. эталон из Excel ----------
df = pd.read_excel(EXCEL_FILE, dtype=str)
df.columns = [c.strip() for c in df.columns]        # на случай пробелов в шапке

df['id']  = df['Табельный номер'].map(norm_id)
df['fio'] = df['Сотрудник'].map(norm_fio)

# строки без табельного (разделы, пустые) выбрасываем
df = df[df['id'].notna()].copy()
# если вдруг дубли табельных в эталоне — берём первую и предупреждаем
dup = df[df.duplicated('id', keep=False)]
if not dup.empty:
    print('⚠ Дубли в 1.xlsx:')
    print(dup[['Табельный номер', 'Сотрудник']].to_string(index=False))
df = df.drop_duplicates('id')

ref_fio      = dict(zip(df['id'], df['fio']))         # нормализованное ФИО
ref_fio_orig = dict(zip(df['id'], df['Сотрудник']))   # как в файле

# ---------- 2. JSON ----------
with open(JSON_FILE, encoding='utf-8-sig') as f:
    data = json.load(f)

diffs = []          # (табельный, ФИО_эталон, ФИО_json)
for item in data:
    jid  = norm_id(item.get('ТабельныйНомер'))
    jfio = item.get('ФИО', '')

    if jid is None:
        continue
    if jid not in ref_fio:
        continue    # нет в Excel → пропускаем
    if str(jfio).strip() != str(ref_fio_orig[jid]).strip():
        diffs.append((jid, ref_fio_orig[jid], jfio))

# ---------- 3. отчёт ----------
with open(OUT_FILE, 'w', encoding='utf-8-sig') as f:
    f.write(f'Найдено различий ФИО: {len(diffs)}\n\n')
    f.write(f'{"Табельный":<10} | {"ФИО в 1.xlsx (эталон)":<42} | {"ФИО в JSON":<42}\n')
    f.write('-' * 100 + '\n')
    for jid, xfio, jfio in diffs:
        f.write(f'{jid:<10} | {xfio:<42} | {jfio:<42}\n')

print(f'Готово. Различий: {len(diffs)}. Результат → {OUT_FILE}')
for jid, xfio, jfio in diffs:
    print(f'  {jid:<6}  Excel: {xfio!r:<44}  JSON: {jfio!r}')