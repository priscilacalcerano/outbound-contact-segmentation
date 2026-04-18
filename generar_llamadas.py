"""
Genera {BDR}_BUYERS_LLAMAR.csv con los buyers a llamar esta semana por BDR.
Aplica filtro de idioma (máx 15% inglés para Enmanuel y Diego),
cap de 2 buyers por empresa, y enriquece con teléfonos de BBDD TELEFONOS.
Output: ENTREGABLE/2_LLAMAR_ESTA_SEMANA/
"""
import pandas as pd, glob, re, os

def norm(url):
    if not url or str(url).strip() in ('', '#REF!', 'N/A', 'nan', '-'): return None
    u = str(url).strip().lower()
    u = re.sub(r'^https?://', '', u)
    u = re.sub(r'^www\.', '', u)
    return u.split('/')[0].split('?')[0].rstrip('.')

def norm_li(url):
    if not url or str(url).strip() in ('', 'nan', ''): return None
    return str(url).strip().lower().rstrip('/')

# ── Constantes ────────────────────────────────────────────────────────────────
ISLANDS     = {'spain balearic islands','spain canary islands','canarian islands spain'}
SPANISH_LAT = {'mexico','argentina','colombia','chile','peru','venezuela','ecuador',
               'bolivia','paraguay','uruguay','costa rica','panama','guatemala','honduras',
               'nicaragua','el salvador','dominican republic','cuba','puerto rico'}
SPANISH_ES  = {'spain','andorra'}
SPANISH_ALL = ISLANDS | SPANISH_LAT | SPANISH_ES
ITALIAN     = {'italy'}

BASE_DIR   = '/Users/pri/Desktop/AFFILIRED/bases originales'
OUTPUT_DIR = '/Users/pri/Desktop/AFFILIRED/output'
PHONES_DIR = '/Users/pri/Downloads/BBDD TELEFONOS'

IDENTITY_BDR = {
    'FEDE':'Federico','FACU':'Federico','CARLOS':'Federico',
    'ENMA':'Enmanuel','LIZ':'Enmanuel','RODRIGO':'Enmanuel',
    'ENRIQUE':'Diego','DIEGO':'Diego',   # DIEGO ya tiene islas tras reorganizar_todo.py
    'SERENA':'Morella','PACO':'Morella','MORELLA':'Morella',
}

BDR_CALLABLE = {
    'Federico': SPANISH_ALL,
    'Enmanuel': SPANISH_ALL,
    'Diego':    SPANISH_ALL,            # español + inglés (no italiano)
    'Morella':  SPANISH_ALL | ITALIAN,  # español + italiano
}
BDR_EN_CAP = {'Enmanuel': 0.15, 'Diego': 0.15}  # 15% English cap

# ── 1. domain → country ───────────────────────────────────────────────────────
domain_country = {}
for f in glob.glob(f'{BASE_DIR}/*.csv'):
    df = pd.read_csv(f, low_memory=False)
    if 'Country' in df.columns and 'Domain' in df.columns:
        for _, row in df.iterrows():
            d = norm(str(row.get('Domain','')))
            c = str(row.get('Country','')).strip().lower()
            if d and c and c != 'nan':
                domain_country[d] = c

# ── 2. Island domains → DIEGO ─────────────────────────────────────────────────
island_domains, emea_spanish_domains = set(), set()
for identity in ['CARLOS','SERENA']:
    fp = f'{OUTPUT_DIR}/tam por identidad/{identity}.csv'
    if os.path.exists(fp):
        for d in pd.read_csv(fp)['Domain'].apply(norm).dropna():
            c = domain_country.get(d,'').lower()
            if c in ISLANDS:
                island_domains.add(d)
            elif c in SPANISH_ALL and identity == 'SERENA':
                emea_spanish_domains.add(d)
diego_new_domains = island_domains | emea_spanish_domains
print(f"Islands → DIEGO: {len(island_domains)} | EMEA Spanish → DIEGO: {len(emea_spanish_domains)}")

# ── 3. Phone lookup (exact LinkedIn match only) ───────────────────────────────
li_to_phone = {}
for f in glob.glob(f'{PHONES_DIR}/Affili*.csv'):
    try:
        df = pd.read_csv(f, dtype={'Teléfono': str})
    except:
        df = pd.read_csv(f, encoding='latin1', dtype={'Teléfono': str})
    if 'Linkedin' not in df.columns or 'Teléfono' not in df.columns:
        continue
    for _, row in df.iterrows():
        li = norm_li(str(row.get('Linkedin','')))
        ph = str(row.get('Teléfono','')).strip()
        if li and ph and ph not in ('nan',''):
            li_to_phone[li] = ph
print(f"Phone lookup entries: {len(li_to_phone)}")

# ── 4. Build buyer rows per BDR ───────────────────────────────────────────────
def get_call_language(country):
    c = country.lower()
    if c in SPANISH_ALL: return 'español'
    if c in ITALIAN:     return 'italiano'
    return 'inglés'

bdr_rows  = {b: {'callable': [], 'english': []} for b in BDR_CALLABLE}

for identity, bdr in IDENTITY_BDR.items():
    callable_langs = BDR_CALLABLE[bdr]

    for src_path, read_fn in [
        (f'{OUTPUT_DIR}/division prospectables/CAMPAÑA/buyers_push/{identity}_BUYERS_PUSH.csv', pd.read_csv),
        (f'{OUTPUT_DIR}/division prospectables/TELEFONO/{identity}_TELEFONO_BUYER.xlsx',        pd.read_excel),
    ]:
        if not os.path.exists(src_path):
            continue
        df = read_fn(src_path)
        df['_d'] = df['Domain'].apply(norm)

        # Group by company domain, take first 2 per domain
        for domain, grp in df.groupby('_d'):
            if not domain:
                continue
            country = domain_country.get(domain, '')
            lang    = get_call_language(country)
            called  = grp.head(2)

            for _, row in called.iterrows():
                li    = norm_li(str(row.get('LinkedIn URL','')))
                phone = li_to_phone.get(li, '') if li else ''
                rec = {
                    'IDENTIDAD':   identity,
                    'Company':     row.get('Company',''),
                    'Domain':      domain,
                    'Country':     country,
                    'First Name':  row.get('First Name',''),
                    'Last Name':   row.get('Last Name',''),
                    'Job Title':   row.get('Job Title',''),
                    'LinkedIn URL':row.get('LinkedIn URL',''),
                    'call_language': lang,
                    'Teléfono':    phone,
                }
                if country.lower() in callable_langs:
                    bdr_rows[bdr]['callable'].append(rec)
                else:
                    bdr_rows[bdr]['english'].append(rec)

# ── 5. Apply 15% English cap and write CSVs ───────────────────────────────────
os.makedirs(f'{OUTPUT_DIR}/llamadas', exist_ok=True)
COLS = ['IDENTIDAD','Company','Domain','Country','First Name','Last Name',
        'Job Title','LinkedIn URL','call_language','Teléfono']

summary = []
for bdr in ['Federico','Enmanuel','Diego','Morella']:
    callable_df = pd.DataFrame(bdr_rows[bdr]['callable'])
    english_df  = pd.DataFrame(bdr_rows[bdr]['english'])

    if bdr in BDR_EN_CAP and not english_df.empty:
        n_callable = len(callable_df)
        cap = round(n_callable * BDR_EN_CAP[bdr] / (1 - BDR_EN_CAP[bdr]))
        english_sample = english_df.head(cap)
        final = pd.concat([callable_df, english_sample], ignore_index=True) if not callable_df.empty else english_sample
    else:
        final = callable_df if not callable_df.empty else pd.DataFrame(columns=COLS)

    # Ensure all columns present and clean
    for c in COLS:
        if c not in final.columns:
            final[c] = ''
    final = final[COLS]
    final['Teléfono'] = final['Teléfono'].fillna('').astype(str).str.strip()
    final.loc[final['Teléfono'] == 'nan', 'Teléfono'] = ''

    # Dedup by LinkedIn URL, then by name+company as fallback
    before = len(final)
    final = final.drop_duplicates(subset=['LinkedIn URL'], keep='first')
    final = final.drop_duplicates(subset=['First Name','Last Name','Company'], keep='first')
    if len(final) < before:
        print(f"  ⚠ {bdr}: {before-len(final)} duplicados eliminados")

    out_path = f'{OUTPUT_DIR}/llamadas/{bdr.upper()}_BUYERS_LLAMAR.csv'
    final.to_csv(out_path, index=False)

    n_es  = (final['call_language'] == 'español').sum()
    n_it  = (final['call_language'] == 'italiano').sum()
    n_en  = (final['call_language'] == 'inglés').sum()
    n_ph  = (final['Teléfono'] != '').sum()
    print(f"{bdr}: {len(final)} buyers → {n_es} esp / {n_it} ita / {n_en} eng | {n_ph} con teléfono → {out_path}")

print("\nDone.")
