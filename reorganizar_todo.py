"""
Reorganización completa de identidades y generación de todos los archivos de output.
Cambios:
  - Islas españolas (Baleares+Canarias) → nueva identidad DIEGO
  - Hoteles hispanos de EMEA (Serena) → DIEGO
  - Generar TAM, CAMPAÑA_AHORA, CAMPAÑA_DESPUÉS, COLD_CALL actualizados
"""
import pandas as pd, glob, re, os, shutil

def norm(url):
    if not url or str(url).strip() in ('', '#REF!', 'N/A', 'nan', '-'): return None
    u = str(url).strip().lower()
    u = re.sub(r'^https?://', '', u)
    u = re.sub(r'^www\.', '', u)
    return u.split('/')[0].split('?')[0].rstrip('.')

ISLANDS     = {'spain balearic islands','spain canary islands','canarian islands spain'}
SPANISH_LAT = {'mexico','argentina','colombia','chile','peru','venezuela','ecuador',
               'bolivia','paraguay','uruguay','costa rica','panama','guatemala','honduras',
               'nicaragua','el salvador','dominican republic','cuba','puerto rico'}
SPANISH_ES  = {'spain','andorra'}
SPANISH_ALL = ISLANDS | SPANISH_LAT | SPANISH_ES
ITALIAN     = {'italy'}

BASE_DIR   = '/Users/pri/Desktop/AFFILIRED/bases originales'
OUTPUT_DIR = '/Users/pri/Desktop/AFFILIRED/output'
ENTREGABLE = '/Users/pri/Desktop/AFFILIRED/ENTREGABLE'

IDENTITY_BDR = {
    'FEDE':'Federico','FACU':'Federico','CARLOS':'Federico',
    'ENMA':'Enmanuel','LIZ':'Enmanuel','RODRIGO':'Enmanuel',
    'ENRIQUE':'Diego',
    'SERENA':'Morella','PACO':'Morella','MORELLA':'Morella',
}
BDR_CALLABLE = {
    'Federico': SPANISH_ALL,
    'Enmanuel': SPANISH_ALL,
    'Diego':    SPANISH_ALL,
    'Morella':  SPANISH_ALL | ITALIAN,
}

# ── 1. domain → country ───────────────────────────────────────────────────────
print("1. Cargando mapa domain→country...")
domain_country = {}
for f in glob.glob(f'{BASE_DIR}/*.csv'):
    df = pd.read_csv(f, low_memory=False)
    if 'Country' in df.columns and 'Domain' in df.columns:
        for _, row in df.iterrows():
            d = norm(str(row.get('Domain','')))
            c = str(row.get('Country','')).strip().lower()
            if d and c and c != 'nan':
                domain_country[d] = c

# ── 2. Identify domains to move ───────────────────────────────────────────────
print("2. Identificando dominios a mover a DIEGO...")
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
print(f"   Islas: {len(island_domains)} | EMEA español: {len(emea_spanish_domains)} | Total→DIEGO: {len(diego_new_domains)}")

# ── 3. Redistribuir TAM files ─────────────────────────────────────────────────
print("3. Redistribuyendo TAM...")

def load_tam(identity):
    fp = f'{OUTPUT_DIR}/tam por identidad/{identity}.csv'
    if not os.path.exists(fp): return pd.DataFrame()
    df = pd.read_csv(fp)
    df['_d'] = df['Domain'].apply(norm)
    return df

def save_tam(df, identity):
    fp = f'{OUTPUT_DIR}/tam por identidad/{identity}.csv'
    df = df.drop(columns=[c for c in df.columns if c.startswith('_')], errors='ignore')
    df.to_csv(fp, index=False)

# Build DIEGO TAM from islands in Carlos + Serena
diego_rows = []
for src in ['CARLOS','SERENA']:
    df = load_tam(src)
    if not df.empty:
        diego_rows.append(df[df['_d'].isin(diego_new_domains)])
        # Remove from source
        df_clean = df[~df['_d'].isin(diego_new_domains)]
        save_tam(df_clean, src)
        print(f"   {src}: quitados {len(df)-len(df_clean)} rows")

if diego_rows:
    diego_df = pd.concat(diego_rows, ignore_index=True)
    if not diego_df.empty:
        save_tam(diego_df, 'DIEGO')
        print(f"   DIEGO creado: {diego_df['_d'].nunique()} empresas, {len(diego_df)} contactos")
    else:
        print("   DIEGO: sin dominios nuevos (redistribución ya realizada previamente)")

# ── 4. Helper: filter a CSV/xlsx file ─────────────────────────────────────────
def filter_file(fp, remove_domains, add_df=None, read_fn=pd.read_csv, write_fn=None):
    """Remove rows with domain in remove_domains, optionally append add_df."""
    if not os.path.exists(fp): return None
    df = read_fn(fp)
    df['_d'] = df['Domain'].apply(norm)
    df_clean = df[~df['_d'].isin(remove_domains)]
    result = df_clean
    if add_df is not None and not add_df.empty:
        add_df = add_df.copy()
        add_df['_d'] = add_df['Domain'].apply(norm)
        result = pd.concat([df_clean, add_df], ignore_index=True)
    result = result.drop(columns=['_d'], errors='ignore')
    if write_fn:
        write_fn(result, fp)
    else:
        result.to_csv(fp, index=False)
    return result

# ── 5. Redistribute all derived files ────────────────────────────────────────
print("4. Redistribuyendo archivos derivados (CAMPAÑA, TELEFONO, BUYERS, COLD CALL)...")

# Collect rows going to DIEGO from Carlos & Serena in each file type
file_specs = [
    (f'{OUTPUT_DIR}/division prospectables/CAMPAÑA/{{id}}_CAMPAÑA.csv',            pd.read_csv, None),
    (f'{OUTPUT_DIR}/division prospectables/CAMPAÑA/buyers_push/{{id}}_BUYERS_PUSH.csv', pd.read_csv, None),
    (f'{OUTPUT_DIR}/division prospectables/TELEFONO/{{id}}_TELEFONO.csv',           pd.read_csv, None),
    (f'{OUTPUT_DIR}/HOTEL COLD CALL/{{id}}_TELEFONO_SIN_BUYER.csv',                 pd.read_csv, None),
]

for spec_template, read_fn, _ in file_specs:
    diego_add_rows = []
    for src in ['CARLOS','SERENA']:
        fp = spec_template.replace('{id}', src)
        if not os.path.exists(fp): continue
        df = read_fn(fp)
        df['_d'] = df['Domain'].apply(norm)
        moved = df[df['_d'].isin(diego_new_domains)].drop(columns=['_d'])
        if not moved.empty:
            diego_add_rows.append(moved)
        df_clean = df[~df['_d'].isin(diego_new_domains)].drop(columns=['_d'])
        df_clean.to_csv(fp, index=False)

    # Create DIEGO file (only if there are new rows to add — don't overwrite existing file with empty)
    fp_diego = spec_template.replace('{id}', 'DIEGO')
    if diego_add_rows:
        diego_combined = pd.concat(diego_add_rows, ignore_index=True)
        if not diego_combined.empty:
            diego_combined.to_csv(fp_diego, index=False)

# TELEFONO_BUYER xlsx files
for src in ['CARLOS','SERENA']:
    fp = f'{OUTPUT_DIR}/division prospectables/TELEFONO/{src}_TELEFONO_BUYER.xlsx'
    if not os.path.exists(fp): continue
    df = pd.read_excel(fp)
    df['_d'] = df['Domain'].apply(norm)
    moved = df[df['_d'].isin(diego_new_domains)].drop(columns=['_d'])
    df_clean = df[~df['_d'].isin(diego_new_domains)].drop(columns=['_d'])
    df_clean.to_excel(fp, index=False)
    if not moved.empty:
        fp_d = f'{OUTPUT_DIR}/division prospectables/TELEFONO/DIEGO_TELEFONO_BUYER.xlsx'
        moved.to_excel(fp_d, index=False)

print("   Archivos derivados actualizados.")

# ── 6. Build buyer domains being called (for campaign exclusion) ─────────────
print("5. Identificando dominios con buyer a llamar esta semana...")
# called_buyers[identity] = {domain: set of linkedin URLs of the 2 called buyers}
called_buyers = {identity: {} for identity in list(IDENTITY_BDR.keys()) + ['DIEGO']}

for identity, bdr in list(IDENTITY_BDR.items()) + [('DIEGO','Diego')]:
    callable_langs = BDR_CALLABLE[bdr]
    for src_path, read_fn in [
        (f'{OUTPUT_DIR}/division prospectables/CAMPAÑA/buyers_push/{identity}_BUYERS_PUSH.csv', pd.read_csv),
        (f'{OUTPUT_DIR}/division prospectables/TELEFONO/{identity}_TELEFONO_BUYER.xlsx', pd.read_excel),
    ]:
        if not os.path.exists(src_path): continue
        df = read_fn(src_path)
        df['_d'] = df['Domain'].apply(norm)
        for domain, grp in df.groupby('_d'):
            if not domain: continue
            c = domain_country.get(domain,'').lower()
            if c not in callable_langs: continue
            top2 = grp.head(2)
            called_li = set(top2['LinkedIn URL'].dropna().str.lower().str.strip())
            called_buyers[identity][domain] = called_li

called_domains_by_identity = {identity: set(v.keys()) for identity, v in called_buyers.items()}

# ── 7. Generate CAMPAÑA_AHORA and CAMPAÑA_DESPUÉS ────────────────────────────
print("6. Generando archivos de campaña...")

all_identities = list(IDENTITY_BDR.keys()) + ['DIEGO']
os.makedirs(f'{OUTPUT_DIR}/campaña_ahora', exist_ok=True)
os.makedirs(f'{OUTPUT_DIR}/campaña_después', exist_ok=True)

for identity in all_identities:
    bdr = 'Diego' if identity == 'DIEGO' else IDENTITY_BDR.get(identity, '')
    callable_langs = BDR_CALLABLE.get(bdr, set())
    called_doms = called_domains_by_identity.get(identity, set())

    # Load main CAMPAÑA (has ≥5 contact companies, buyers already extracted)
    fp_camp = f'{OUTPUT_DIR}/division prospectables/CAMPAÑA/{identity}_CAMPAÑA.csv'
    # Load TELEFONO (has <5 contact companies)
    fp_tel = f'{OUTPUT_DIR}/division prospectables/TELEFONO/{identity}_TELEFONO.csv'

    camp_df = pd.read_csv(fp_camp) if os.path.exists(fp_camp) else pd.DataFrame()
    tel_df  = pd.read_csv(fp_tel)  if os.path.exists(fp_tel)  else pd.DataFrame()

    # Re-add non-callable buyers to CAMPAÑA_AHORA
    # (buyers extracted for calling but in a language this BDR can't call)
    bp_fp = f'{OUTPUT_DIR}/division prospectables/CAMPAÑA/buyers_push/{identity}_BUYERS_PUSH.csv'
    tb_fp = f'{OUTPUT_DIR}/division prospectables/TELEFONO/{identity}_TELEFONO_BUYER.xlsx'

    uncallable_buyers = []
    for src_path, read_fn in [(bp_fp, pd.read_csv), (tb_fp, pd.read_excel)]:
        if not os.path.exists(src_path): continue
        df = read_fn(src_path)
        df['_d'] = df['Domain'].apply(norm)
        for domain, grp in df.groupby('_d'):
            c = domain_country.get(domain,'').lower()
            if c not in callable_langs and domain not in called_doms:
                uncallable_buyers.append(grp.drop(columns=['_d']))

    # CAMPAÑA_AHORA = all contacts NOT being called + re-add uncallable buyers
    camp_after = camp_df.copy() if not camp_df.empty else pd.DataFrame()
    if not camp_after.empty:
        camp_after['_d'] = camp_after['Domain'].apply(norm)
        camp_ahora  = camp_after[~camp_after['_d'].isin(called_doms)].drop(columns=['_d'])
        camp_despues_base = camp_after[camp_after['_d'].isin(called_doms)].copy()
    else:
        camp_ahora = pd.DataFrame()
        camp_despues_base = pd.DataFrame()

    # Re-add uncallable buyers to CAMPAÑA_AHORA so the full company is together.
    # (Their influ/refe are already in camp_ahora via CAMPAÑA.csv; buyers were extracted
    # to BUYERS_PUSH but since we're not calling them, they go back with their company.)
    # Only applies to CAMPAÑA companies (≥5 contacts); TELEFONO (<5 contacts) → NO_PROSPECTABLE.
    if uncallable_buyers:
        ub_df = pd.concat(uncallable_buyers, ignore_index=True)
        camp_ahora = pd.concat([camp_ahora, ub_df], ignore_index=True) if not camp_ahora.empty else ub_df

    # CAMPAÑA_DESPUÉS: contacts from called domains, MINUS the 2 buyers being called
    if not camp_despues_base.empty:
        called_li_for_identity = called_buyers.get(identity, {})
        rows_despues = []
        for _, row in camp_despues_base.iterrows():
            d = norm(str(row.get('Domain','')))
            li = str(row.get('LinkedIn URL','')).lower().strip()
            called_li = called_li_for_identity.get(d, set())
            if li not in called_li:  # keep if not one of the 2 being called
                rows_despues.append(row)
        camp_despues = pd.DataFrame(rows_despues).drop(columns=['_d'], errors='ignore')
    else:
        camp_despues = pd.DataFrame()

    # Save
    if not camp_ahora.empty:
        camp_ahora.to_csv(f'{OUTPUT_DIR}/campaña_ahora/{identity}_CAMPAÑA_AHORA.csv', index=False)
    if not camp_despues.empty:
        camp_despues.to_csv(f'{OUTPUT_DIR}/campaña_después/{identity}_CAMPAÑA_DESPUÉS.csv', index=False)

print("   Archivos de campaña generados.")

# ── 8. Generate cold call files ───────────────────────────────────────────────
print("7. Generando listas de cold call...")
os.makedirs(f'{OUTPUT_DIR}/cold_call', exist_ok=True)

CC_COLS     = ['IDENTIDAD','Company','Domain','Country','First Name','Last Name',
               'Job Title','LinkedIn URL','tipo_cold_call']
CC_CO_COLS  = ['IDENTIDAD','Company','Domain','Country','tipo_cold_call']  # sin_contactos has no person

def load_sin_buyer(identity):
    fp = f'{OUTPUT_DIR}/HOTEL COLD CALL/{identity}_TELEFONO_SIN_BUYER.csv'
    if not os.path.exists(fp): return pd.DataFrame()
    return pd.read_csv(fp)

def load_sin_contactos(fn):
    fp = f'{OUTPUT_DIR}/HOTEL COLD CALL/{fn}'
    if not os.path.exists(fp): return pd.DataFrame()
    df = pd.read_csv(fp)
    df['tipo_cold_call'] = 'sin_contactos'
    return df

# Track which domains go to cold_call as con_contactos (for NO_PROSPECTABLE exclusion)
cold_call_con_contactos_domains = set()

# DIEGO cold call: all Spanish TELEFONO_SIN_BUYER (up to 2 contacts per company) + Spain+Islas SIN_CONTACTOS
diego_cc_rows = []
for identity in all_identities:
    sb = load_sin_buyer(identity)
    if sb.empty: continue
    sb['_d'] = sb['Domain'].apply(norm)
    if 'Country' not in sb.columns: continue
    mask = sb['Country'].str.lower().isin(SPANISH_ALL)
    for domain, grp in sb[mask].groupby('_d'):
        cold_call_con_contactos_domains.add(domain)
        top2 = grp.head(2).copy()
        top2['IDENTIDAD'] = identity
        top2['tipo_cold_call'] = 'con_contactos'
        for c in CC_COLS:
            if c not in top2.columns: top2[c] = ''
        diego_cc_rows.append(top2[CC_COLS])

for fn in ['SIN_CONTACTOS_SP_Spain.csv', 'SIN_CONTACTOS_SP_Islas.csv']:
    sc = load_sin_contactos(fn)
    if not sc.empty:
        sc['IDENTIDAD'] = 'DIEGO'
        for c in CC_CO_COLS:
            if c not in sc.columns: sc[c] = ''
        # sin_contactos rows have no person — fill person columns blank
        for c in ['First Name','Last Name','Job Title','LinkedIn URL']:
            sc[c] = ''
        diego_cc_rows.append(sc[CC_COLS])

if diego_cc_rows:
    diego_cc = pd.concat(diego_cc_rows, ignore_index=True)
    diego_cc.to_csv(f'{OUTPUT_DIR}/cold_call/DIEGO_COLD_CALL.csv', index=False)
    n_con = (diego_cc['tipo_cold_call'] == 'con_contactos').sum()
    n_sin = (diego_cc['tipo_cold_call'] == 'sin_contactos').sum()
    print(f"   DIEGO: {diego_cc['Domain'].apply(norm).nunique()} hoteles ({n_con} con contactos / {n_sin} sin contactos)")

# Federico cold call: first half of LATAM español SIN_CONTACTOS
# Enmanuel cold call: second half
sc_latam = load_sin_contactos('SIN_CONTACTOS_LATAM.csv')
if not sc_latam.empty and 'Country' in sc_latam.columns:
    sc_latam_es = sc_latam[sc_latam['Country'].str.lower().isin(SPANISH_LAT)].copy()
    half = len(sc_latam_es) // 2
    for bdr_name, chunk in [('FEDERICO', sc_latam_es.iloc[:half]), ('ENMANUEL', sc_latam_es.iloc[half:])]:
        chunk = chunk.copy()
        chunk['IDENTIDAD'] = bdr_name
        for c in ['First Name','Last Name','Job Title','LinkedIn URL']:
            chunk[c] = ''
        for c in CC_COLS:
            if c not in chunk.columns: chunk[c] = ''
        chunk[CC_COLS].to_csv(f'{OUTPUT_DIR}/cold_call/{bdr_name}_COLD_CALL.csv', index=False)
    print(f"   Federico: {half} | Enmanuel: {len(sc_latam_es)-half} hoteles cold call LATAM español")

# Morella cold call: Italy SIN_CONTACTOS_EMEA
sc_emea = load_sin_contactos('SIN_CONTACTOS_EMEA.csv')
if not sc_emea.empty and 'Country' in sc_emea.columns:
    sc_italy = sc_emea[sc_emea['Country'].str.lower() == 'italy'].copy()
    sc_italy['IDENTIDAD'] = 'MORELLA'
    for c in ['First Name','Last Name','Job Title','LinkedIn URL']:
        sc_italy[c] = ''
    for c in CC_COLS:
        if c not in sc_italy.columns: sc_italy[c] = ''
    sc_italy[CC_COLS].to_csv(f'{OUTPUT_DIR}/cold_call/MORELLA_COLD_CALL.csv', index=False)
    print(f"   Morella: {len(sc_italy)} hoteles cold call Italia")

print("   Cold call generado.")

# ── 9. Generate NO_PROSPECTABLE files ────────────────────────────────────────
# Companies with <5 contacts (TELEFONO) that are:
#   - NOT being called (not in called_doms)
#   - NOT in cold_call con_contactos (cold_call_con_contactos_domains)
# Include ALL their contacts: TELEFONO.csv + TELEFONO_BUYER.xlsx (whole company together)
print("8. Generando archivos NO_PROSPECTABLE...")
os.makedirs(f'{OUTPUT_DIR}/no_prospectable', exist_ok=True)

for identity in all_identities:
    called_doms  = called_domains_by_identity.get(identity, set())
    excluded_doms = called_doms | cold_call_con_contactos_domains

    fp_tel = f'{OUTPUT_DIR}/division prospectables/TELEFONO/{identity}_TELEFONO.csv'
    tb_fp  = f'{OUTPUT_DIR}/division prospectables/TELEFONO/{identity}_TELEFONO_BUYER.xlsx'

    np_parts = []
    for fp, read_fn in [(fp_tel, pd.read_csv), (tb_fp, pd.read_excel)]:
        if not os.path.exists(fp): continue
        df = read_fn(fp)
        df['_d'] = df['Domain'].apply(norm)
        rows = df[~df['_d'].isin(excluded_doms)].drop(columns=['_d'])
        if not rows.empty:
            np_parts.append(rows)

    if np_parts:
        np_df = pd.concat(np_parts, ignore_index=True).drop_duplicates()
        np_df.to_csv(f'{OUTPUT_DIR}/no_prospectable/{identity}_NO_PROSPECTABLE.csv', index=False)

n_np = len(glob.glob(f'{OUTPUT_DIR}/no_prospectable/*.csv'))
print(f"   {n_np} archivos NO_PROSPECTABLE generados.")

# ── 10. Copy everything to ENTREGABLE ────────────────────────────────────────
print("9. Copiando todo al ENTREGABLE...")

for folder in ['1_TAM_POR_IDENTIDAD','2_LLAMAR_ESTA_SEMANA','3_CAMPAÑA_MAIL_AHORA',
               '4_CAMPAÑA_MAIL_DESPUÉS','5_COLD_CALL_HOTELES','6_NO_PROSPECTABLE']:
    os.makedirs(f'{ENTREGABLE}/{folder}', exist_ok=True)

# 1_TAM
for f in glob.glob(f'{OUTPUT_DIR}/tam por identidad/*.csv'):
    shutil.copy2(f, f'{ENTREGABLE}/1_TAM_POR_IDENTIDAD/')

# 2_LLAMAR already done by generar_llamadas.py (copy from llamadas/)
for f in glob.glob(f'{OUTPUT_DIR}/llamadas/*.csv'):
    shutil.copy2(f, f'{ENTREGABLE}/2_LLAMAR_ESTA_SEMANA/')

# 3_CAMPAÑA_MAIL_AHORA
for f in glob.glob(f'{OUTPUT_DIR}/campaña_ahora/*.csv'):
    shutil.copy2(f, f'{ENTREGABLE}/3_CAMPAÑA_MAIL_AHORA/')

# 4_CAMPAÑA_MAIL_DESPUÉS
for f in glob.glob(f'{OUTPUT_DIR}/campaña_después/*.csv'):
    shutil.copy2(f, f'{ENTREGABLE}/4_CAMPAÑA_MAIL_DESPUÉS/')

# 5_COLD_CALL
for f in glob.glob(f'{OUTPUT_DIR}/cold_call/*.csv'):
    shutil.copy2(f, f'{ENTREGABLE}/5_COLD_CALL_HOTELES/')

# 6_NO_PROSPECTABLE
for f in glob.glob(f'{OUTPUT_DIR}/no_prospectable/*.csv'):
    shutil.copy2(f, f'{ENTREGABLE}/6_NO_PROSPECTABLE/')

print("   Copiado.")

# ── 11. Print summary ────────────────────────────────────────────────────────
print()
print("=" * 65)
print("RESUMEN FINAL")
print("=" * 65)
for folder in ['1_TAM_POR_IDENTIDAD','2_LLAMAR_ESTA_SEMANA','3_CAMPAÑA_MAIL_AHORA',
               '4_CAMPAÑA_MAIL_DESPUÉS','5_COLD_CALL_HOTELES','6_NO_PROSPECTABLE']:
    if not os.path.exists(f'{ENTREGABLE}/{folder}'): continue
    files = os.listdir(f'{ENTREGABLE}/{folder}')
    print(f"  {folder}/: {len(files)} archivos")
    for f in sorted(files):
        fp = f'{ENTREGABLE}/{folder}/{f}'
        try:
            if f.endswith('.csv'):
                df = pd.read_csv(fp)
                rows = len(df)
                cos = df['Domain'].apply(norm).nunique() if 'Domain' in df.columns else '?'
                print(f"    {f}: {rows} filas, {cos} empresas")
            else:
                print(f"    {f}")
        except: print(f"    {f}")

