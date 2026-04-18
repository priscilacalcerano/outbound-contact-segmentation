"""
TAM de aerolíneas de Roy/Diego:
- TAM empresas: DIEGO_AEROLINEAS + RODRIGO_AEROLINEAS (175 compañías)
- TAM contactos: desde CLEAN-CONTACTS...7458.csv, matcheado por dominio
- Cap máx 3 LOW QUALITY por empresa
- Resumen por empresa: buyers, influencers, referidores, low quality
- Lista buyers a llamar para Diego (español + inglés, máx 15% inglés, máx 2 por empresa)
- Output: empresas_AEROLINEAS_DIEGO.csv, empresas_AEROLINEAS_RODRIGO.csv,
          AEROLINEAS_CONTACTOS_TAM.csv, DIEGO_AEROLINEAS_LLAMAR.csv
"""
import pandas as pd, re, os, glob
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

def norm(url):
    if not url or str(url).strip() in ('', '#REF!', 'N/A', 'nan', '-'): return None
    u = str(url).strip().lower()
    u = re.sub(r'^https?://', '', u)
    u = re.sub(r'^www\.', '', u)
    return u.split('/')[0].split('?')[0].rstrip('.')

def norm_li(url):
    if not url or str(url).strip() in ('', 'nan'): return None
    return str(url).strip().lower().rstrip('/')

OUTPUT    = '/Users/pri/Desktop/AFFILIRED/output'
ENTREGABLE= '/Users/pri/Desktop/AFFILIRED/ENTREGABLE'
PHONES_DIR= '/Users/pri/Downloads/BBDD TELEFONOS'

SPANISH_LAT = {'mexico','argentina','colombia','chile','peru','venezuela','ecuador',
               'bolivia','paraguay','uruguay','costa rica','panama','guatemala','honduras',
               'nicaragua','el salvador','dominican republic','cuba','puerto rico','bahamas'}
SPANISH_ES  = {'spain','andorra'}
SPANISH_ALL = SPANISH_LAT | SPANISH_ES

# Country name normalization (HubSpot uses Spanish names for some)
COUNTRY_MAP = {
    'españa':'spain','espana':'spain','estados unidos':'united states',
    'reino unido':'united kingdom','países bajos':'netherlands','paises bajos':'netherlands',
    'sudáfrica':'south africa','sudafrica':'south africa','turquía':'turkey','turquia':'turkey',
    'hungría':'hungary','hungria':'hungary','italia':'italy','arabía saudita':'saudi arabia',
    'arabia saudita':'saudi arabia','alemania':'germany','francia':'france',
    'república dominicana':'dominican republic','republica dominicana':'dominican republic',
    'costa rica':'costa rica',
}

def std_country(c):
    if not c or str(c).strip().lower() in ('', 'nan'): return ''
    c2 = str(c).strip().lower()
    return COUNTRY_MAP.get(c2, c2)

def get_call_language(country):
    c = std_country(country)
    if c in SPANISH_ALL: return 'español'
    return 'inglés'

# ── 1. Load company TAMs ───────────────────────────────────────────────────────
diego_co  = pd.read_csv(f'{OUTPUT}/tam por identidad/DIEGO_AEROLINEAS.csv')
rodrigo_co= pd.read_csv(f'{OUTPUT}/tam por identidad/RODRIGO_AEROLINEAS.csv')
diego_co['_identity']  = 'DIEGO_AEROLINEAS'
rodrigo_co['_identity']= 'RODRIGO_AEROLINEAS'

all_co = pd.concat([diego_co, rodrigo_co], ignore_index=True)
all_co['_d']      = all_co['Nombre de dominio de la empresa'].apply(norm)
all_co['_country']= all_co['País Cuenta'].apply(std_country)
all_co['_lang']   = all_co['_country'].apply(get_call_language)
co_domains = set(all_co['_d'].dropna())
co_info    = all_co.drop_duplicates('_d').set_index('_d')

print(f"Empresas en TAM: {len(co_domains)}")
print(f"  DIEGO: {(all_co['_identity']=='DIEGO_AEROLINEAS').sum()}")
print(f"  RODRIGO: {(all_co['_identity']=='RODRIGO_AEROLINEAS').sum()}")

# ── 2. Load contacts and match ─────────────────────────────────────────────────
contacts_fp = '/Users/pri/Downloads/CLEAN-CONTACTS-Default-view-export-1776441117458.csv'
contacts = pd.read_csv(contacts_fp, low_memory=False)
contacts['_d'] = contacts['Domain'].apply(norm)
matched  = contacts[contacts['_d'].isin(co_domains)].copy()
print(f"\nContactos totales en archivo: {len(contacts)}")
print(f"Contactos matcheados con TAM aerolíneas: {len(matched)} en {matched['_d'].nunique()} empresas")
print(f"TOC: {matched['TOC'].value_counts().to_dict()}")

# ── 3. Cap: máx 3 LOW QUALITY por empresa ─────────────────────────────────────
lq_mask  = matched['TOC'] == 'LOW QUALITY'
non_lq   = matched[~lq_mask]
lq_capped= matched[lq_mask].groupby('_d').head(3)
matched_clean = pd.concat([non_lq, lq_capped], ignore_index=True)
removed_lq = len(matched) - len(matched_clean)
print(f"\nLOW QUALITY eliminados por cap (>3 por empresa): {removed_lq}")

# ── 4. Phone lookup ────────────────────────────────────────────────────────────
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

# ── 5. Buyer call list for Diego ───────────────────────────────────────────────
buyers = matched_clean[matched_clean['TOC'] == 'BUYER'].copy()
buyers['_country'] = buyers['_d'].map(lambda d: co_info.loc[d,'_country'] if d in co_info.index else '')
buyers['_lang']    = buyers['_country'].apply(get_call_language)

callable_rows = []
english_rows  = []

for domain, grp in buyers.groupby('_d'):
    lang = get_call_language(co_info.loc[domain,'_country'] if domain in co_info.index else '')
    called = grp.head(2)
    for _, row in called.iterrows():
        li    = norm_li(str(row.get('LinkedIn URL', '')))
        phone = li_to_phone.get(li, '') if li else ''
        rec = {
            'IDENTIDAD':    co_info.loc[domain,'_identity'] if domain in co_info.index else '',
            'Company':      row.get('Company',''),
            'Domain':       domain,
            'Country':      co_info.loc[domain,'País Cuenta'] if domain in co_info.index else '',
            'First Name':   row.get('First Name',''),
            'Last Name':    row.get('Last Name',''),
            'Job Title':    row.get('Job Title',''),
            'LinkedIn URL': row.get('LinkedIn URL',''),
            'call_language':lang,
            'Teléfono':     phone,
        }
        if lang == 'español':
            callable_rows.append(rec)
        else:
            english_rows.append(rec)

# Apply 15% English cap
cap = round(len(callable_rows) * 0.15 / 0.85) if callable_rows else 0
final_buyers = pd.DataFrame(callable_rows + english_rows[:cap])
final_buyers = final_buyers.drop_duplicates(subset=['LinkedIn URL'], keep='first')
final_buyers = final_buyers.drop_duplicates(subset=['First Name','Last Name','Company'], keep='first')
final_buyers['Teléfono'] = final_buyers['Teléfono'].fillna('').astype(str).str.strip().replace('nan','')

n_esp = (final_buyers['call_language']=='español').sum()
n_eng = (final_buyers['call_language']=='inglés').sum()
n_tel = (final_buyers['Teléfono']!='').sum()
print(f"\nBuyers a llamar: {len(final_buyers)} ({n_esp} esp / {n_eng} eng) | {n_tel} con teléfono")

# ── 6. Company-level summary ───────────────────────────────────────────────────
def make_company_summary(identity_filter):
    co_subset = all_co[all_co['_identity']==identity_filter].copy()
    rows = []
    for _, co_row in co_subset.iterrows():
        d = co_row['_d']
        grp = matched_clean[matched_clean['_d']==d] if d else pd.DataFrame()
        toc = grp['TOC'].value_counts().to_dict() if not grp.empty else {}
        rows.append({
            'Company':          co_row.get('Nombre de la empresa',''),
            'Domain':           d or '',
            'Country':          co_row.get('País Cuenta',''),
            'Language':         co_row['_lang'],
            'Total contactos':  len(grp),
            'Buyers':           toc.get('BUYER',0),
            'Influencers':      toc.get('INFLUENCER',0),
            'Referidores':      toc.get('REFERIDOR',0)+toc.get('REF',0),
            'Low Quality':      toc.get('LOW QUALITY',0),
            'Sin contactos':    'SÍ' if grp.empty else '',
        })
    return pd.DataFrame(rows).sort_values('Company')

# ── 7. Save outputs ────────────────────────────────────────────────────────────
os.makedirs(f'{ENTREGABLE}/1_TAM_POR_IDENTIDAD', exist_ok=True)
os.makedirs(f'{ENTREGABLE}/2_LLAMAR_ESTA_SEMANA', exist_ok=True)

# Contact TAM
tam_out = matched_clean.drop(columns=['_d'], errors='ignore')
tam_out.to_csv(f'{OUTPUT}/AEROLINEAS_CONTACTOS_TAM.csv', index=False)

# Company summaries
for identity, label in [('DIEGO_AEROLINEAS','DIEGO'), ('RODRIGO_AEROLINEAS','RODRIGO')]:
    df_co = make_company_summary(identity)
    out_path = f'{ENTREGABLE}/1_TAM_POR_IDENTIDAD/empresas_{identity}.csv'
    df_co.to_csv(out_path, index=False)
    print(f"\n{identity}: {len(df_co)} empresas | {df_co['Total contactos'].sum()} contactos")
    print(f"  Buyers: {df_co['Buyers'].sum()} | Influ: {df_co['Influencers'].sum()} | Ref: {df_co['Referidores'].sum()} | LQ: {df_co['Low Quality'].sum()}")
    sin = (df_co['Total contactos']==0).sum()
    print(f"  Sin contactos: {sin}")

# Buyer call list
llamar_path = f'{ENTREGABLE}/2_LLAMAR_ESTA_SEMANA/DIEGO_AEROLINEAS_LLAMAR.csv'
final_buyers.to_csv(llamar_path, index=False)

print(f"\nArchivos guardados en ENTREGABLE/")
print(f"  empresas_DIEGO_AEROLINEAS.csv")
print(f"  empresas_RODRIGO_AEROLINEAS.csv")
print(f"  DIEGO_AEROLINEAS_LLAMAR.csv → {len(final_buyers)} buyers ({n_tel} con teléfono)")
