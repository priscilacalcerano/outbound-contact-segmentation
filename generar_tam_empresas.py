"""
Genera TAM_EMPRESAS.xlsx — 1 fila por empresa (no por contacto).
- Hoja "Resumen" con todas las identidades
- 1 hoja por identidad
Columnas: Identidad | BDR | Company | Domain | Country |
          Total contactos | Buyers | Influencers | Referidores | Low Quality |
          Canal esta semana
"""
import pandas as pd, glob, re, os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

def norm(url):
    if not url or str(url).strip() in ('', '#REF!', 'N/A', 'nan', '-'): return None
    u = str(url).strip().lower()
    u = re.sub(r'^https?://', '', u)
    u = re.sub(r'^www\.', '', u)
    return u.split('/')[0].split('?')[0].rstrip('.')

OUTPUT     = '/Users/pri/Desktop/AFFILIRED/output'
ENTREGABLE = '/Users/pri/Desktop/AFFILIRED/ENTREGABLE'

IDENTITY_BDR = {
    'FEDE':'Federico','FACU':'Federico','CARLOS':'Federico',
    'ENMA':'Enmanuel','LIZ':'Enmanuel','RODRIGO':'Enmanuel',
    'ENRIQUE':'Diego','DIEGO':'Diego',
    'SERENA':'Morella','PACO':'Morella','MORELLA':'Morella',
}
IDENTITY_DISPLAY = {
    'FEDE':'Fede','FACU':'Facu','CARLOS':'Carlos',
    'ENMA':'Enma','LIZ':'Liz','RODRIGO':'Rodrigo',
    'ENRIQUE':'Enrique','DIEGO':'Diego (nuevo)',
    'SERENA':'Serena','PACO':'Paco','MORELLA':'Morella',
}
ORDER = ['FEDE','FACU','CARLOS','ENMA','LIZ','RODRIGO','ENRIQUE','DIEGO','SERENA','PACO','MORELLA']

BDR_COLORS = {
    'Federico': ('C0392B','FADBD8','F1948A'),
    'Enmanuel': ('1A5276','D6EAF8','7FB3D3'),
    'Diego':    ('1E8449','D5F5E3','7DCEA0'),
    'Morella':  ('784212','FDEBD0','F0B27A'),
}

CANAL_COLORS = {
    'LLAMAR esta semana':                    'F9E79F',
    'Campaña después (si no cierra llamada)':'FDEBD0',
    'Campaña mail ahora':                    'D5F5E3',
    'Cold call hoteles':                     'D6EAF8',
    'No prospectable (reserva)':             'F2F3F4',
    'Sin asignar':                           'FDFEFE',
}

# ── 1. Build lookup maps ───────────────────────────────────────────────────────
domain_country = {}
for f in glob.glob('/Users/pri/Desktop/AFFILIRED/bases originales/*.csv'):
    df = pd.read_csv(f, low_memory=False)
    if 'Country' in df.columns and 'Domain' in df.columns:
        for _, row in df.iterrows():
            d = norm(str(row.get('Domain','')))
            c = str(row.get('Country','')).strip()
            if d and c and c.lower() != 'nan':
                domain_country[d] = c

called_domains = {}
for f in glob.glob(f'{OUTPUT}/llamadas/*.csv'):
    df = pd.read_csv(f)
    for identity, grp in df.groupby('IDENTIDAD'):
        called_domains.setdefault(identity, set()).update(grp['Domain'].apply(norm).dropna())

camp_ahora_domains = {}
for f in glob.glob(f'{OUTPUT}/campaña_ahora/*.csv'):
    identity = f.split('/')[-1].replace('_CAMPAÑA_AHORA.csv','')
    df = pd.read_csv(f)
    camp_ahora_domains[identity] = set(df['Domain'].apply(norm).dropna()) if 'Domain' in df.columns else set()

cold_call_domains = set()
for f in glob.glob(f'{OUTPUT}/cold_call/*.csv'):
    df = pd.read_csv(f)
    cold_call_domains.update(df['Domain'].apply(norm).dropna() if 'Domain' in df.columns else [])

no_prosp_domains = {}
for f in glob.glob(f'{OUTPUT}/no_prospectable/*.csv'):
    identity = f.split('/')[-1].replace('_NO_PROSPECTABLE.csv','')
    df = pd.read_csv(f)
    no_prosp_domains[identity] = set(df['Domain'].apply(norm).dropna()) if 'Domain' in df.columns else set()

# ── 2. Build rows ──────────────────────────────────────────────────────────────
all_rows = []
rows_by_identity = {i: [] for i in ORDER}

for identity in ORDER:
    fp = f'{OUTPUT}/tam por identidad/{identity}.csv'
    if not os.path.exists(fp): continue
    df = pd.read_csv(fp)
    df['_d'] = df['Domain'].apply(norm)

    for domain, grp in df.groupby('_d'):
        company = grp['Company'].iloc[0] if 'Company' in grp.columns else ''
        country = domain_country.get(domain, '')
        toc     = grp['TOC'].value_counts().to_dict() if 'TOC' in grp.columns else {}

        n_buyers = toc.get('BUYER', 0)
        n_influ  = toc.get('INFLUENCER', 0)
        n_ref    = toc.get('REFERIDOR', 0) + toc.get('REF', 0)
        n_lq     = toc.get('LOW QUALITY', 0)
        n_total  = len(grp)

        if identity in called_domains and domain in called_domains[identity]:
            canal = 'LLAMAR esta semana'
        elif identity in camp_ahora_domains and domain in camp_ahora_domains[identity]:
            canal = 'Campaña mail ahora'
        elif domain in cold_call_domains:
            canal = 'Cold call hoteles'
        elif identity in no_prosp_domains and domain in no_prosp_domains[identity]:
            canal = 'No prospectable (reserva)'
        else:
            canal = 'Sin asignar'

        row = {
            'Identidad':        IDENTITY_DISPLAY[identity],
            'BDR':              IDENTITY_BDR[identity],
            'Company':          company,
            'Domain':           domain,
            'Country':          country,
            'Total contactos':  n_total,
            'Buyers':           n_buyers,
            'Influencers':      n_influ,
            'Referidores':      n_ref,
            'Low Quality':      n_lq,
            'Canal esta semana':canal,
        }
        all_rows.append(row)
        rows_by_identity[identity].append(row)

COLS = ['Identidad','BDR','Company','Domain','Country',
        'Total contactos','Buyers','Influencers','Referidores','Low Quality',
        'Canal esta semana']

# ── 3. Styling helpers ─────────────────────────────────────────────────────────
THIN = Border(
    left=Side(style='thin', color='CCCCCC'), right=Side(style='thin', color='CCCCCC'),
    top=Side(style='thin', color='CCCCCC'),  bottom=Side(style='thin', color='CCCCCC'),
)

def write_sheet(ws, rows, title, header_dark, header_light, identity_col=True):
    cols = COLS if identity_col else [c for c in COLS if c not in ('Identidad','BDR')]
    df   = pd.DataFrame(rows)[COLS] if rows else pd.DataFrame(columns=COLS)
    if not identity_col:
        df = df.drop(columns=['Identidad','BDR'], errors='ignore')
        use_cols = [c for c in COLS if c not in ('Identidad','BDR')]
    else:
        use_cols = COLS

    # Title row
    ws['A1'] = title
    ws['A1'].font = Font(name='Calibri', bold=True, size=13, color='1F3864')
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(use_cols))
    ws.row_dimensions[1].height = 26

    # Header row
    for ci, col in enumerate(use_cols, 1):
        c = ws.cell(2, ci, col)
        c.fill  = PatternFill('solid', fgColor=header_dark)
        c.font  = Font(name='Calibri', bold=True, color='FFFFFF', size=10)
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.border = THIN
    ws.row_dimensions[2].height = 32

    # Data rows
    for ri, row in enumerate(rows, 3):
        canal_fill = PatternFill('solid', fgColor=CANAL_COLORS.get(row.get('Canal esta semana',''), 'FFFFFF'))
        for ci, col in enumerate(use_cols, 1):
            val = row.get(col, '')
            c   = ws.cell(ri, ci, val)
            c.font      = Font(name='Calibri', size=10)
            c.alignment = Alignment(vertical='center',
                                    horizontal='left' if col in ('Company','Canal esta semana') else 'center')
            c.border = THIN
            # Color the canal column; light fill for others
            if col == 'Canal esta semana':
                c.fill = canal_fill
                c.font = Font(name='Calibri', size=10, bold=True,
                              color='333333')
            else:
                alt = PatternFill('solid', fgColor=header_light) if (ri-3) % 2 == 0 else PatternFill()
                c.fill = alt
        ws.row_dimensions[ri].height = 18

    # Column widths
    width_map = {
        'Identidad':10,'BDR':10,'Company':30,'Domain':24,'Country':18,
        'Total contactos':8,'Buyers':7,'Influencers':10,'Referidores':10,'Low Quality':9,
        'Canal esta semana':28,
    }
    for ci, col in enumerate(use_cols, 1):
        ws.column_dimensions[get_column_letter(ci)].width = width_map.get(col, 12)

    ws.freeze_panes = ws.cell(3, 1)
    return len(rows)

# ── 4. Write workbook ──────────────────────────────────────────────────────────
os.makedirs(f'{OUTPUT}/tam por empresa', exist_ok=True)
out_path = f'{ENTREGABLE}/1_TAM_POR_IDENTIDAD/TAM_EMPRESAS.xlsx'

wb = Workbook()

# ── Resumen sheet ──────────────────────────────────────────────────────────────
ws_res = wb.active
ws_res.title = 'Resumen — Todas'
write_sheet(ws_res, all_rows, 'TAM Completo — Todas las identidades',
            header_dark='1F3864', header_light='DCE6F1', identity_col=True)

# ── One sheet per identity ─────────────────────────────────────────────────────
for identity in ORDER:
    rows = rows_by_identity[identity]
    if not rows: continue
    bdr        = IDENTITY_BDR[identity]
    dark, light, _ = BDR_COLORS[bdr]
    display    = IDENTITY_DISPLAY[identity]
    ws         = wb.create_sheet(title=display)
    n          = write_sheet(ws, rows,
                             f'{display} ({bdr}) — {len(rows)} empresas',
                             header_dark=dark, header_light=light,
                             identity_col=False)
    print(f'  {display}: {n} empresas')

wb.save(out_path)
print(f'\nGuardado: {out_path}')

# Quick stats
df_all = pd.DataFrame(all_rows)
print()
print('Distribución canales:')
print(df_all['Canal esta semana'].value_counts().to_string())
print()
print('Empresas por identidad:')
print(df_all.groupby(['BDR','Identidad'])['Company'].count().to_string())
