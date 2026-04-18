"""
Genera RESUMEN_EJECUTIVO.xlsx — 1 tabla por BDR con todas las métricas:
  Identidad | BDR | TAM (empresas) | TAM (contactos) |
  Buyers/Influ/Ref (TAM previo al cap) | Buyers/Influ/Ref (con cap) |
  Low Quality | Buyers con tel. | Buyers a scrapear |
  Campaña mail (empresas) | Cold call hoteles

Columnas "en crudo" = colores BDR (rosa/azul/verde/naranja según BDR)
Columnas "con cap"  = morado claro/oscuro (siempre, independiente del BDR)
"""
import pandas as pd, glob, re, os
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl import Workbook, load_workbook

def norm(url):
    if not url or str(url).strip() in ('', '#REF!', 'N/A', 'nan', '-'): return None
    u = str(url).strip().lower()
    u = re.sub(r'^https?://', '', u)
    u = re.sub(r'^www\.', '', u)
    return u.split('/')[0].split('?')[0].rstrip('.')

OUTPUT    = '/Users/pri/Desktop/AFFILIRED/output'
ENTREGABLE= '/Users/pri/Desktop/AFFILIRED/ENTREGABLE'
CAP_SEMANA= f'{ENTREGABLE}/CAMPAÑA MAIL/CAMPAÑA_SEMANA'
CAP_OLAF  = f'{ENTREGABLE}/CAMPAÑA MAIL/CAMPAÑA_OLAF'

IDENTITY_BDR = {
    'FEDE':'Federico','FACU':'Federico','CARLOS':'Federico',
    'ENMA':'Enmanuel','LIZ':'Enmanuel','RODRIGO':'Enmanuel',
    'ENRIQUE':'Diego','DIEGO':'Diego',
    'SERENA':'Morella','PACO':'Morella','MORELLA':'Morella',
}
IDENTITY_DISPLAY = {
    'FEDE':'Fede','FACU':'Facu','CARLOS':'Carlos',
    'ENMA':'Enma','LIZ':'Liz','RODRIGO':'Rodrigo',
    'ENRIQUE':'Enrique','DIEGO':'Diego (sin aerolíneas)',
    'SERENA':'Serena','PACO':'Paco','MORELLA':'Morella',
}
ORDER = ['FEDE','FACU','CARLOS','ENMA','LIZ','RODRIGO','ENRIQUE','DIEGO','SERENA','PACO','MORELLA']

BDR_COLORS = {
    'Federico': ('C0392B', 'FADBD8'),   # red dark / light
    'Enmanuel': ('1A5276', 'D6EAF8'),   # navy / light blue
    'Diego':    ('1E8449', 'D5F5E3'),   # green dark / light
    'Morella':  ('784212', 'FDEBD0'),   # brown / peach
}
# Purple for capped columns (same for all BDRs — visually distinct)
CAP_DARK  = '6C3483'
CAP_LIGHT = 'E8DAEF'
CAP_COLS  = {'Buyers (con cap)', 'Influencers (con cap)', 'Referidores (con cap)'}

# ── 1. Gather data ─────────────────────────────────────────────────────────────
tam_emp = {}; tam_cont = {}
toc_counts = {}
for identity in ORDER:
    fp = f'{OUTPUT}/tam por identidad/{identity}.csv'
    if os.path.exists(fp):
        df = pd.read_csv(fp)
        tam_emp[identity]  = df['Domain'].apply(norm).nunique()
        tam_cont[identity] = len(df)
        vc = df['TOC'].value_counts().to_dict() if 'TOC' in df.columns else {}
        toc_counts[identity] = {
            'toc_buyers': vc.get('BUYER', 0),
            'toc_influ':  vc.get('INFLUENCER', 0),
            'toc_ref':    vc.get('REFERIDOR', 0) + vc.get('REF', 0),
            'toc_lq':     vc.get('LOW QUALITY', 0),
        }

buyers_tel = {}; buyers_notel = {}
for f in glob.glob(f'{OUTPUT}/llamadas/*.csv'):
    df = pd.read_csv(f, dtype={'Teléfono': str})
    df['Teléfono'] = df['Teléfono'].fillna('').astype(str).str.strip().replace('nan','')
    for identity, grp in df.groupby('IDENTIDAD'):
        buyers_tel[identity]   = buyers_tel.get(identity,0)   + (grp['Teléfono'] != '').sum()
        buyers_notel[identity] = buyers_notel.get(identity,0) + (grp['Teléfono'] == '').sum()

camp_emp = {}
for identity in ORDER:
    fp = f'{OUTPUT}/campaña_ahora/{identity}_CAMPAÑA_AHORA.csv'
    if os.path.exists(fp):
        df = pd.read_csv(fp)
        camp_emp[identity] = df['Domain'].apply(norm).nunique() if 'Domain' in df.columns else 0

cold_call_bdr = {}
for f in glob.glob(f'{OUTPUT}/cold_call/*.csv'):
    bdr = f.split('/')[-1].replace('_COLD_CALL.csv','').capitalize()
    df = pd.read_csv(f)
    cold_call_bdr[bdr] = df['Domain'].apply(norm).nunique() if 'Domain' in df.columns else len(df)

# Capped counts: CAMPAÑA_SEMANA + CAMPAÑA_OLAF combined
capped_counts = {}
for identity in ORDER:
    parts = []
    for fp in [f'{CAP_SEMANA}/{identity}_CONTACTOS.csv',
               f'{CAP_OLAF}/{identity}_OLAF_CAP.csv']:
        if os.path.exists(fp):
            parts.append(pd.read_csv(fp, low_memory=False))
    if not parts:
        capped_counts[identity] = {'cap_buyers': 0, 'cap_influ': 0, 'cap_ref': 0}
        continue
    df = pd.concat(parts, ignore_index=True)
    df['TOC'] = df['TOC'].replace('REF', 'REFERIDOR')
    vc = df['TOC'].value_counts().to_dict()
    capped_counts[identity] = {
        'cap_buyers': vc.get('BUYER', 0),
        'cap_influ':  vc.get('INFLUENCER', 0),
        'cap_ref':    vc.get('REFERIDOR', 0),
    }

# ── 2. Build rows ──────────────────────────────────────────────────────────────
rows = []
current_bdr = None
bdr_accum = {}

def flush_bdr(bdr, accum, cc):
    return {
        '_type': 'subtotal',
        '_bdr': bdr,
        'Identidad': f'TOTAL {bdr.upper()}',
        'BDR': bdr,
        'TAM (empresas)':   accum['tam_emp'],
        'TAM (contactos)':  accum['tam_cont'],
        'Buyers (TAM previo al cap)':      accum['toc_buyers'],
        'Buyers (con cap)':                accum['cap_buyers'],
        'Influencers (TAM previo al cap)': accum['toc_influ'],
        'Influencers (con cap)':           accum['cap_influ'],
        'Referidores (TAM previo al cap)': accum['toc_ref'],
        'Referidores (con cap)':           accum['cap_ref'],
        'Low Quality (TAM con cap de 3)':  accum['toc_lq'],
        'Buyers con tel. (filtro idioma y cap)':   accum['b_tel'],
        'Buyers a scrapear (filtro idioma y cap)':  accum['b_notel'],
        'Campaña mail (empresas que no se llaman, mandamos 15 manual)': accum['camp'],
        'Cold call hoteles': cc,
    }

for identity in ORDER:
    bdr = IDENTITY_BDR[identity]
    if bdr != current_bdr:
        if current_bdr and bdr_accum:
            rows.append(flush_bdr(current_bdr, bdr_accum, cold_call_bdr.get(current_bdr, 0)))
        current_bdr = bdr
        bdr_accum = {
            'tam_emp':0,'tam_cont':0,'b_tel':0,'b_notel':0,'camp':0,
            'toc_buyers':0,'toc_influ':0,'toc_ref':0,'toc_lq':0,
            'cap_buyers':0,'cap_influ':0,'cap_ref':0,
        }

    b_tel   = buyers_tel.get(identity, 0)
    b_notel = buyers_notel.get(identity, 0)
    te      = tam_emp.get(identity, 0)
    tc      = tam_cont.get(identity, 0)
    ce      = camp_emp.get(identity, 0)
    toc     = toc_counts.get(identity, {})
    cap     = capped_counts.get(identity, {})

    rows.append({
        '_type': 'data',
        '_bdr': bdr,
        'Identidad': IDENTITY_DISPLAY[identity],
        'BDR': bdr,
        'TAM (empresas)':    te,
        'TAM (contactos)':   tc,
        'Buyers (TAM previo al cap)':      toc.get('toc_buyers', 0),
        'Buyers (con cap)':                cap.get('cap_buyers', 0),
        'Influencers (TAM previo al cap)': toc.get('toc_influ', 0),
        'Influencers (con cap)':           cap.get('cap_influ', 0),
        'Referidores (TAM previo al cap)': toc.get('toc_ref', 0),
        'Referidores (con cap)':           cap.get('cap_ref', 0),
        'Low Quality (TAM con cap de 3)':  toc.get('toc_lq', 0),
        'Buyers con tel. (filtro idioma y cap)':   b_tel,
        'Buyers a scrapear (filtro idioma y cap)':  b_notel,
        'Campaña mail (empresas que no se llaman, mandamos 15 manual)': ce,
        'Cold call hoteles': '—',
    })
    bdr_accum['tam_emp']    += te
    bdr_accum['tam_cont']   += tc
    bdr_accum['b_tel']      += b_tel
    bdr_accum['b_notel']    += b_notel
    bdr_accum['camp']       += ce
    bdr_accum['toc_buyers'] += toc.get('toc_buyers', 0)
    bdr_accum['toc_influ']  += toc.get('toc_influ', 0)
    bdr_accum['toc_ref']    += toc.get('toc_ref', 0)
    bdr_accum['toc_lq']     += toc.get('toc_lq', 0)
    bdr_accum['cap_buyers'] += cap.get('cap_buyers', 0)
    bdr_accum['cap_influ']  += cap.get('cap_influ', 0)
    bdr_accum['cap_ref']    += cap.get('cap_ref', 0)

if current_bdr and bdr_accum:
    rows.append(flush_bdr(current_bdr, bdr_accum, cold_call_bdr.get(current_bdr, 0)))

# Grand total
all_toc = {k: sum(toc_counts[i].get(k,0) for i in ORDER if i in toc_counts)
           for k in ('toc_buyers','toc_influ','toc_ref','toc_lq')}
all_cap = {k: sum(capped_counts[i].get(k,0) for i in ORDER if i in capped_counts)
           for k in ('cap_buyers','cap_influ','cap_ref')}
rows.append({
    '_type': 'total',
    '_bdr': 'TOTAL',
    'Identidad': 'GRAND TOTAL',
    'BDR': '',
    'TAM (empresas)':    sum(tam_emp.values()),
    'TAM (contactos)':   sum(tam_cont.values()),
    'Buyers (TAM previo al cap)':      all_toc['toc_buyers'],
    'Buyers (con cap)':                all_cap['cap_buyers'],
    'Influencers (TAM previo al cap)': all_toc['toc_influ'],
    'Influencers (con cap)':           all_cap['cap_influ'],
    'Referidores (TAM previo al cap)': all_toc['toc_ref'],
    'Referidores (con cap)':           all_cap['cap_ref'],
    'Low Quality (TAM con cap de 3)':  all_toc['toc_lq'],
    'Buyers con tel. (filtro idioma y cap)':   sum(buyers_tel.values()),
    'Buyers a scrapear (filtro idioma y cap)':  sum(buyers_notel.values()),
    'Campaña mail (empresas que no se llaman, mandamos 15 manual)': sum(camp_emp.values()),
    'Cold call hoteles': sum(cold_call_bdr.values()),
})

# ── 3. Write Excel ─────────────────────────────────────────────────────────────
out_path = f'{ENTREGABLE}/RESUMEN_EJECUTIVO.xlsx'
COLS = [
    'Identidad','BDR',
    'TAM (empresas)','TAM (contactos)',
    'Buyers (TAM previo al cap)','Buyers (con cap)',
    'Influencers (TAM previo al cap)','Influencers (con cap)',
    'Referidores (TAM previo al cap)','Referidores (con cap)',
    'Low Quality (TAM con cap de 3)',
    'Buyers con tel. (filtro idioma y cap)','Buyers a scrapear (filtro idioma y cap)',
    'Campaña mail (empresas que no se llaman, mandamos 15 manual)','Cold call hoteles',
]

THIN = Border(
    left=Side(style='thin', color='CCCCCC'), right=Side(style='thin', color='CCCCCC'),
    top=Side(style='thin', color='CCCCCC'),  bottom=Side(style='thin', color='CCCCCC'),
)
THICK_BOTTOM = Border(
    left=Side(style='thin', color='CCCCCC'), right=Side(style='thin', color='CCCCCC'),
    top=Side(style='thin', color='CCCCCC'),  bottom=Side(style='medium', color='888888'),
)

wb = Workbook()
ws = wb.active
ws.title = 'Resumen Ejecutivo'

# Title
ws['A1'] = 'Resumen de Distribución por BDR'
ws['A1'].font = Font(name='Calibri', bold=True, size=14, color='1F3864')
ws.merge_cells('A1:H1')
ws.row_dimensions[1].height = 28

# Subtitle / legend
ws['A2'] = (
    'Buyers con tel. = tienen número en BBDD hoy  |  '
    'Buyers a scrapear = sin teléfono, hay que buscar  |  '
    'Campaña mail = empresas para mail que no se llaman por tema de idioma  |  '
    'Columnas moradas = contactos después del cap 4/6/6'
)
ws['A2'].font = Font(name='Calibri', italic=True, size=9, color='888888')
ws.merge_cells('A2:O2')
ws.row_dimensions[2].height = 16

# Column headers (row 3)
header_row = 3
for col_idx, col_name in enumerate(COLS, 1):
    cell = ws.cell(header_row, col_idx, col_name)
    is_cap = col_name in CAP_COLS
    cell.fill = PatternFill('solid', fgColor=CAP_DARK if is_cap else '1F3864')
    cell.font = Font(name='Calibri', bold=True, color='FFFFFF', size=10)
    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    cell.border = THIN
ws.row_dimensions[header_row].height = 42

# Data rows (starting row 4)
data_start = 4
for row_idx, row in enumerate(rows, data_start):
    row_type = row['_type']
    bdr      = row['_bdr']
    dark_hex, light_hex = BDR_COLORS.get(bdr, ('444444', 'F5F5F5'))

    for col_idx, col in enumerate(COLS, 1):
        val  = row.get(col, '')
        cell = ws.cell(row_idx, col_idx, val)
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = THIN if row_type == 'data' else THICK_BOTTOM

        is_cap = col in CAP_COLS

        if row_type == 'data':
            cell.fill = PatternFill('solid', fgColor=CAP_LIGHT if is_cap else light_hex)
            text_color = '4A235A' if is_cap else '333333'
            cell.font = Font(name='Calibri', size=10, color=text_color)
            if col == 'Identidad':
                cell.alignment = Alignment(horizontal='left', vertical='center', indent=2)
        elif row_type == 'subtotal':
            cell.fill = PatternFill('solid', fgColor=CAP_DARK if is_cap else dark_hex)
            cell.font = Font(name='Calibri', bold=True, color='FFFFFF', size=10)
        elif row_type == 'total':
            cell.fill = PatternFill('solid', fgColor=CAP_DARK if is_cap else '1F3864')
            cell.font = Font(name='Calibri', bold=True, color='FFFFFF', size=11)

    ws.row_dimensions[row_idx].height = 22

# Column widths
col_widths = [18, 12, 13, 13, 13, 11, 14, 12, 14, 13, 13, 14, 15, 28, 16]
for i, w in enumerate(col_widths, 1):
    ws.column_dimensions[get_column_letter(i)].width = w

ws.freeze_panes = 'A4'

wb.save(out_path)
print(f'Guardado: {out_path}')

# Print preview
print()
df_preview = pd.DataFrame([{k: v for k, v in r.items() if not k.startswith('_')} for r in rows])
print(df_preview.to_string(index=False))


# ── 4. Reload and append AEROLÍNEAS section ────────────────────────────────────
# Data
AERO_ENTREGABLE = '/Users/pri/Desktop/AFFILIRED/ENTREGABLE'
AERO_CAP_DIR    = f'{AERO_ENTREGABLE}/AEROLINEAS'
aero_rows = []

# Per-identity data — sourced from GEO files (split by contact timezone region)
# TAM previo al cap = empresa-level summary (original HubSpot assignment)
# Con cap = GEO files post-Enginy curation, split by geo region
for identity_key, geo_file, display_name, bdr_label, bdr_color_key in [
    ('DIEGO_AEROLINEAS',   'DIEGO_AEROLINEAS_GEO.csv',   'Diego Aero (EMEA/APAC)',   'Diego',    'Diego'),
    ('RODRIGO_AEROLINEAS', 'RODRIGO_AEROLINEAS_GEO.csv', 'Rodrigo Aero (LATAM/USA)', 'Enmanuel', 'Enmanuel'),
]:
    # Everything from GEO file — company and contact split are coherent
    geo_fp = f'{AERO_CAP_DIR}/{geo_file}'
    if os.path.exists(geo_fp):
        geo_df  = pd.read_csv(geo_fp, low_memory=False)
        geo_vc  = geo_df['TOC'].value_counts().to_dict()
        n_emp   = geo_df['Domain'].nunique()
        n_cont  = len(geo_df)
        n_buy   = geo_vc.get('BUYER', 0)
        n_inf   = geo_vc.get('INFLUENCER', 0)
        n_ref   = geo_vc.get('REFERIDOR', 0)
        n_lq    = geo_vc.get('LOW QUALITY', 0)
        cap_buy = n_buy
        cap_inf = n_inf
        cap_ref = n_ref
        cap_emp = n_emp
    else:
        n_emp = n_cont = n_buy = n_inf = n_ref = n_lq = 0
        cap_buy = cap_inf = cap_ref = cap_emp = 0

    aero_rows.append({
        '_type':   'data',
        '_bdr':    bdr_color_key,
        'Identidad': display_name,
        'BDR':     bdr_label,
        'TAM (empresas)':  n_emp,
        'TAM (contactos)': n_cont,
        'Buyers (TAM previo al cap)':      '—',
        'Buyers (con cap)':                cap_buy,
        'Influencers (TAM previo al cap)': '—',
        'Influencers (con cap)':           cap_inf,
        'Referidores (TAM previo al cap)': '—',
        'Referidores (con cap)':           cap_ref,
        'Low Quality (TAM con cap de 3)':  '—',
        'Buyers con tel. (filtro idioma y cap)':   'pendiente',
        'Buyers a scrapear (filtro idioma y cap)':  'pendiente',
        'Campaña mail (empresas que no se llaman, mandamos 15 manual)': cap_emp,
        'Cold call hoteles': '—',
    })

# Subtotal row
aero_rows.append({
    '_type':   'subtotal',
    '_bdr':    'AERO',
    'Identidad': 'TOTAL AEROLÍNEAS',
    'BDR':     'Diego + Enmanuel',
    'TAM (empresas)':  sum(r['TAM (empresas)'] for r in aero_rows),
    'TAM (contactos)': sum(r['TAM (contactos)'] for r in aero_rows),
    'Buyers (TAM previo al cap)':      '—',
    'Buyers (con cap)':                sum(r['Buyers (con cap)'] for r in aero_rows),
    'Influencers (TAM previo al cap)': '—',
    'Influencers (con cap)':           sum(r['Influencers (con cap)'] for r in aero_rows),
    'Referidores (TAM previo al cap)': '—',
    'Referidores (con cap)':           sum(r['Referidores (con cap)'] for r in aero_rows),
    'Low Quality (TAM con cap de 3)':  '—',
    'Buyers con tel. (filtro idioma y cap)':   'pendiente',
    'Buyers a scrapear (filtro idioma y cap)':  'pendiente',
    'Campaña mail (empresas que no se llaman, mandamos 15 manual)': sum(r['Campaña mail (empresas que no se llaman, mandamos 15 manual)'] for r in aero_rows),
    'Cold call hoteles': '—',
})

# Write aero section to Excel
wb2 = load_workbook(out_path)
ws2 = wb2.active

# Current last data row = header(3) + len(rows) data rows
last_row = 3 + len(rows)   # row of GRAND TOTAL
sep_row  = last_row + 1    # blank separator
hdr_row  = last_row + 2    # "AEROLÍNEAS" section header
aero_start = last_row + 3  # first aero data row

# Blank separator
ws2.row_dimensions[sep_row].height = 8

# Section header
hdr_cell = ws2.cell(hdr_row, 1, 'AEROLÍNEAS')
hdr_cell.font = Font(name='Calibri', bold=True, size=12, color='FFFFFF')
hdr_cell.fill = PatternFill('solid', fgColor='1B2631')
hdr_cell.alignment = Alignment(horizontal='left', vertical='center', indent=1)
ws2.merge_cells(start_row=hdr_row, start_column=1, end_row=hdr_row, end_column=len(COLS))
note_cell = ws2.cell(hdr_row, 1)
note_cell.value = 'AEROLÍNEAS  —  cap 4/6/6, campaña mail y scrapeo de teléfonos: pendiente'
ws2.row_dimensions[hdr_row].height = 22

AERO_BDR_COLORS = {
    'Diego':    ('1E8449', 'D5F5E3'),
    'Enmanuel': ('1A5276', 'D6EAF8'),
    'AERO':     ('1B2631', 'D5D8DC'),
}

for row_idx, row in enumerate(aero_rows, aero_start):
    row_type = row['_type']
    bdr      = row['_bdr']
    dark_hex, light_hex = AERO_BDR_COLORS.get(bdr, ('444444', 'F5F5F5'))

    for col_idx, col in enumerate(COLS, 1):
        val  = row.get(col, '')
        cell = ws2.cell(row_idx, col_idx, val)
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = THIN if row_type == 'data' else THICK_BOTTOM

        is_cap     = col in CAP_COLS
        is_pending = val == 'pendiente'

        if row_type == 'data':
            if is_pending:
                cell.fill = PatternFill('solid', fgColor='FEF9E7')
                cell.font = Font(name='Calibri', size=10, color='9A7D0A', italic=True)
            elif is_cap:
                cell.fill = PatternFill('solid', fgColor=CAP_LIGHT)
                cell.font = Font(name='Calibri', size=10, color='4A235A')
            else:
                cell.fill = PatternFill('solid', fgColor=light_hex)
                cell.font = Font(name='Calibri', size=10, color='333333')
            if col == 'Identidad':
                cell.alignment = Alignment(horizontal='left', vertical='center', indent=2)
        elif row_type == 'subtotal':
            if is_pending:
                cell.fill = PatternFill('solid', fgColor='F0B429')
                cell.font = Font(name='Calibri', bold=True, size=10, color='1B1B1B', italic=True)
            elif is_cap:
                cell.fill = PatternFill('solid', fgColor=CAP_DARK)
                cell.font = Font(name='Calibri', bold=True, color='FFFFFF', size=10)
            else:
                cell.fill = PatternFill('solid', fgColor=dark_hex)
                cell.font = Font(name='Calibri', bold=True, color='FFFFFF', size=10)

    ws2.row_dimensions[row_idx].height = 22

wb2.save(out_path)
print(f'\nAerolíneas agregado: {out_path}')
for r in aero_rows:
    print(f"  {r['Identidad']:30s} emp={r['TAM (empresas)']:>4}  ctc={r['TAM (contactos)']:>5}  B={r['Buyers (TAM previo al cap)']:>4}  I={r['Influencers (TAM previo al cap)']:>4}  R={r['Referidores (TAM previo al cap)']:>4}  llamar_tel={r['Buyers con tel. (filtro idioma y cap)']}")
