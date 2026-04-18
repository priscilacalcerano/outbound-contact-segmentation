"""
Genera un Excel por BDR con:
  Hoja 1 – Buyers a Llamar       (desde output/llamadas/)
  Hoja 2 – Cold Call Hoteles     (desde output/cold_call/; Diego: con/sin influ separados)
  Hoja 3 – Influencers (Diego)   (contactos reales de los hoteles con influ)

Más un RESUMEN_SEMANA.xlsx con la tabla ejecutiva que muestra
teléfonos disponibles y cuántos hay que scrapear.
"""
import pandas as pd, re, glob, os
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

def norm(url):
    if not url or str(url).strip() in ('', '#REF!', 'N/A', 'nan', '-'): return None
    u = str(url).strip().lower()
    u = re.sub(r'^https?://', '', u)
    u = re.sub(r'^www\.', '', u)
    return u.split('/')[0].split('?')[0].rstrip('.')

OUTPUT_DIR = '/Users/pri/Desktop/AFFILIRED/output'
ENTREGABLE = '/Users/pri/Desktop/AFFILIRED/ENTREGABLE'
OUT_DIR    = f'{ENTREGABLE}/2_LLAMAR_ESTA_SEMANA'  # reuse same folder

# ── Styling helpers ───────────────────────────────────────────────────────────
HEADER_FILL   = PatternFill('solid', fgColor='1F3864')   # dark navy
SUBHEADER_FILL= PatternFill('solid', fgColor='2F5496')   # medium blue
ALT_FILL      = PatternFill('solid', fgColor='DCE6F1')   # light blue
ORANGE_FILL   = PatternFill('solid', fgColor='F4B942')   # orange accent
GREEN_FILL    = PatternFill('solid', fgColor='70AD47')   # green accent
WHITE_FONT    = Font(name='Calibri', bold=True, color='FFFFFF', size=11)
BOLD_FONT     = Font(name='Calibri', bold=True, size=11)
NORMAL_FONT   = Font(name='Calibri', size=10)
THIN_BORDER   = Border(
    left=Side(style='thin', color='B8CCE4'),
    right=Side(style='thin', color='B8CCE4'),
    top=Side(style='thin', color='B8CCE4'),
    bottom=Side(style='thin', color='B8CCE4'),
)

def style_header_row(ws, row, ncols, fill=None):
    fill = fill or HEADER_FILL
    for col in range(1, ncols + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = fill
        cell.font = WHITE_FONT
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = THIN_BORDER

def style_data_rows(ws, start_row, end_row, ncols):
    for r in range(start_row, end_row + 1):
        fill = ALT_FILL if (r - start_row) % 2 == 0 else PatternFill()
        for col in range(1, ncols + 1):
            cell = ws.cell(row=r, column=col)
            cell.fill = fill
            cell.font = NORMAL_FONT
            cell.alignment = Alignment(vertical='center', wrap_text=False)
            cell.border = THIN_BORDER

def auto_col_widths(ws, df, start_col=1):
    for i, col in enumerate(df.columns):
        col_letter = get_column_letter(start_col + i)
        max_len = max(len(str(col)), df[col].astype(str).str.len().max() if len(df) else 0)
        ws.column_dimensions[col_letter].width = min(max(max_len + 2, 10), 50)

def write_df_to_sheet(ws, df, title=None, header_fill=None):
    """Write a DataFrame to a worksheet with styling. Returns last row written."""
    start_row = 1
    if title:
        ws.cell(1, 1, title)
        ws.cell(1, 1).font = Font(name='Calibri', bold=True, size=13, color='1F3864')
        ws.cell(1, 1).alignment = Alignment(horizontal='left')
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(len(df.columns), 1))
        start_row = 2

    # Header
    for col_idx, col_name in enumerate(df.columns, 1):
        ws.cell(start_row, col_idx, col_name)
    style_header_row(ws, start_row, len(df.columns), fill=header_fill)

    # Data
    for row_idx, row in enumerate(df.itertuples(index=False), start_row + 1):
        for col_idx, val in enumerate(row, 1):
            ws.cell(row_idx, col_idx, '' if pd.isna(val) else val)
    if len(df) > 0:
        style_data_rows(ws, start_row + 1, start_row + len(df), len(df.columns))

    auto_col_widths(ws, df)
    ws.row_dimensions[start_row].height = 30
    ws.freeze_panes = ws.cell(start_row + 1, 1)
    return start_row + len(df)

# ── Load con_contactos influencer data (Diego) ────────────────────────────────
def get_diego_influencers():
    cc = pd.read_csv(f'{OUTPUT_DIR}/cold_call/DIEGO_COLD_CALL.csv')
    con_doms = set(cc[cc['tipo_cold_call'] == 'con_contactos']['Domain'].apply(norm).dropna())
    parts = []
    for fp in glob.glob(f'{OUTPUT_DIR}/division prospectables/TELEFONO/*_TELEFONO.csv'):
        df = pd.read_csv(fp)
        df['_d'] = df['Domain'].apply(norm)
        hits = df[df['_d'].isin(con_doms)].copy()
        if not hits.empty:
            identity = fp.split('/')[-1].replace('_TELEFONO.csv', '')
            hits['IDENTIDAD_ORIGEN'] = identity
            parts.append(hits.drop(columns=['_d']))
    if not parts:
        return pd.DataFrame()
    influ = pd.concat(parts, ignore_index=True)
    # Keep relevant columns
    keep = [c for c in ['IDENTIDAD_ORIGEN','Company','Domain','Country',
                         'First Name','Last Name','Job Title','LinkedIn URL','TOC'] if c in influ.columns]
    return influ[keep].sort_values(['Domain','TOC'] if 'TOC' in influ.columns else ['Domain'])

# ── Build Excel per BDR ───────────────────────────────────────────────────────
BDR_COLORS = {
    'FEDERICO':  'C6504A',   # red
    'ENMANUEL':  '4472C4',   # blue
    'DIEGO':     '70AD47',   # green
    'MORELLA':   'ED7D31',   # orange
}

summary_rows = []

for bdr in ['FEDERICO', 'ENMANUEL', 'DIEGO', 'MORELLA']:
    out_path = f'{OUT_DIR}/{bdr}_SEMANA.xlsx'
    accent_fill = PatternFill('solid', fgColor=BDR_COLORS[bdr])

    with pd.ExcelWriter(out_path, engine='openpyxl') as writer:

        # ── Hoja 1: Buyers a Llamar ──────────────────────────────────────────
        fp_llamar = f'{OUTPUT_DIR}/llamadas/{bdr}_BUYERS_LLAMAR.csv'
        if os.path.exists(fp_llamar):
            df_ll = pd.read_csv(fp_llamar, dtype={'Teléfono': str})
            df_ll['Teléfono'] = df_ll['Teléfono'].fillna('').str.strip().replace('nan', '')
            # Reorder columns for readability
            cols_order = [c for c in ['IDENTIDAD','Company','Domain','Country',
                                       'First Name','Last Name','Job Title',
                                       'LinkedIn URL','call_language','Teléfono']
                          if c in df_ll.columns]
            df_ll = df_ll[cols_order]
            df_ll.to_excel(writer, sheet_name='Buyers_a_Llamar', index=False)
            ws = writer.sheets['Buyers_a_Llamar']
            write_df_to_sheet(ws, df_ll,
                              title=f'{bdr} — Buyers a Llamar Esta Semana',
                              header_fill=accent_fill)

            n_con_tel  = (df_ll['Teléfono'].astype(str).str.strip() != '').sum()
            n_sin_tel  = len(df_ll) - n_con_tel
            n_esp = (df_ll.get('call_language', pd.Series()) == 'español').sum()
            n_ita = (df_ll.get('call_language', pd.Series()) == 'italiano').sum()
            n_eng = (df_ll.get('call_language', pd.Series()) == 'inglés').sum()
        else:
            df_ll = pd.DataFrame()
            n_con_tel = n_sin_tel = n_esp = n_ita = n_eng = 0

        # ── Hoja 2: Cold Call Hoteles ────────────────────────────────────────
        fp_cc = f'{OUTPUT_DIR}/cold_call/{bdr}_COLD_CALL.csv'
        if os.path.exists(fp_cc):
            df_cc = pd.read_csv(fp_cc)
            # Company-level dedup for the hotel list
            hotel_cols = [c for c in ['IDENTIDAD','Company','Domain','Country','tipo_cold_call']
                          if c in df_cc.columns]
            df_hotels = df_cc[hotel_cols].drop_duplicates('Domain') if 'Domain' in df_cc.columns else df_cc[hotel_cols].drop_duplicates()

            if bdr == 'DIEGO':
                # Sort: con_contactos first, then sin_contactos
                type_order = {'con_contactos': 0, 'sin_contactos': 1}
                df_hotels['_sort'] = df_hotels['tipo_cold_call'].map(type_order).fillna(2)
                df_hotels = df_hotels.sort_values('_sort').drop(columns=['_sort'])
                # Add readable label
                df_hotels['tipo_cold_call'] = df_hotels['tipo_cold_call'].map({
                    'con_contactos': 'Con influencer (contactar)',
                    'sin_contactos': 'Sin contactos (puerta fría)',
                })

            df_hotels.to_excel(writer, sheet_name='Cold_Call_Hoteles', index=False)
            ws = writer.sheets['Cold_Call_Hoteles']
            write_df_to_sheet(ws, df_hotels,
                              title=f'{bdr} — Cold Call Hoteles',
                              header_fill=accent_fill)

            n_con_influ = (df_hotels.get('tipo_cold_call', pd.Series()).str.contains('influ', case=False, na=False)).sum() if 'tipo_cold_call' in df_hotels.columns else 0
            n_sin_cont  = len(df_hotels) - n_con_influ if bdr == 'DIEGO' else len(df_hotels)
        else:
            df_hotels = pd.DataFrame()
            n_con_influ = n_sin_cont = 0
            n_sin_cont = len(df_hotels) if not df_hotels.empty else 0

        # ── Hoja 3 (Diego): Influencers con contacto ─────────────────────────
        if bdr == 'DIEGO':
            df_influ = get_diego_influencers()
            if not df_influ.empty:
                df_influ.to_excel(writer, sheet_name='Influencers_Con_Contacto', index=False)
                ws = writer.sheets['Influencers_Con_Contacto']
                write_df_to_sheet(ws, df_influ,
                                  title='Diego — Contactos Influencer de Hoteles Con Influ',
                                  header_fill=GREEN_FILL)

        # Save summary row
        summary_rows.append({
            'BDR':                bdr.capitalize(),
            'Buyers a llamar':    len(df_ll),
            'Con teléfono':       n_con_tel,
            'Sin teléfono (scraper)': n_sin_tel,
            'Idioma buyers':      f'{n_esp} esp / {n_ita} ita / {n_eng} eng',
            'Hoteles cold call':  len(df_hotels) if not df_hotels.empty else 0,
            'Con influ (contactar)': n_con_influ,
            'Sin contactos (puerta fría)': n_sin_cont if bdr == 'DIEGO' else len(df_hotels) if not df_hotels.empty else 0,
        })

    print(f"  {bdr}: {out_path}")

# ── RESUMEN_SEMANA.xlsx ───────────────────────────────────────────────────────
resumen_path = f'{ENTREGABLE}/RESUMEN_SEMANA.xlsx'
df_res = pd.DataFrame(summary_rows)

# Totals row
totals = {
    'BDR': 'TOTAL',
    'Buyers a llamar': df_res['Buyers a llamar'].sum(),
    'Con teléfono': df_res['Con teléfono'].sum(),
    'Sin teléfono (scraper)': df_res['Sin teléfono (scraper)'].sum(),
    'Idioma buyers': '',
    'Hoteles cold call': df_res['Hoteles cold call'].sum(),
    'Con influ (contactar)': df_res['Con influ (contactar)'].sum(),
    'Sin contactos (puerta fría)': df_res['Sin contactos (puerta fría)'].sum(),
}
df_res_full = pd.concat([df_res, pd.DataFrame([totals])], ignore_index=True)

with pd.ExcelWriter(resumen_path, engine='openpyxl') as writer:
    df_res_full.to_excel(writer, sheet_name='Resumen', index=False)
    ws = writer.sheets['Resumen']

# Post-process resumen styling
wb = load_workbook(resumen_path)
ws = wb['Resumen']
ncols = len(df_res_full.columns)

# Title
ws.insert_rows(1)
ws['A1'] = 'Resumen Semana — Llamadas y Cold Call'
ws['A1'].font = Font(name='Calibri', bold=True, size=14, color='1F3864')
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)

# Header row (now row 2)
style_header_row(ws, 2, ncols, fill=HEADER_FILL)
for col in range(1, ncols + 1):
    ws.row_dimensions[2].height = 32

# Data rows
ndata = len(df_res_full)
for r in range(3, 3 + ndata - 1):  # skip totals row
    fill = ALT_FILL if (r - 3) % 2 == 0 else PatternFill()
    for col in range(1, ncols + 1):
        cell = ws.cell(r, col)
        cell.fill = fill
        cell.font = NORMAL_FONT
        cell.alignment = Alignment(vertical='center')
        cell.border = THIN_BORDER

# Totals row (last row) — bold accent
total_row = 3 + ndata - 1
for col in range(1, ncols + 1):
    cell = ws.cell(total_row, col)
    cell.fill = HEADER_FILL
    cell.font = WHITE_FONT
    cell.alignment = Alignment(horizontal='center', vertical='center')
    cell.border = THIN_BORDER

# Column widths
col_widths = [12, 16, 14, 22, 22, 18, 20, 26]
for i, w in enumerate(col_widths[:ncols], 1):
    ws.column_dimensions[get_column_letter(i)].width = w

ws.row_dimensions[1].height = 28
ws.freeze_panes = 'A3'

wb.save(resumen_path)
print(f'\nRESUMEN_SEMANA.xlsx guardado en {resumen_path}')
print()
print(df_res_full.to_string(index=False))
