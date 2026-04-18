"""
Selecciona las 15 mejores empresas para campaña de mail esta semana por identidad.
Criterio: top 15 por n_contactos (mayor alcance). Si hay menos de 15, tomar todas.

Outputs por identidad en ENTREGABLE/3_CAMPAÑA_MAIL_AHORA/:
  {IDENTITY}_CAMPAÑA_SEMANA.csv          → resumen de empresas (1 fila/empresa)
  {IDENTITY}_CAMPAÑA_SEMANA_CONTACTOS.csv → contactos completos de esas empresas
"""
import pandas as pd, re, glob, os

def norm(url):
    if not url or str(url).strip() in ('', '#REF!', 'N/A', 'nan', '-'): return None
    u = str(url).strip().lower()
    u = re.sub(r'^https?://', '', u)
    u = re.sub(r'^www\.', '', u)
    return u.split('/')[0].split('?')[0].rstrip('.')

OUTPUT    = '/Users/pri/Desktop/AFFILIRED/output'
ENTREGABLE= '/Users/pri/Desktop/AFFILIRED/ENTREGABLE'
BASES     = '/Users/pri/Desktop/AFFILIRED/bases originales'

ORDER = ['FEDE','FACU','CARLOS','ENMA','LIZ','RODRIGO','ENRIQUE','DIEGO','SERENA','PACO','MORELLA']
N = 15

# ── 1. Build domain → country lookup ──────────────────────────────────────────
domain_country = {}
for f in glob.glob(f'{BASES}/*.csv'):
    df = pd.read_csv(f, low_memory=False)
    if 'Country' in df.columns and 'Domain' in df.columns:
        for _, row in df.iterrows():
            d = norm(str(row.get('Domain', '')))
            c = str(row.get('Country', '')).strip()
            if d and c and c.lower() != 'nan':
                domain_country[d] = c

# ── 2. Process each identity ───────────────────────────────────────────────────
os.makedirs(f'{ENTREGABLE}/3_CAMPAÑA_MAIL_AHORA', exist_ok=True)

summary = []

for identity in ORDER:
    fp = f'{OUTPUT}/campaña_ahora/{identity}_CAMPAÑA_AHORA.csv'
    if not os.path.exists(fp):
        print(f'{identity}: archivo no encontrado, saltando')
        continue

    df = pd.read_csv(fp, low_memory=False)
    df['_d'] = df['Domain'].apply(norm)
    df['TOC'] = df['TOC'].replace('REF', 'REFERIDOR')

    # Group by company domain
    def toc_count(toc_values, *labels):
        return sum(1 for t in toc_values if t in labels)

    companies = df.groupby('_d').agg(
        Company      =('Company', 'first'),
        n_contactos  =('_d', 'count'),
        Buyers       =('TOC', lambda x: toc_count(x, 'BUYER')),
        Influencers  =('TOC', lambda x: toc_count(x, 'INFLUENCER')),
        Referidores  =('TOC', lambda x: toc_count(x, 'REFERIDOR')),
        Low_Quality  =('TOC', lambda x: toc_count(x, 'LOW QUALITY')),
    ).reset_index().rename(columns={'_d': 'Domain'})

    companies['Country'] = companies['Domain'].map(domain_country)
    companies = companies.sort_values('n_contactos', ascending=False)

    top = companies.head(N)

    # File 1: company summary
    cols_out = ['Company', 'Domain', 'Country', 'n_contactos', 'Buyers', 'Influencers', 'Referidores', 'Low_Quality']
    top[cols_out].to_csv(f'{ENTREGABLE}/3_CAMPAÑA_MAIL_AHORA/{identity}_CAMPAÑA_SEMANA.csv', index=False)

    # File 2: full contacts
    top_domains = set(top['Domain'])
    contacts_out = df[df['_d'].isin(top_domains)].drop(columns=['_d'])
    contacts_out.to_csv(f'{ENTREGABLE}/3_CAMPAÑA_MAIL_AHORA/{identity}_CAMPAÑA_SEMANA_CONTACTOS.csv', index=False)

    n_countries = top['Country'].nunique()
    print(f'{identity:10s}: {len(top):2d} empresas | {len(contacts_out):4d} contactos | {n_countries} países | top: {top.iloc[0]["Company"]} ({top.iloc[0]["n_contactos"]} ctc)')
    summary.append({'Identidad': identity, 'Empresas': len(top), 'Contactos': len(contacts_out), 'Países': n_countries})

print()
df_sum = pd.DataFrame(summary)
print(df_sum.to_string(index=False))
print(f'\nTotal contactos campaña semana: {df_sum["Contactos"].sum()}')
print(f'Archivos guardados en ENTREGABLE/3_CAMPAÑA_MAIL_AHORA/')
