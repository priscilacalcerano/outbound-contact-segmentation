"""
Genera segunda tanda de contactos para re-prospección en ~3 meses.
Solo para empresas extremas (donde se aplicó cap en la primera tanda).
Toma los siguientes contactos en el ranking después de los de esta semana:
  - BUYER:     siguientes 4 (por buyer_score)
  - INFLUENCER:siguientes 6 (por influ_score)
  - REFERIDOR: siguientes 6 (por ref_score, excluyendo juniors)
Se genera el archivo solo si quedan contactos disponibles.

Output: ENTREGABLE/3_CAMPAÑA_MAIL_AHORA/2_RESERVA_3_MESES/{IDENTITY}_CONTACTOS.csv
"""
import pandas as pd, re, os, glob

def norm(url):
    if not url or str(url).strip() in ('', '#REF!', 'N/A', 'nan', '-'): return None
    u = str(url).strip().lower()
    u = re.sub(r'^https?://', '', u)
    u = re.sub(r'^www\.', '', u)
    return u.split('/')[0].split('?')[0].rstrip('.')

def t(title):
    return str(title).lower() if title and str(title) not in ('nan','') else ''

def buyer_score(title):
    s = t(title)
    if any(k in s for k in ['vp ','vice president','evp','svp','chief commercial','chief marketing',
                              'chief revenue','chief sales','executive director']): return 3
    if any(k in s for k in ['director of sales','director of marketing','director of revenue',
                              'director, sales','director, marketing','director sales','director marketing',
                              'global sales director','regional director of sales','area director of sales',
                              'area director of marketing','corporate director']): return 2
    if any(k in s for k in ['revenue manager','marketing manager','sales manager','marketing director',
                              'national sales','group sales','senior sales','area sales',
                              'digital marketing','crm','e-commerce','ecommerce']): return 1
    return 0

def influ_score(title):
    s = t(title)
    excl = ['sales','marketing','revenue','commercial']
    if any(k in s for k in ['general manager','chief executive','chief operating','chief financial',
                              'chief people','chief hr','ceo','coo','cfo','cmo','president',
                              'owner','managing director']): return 3
    if 'director' in s and not any(k in s for k in excl): return 2
    if any(k in s for k in ['vice president','vp ','head of','senior vice','svp','evp']): return 1
    if any(k in s for k in ['manager','supervisor','lead']): return 0
    return -1

EXCL_REF = ['junior','trainee','intern','apprentice','graduate','entry level','entry-level']
REF_PRIO = ['sales','marketing','revenue','reservations','reservation','booking',
            'conference','events','event','distribution','ecommerce','e-commerce','crm']

def ref_score(title):
    s = t(title)
    if any(k in s for k in EXCL_REF): return -1
    if any(k in s for k in REF_PRIO): return 1
    return 0

CAP = 4   # buyers
CAP_I = 6  # influencers
CAP_R = 6  # referidores

THRESH_BUYER = 10
THRESH_INFLU = 15
THRESH_REF   = 15

OUTPUT   = '/Users/pri/Desktop/AFFILIRED/output/campaña_ahora'
OUT2     = '/Users/pri/Desktop/AFFILIRED/ENTREGABLE/3_CAMPAÑA_MAIL_AHORA/2_RESERVA_3_MESES'
SEMANA1  = '/Users/pri/Desktop/AFFILIRED/ENTREGABLE/3_CAMPAÑA_MAIL_AHORA/1_ESTA_SEMANA'
os.makedirs(OUT2, exist_ok=True)

ORDER = ['FEDE','FACU','CARLOS','ENMA','LIZ','RODRIGO','ENRIQUE','DIEGO','SERENA','PACO','MORELLA']

for identity in ORDER:
    fp_full   = f'{OUTPUT}/{identity}_CAMPAÑA_AHORA.csv'
    fp_semana = f'{SEMANA1}/{identity}_CONTACTOS.csv'
    if not os.path.exists(fp_full) or not os.path.exists(fp_semana): continue

    full   = pd.read_csv(fp_full, low_memory=False)
    semana = pd.read_csv(fp_semana, low_memory=False)
    full['TOC']   = full['TOC'].replace('REF','REFERIDOR')
    semana['TOC'] = semana['TOC'].replace('REF','REFERIDOR')
    full['_d']   = full['Domain'].apply(norm)
    semana['_d'] = semana['Domain'].apply(norm)

    # Find extreme domains (same logic as limpiar_extremos.py)
    counts = full.groupby('_d')['TOC'].value_counts().unstack(fill_value=0)
    extreme_domains = set()
    for col, thresh in [('BUYER', THRESH_BUYER), ('INFLUENCER', THRESH_INFLU), ('REFERIDOR', THRESH_REF)]:
        if col in counts.columns:
            extreme_domains |= set(counts[counts[col] >= thresh].index)

    if not extreme_domains: continue

    # For each extreme domain: find contacts NOT in semana1 → rank → take next CAP
    reserva_parts = []
    for domain in extreme_domains:
        full_d   = full[full['_d'] == domain].copy()
        semana_d = semana[semana['_d'] == domain].copy()

        # Identify already-used contacts by LinkedIn URL (fallback: name+company)
        used_li = set(semana_d['LinkedIn URL'].dropna().str.strip().str.lower())

        def not_used(row):
            li = str(row.get('LinkedIn URL','')).strip().lower()
            if li and li != 'nan': return li not in used_li
            return True  # can't dedup, include

        remaining = full_d[full_d.apply(not_used, axis=1)].copy()
        if remaining.empty: continue

        parts = []
        for toc, score_fn, cap in [('BUYER', buyer_score, CAP),
                                    ('INFLUENCER', influ_score, CAP_I),
                                    ('REFERIDOR', ref_score, CAP_R)]:
            pool = remaining[remaining['TOC'] == toc].copy()
            pool['_score'] = pool['Job Title'].apply(score_fn)
            pool = pool[pool['_score'] >= 0].sort_values('_score', ascending=False).head(cap)
            if not pool.empty:
                parts.append(pool)

        if parts:
            reserva_parts.append(pd.concat(parts, ignore_index=True))

    if not reserva_parts: continue

    reserva = pd.concat(reserva_parts, ignore_index=True)
    reserva = reserva.drop(columns=[c for c in ['_d','_score'] if c in reserva.columns])
    reserva.to_csv(f'{OUT2}/{identity}_CONTACTOS.csv', index=False)

    toc_dist = reserva['TOC'].value_counts().to_dict()
    n_emp = reserva['Domain'].apply(norm).nunique()
    print(f'{identity:10s}: {n_emp} empresas | {len(reserva):4d} contactos | B={toc_dist.get("BUYER",0)} I={toc_dist.get("INFLUENCER",0)} R={toc_dist.get("REFERIDOR",0)}')

print(f'\nGuardado en 2_RESERVA_3_MESES/')
