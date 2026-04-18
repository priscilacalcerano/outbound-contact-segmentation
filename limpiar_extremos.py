"""
Limpieza de empresas extremas en listas de campaña semana.
Aplica caps y priorización por Job Title:
  - BUYER:     máx 4, prioridad VP/EVP/Chief > Director > Manager de Sales/Mktg/Revenue
  - INFLUENCER:máx 6, prioridad GM/C-level > Director (otras áreas) > VP/Head
  - REFERIDOR: máx 6, prioridad Sales/Marketing/Revenue/Reservations > resto (excl. juniors)

Input:  ENTREGABLE/3_CAMPAÑA_MAIL_AHORA/{IDENTITY}_CAMPAÑA_SEMANA_CONTACTOS.csv
Output: mismo path, sobreescribe (guarda backup _ORIGINAL si no existe)
"""
import pandas as pd, re, os

ENTREGABLE = '/Users/pri/Desktop/AFFILIRED/ENTREGABLE/3_CAMPAÑA_MAIL_AHORA'

# Umbral para considerar una empresa "extrema" (cualquiera de los tres)
CAP_BUYER  = 4
CAP_INFLU  = 6
CAP_REF    = 6
THRESH_BUYER = 10
THRESH_INFLU = 15
THRESH_REF   = 15

# ── Scoring helpers ───────────────────────────────────────────────────────────
def t(title):
    return str(title).lower() if title and str(title) not in ('nan','') else ''

# BUYER: sales / marketing / revenue hierarchy
def buyer_score(title):
    s = t(title)
    top_kw   = ['vp ','vice president','evp','svp','chief commercial','chief marketing',
                'chief revenue','chief sales','executive director']
    dir_kw   = ['director of sales','director of marketing','director of revenue',
                'director, sales','director, marketing','director sales','director marketing',
                'global sales director','regional director of sales','area director of sales',
                'area director of marketing','corporate director']
    mgr_kw   = ['revenue manager','marketing manager','sales manager','marketing director',
                'national sales','group sales','senior sales','area sales','senior catering sales',
                'distribution','e-commerce','ecommerce','digital marketing','crm']
    if any(k in s for k in top_kw):   return 3
    if any(k in s for k in dir_kw):   return 2
    if any(k in s for k in mgr_kw):   return 1
    return 0

# INFLUENCER: general management / c-level, then directors of other areas
def influ_score(title):
    s = t(title)
    excl_sales = ['sales','marketing','revenue','commercial']
    gm_kw  = ['general manager','chief executive','chief operating','chief financial',
              'chief people','chief hr','ceo','coo','cfo','cmo','president','owner','managing director']
    dir_kw = ['director']
    vp_kw  = ['vice president','vp ','head of','senior vice','svp','evp']
    mgr_kw = ['manager','supervisor','lead']
    if any(k in s for k in gm_kw):    return 3
    if any(k in s for k in dir_kw) and not any(k in s for k in excl_sales): return 2
    if any(k in s for k in vp_kw):    return 1
    if any(k in s for k in mgr_kw):   return 0
    return -1  # coordinator, admin, etc — lowest

# REFERIDOR: máx 6, prioridad Sales/Marketing/Revenue/Reservations, excluir juniors
EXCL_REF = ['junior','trainee','intern','apprentice','graduate','entry level','entry-level']
REF_PRIO_KW = ['sales','marketing','revenue','reservations','reservation','booking',
               'conference','events','event','distribution','ecommerce','e-commerce','crm']

def ref_score(title):
    s = t(title)
    if any(k in s for k in EXCL_REF): return -1  # exclude
    if any(k in s for k in REF_PRIO_KW): return 1  # priority
    return 0  # keep but lower priority

# ── Process each identity ─────────────────────────────────────────────────────
identities = ['FEDE','FACU','CARLOS','ENMA','LIZ','RODRIGO','ENRIQUE','DIEGO','SERENA','PACO','MORELLA']

total_removed = 0

for identity in identities:
    fp = f'{ENTREGABLE}/{identity}_CAMPAÑA_SEMANA_CONTACTOS.csv'
    if not os.path.exists(fp):
        continue

    df = pd.read_csv(fp, low_memory=False)
    df['TOC'] = df['TOC'].replace('REF', 'REFERIDOR')

    # Identify extreme companies
    def norm(url):
        if not url or str(url).strip() in ('', '#REF!', 'N/A', 'nan', '-'): return None
        u = str(url).strip().lower()
        u = re.sub(r'^https?://', '', u)
        u = re.sub(r'^www\.', '', u)
        return u.split('/')[0].split('?')[0].rstrip('.')

    df['_d'] = df['Domain'].apply(norm)
    counts = df.groupby('_d')['TOC'].value_counts().unstack(fill_value=0)
    extreme_domains = set()
    for col, thresh in [('BUYER', THRESH_BUYER), ('INFLUENCER', THRESH_INFLU), ('REFERIDOR', THRESH_REF)]:
        if col in counts.columns:
            extreme_domains |= set(counts[counts[col] >= thresh].index)

    if not extreme_domains:
        continue

    # Split: normal rows stay as-is, extreme rows get filtered
    normal = df[~df['_d'].isin(extreme_domains)].copy()
    extreme = df[df['_d'].isin(extreme_domains)].copy()
    before = len(extreme)

    filtered_parts = []
    for domain, grp in extreme.groupby('_d'):
        parts = []

        # BUYER
        buyers = grp[grp['TOC'] == 'BUYER'].copy()
        if len(buyers) > CAP_BUYER:
            buyers['_score'] = buyers['Job Title'].apply(buyer_score)
            buyers = buyers.sort_values('_score', ascending=False).head(CAP_BUYER)
        parts.append(buyers)

        # INFLUENCER
        influ = grp[grp['TOC'] == 'INFLUENCER'].copy()
        if len(influ) > CAP_INFLU:
            influ['_score'] = influ['Job Title'].apply(influ_score)
            influ = influ.sort_values('_score', ascending=False).head(CAP_INFLU)
        parts.append(influ)

        # REFERIDOR — exclude juniors, cap at 6, prioritize sales/mktg/revenue/reservations
        ref = grp[grp['TOC'] == 'REFERIDOR'].copy()
        ref['_score'] = ref['Job Title'].apply(ref_score)
        ref = ref[ref['_score'] >= 0]  # drop excluded
        if len(ref) > CAP_REF:
            ref = ref.sort_values('_score', ascending=False).head(CAP_REF)
        parts.append(ref)

        # LOW QUALITY — keep as-is (cap already applied upstream)
        lq = grp[grp['TOC'] == 'LOW QUALITY'].copy()
        parts.append(lq)

        filtered_parts.append(pd.concat(parts, ignore_index=True))

    filtered = pd.concat(filtered_parts, ignore_index=True) if filtered_parts else pd.DataFrame()
    after = len(filtered)

    result = pd.concat([normal, filtered], ignore_index=True)
    result = result.drop(columns=[c for c in ['_d','_score'] if c in result.columns])

    # Save backup of original
    backup = fp.replace('_CONTACTOS.csv', '_CONTACTOS_ORIGINAL.csv')
    if not os.path.exists(backup):
        pd.read_csv(fp, low_memory=False).to_csv(backup, index=False)

    result.to_csv(fp, index=False)

    removed = before - after
    total_removed += removed
    print(f'{identity}: {len(extreme_domains)} empresas extremas | {before} → {after} contactos ({removed} eliminados)')

    # Show detail per extreme company
    for domain in sorted(extreme_domains):
        sub = filtered[filtered['_d'] == domain] if '_d' in filtered.columns else \
              result[result['Domain'].apply(norm) == domain]
        toc = sub['TOC'].value_counts().to_dict() if not sub.empty else {}
        company = extreme[extreme['_d'] == domain]['Company'].iloc[0] if domain in extreme['_d'].values else domain
        orig_toc = extreme[extreme['_d'] == domain]['TOC'].value_counts().to_dict()
        print(f'  {company[:45]:45s} | antes: B={orig_toc.get("BUYER",0)} I={orig_toc.get("INFLUENCER",0)} R={orig_toc.get("REFERIDOR",0)} → después: B={toc.get("BUYER",0)} I={toc.get("INFLUENCER",0)} R={toc.get("REFERIDOR",0)}')

print(f'\nTotal contactos eliminados: {total_removed}')
