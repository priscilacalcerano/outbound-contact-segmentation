"""
Distribución completa de BBDDs Affilired.

Reglas:
  1. División por región (MÁXIMA, no se rompe)
  2. Equitativa dentro de cada sub-región (por nº de contactos disponibles)
  3. Empresas con reunión pactada → excluidas de todo
  4. Contactos que respondieron en campaña → excluidos (pero su empresa sí se asigna)
  5. Empresas ya en campaña (sin respuesta) en nuestra BBDD → pre-asignadas a su identidad

Salida: ~/Desktop/AFFILIRED/output/<IDENTIDAD>.csv
"""

import os, re
import pandas as pd

BASE       = os.path.expanduser("~/Desktop/AFFILIRED")
BASES_DIR  = os.path.join(BASE, "bases originales")
CAMP_DIR   = os.path.join(BASE, "exclusion en campana")
OUTPUT_DIR = os.path.join(BASE, "output")
REUNIONES  = os.path.join(BASE, "exclusion por reunion pactada", "Reuniones Affilired.csv")

os.makedirs(OUTPUT_DIR, exist_ok=True)

# ── helpers ──────────────────────────────────────────────────────────────────

def norm_domain(d):
    if pd.isna(d) or str(d).strip() == "": return None
    d = str(d).strip().lower()
    d = re.sub(r'^https?://', '', d)
    d = re.sub(r'^www\.', '', d)
    return d.rstrip('/')

def classify_sp_pg_country(country):
    """
    Clasifica una empresa de SP_PG por su campo Country (nivel empresa).
    Usa el Country de SP_PG.csv — fuente única de verdad por empresa.
    """
    if pd.isna(country): return "Other"
    s = str(country).strip()
    if s in ("Spain Balearic Islands", "Spain Canary Islands", "Canarian Islands Spain"):
        return "Islas"
    if s == "Portugal":
        return "Portugal"
    if s in ("Spain", "Andorra"):
        return "Spain"
    return "Other"

def greedy_assign(companies_df, identities, contact_col='_n_contacts'):
    """
    Bin-packing greedy: ordena empresas de mayor a menor contactos
    y asigna cada una a la identidad con menos contactos acumulados.
    Devuelve dict {domain: identidad}.
    """
    sorted_co = companies_df.sort_values(contact_col, ascending=False)
    totals = {ident: 0 for ident in identities}
    assignment = {}
    for _, row in sorted_co.iterrows():
        target = min(totals, key=totals.get)
        assignment[row['_domain_norm']] = target
        totals[target] += row[contact_col]
    return assignment, totals

# ── cargar exclusiones ────────────────────────────────────────────────────────

print("Cargando exclusiones…")

# 1. Reuniones pactadas → excluir empresa completa
reuniones_df = pd.read_csv(REUNIONES)
excl_reuniones = set(reuniones_df['company_web'].apply(norm_domain).dropna())
print(f"  Reuniones pactadas: {len(excl_reuniones)} dominios excluidos")

# 2. Contactos que respondieron en campaña → excluir contacto (no empresa)
# Cargamos EXCLUSION_TEMPORAL si ya existe, o lo regeneramos inline
excl_temporal_path = os.path.join(OUTPUT_DIR, "EXCLUSION_TEMPORAL.csv")
if os.path.exists(excl_temporal_path):
    excl_temp_df = pd.read_csv(excl_temporal_path)
    excl_temp_df['_dn'] = excl_temp_df['Domain'].apply(norm_domain)
    # Identificador único por contacto: LinkedIn profile URL o Domain+nombre
    if 'LinkedIn profile URL' in excl_temp_df.columns:
        excl_replied_contacts = set(excl_temp_df['LinkedIn profile URL'].dropna())
    else:
        excl_replied_contacts = set()
    print(f"  Replied contacts a excluir: {len(excl_temp_df)}")
else:
    excl_replied_contacts = set()
    print("  EXCLUSION_TEMPORAL.csv no encontrado, se omite")

# ── cargar reservadas (pre-asignaciones por campaña activa) ──────────────────

print("\nCargando empresas reservadas por identidad…")

# Mapa identidad → bases de contactos + sub-región permitida
# Se usa para validar que el dominio campaña pertenece a la región correcta
# (ya fue validado en el script anterior, pero re-validamos para consistencia)

def extract_identity_from_filename(f):
    m = re.match(r'^([A-Z]+)_', os.path.basename(f).upper())
    return m.group(1) if m else None

# Dominios reservados por identidad (de campaña activa, sin respuesta, en BBDD)
reserved = {}   # {identidad: set(domains)}

reserved_files = [f for f in os.listdir(OUTPUT_DIR) if f.startswith("RESERVADAS_") and f.endswith(".csv")]
for rf in reserved_files:
    identity = rf.replace("RESERVADAS_", "").replace(".csv", "")
    df = pd.read_csv(os.path.join(OUTPUT_DIR, rf))
    df['_dn'] = df['Domain'].apply(norm_domain)
    reserved[identity] = set(df['_dn'].dropna())
    print(f"  {identity}: {len(reserved[identity])} dominios pre-asignados")

# ── cargar bases de contactos ─────────────────────────────────────────────────

print("\nCargando bases de contactos limpias…")

emea_ct    = pd.read_csv(os.path.join(BASES_DIR, "CONTACTOS_EMEA_clean.csv"))
americas_ct = pd.read_csv(os.path.join(BASES_DIR, "CONTACTOS_Americas_clean.csv"))
latam_ct   = pd.read_csv(os.path.join(BASES_DIR, "CONTACTOS_LATAM_clean.csv"))
sp_pg_ct   = pd.read_csv(os.path.join(BASES_DIR, "CONTACTOS_SP_PG_clean.csv"))

# Normalizar Domain
for df in [emea_ct, americas_ct, latam_ct, sp_pg_ct]:
    df['_domain_norm'] = df['Domain'].apply(norm_domain)

# Clasificar SP_PG por sub-región usando el Country de la base de EMPRESAS
# (no el Location del contacto individual → evita que la misma empresa caiga en 2 sub-regiones)
sp_co = pd.read_csv(os.path.join(BASES_DIR, "SP_PG.csv"))
sp_co['_domain_norm'] = sp_co['Domain'].apply(norm_domain)
sp_co['_sub'] = sp_co['Country'].apply(classify_sp_pg_country)
domain_to_sub = sp_co.set_index('_domain_norm')['_sub'].to_dict()

sp_pg_ct['_sub'] = sp_pg_ct['_domain_norm'].map(domain_to_sub).fillna('Other')

# Añadir origen a LATAM y Americas para trazabilidad
latam_ct['_source_region']   = 'LATAM'
americas_ct['_source_region'] = 'Americas'

# ── aplicar exclusión de reuniones pactadas ───────────────────────────────────

def exclude_reuniones(df):
    before = len(df)
    df = df[~df['_domain_norm'].isin(excl_reuniones)].copy()
    after = len(df)
    return df, before - after

emea_ct,     n1 = exclude_reuniones(emea_ct)
americas_ct, n2 = exclude_reuniones(americas_ct)
latam_ct,    n3 = exclude_reuniones(latam_ct)
sp_pg_ct,    n4 = exclude_reuniones(sp_pg_ct)
print(f"\nExcluidos por reunión pactada: EMEA={n1}, Americas={n2}, LATAM={n3}, SP_PG={n4}")

# ── aplicar exclusión de contactos que respondieron ──────────────────────────

if excl_replied_contacts and 'LinkedIn profile URL' in emea_ct.columns:
    for df in [emea_ct, americas_ct, latam_ct, sp_pg_ct]:
        if 'LinkedIn profile URL' in df.columns:
            df.drop(df[df['LinkedIn profile URL'].isin(excl_replied_contacts)].index, inplace=True)
    print("Contactos replied excluidos de las bases.")

# ── función principal de distribución ────────────────────────────────────────

def distribute_region(contacts_df, identities, region_name, reserved_map=None):
    """
    Distribuye un DataFrame de contactos entre las identidades dadas.
    - reserved_map: {identidad: set(domains)} para pre-asignaciones
    - Agrupa por empresa (domain), hace bin-packing por nº contactos
    - Devuelve dict {domain: identidad}
    """
    if reserved_map is None:
        reserved_map = {}

    # Calcular contactos por empresa
    co_stats = (
        contacts_df.groupby('_domain_norm')
        .size()
        .reset_index(name='_n_contacts')
    )

    # Separar pre-asignadas
    pre_assigned = {}
    pre_totals   = {i: 0 for i in identities}
    free_domains = []

    for _, row in co_stats.iterrows():
        dom = row['_domain_norm']
        owner = None
        for ident in identities:
            if dom in reserved_map.get(ident, set()):
                owner = ident
                break
        if owner:
            pre_assigned[dom] = owner
            pre_totals[owner] += row['_n_contacts']
        else:
            free_domains.append(row)

    free_df = pd.DataFrame(free_domains)

    # Greedy bin-packing sobre las libres, arrancando desde los totales pre-asignados
    totals = pre_totals.copy()
    assignment = pre_assigned.copy()

    if len(free_df):
        free_sorted = free_df.sort_values('_n_contacts', ascending=False)
        for _, row in free_sorted.iterrows():
            target = min(totals, key=totals.get)
            assignment[row['_domain_norm']] = target
            totals[target] += row['_n_contacts']

    # Resumen
    print(f"\n  [{region_name}] Empresas distribuidas: {len(assignment)}")
    print(f"  Pre-asignadas: {len(pre_assigned)} | Libres: {len(free_df)}")
    for ident in identities:
        n_co = sum(1 for v in assignment.values() if v == ident)
        print(f"    {ident}: {n_co} empresas, {totals[ident]} contactos")

    return assignment

# ── DISTRIBUCIÓN ──────────────────────────────────────────────────────────────

print("\n" + "="*60)
print("DISTRIBUYENDO…")
print("="*60)

# --- LATAM + Americas (Liz, Rodrigo, Enma, Fede, Facu) ---
latam_amer = pd.concat([latam_ct, americas_ct], ignore_index=True)
# Si el mismo domain aparece en ambas, mantener todas las filas (son contactos distintos)

latam_amer_identities = ['LIZ', 'RODRIGO', 'ENMA', 'FEDE', 'FACU']
reserved_latam_amer = {i: reserved.get(i, set()) for i in latam_amer_identities}

assign_latam_amer = distribute_region(
    latam_amer, latam_amer_identities,
    "LATAM+Americas", reserved_latam_amer
)

# --- EMEA (Enrique, Serena, Paco) ---
emea_identities = ['ENRIQUE', 'SERENA', 'PACO']
reserved_emea = {i: reserved.get(i, set()) for i in emea_identities}

assign_emea = distribute_region(
    emea_ct, emea_identities,
    "EMEA", reserved_emea
)

# --- SP_PG: Spain mainland (Carlos, Morella) ---
spain_ct = sp_pg_ct[sp_pg_ct['_sub'] == 'Spain'].copy()
reserved_spain = {i: reserved.get(i, set()) for i in ['CARLOS', 'MORELLA']}
assign_spain = distribute_region(
    spain_ct, ['CARLOS', 'MORELLA'],
    "SP - Spain mainland", reserved_spain
)

# --- SP_PG: Portugal (Paco, Morella) ---
portugal_ct = sp_pg_ct[sp_pg_ct['_sub'] == 'Portugal'].copy()
reserved_portugal = {i: reserved.get(i, set()) for i in ['PACO', 'MORELLA']}
assign_portugal = distribute_region(
    portugal_ct, ['PACO', 'MORELLA'],
    "PG - Portugal", reserved_portugal
)

# --- SP_PG: Islas (Serena, Morella) ---
islas_ct = sp_pg_ct[sp_pg_ct['_sub'] == 'Islas'].copy()
reserved_islas = {i: reserved.get(i, set()) for i in ['SERENA', 'MORELLA']}
assign_islas = distribute_region(
    islas_ct, ['SERENA', 'MORELLA'],
    "Islas (Baleares + Canarias)", reserved_islas
)

# --- SP_PG: Other → asignar a Morella (catch-all de SP_PG) ---
other_ct = sp_pg_ct[sp_pg_ct['_sub'] == 'Other'].copy()
if len(other_ct):
    print(f"\n  [SP_PG Other] {len(other_ct)} contactos sin sub-región clara → asignados a MORELLA")
    assign_other = {d: 'MORELLA' for d in other_ct['_domain_norm'].dropna().unique()}
else:
    assign_other = {}

# ── combinar asignaciones por identidad ──────────────────────────────────────

# Unificar todos los assignment maps con su DataFrame de origen
region_pools = [
    (latam_amer,   assign_latam_amer),
    (emea_ct,      assign_emea),
    (spain_ct,     assign_spain),
    (portugal_ct,  assign_portugal),
    (islas_ct,     assign_islas),
    (other_ct,     assign_other),
]

all_identities = ['LIZ', 'RODRIGO', 'ENMA', 'FEDE', 'FACU',
                  'ENRIQUE', 'SERENA', 'PACO', 'CARLOS', 'MORELLA']

output_frames = {i: [] for i in all_identities}

for contacts_df, assignment in region_pools:
    if len(contacts_df) == 0:
        continue
    contacts_df = contacts_df.copy()
    contacts_df['_identidad'] = contacts_df['_domain_norm'].map(assignment)
    for ident in all_identities:
        chunk = contacts_df[contacts_df['_identidad'] == ident].copy()
        if len(chunk):
            output_frames[ident].append(chunk)

# ── guardar CSVs finales ──────────────────────────────────────────────────────

# Columnas internas a eliminar antes de guardar
internal_cols = ['_domain_norm', '_sub', '_source_region', '_identidad', '_n_contacts']

print("\n" + "="*60)
print("GUARDANDO OUTPUTS…")
print("="*60)

total_contacts = 0
for ident in all_identities:
    frames = output_frames[ident]
    if not frames:
        print(f"  {ident}: 0 contactos (sin datos)")
        continue
    df_out = pd.concat(frames, ignore_index=True)
    df_out = df_out.drop(columns=[c for c in internal_cols if c in df_out.columns])
    # Eliminar duplicados de contacto (mismo LinkedIn URL) si los hubiera
    if 'LinkedIn URL' in df_out.columns:
        df_out = df_out.drop_duplicates(subset=['LinkedIn URL'])
    n_co = df_out['Domain'].nunique() if 'Domain' in df_out.columns else '?'
    out_path = os.path.join(OUTPUT_DIR, f"{ident}.csv")
    df_out.to_csv(out_path, index=False)
    print(f"  ✓ {ident}.csv → {len(df_out)} contactos, {n_co} empresas")
    total_contacts += len(df_out)

print(f"\nTotal contactos distribuidos: {total_contacts}")

# ── resumen de balance ────────────────────────────────────────────────────────

print("\n" + "="*60)
print("RESUMEN DE BALANCE")
print("="*60)

groups = {
    "LATAM+Americas (÷5)": ['LIZ', 'RODRIGO', 'ENMA', 'FEDE', 'FACU'],
    "EMEA (÷3)":           ['ENRIQUE', 'SERENA', 'PACO'],
    "SP (÷2)":             ['CARLOS', 'MORELLA'],
}

for group_name, members in groups.items():
    print(f"\n  {group_name}")
    for ident in members:
        frames = output_frames[ident]
        if frames:
            df = pd.concat(frames)
            n_co  = df['_domain_norm'].nunique() if '_domain_norm' in df.columns else df['Domain'].nunique()
            n_ctc = len(df)
        else:
            n_co, n_ctc = 0, 0
        print(f"    {ident:<12} {n_co:>4} empresas  {n_ctc:>5} contactos")
