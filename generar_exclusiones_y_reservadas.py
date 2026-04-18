"""
Genera:
1. EXCLUSION_TEMPORAL.csv  → todos los contactos con "Message Replied" en cualquier archivo de campaña
2. RESERVADAS_<IDENTIDAD>.csv → contactos de las BBDDs limpias cuya empresa
   (por Domain) aparece en campaña para esa identidad, pero que NO respondieron

Uso:
    python3 generar_exclusiones_y_reservadas.py
"""

import os
import re
import pandas as pd

BASE = os.path.expanduser("~/Desktop/AFFILIRED")
CAMPAIGN_DIR = os.path.join(BASE, "exclusion en campana")
BASES_DIR = os.path.join(BASE, "bases originales")
OUTPUT_DIR = os.path.join(BASE, "output")

os.makedirs(OUTPUT_DIR, exist_ok=True)

# ---------------------------------------------------------------------------
# Cargar bases de contactos limpias
# ---------------------------------------------------------------------------
print("Cargando bases de contactos...")
emea    = pd.read_csv(os.path.join(BASES_DIR, "CONTACTOS_EMEA_clean.csv"))
americas = pd.read_csv(os.path.join(BASES_DIR, "CONTACTOS_Americas_clean.csv"))
latam   = pd.read_csv(os.path.join(BASES_DIR, "CONTACTOS_LATAM_clean.csv"))
sp_pg   = pd.read_csv(os.path.join(BASES_DIR, "CONTACTOS_SP_PG_clean.csv"))

def normalize_domain(d):
    if pd.isna(d) or str(d).strip() == "":
        return None
    d = str(d).strip().lower()
    d = re.sub(r'^https?://', '', d)
    d = re.sub(r'^www\.', '', d)
    d = d.rstrip('/')
    return d

for df in [emea, americas, latam, sp_pg]:
    df['_domain_norm'] = df['Domain'].apply(normalize_domain)

# Helpers para filtrar SP/PG por subregión
def is_spain_mainland(loc):
    if pd.isna(loc): return False
    loc = str(loc)
    return ("Spain" in loc or "Spain, Spain" in loc) and \
           "Balearic" not in loc and "Canary" not in loc and "Canarian" not in loc

def is_islas(loc):
    if pd.isna(loc): return False
    loc = str(loc)
    return "Balearic" in loc or "Canary" in loc or "Canarian" in loc

def is_portugal(loc):
    if pd.isna(loc): return False
    return "Portugal" in str(loc) or "Madeira" in str(loc)

# Subsets de SP_PG
sp_pg_spain   = sp_pg[sp_pg['Location'].apply(is_spain_mainland)].copy()
sp_pg_islas   = sp_pg[sp_pg['Location'].apply(is_islas)].copy()
sp_pg_portugal = sp_pg[sp_pg['Location'].apply(is_portugal)].copy()

# Mapa identidad → base(s) de contactos permitidas
# Cada entrada: list of DataFrames ya filtrados
IDENTITY_BASES = {
    "LIZ":     [latam, americas],
    "ROY":     [latam, americas],
    "ENMA":    [latam, americas],
    "FEDE":    [latam, americas],
    "FACU":    [latam, americas],
    "CARLOS":  [sp_pg_spain],
    "ENRIQUE": [emea],
    "SERENA":  [emea, sp_pg_islas],
    "PACO":    [emea, sp_pg_portugal],
}

# Regex para extraer identidad del nombre de archivo
# Ej: "CARLOS_-SP___CAMPAIGN.csv" → "CARLOS"
def extract_identity(filename):
    m = re.match(r'^([A-Z]+)_', os.path.basename(filename).upper())
    return m.group(1) if m else None

# ---------------------------------------------------------------------------
# Procesar archivos de campaña
# ---------------------------------------------------------------------------
print("Procesando archivos de campaña...\n")

all_replied = []
reservadas_por_identidad = {}

campaign_files = [
    os.path.join(CAMPAIGN_DIR, f)
    for f in sorted(os.listdir(CAMPAIGN_DIR))
    if f.endswith(".csv")
]

for path in campaign_files:
    identity = extract_identity(path)
    if identity not in IDENTITY_BASES:
        print(f"  [SKIP] {os.path.basename(path)} — identidad '{identity}' no reconocida")
        continue

    df = pd.read_csv(path)
    df.columns = df.columns.str.lstrip('\ufeff')  # quitar BOM si hay

    if 'Campaign engagement status' not in df.columns:
        print(f"  [WARN] {os.path.basename(path)} — sin columna 'Campaign engagement status'")
        continue
    if 'Domain' not in df.columns:
        print(f"  [WARN] {os.path.basename(path)} — sin columna 'Domain'")
        continue

    df['_domain_norm'] = df['Domain'].apply(normalize_domain)

    replied_mask = df['Campaign engagement status'].apply(
        lambda x: 'message replied' in str(x).lower() if pd.notna(x) else False
    )
    not_replied_mask = ~replied_mask

    replied_df    = df[replied_mask].copy()
    not_replied_df = df[not_replied_mask].copy()

    replied_df['_identidad_campana'] = identity
    all_replied.append(replied_df)

    # Dominios en campaña pero sin respuesta → empresas "reservadas" para esta identidad
    reserved_domains = set(
        not_replied_df['_domain_norm'].dropna().unique()
    )

    # Buscar esos dominios en las bases limpias de la región de esta identidad
    bases = IDENTITY_BASES[identity]
    matches = []
    for base_df in bases:
        found = base_df[base_df['_domain_norm'].isin(reserved_domains)].copy()
        if len(found):
            matches.append(found)

    if matches:
        combined = pd.concat(matches, ignore_index=True)
        combined = combined.drop(columns=['_domain_norm'], errors='ignore')
        reservadas_por_identidad[identity] = combined
        print(f"  {identity}: {len(replied_df)} respondieron | "
              f"{len(reserved_domains)} dominios reservados | "
              f"{len(combined)} contactos encontrados en BBDD")
    else:
        print(f"  {identity}: {len(replied_df)} respondieron | "
              f"{len(reserved_domains)} dominios reservados | 0 contactos en BBDD")

# ---------------------------------------------------------------------------
# Guardar EXCLUSION_TEMPORAL.csv
# ---------------------------------------------------------------------------
if all_replied:
    exclusion_df = pd.concat(all_replied, ignore_index=True)
    exclusion_df = exclusion_df.drop(columns=['_domain_norm'], errors='ignore')
    out_excl = os.path.join(OUTPUT_DIR, "EXCLUSION_TEMPORAL.csv")
    exclusion_df.to_csv(out_excl, index=False)
    print(f"\n✓ EXCLUSION_TEMPORAL.csv → {len(exclusion_df)} contactos guardados")
else:
    print("\n⚠ No se encontraron contactos con respuesta.")

# ---------------------------------------------------------------------------
# Guardar RESERVADAS por identidad
# ---------------------------------------------------------------------------
print()
for identity, df_out in reservadas_por_identidad.items():
    fname = f"RESERVADAS_{identity}.csv"
    out_path = os.path.join(OUTPUT_DIR, fname)
    df_out.to_csv(out_path, index=False)
    print(f"✓ {fname} → {len(df_out)} contactos")

print("\nListo.")
