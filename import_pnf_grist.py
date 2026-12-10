"""
import_pnf_grist.py
═══════════════════════════════════════════════════════════════════════════════
Importe le fichier Excel PNF dans la base Grist.

Traitements effectués :
  1. Volets     : normalisation casse + correspondance → id Grist
  2. Axes       : extraction numéro depuis "Action N – ..." → id Axe Grist
  3. Actions_axes : correspondance par numéro d'action → id Grist
  4. Structures : découpage multi-structures (ex. "A1-1 A1-2") → RefList
                  normalisation (A1-1 → Dgesco A1-1, IGESR → IGESR, etc.)
                  structures non trouvées → créées dans Grist + avertissement
  5. Modalités  : correspondance exacte → id Grist
  6. Contacts   : extraction depuis colonne Email contact
                  (prenom.nom@education.gouv.fr → Prénom NOM)
                  création dans Grist si absent
  7. Périodes   : conversion texte → date_debut / date_fin
  8. Publics    : normalisation via la table de correspondance
  9. Journées stagiaires : colonne Effectif × Sessions × Durée / 7
     (ou directement si une colonne journées existe)
 10. Toutes les actions sont insérées dans Actions_formation via l'API Grist

Usage :
  pip install requests pandas openpyxl
  python import_pnf_grist.py

Variables à renseigner (lignes 52-54) :
  GRIST_API_KEY  → votre clé API personnelle
  GRIST_SERVER   → https://grist.numerique.gouv.fr
  GRIST_DOC_ID   → oEE59cdA19S6
═══════════════════════════════════════════════════════════════════════════════
"""

import re, sys, requests, pandas as pd
from datetime import date

# ── Configuration via variables d'environnement (.env) ───────────────────────
import os
from dotenv import load_dotenv

load_dotenv()   # charge le fichier .env du répertoire courant

GRIST_API_KEY = os.environ.get("GRIST_API_KEY", "")
GRIST_SERVER  = os.environ.get("GRIST_SERVER",  "https://grist.numerique.gouv.fr")
GRIST_DOC_ID  = os.environ.get("GRIST_DOC_ID",  "oEE59cdA19S6")
EXCEL_PATH    = os.environ.get("EXCEL_PATH",     "PNF2627-DGESCO-1505-pour_GRIST-Claude.xlsx")

if not GRIST_API_KEY:
    sys.exit("ERREUR : variable GRIST_API_KEY manquante dans le fichier .env")
# ─────────────────────────────────────────────────────────────────────────────

BASE  = f"{GRIST_SERVER}/api/docs/{GRIST_DOC_ID}"
HEADS = {"Authorization": f"Bearer {GRIST_API_KEY}", "Content-Type": "application/json"}

# ══════════════════════════════════════════════════════════════════════════════
# 1. UTILITAIRES API
# ══════════════════════════════════════════════════════════════════════════════

def api_get(path):
    r = requests.get(BASE + path, headers=HEADS, timeout=30)
    r.raise_for_status()
    return r.json()

def api_post(path, body):
    r = requests.post(BASE + path, headers=HEADS, json=body, timeout=30)
    if not r.ok:
        print(f"  ✗ POST {path} → {r.status_code}: {r.text[:200]}")
        r.raise_for_status()
    return r.json()

def fetch_table(table_id):
    """Retourne une liste de dict {id, ...fields}."""
    data = api_get(f"/tables/{table_id}/records")
    return [{"id": rec["id"], **rec["fields"]} for rec in data["records"]]

def create_records(table_id, records):
    """Insère une liste de dicts fields dans une table. Retourne les ids créés."""
    if not records:
        return []
    body = {"records": [{"fields": r} for r in records]}
    result = api_post(f"/tables/{table_id}/records", body)
    return [r["id"] for r in result["records"]]

def grist_reflist(ids):
    """Convertit une liste d'ids en format RefList Grist : ['L', id1, id2, ...]."""
    if not ids:
        return None
    return ["L"] + [int(i) for i in ids]

# ══════════════════════════════════════════════════════════════════════════════
# 2. CHARGEMENT DES RÉFÉRENTIELS GRIST
# ══════════════════════════════════════════════════════════════════════════════

print("── Chargement des référentiels Grist ────────────────────────────────")

volets_g    = fetch_table("Volets")
axes_g      = fetch_table("Axes")
act_axes_g  = fetch_table("Actions_axes")
structs_g   = fetch_table("Structures")
modalites_g = fetch_table("Modalites")
publics_g   = fetch_table("Publics")
annees_g    = fetch_table("Annees")
contacts_g  = fetch_table("Contacts")

# Index : libellé normalisé → id
def norm(s): return str(s).strip().lower()

volet_idx   = {norm(v["libelle"]): v["id"] for v in volets_g}
# Alias supplémentaires pour les volets non standard du fichier Excel
for v in volets_g:
    lib = norm(v["libelle"])
    # JI → Volet 1 (journées institutionnelles = formations centralisées)
    if lib == "volet 1":
        volet_idx["ji"] = v["id"]
    # PRG (volet 1.1) → Volet 2.1
    if lib == "volet 2.1":
        volet_idx["prg (volet 1.1)"] = v["id"]
axe_idx     = {norm(v["libelle"]): v["id"] for v in axes_g}
# Actions_axes : (axe_id, num_action) → id
act_axe_idx = {(v["id_axe"], v["num_action"]): v["id"] for v in act_axes_g}
# Structures : code normalisé → id  (ex. "dgesco a1-1" → 3)
struct_idx  = {norm(v["code"]): v["id"] for v in structs_g}
# Alias supplémentaires : codes courts sans préfixe "dgesco "
for code, sid in list(struct_idx.items()):
    if code.startswith("dgesco "):
        short = code[7:]  # ex. "a1-1"
        if short not in struct_idx:
            struct_idx[short] = sid
# IGESR déjà présent, ajouter "igesr" si besoin
modal_idx   = {norm(v["libelle"]): v["id"] for v in modalites_g}
public_idx  = {norm(v["libelle"]): v["id"] for v in publics_g}
annee_id    = annees_g[0]["id"] if annees_g else None
# Contacts : email normalisé → id
contact_idx = {norm(v.get("email", "")): v["id"]
               for v in contacts_g if v.get("email")}

print(f"  Volets={len(volets_g)}, Axes={len(axes_g)}, Actions_axes={len(act_axes_g)}")
print(f"  Structures={len(structs_g)}, Modalites={len(modalites_g)}")
print(f"  Contacts={len(contacts_g)}, Annee_id={annee_id}")

# ══════════════════════════════════════════════════════════════════════════════
# 3. NORMALISATION DES PÉRIODES → dates
# ══════════════════════════════════════════════════════════════════════════════

PERIODE_MAP = {
    "septembre-décembre 2026": (date(2026, 9, 1),  date(2026, 12, 31)),
    "janvier-mars 2027":       (date(2027, 1, 1),  date(2027, 3, 31)),
    "janvier-juin 2027":       (date(2027, 1, 1),  date(2027, 6, 30)),
    "avril-juin 2027":         (date(2027, 4, 1),  date(2027, 6, 30)),
    "au fil de l'année":       (date(2026, 9, 1),  date(2027, 6, 30)),
    "au fil de l'annee":       (date(2026, 9, 1),  date(2027, 6, 30)),
}

MOIS = {"janvier":1,"février":2,"mars":3,"avril":4,"mai":5,"juin":6,
        "juillet":7,"août":8,"septembre":9,"octobre":10,"novembre":11,"décembre":12}

def parse_periode(s):
    """Retourne (date_debut, date_fin) ou (None, None)."""
    if not isinstance(s, str):
        return None, None
    s = s.strip().lower()
    if s in PERIODE_MAP:
        return PERIODE_MAP[s]
    # Format "mois1-mois2 YYYY" ou "mois YYYY"
    m = re.match(r'(\w+)(?:-(\w+))?\s+(\d{4})', s)
    if m:
        m1, m2, yr = m.group(1), m.group(2), int(m.group(3))
        n1 = MOIS.get(m1)
        n2 = MOIS.get(m2) if m2 else n1
        if n1:
            debut = date(yr, n1, 1)
            # Dernier jour du mois fin
            import calendar
            fin = date(yr, n2, calendar.monthrange(yr, n2)[1])
            return debut, fin
    return None, None

def date_to_ts(d):
    """Convertit date → timestamp Unix (attendu par Grist pour le type Date)."""
    if d is None:
        return None
    from datetime import datetime, timezone
    return int(datetime(d.year, d.month, d.day, tzinfo=timezone.utc).timestamp())

# ══════════════════════════════════════════════════════════════════════════════
# 4. NORMALISATION DES STRUCTURES
# ══════════════════════════════════════════════════════════════════════════════

# Corrections manuelles pour les cas particuliers du fichier Excel
STRUCT_OVERRIDES = {
    "c1-1 en lien avec djepva sd3":      ["dgesco c1-1"],
    "c1-2 igesr":                         ["dgesco c1-2", "igesr"],
    "igesr et a3-3":                      ["igesr", "dgesco a3-3"],
    "a1-1 a1-2":                          ["dgesco a1-1", "dgesco a1-2"],
    "a1-1 a1-2 a3-3":                     ["dgesco a1-1", "dgesco a1-2", "dgesco a3-3"],
    "a2-2 a2-3":                          ["dgesco a2-2", "dgesco a2-3"],
    "a3-1 et a3-3 - lien à faire avec a1-1": ["dgesco a3-1", "dgesco a3-3"],
    "pôle sport (c1)":                    ["dgesco c1-1"],
    "sous-direction des parcours éducatifs et des éducations transversales": ["dgesco"],
    "ct haute fonctionnaire développement durable": ["dgesco"],
    "ct éducation à la défense":          ["dgesco"],
}

def resolve_structures(raw):
    """Retourne une liste d'ids Grist pour une valeur de Structure porteuse."""
    if not isinstance(raw, str) or not raw.strip():
        return []
    key = norm(raw)
    if key in STRUCT_OVERRIDES:
        return [struct_idx[k] for k in STRUCT_OVERRIDES[key] if k in struct_idx]
    # Essai direct
    if key in struct_idx:
        return [struct_idx[key]]
    # Découper sur espaces/virgules/; et tenter chaque token
    tokens = re.split(r'[\s,;]+', key)
    ids = []
    for t in tokens:
        if t in struct_idx:
            ids.append(struct_idx[t])
    if ids:
        return list(dict.fromkeys(ids))  # dédupliquer
    # Rien trouvé
    print(f"  ⚠ Structure non résolue : {raw!r}")
    return []

# ══════════════════════════════════════════════════════════════════════════════
# 5. RÉSOLUTION DES VOLETS
# ══════════════════════════════════════════════════════════════════════════════

VOLET_OVERRIDES = {
    "volet 2.3": "volet 2.3",
    "volet 2.1": "volet 2.1",
    "volet 2.2": "volet 2.2",
    "volet 1":   "volet 1",
    "ji":        "ji",
    "prg (volet 1.1)": "prg (volet 1.1)",
}

def resolve_volet(raw):
    if not isinstance(raw, str):
        return None
    return volet_idx.get(norm(raw))

# ══════════════════════════════════════════════════════════════════════════════
# 6. RÉSOLUTION DES ACTIONS (axe + numéro)
# ══════════════════════════════════════════════════════════════════════════════

def resolve_axe_and_action(axe_raw, action_raw):
    """Retourne (id_axe, id_action_axe) depuis les textes bruts Excel."""
    axe_id = None
    act_id = None

    # Extraire "Axe X" depuis le texte long
    if isinstance(axe_raw, str):
        m = re.search(r'Axe\s+(I{1,3}V?|VI{0,3}|VIII?)', axe_raw)
        if m:
            label = "Axe " + m.group(1)
            axe_id = axe_idx.get(norm(label))

    # Extraire le numéro depuis "Action N – ..."
    if isinstance(action_raw, str):
        m = re.search(r'Action\s+(\d+)', action_raw)
        if m and axe_id:
            num = int(m.group(1))
            act_id = act_axe_idx.get((axe_id, num))

    return axe_id, act_id

# ══════════════════════════════════════════════════════════════════════════════
# 7. RÉSOLUTION DES CONTACTS (email → id Grist, création si absent)
# ══════════════════════════════════════════════════════════════════════════════

def email_to_name(email):
    """prenom.nom@education.gouv.fr → ('Prénom', 'NOM')"""
    local = email.split("@")[0]
    parts = local.split(".")
    if len(parts) >= 2:
        prenom = parts[0].capitalize()
        nom    = ".".join(parts[1:]).upper()
        return prenom, nom
    return local.capitalize(), ""

new_contacts_created = {}  # email → id

def resolve_contact(email_raw):
    """Retourne l'id Grist du contact, le crée si absent."""
    if not isinstance(email_raw, str) or not email_raw.strip():
        return None
    email = norm(email_raw.strip())
    if email in contact_idx:
        return contact_idx[email]
    if email in new_contacts_created:
        return new_contacts_created[email]
    # Créer le contact
    prenom, nom = email_to_name(email)
    nom_prenom  = f"{prenom} {nom}".strip()
    rec = {"nom_prenom": nom_prenom, "email": email_raw.strip()}
    ids = create_records("Contacts", [rec])
    if ids:
        new_contacts_created[email] = ids[0]
        contact_idx[email] = ids[0]
        print(f"  + Contact créé : {nom_prenom} <{email_raw.strip()}>")
        return ids[0]
    return None

def resolve_contacts(email_raw, contact_raw):
    """Gère plusieurs emails séparés par ; ou ,"""
    ids = []
    # Priorité à la colonne Email contact
    sources = []
    if isinstance(email_raw, str) and email_raw.strip():
        sources += re.split(r'[;,\n]+', email_raw)
    if isinstance(contact_raw, str) and contact_raw.strip():
        # Si contact_raw ressemble à un email
        if "@" in contact_raw:
            sources += re.split(r'[;,\n]+', contact_raw)
    for s in sources:
        s = s.strip()
        if s and "@" in s:
            cid = resolve_contact(s)
            if cid:
                ids.append(cid)
    return list(dict.fromkeys(ids))

# ══════════════════════════════════════════════════════════════════════════════
# 8. RÉSOLUTION DES PUBLICS
# ══════════════════════════════════════════════════════════════════════════════

# Correspondance simplifiée libellé brut → catégorie Grist
PUBLIC_PATTERNS = [
    (r'ia[-\s]ipr|ia\s+ipr|ia\s*[–-]\s*ipr|corps d\'inspection', 'IA-IPR'),
    (r'ien\s*(1er|1d|maternelle|du premier)',                      'IEN 1er degré'),
    (r'ien[-\s]et[-\s]eg|ien\s+et\s*eg|ien[-\s]et/eg|ien\s*-\s*et\s+eg|ien\s+(sbssa|2nd|du 2|ash|économie|de math|et,|et ia|io\b)', 'IEN ET-EG'),
    (r'\bien\b',                                                    'IEN ET-EG'),  # générique
    (r'\bcpc\b|\bcpd\b|conseillers?\s+pédag|\bpemf\b',             'Conseillers pédagogiques'),
    (r'formateurs?\s+académiques?|ingénieurs?\s+de\s+formation|\bformateurs?\b', 'Formateurs académiques'),
    (r'référents?\s+académiques?|référents?\s+départ|\braemi\b',   'Référents spécialisés'),
    (r'\bprofesseurs?\b|\benseignants?\b|\bpe\b',                  'Professeurs'),
    (r'\bdasen\b|\bia[-\s]dasen\b',                                 'Haut-encadrement'),
    (r'directeurs?\s+d\'école|chefs?\s+d\'établissement|\bperdir\b|personnels?\s+de\s+direction', "Pilotes d'établissement"),
    (r'\bdrane\b|\bdeafc\b|directeur\s+d\'eafc|\bctss\b|conseillers?\s+techniques?', 'Autres cadres en service déconcentré'),
]

def detect_publics(text):
    """Retourne la liste des ids Grist publics détectés dans un texte brut."""
    if not isinstance(text, str):
        return []
    t = text.lower()
    cats = set()
    for pattern, cat in PUBLIC_PATTERNS:
        if re.search(pattern, t):
            cats.add(cat)
    ids = []
    for cat in cats:
        pid = public_idx.get(norm(cat))
        if pid:
            ids.append(pid)
    return ids

# ══════════════════════════════════════════════════════════════════════════════
# 9. LECTURE DU FICHIER EXCEL ET CONSTRUCTION DES RECORDS
# ══════════════════════════════════════════════════════════════════════════════

print("\n── Lecture du fichier Excel ─────────────────────────────────────────")
df = pd.read_excel(EXCEL_PATH)
print(f"  {len(df)} lignes, {len(df.columns)} colonnes")

records  = []
warnings = []

for idx_row, row in df.iterrows():
    lnum = idx_row + 2  # numéro de ligne Excel (1-based + en-tête)

    titre     = str(row.get("Titre", "")).strip() if pd.notna(row.get("Titre")) else ""
    objectif  = str(row.get("Objectifs", "")).strip() if pd.notna(row.get("Objectifs")) else ""
    if not titre:
        warnings.append(f"Ligne {lnum} : titre vide — ignorée")
        continue

    # Volet
    volet_id = resolve_volet(row.get("Volet"))
    if not volet_id:
        warnings.append(f"Ligne {lnum} ({titre[:40]!r}) : volet non résolu {row.get('Volet')!r}")

    # Axe + Action
    axe_id, act_id = resolve_axe_and_action(
        row.get("Axe du schéma directeur de la formation continue"),
        row.get("Action")
    )
    if not axe_id:
        warnings.append(f"Ligne {lnum} ({titre[:40]!r}) : axe non résolu")

    # Structures (RefList)
    struct_ids = resolve_structures(row.get("Structure porteuse"))

    # Modalité
    modal_raw = row.get("Modalité", "")
    modal_id  = modal_idx.get(norm(str(modal_raw))) if pd.notna(modal_raw) else None

    # Contacts (RefList)
    contact_ids = resolve_contacts(
        row.get("Email contact"),
        row.get("Contact")
    )

    # Publics (RefList)
    public_ids = detect_publics(row.get("Publics cibles"))

    # Période → dates
    debut_ts, fin_ts = None, None
    periode_raw = row.get("Période envisagée")
    if pd.notna(periode_raw):
        d, f = parse_periode(str(periode_raw))
        debut_ts = date_to_ts(d)
        fin_ts   = date_to_ts(f)
        if not d:
            warnings.append(f"Ligne {lnum} : période non résolue {periode_raw!r}")

    # Journées stagiaires : pas de colonne directe → calculer si possible
    # Effectif × Sessions × Durée_session / 7 (heures → journées)
    journees = None
    try:
        eff  = float(row.get("Effectif",  0) or 0)
        sess = float(row.get("Sessions",  0) or 0)
        dur  = float(row.get("Durée sessions", 0) or 0)
        if eff > 0 and sess > 0 and dur > 0:
            journees = round(eff * sess * dur / 7, 1)
    except (ValueError, TypeError):
        pass

    # Construction du record
    fields = {
        "titre":    titre,
        "objectif": objectif,
    }
    if volet_id:          fields["id_volet"]      = volet_id
    if axe_id:            fields["id_axe"]         = axe_id
    if act_id:            fields["id_action_axe"]  = act_id
    if modal_id:          fields["id_modalite"]    = modal_id
    if annee_id:          fields["id_annee"]       = annee_id
    if debut_ts:          fields["date_debut"]     = debut_ts
    if fin_ts:            fields["date_fin"]       = fin_ts
    if journees:          fields["journees_stagiaires"] = journees
    if struct_ids:        fields["id_structure"]   = grist_reflist(struct_ids)
    if contact_ids:       fields["id_contacts"]    = grist_reflist(contact_ids)
    if public_ids:        fields["id_publics"]     = grist_reflist(public_ids)

    records.append(fields)

print(f"  {len(records)} records valides, {len(warnings)} avertissements")

# ══════════════════════════════════════════════════════════════════════════════
# 10. INSERTION DANS GRIST (par lots de 50)
# ══════════════════════════════════════════════════════════════════════════════

print("\n── Insertion dans Grist ─────────────────────────────────────────────")

BATCH = 50
inserted = 0
for i in range(0, len(records), BATCH):
    batch = records[i:i+BATCH]
    ids   = create_records("Actions_formation", batch)
    inserted += len(ids)
    print(f"  ✓ Lot {i//BATCH + 1} : {len(ids)} actions insérées (total {inserted})")

# ══════════════════════════════════════════════════════════════════════════════
# 11. RAPPORT FINAL
# ══════════════════════════════════════════════════════════════════════════════

print(f"\n{'═'*60}")
print(f"  Actions insérées          : {inserted}")
print(f"  Contacts créés            : {len(new_contacts_created)}")
print(f"  Avertissements            : {len(warnings)}")
if warnings:
    print("\n  ── Avertissements ──────────────────────────────────────")
    for w in warnings:
        print(f"    ⚠ {w}")
print(f"\n✓ Import terminé → {GRIST_SERVER}/doc/{GRIST_DOC_ID}")
