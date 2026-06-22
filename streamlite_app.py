"""
APPLICATION GESTION DE FLOTTE - VNSA / MAHELMA
Fonctionne hors connexion (SQLite local)
Synchronisation possible via export/import
"""

import streamlit as st
import pandas as pd
import sqlite3
import os
from datetime import datetime, date
import json

# ─────────────────────────────────────────────
# CONFIGURATION
# ─────────────────────────────────────────────
st.set_page_config(
    page_title="Flotte VNSA – Gestion",
    page_icon="🚛",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Base de données — chemin universel garanti Windows y compris MS Store Python
import tempfile

def get_db_path():
    """Trouve automatiquement un chemin accessible sur tous les Windows."""
    candidates = [
        os.path.join(os.environ.get("USERPROFILE", "C:\\Users\\Default"), "Documents", "flotte_vnsa.db"),
        os.path.join(os.environ.get("USERPROFILE", "C:\\Users\\Default"), "Desktop", "flotte_vnsa.db"),
        os.path.join(os.environ.get("USERPROFILE", "C:\\Users\\Default"), "flotte_vnsa.db"),
        os.path.join(tempfile.gettempdir(), "flotte_vnsa.db"),
    ]
    import sqlite3 as _sq
    for path in candidates:
        try:
            folder = os.path.dirname(path)
            if folder:
                os.makedirs(folder, exist_ok=True)
            c = _sq.connect(path)
            c.execute("CREATE TABLE IF NOT EXISTS _test (id INTEGER)")
            c.close()
            return path
        except Exception:
            continue
    return os.path.join(tempfile.gettempdir(), "flotte_vnsa.db")

DB_PATH = get_db_path()

st.markdown("""
<style>
.main-header {
    background: linear-gradient(135deg, #1a237e 0%, #b71c1c 100%);
    padding: 18px 28px; border-radius: 12px;
    margin-bottom: 20px; color: white; text-align: center;
}
.main-header h1 { font-size: 1.8rem; margin: 0; }
.main-header p { font-size: 0.9rem; opacity: 0.85; margin: 4px 0 0; }
.kpi-card {
    background: white; border-left: 5px solid #1a237e;
    border-radius: 8px; padding: 14px 18px;
    box-shadow: 0 2px 8px rgba(0,0,0,0.1); text-align: center;
}
.kpi-card .value { font-size: 1.8rem; font-weight: 700; color: #1a237e; }
.kpi-card .label { font-size: 0.8rem; color: #555; margin-top: 2px; }
.kpi-red { border-left-color: #b71c1c !important; }
.kpi-red .value { color: #b71c1c !important; }
.kpi-green { border-left-color: #2e7d32 !important; }
.kpi-green .value { color: #2e7d32 !important; }
.kpi-orange{ border-left-color: #e65100 !important; }
.kpi-orange .value { color: #e65100 !important; }
.section-title {
    border-left: 4px solid #1a237e; padding-left: 10px;
    font-size: 1.2rem; font-weight: 600; color: #1a237e;
    margin: 18px 0 12px;
}
.badge-marche { background:#e8f5e9; color:#2e7d32; padding:3px 10px; border-radius:12px; font-weight:600; }
.badge-panne { background:#ffebee; color:#b71c1c; padding:3px 10px; border-radius:12px; font-weight:600; }
</style>
""", unsafe_allow_html=True)


# ─────────────────────────────────────────────
# FONCTIONS GÉNÉRATION PDF (vrais fichiers PDF avec reportlab)
# ─────────────────────────────────────────────
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.units import cm
from reportlab.lib import colors as rl_colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import (SimpleDocTemplate, Table, TableStyle,
                                 Paragraph, Spacer)
import io


def _pdf_styles():
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "TitreVNSA", parent=styles["Title"],
        fontSize=15, textColor=rl_colors.HexColor("#1a237e"),
        spaceAfter=4, alignment=1
    )
    sub_style = ParagraphStyle(
        "SousTitreVNSA", parent=styles["Normal"],
        fontSize=9, textColor=rl_colors.HexColor("#555555"),
        alignment=1, spaceAfter=2
    )
    section_style = ParagraphStyle(
        "SectionVNSA", parent=styles["Heading2"],
        fontSize=11, textColor=rl_colors.HexColor("#1a237e"),
        spaceBefore=10, spaceAfter=6
    )
    normal_style = styles["Normal"]
    return title_style, sub_style, section_style, normal_style


def _df_to_table(df, max_cols=8, col_widths=None):
    """Convertit un DataFrame en flowable Table reportlab, avec en-têtes."""
    if df is None or df.empty:
        return Paragraph("Aucune donnée disponible.", getSampleStyleSheet()["Normal"])

    excl = ['id', 'vehicule_id', 'created_at', 'updated_at']
    cols = [c for c in df.columns if c not in excl][:max_cols]

    header = [c.replace("_", " ").capitalize() for c in cols]
    data = [header]
    for _, row in df.iterrows():
        line = []
        for c in cols:
            val = row.get(c, "")
            if val is None:
                val = ""
            line.append(str(val))
        data.append(line)

    table = Table(data, repeatRows=1, colWidths=col_widths)
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), rl_colors.HexColor("#1a237e")),
        ("TEXTCOLOR", (0, 0), (-1, 0), rl_colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 7),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("GRID", (0, 0), (-1, -1), 0.4, rl_colors.HexColor("#cccccc")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1),
         [rl_colors.white, rl_colors.HexColor("#f2f2f7")]),
        ("TOPPADDING", (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ]))
    return table


def _build_pdf_document(elements, landscape_mode=True):
    """Construit le PDF final à partir d'une liste de flowables et retourne les bytes."""
    buffer = io.BytesIO()
    pagesize = landscape(A4) if landscape_mode else A4
    doc = SimpleDocTemplate(
        buffer, pagesize=pagesize,
        leftMargin=1.5 * cm, rightMargin=1.5 * cm,
        topMargin=1.5 * cm, bottomMargin=1.5 * cm,
        title="Rapport VNSA Mahelma"
    )
    doc.build(elements)
    buffer.seek(0)
    return buffer.getvalue()


def _generate_carburant_pdf(df, titre, date_debut, date_fin):
    """Génère un vrai PDF de rapport carburant."""
    title_style, sub_style, section_style, normal_style = _pdf_styles()
    elements = []

    elements.append(Paragraph("RAPPORT CARBURANT – VNSA / MAHELMA", title_style))
    elements.append(Paragraph(f"Titre : {titre}", sub_style))
    elements.append(Paragraph(f"Période : {date_debut} au {date_fin}", sub_style))
    elements.append(Paragraph(
        f"Généré le : {datetime.now().strftime('%d/%m/%Y %H:%M')}", sub_style))
    elements.append(Spacer(1, 0.4 * cm))

    # Résumé global
    elements.append(Paragraph("Résumé global", section_style))
    total_litres = df['litres'].sum() if not df.empty else 0
    total_montant = df['montant_total'].sum() if not df.empty else 0
    conso_moy = 0
    if not df.empty and 'consommation_100km' in df.columns:
        conso_vals = df[df['consommation_100km'] > 0]['consommation_100km']
        conso_moy = conso_vals.mean() if not conso_vals.empty else 0

    resume_data = [
        ["Nombre de pleins", f"{len(df)}"],
        ["Total litres", f"{total_litres:,.1f} L"],
        ["Coût total", f"{total_montant:,.0f} DA"],
        ["Consommation moyenne", f"{conso_moy:.1f} L/100km" if conso_moy else "N/A"],
    ]
    resume_table = Table(resume_data, colWidths=[6 * cm, 6 * cm])
    resume_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (0, -1), rl_colors.HexColor("#e8eaf6")),
        ("FONTNAME", (0, 0), (0, -1), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 9),
        ("GRID", (0, 0), (-1, -1), 0.4, rl_colors.HexColor("#cccccc")),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    elements.append(resume_table)
    elements.append(Spacer(1, 0.5 * cm))

    # Détail par véhicule
    if not df.empty:
        elements.append(Paragraph("Détail par véhicule", section_style))
        veh_data = [["Matricule", "Marque", "Pleins", "Litres", "Coût (DA)"]]
        for mat, grp in df.groupby("matricule"):
            marque = grp['marque'].iloc[0] if 'marque' in grp.columns else "N/A"
            veh_data.append([
                str(mat), str(marque), str(len(grp)),
                f"{grp['litres'].sum():,.1f}",
                f"{grp['montant_total'].sum():,.0f}"
            ])
        veh_table = Table(veh_data, repeatRows=1)
        veh_table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), rl_colors.HexColor("#1a237e")),
            ("TEXTCOLOR", (0, 0), (-1, 0), rl_colors.white),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, -1), 8),
            ("ALIGN", (0, 0), (-1, -1), "CENTER"),
            ("GRID", (0, 0), (-1, -1), 0.4, rl_colors.HexColor("#cccccc")),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1),
             [rl_colors.white, rl_colors.HexColor("#f2f2f7")]),
            ("TOPPADDING", (0, 0), (-1, -1), 3),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
        ]))
        elements.append(veh_table)
        elements.append(Spacer(1, 0.5 * cm))

    # Détail complet des opérations
    elements.append(Paragraph("Détail des opérations", section_style))
    cols_carb = ["date_plein", "matricule", "chauffeur", "km_compteur",
                  "litres", "prix_litre", "montant_total", "station"]
    df_detail = df[[c for c in cols_carb if c in df.columns]] if not df.empty else df
    elements.append(_df_to_table(df_detail, max_cols=8))

    elements.append(Spacer(1, 0.6 * cm))
    elements.append(Paragraph(
        "Application Gestion de Flotte – VNSA Mahelma", sub_style))

    return _build_pdf_document(elements, landscape_mode=True)


def _generate_generic_pdf(df, titre, date_debut, date_fin):
    """Génère un vrai PDF générique pour n'importe quelle table."""
    title_style, sub_style, section_style, normal_style = _pdf_styles()
    elements = []

    elements.append(Paragraph(titre.upper(), title_style))
    elements.append(Paragraph(f"Période : {date_debut} au {date_fin}", sub_style))
    elements.append(Paragraph(
        f"Généré le : {datetime.now().strftime('%d/%m/%Y %H:%M')}", sub_style))
    elements.append(Paragraph(
        f"Nombre d'enregistrements : {len(df)}", sub_style))
    elements.append(Spacer(1, 0.4 * cm))

    elements.append(_df_to_table(df, max_cols=8))

    elements.append(Spacer(1, 0.6 * cm))
    elements.append(Paragraph(
        "Application Gestion de Flotte – VNSA Mahelma", sub_style))

    return _build_pdf_document(elements, landscape_mode=True)

# ─────────────────────────────────────────────
# BASE DE DONNÉES SQLite
# ─────────────────────────────────────────────
def get_conn():
    return sqlite3.connect(DB_PATH, check_same_thread=False)

def init_db():
    conn = get_conn()
    c = conn.cursor()

    # Table véhicules (fiche technique)
    c.execute("""CREATE TABLE IF NOT EXISTS vehicules (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        unite TEXT DEFAULT 'VNSA',
        commune TEXT,
        genre TEXT,
        marque TEXT,
        matricule TEXT UNIQUE,
        num_chassis TEXT,
        volume_m3 REAL,
        origine TEXT,
        annee_fab INTEGER,
        couleur TEXT,
        observation TEXT,
        nature_panne TEXT,
        -- Documents administratifs
        date_ct DATE,
        date_vignette DATE,
        date_assurance TEXT,
        num_assurance TEXT,
        -- Informations complémentaires
        date_mise_service DATE,
        kilometrage INTEGER DEFAULT 0,
        chauffeur TEXT,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
    )""")

    # Table maintenance curative (pannes)
    c.execute("""CREATE TABLE IF NOT EXISTS maintenance_curative (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        vehicule_id INTEGER,
        matricule TEXT,
        date_panne DATE,
        description_panne TEXT,
        nature_panne TEXT,
        lieu TEXT,
        km_panne INTEGER,
        date_debut_reparation DATE,
        date_fin_reparation DATE,
        statut TEXT DEFAULT 'En cours',
        cout REAL DEFAULT 0,
        remarques TEXT,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        FOREIGN KEY (vehicule_id) REFERENCES vehicules(id)
    )""")

    # Table maintenance préventive
    c.execute("""CREATE TABLE IF NOT EXISTS maintenance_preventive (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        vehicule_id INTEGER,
        matricule TEXT,
        type_maintenance TEXT,
        date_prevue DATE,
        date_realisee DATE,
        km_prevu INTEGER,
        km_realise INTEGER,
        statut TEXT DEFAULT 'Planifié',
        observations TEXT,
        technicien TEXT,
        cout REAL DEFAULT 0,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        FOREIGN KEY (vehicule_id) REFERENCES vehicules(id)
    )""")

    # Table réparations (interne/externe)
    c.execute("""CREATE TABLE IF NOT EXISTS reparations (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        vehicule_id INTEGER,
        matricule TEXT,
        type_reparation TEXT,
        date_entree DATE,
        date_sortie DATE,
        description TEXT,
        pieces_changees TEXT,
        prestataire TEXT,
        bon_commande TEXT,
        cout_pieces REAL DEFAULT 0,
        cout_main_oeuvre REAL DEFAULT 0,
        cout_total REAL DEFAULT 0,
        statut TEXT DEFAULT 'En cours',
        technicien TEXT,
        remarques TEXT,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        FOREIGN KEY (vehicule_id) REFERENCES vehicules(id)
    )""")

    # Table lavage
    c.execute("""CREATE TABLE IF NOT EXISTS lavage (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        vehicule_id INTEGER,
        matricule TEXT,
        date_lavage DATE,
        type_lavage TEXT,
        agent TEXT,
        observations TEXT,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        FOREIGN KEY (vehicule_id) REFERENCES vehicules(id)
    )""")

    # Table huiles et fluides
    c.execute("""CREATE TABLE IF NOT EXISTS huiles_fluides (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        vehicule_id INTEGER,
        matricule TEXT,
        date_operation DATE,
        type_operation TEXT,
        produit TEXT,
        quantite_litres REAL,
        km_operation INTEGER,
        prochain_km INTEGER,
        technicien TEXT,
        observations TEXT,
        cout REAL DEFAULT 0,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        FOREIGN KEY (vehicule_id) REFERENCES vehicules(id)
    )""")

    # Table filtres et flexibles
    c.execute("""CREATE TABLE IF NOT EXISTS filtres_flexibles (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        vehicule_id INTEGER,
        matricule TEXT,
        date_operation DATE,
        type_element TEXT,
        reference TEXT,
        km_changement INTEGER,
        prochain_km INTEGER,
        technicien TEXT,
        fournisseur TEXT,
        cout REAL DEFAULT 0,
        observations TEXT,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        FOREIGN KEY (vehicule_id) REFERENCES vehicules(id)
    )""")

    # Table carburant
    c.execute("""CREATE TABLE IF NOT EXISTS carburant (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        vehicule_id INTEGER,
        matricule TEXT,
        date_plein DATE,
        heure TEXT,
        chauffeur TEXT,
        km_compteur INTEGER,
        km_parcourus INTEGER,
        litres REAL,
        prix_litre REAL,
        montant_total REAL,
        type_carburant TEXT DEFAULT 'Gasoil',
        station TEXT,
        bon_numero TEXT,
        plein_complet INTEGER DEFAULT 1,
        consommation_100km REAL,
        observations TEXT,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        FOREIGN KEY (vehicule_id) REFERENCES vehicules(id)
    )""")

    # Table pneumatiques
    c.execute("""CREATE TABLE IF NOT EXISTS pneumatiques (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        vehicule_id INTEGER,
        matricule TEXT,
        date_operation DATE,
        type_operation TEXT,
        position TEXT,
        marque_pneu TEXT,
        dimension TEXT,
        indice_charge TEXT,
        num_serie TEXT,
        etat_avant TEXT,
        km_pose INTEGER,
        km_prevu_remplacement INTEGER,
        pression_recommandee REAL,
        pression_constatee REAL,
        fournisseur TEXT,
        cout REAL DEFAULT 0,
        technicien TEXT,
        observations TEXT,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        FOREIGN KEY (vehicule_id) REFERENCES vehicules(id)
    )""")

    # Table batteries
    c.execute("""CREATE TABLE IF NOT EXISTS batteries (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        vehicule_id INTEGER,
        matricule TEXT,
        date_operation DATE,
        type_operation TEXT,
        marque_batterie TEXT,
        reference TEXT,
        capacite_ah INTEGER,
        tension_v REAL DEFAULT 12,
        tension_mesuree REAL,
        etat TEXT,
        km_pose INTEGER,
        date_prochaine_verification DATE,
        fournisseur TEXT,
        cout REAL DEFAULT 0,
        technicien TEXT,
        observations TEXT,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        FOREIGN KEY (vehicule_id) REFERENCES vehicules(id)
    )""")

    conn.commit()
    conn.close()

    # Pré-remplir les véhicules depuis le tableau photo
    _seed_vehicules()

def _seed_vehicules():
    """Insère les véhicules du tableau si la table est vide."""
    conn = get_conn()
    c = conn.cursor()
    c.execute("SELECT COUNT(*) FROM vehicules")
    if c.fetchone()[0] > 0:
        conn.close()
        return

    vehicules = [
        # (unite, commune, genre, marque, matricule, volume, origine, observation, nature_panne)
        ("VNSA","Mahelma","BENNE TASSEUSE","SHACMAN F 2000","000524-221-16",20,"EXTRANET","marche",""),
        ("VNSA","Mahelma","BENNE TASSEUSE","SHACMAN F 2000","000524-221-16",20,"EXTRANET","marche",""),
        ("VNSA","Mahelma","BENNE TASSEUSE","HYUNDAI","000883-217-16",18,"EXTRANET","marche",""),
        ("VNSA","Mahelma","BENNE TASSEUSE","HYUNDAI","001912-215-16",18,"EXTRANET","panne","Mécanique"),
        ("VNSA","Mahelma","BENNE TASSEUSE","IVECO","000120-213-16",12,"APC","panne","Mécanique"),
        ("VNSA","Mahelma","BENNE TASSEUSE","SONACOME","000727-217-16",10,"EXTRANET","panne",""),
        ("VNSA","Mahelma","BENNE TASSEUSE","MITSUBISHI","001057-218-16",8,"EXTRANET","panne","Hydraulique et Mécanique"),
        ("VNSA","Mahelma","BENNE TASSEUSE","MERCEDES","110940-00-16",13,"EXTRANET","marche",""),
        ("VNSA","Mahelma","BENNE TASSEUSE","MERCEDES","110937-00-16",13,"EXTRANET","panne","Mécanique"),
        ("VNSA","Mahelma","BENNE TASSEUSE","MERCEDES","123483-00-16",13,"EXTRANET","marche",""),
        ("VNSA","Mahelma","BENNE TASSEUSE","MERCEDES","132703-00-16",13,"EXTRANET","marche",""),
        ("VNSA","Mahelma","BENNE TASSEUSE","MERCEDES","132334-00-16",23,"EXTRANET","marche",""),
        ("VNSA","Mahelma","BENNE TASSEUSE","MERCEDES","139340-00-16 (2025)",13,"EXTRANET","marche",""),
        ("VNSA","Mahelma","MICRO BENNE","SHACMAN L 3000","000303-223-16",4,"EXTRANET","marche",""),
        ("VNSA","Mahelma","AMPU-ROLL","SHACMAN","000305-223-16",7,"EXTRANET","marche",""),
        ("VNSA","Mahelma","Station Lavage","JMC","001418-217-16",None,"EXTRANET","marche",""),
        ("VNSA","Mahelma","BENNE TASSEUSE","MERCEDES","159355-00-16",23,"EXTRANET","marche",""),
        ("VNSA","Mahelma","Véhicule de service","CHERY","4090-319-16",None,"APC","panne","mécanique"),
        ("VNSA","Mahelma","BENNE TASSEUSE","ISUZU","01171-212-16",12,"APC","panne","mécanique"),
        ("VNSA","Mahelma","BENNE TASSEUSE","FUSO","000726-217-16",10,"EXTRANET","panne","mécanique"),
        ("VNSA","Rahmania","BENNE ENTREPRENEUR","HYUNDAI","02030-210-16",6,"APC","panne","mécanique"),
        ("VNSA","Rahmania","MINI MICRO BENNE","DFSK","003564-317-16",1,"EXTRANET","marche",""),
        ("VNSA","Rahmania","BENNE TASSEUSE","MERCEDES","127702-00-16",13,"EXTRANET","marche",""),
        ("VNSA","Rahmania","BENNE TASSEUSE","MERCEDES BENZ","139331-00-16",13,"EXTRANET","marche",""),
    ]

    for v in vehicules:
        try:
            c.execute("""INSERT OR IGNORE INTO vehicules
                (unite,commune,genre,marque,matricule,volume_m3,origine,observation,nature_panne)
                VALUES (?,?,?,?,?,?,?,?,?)""", v)
        except Exception:
            pass
    conn.commit()
    conn.close()

# ─────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────
def query(sql, params=()):
    conn = get_conn()
    df = pd.read_sql_query(sql, conn, params=params)
    conn.close()
    return df

def execute(sql, params=()):
    conn = get_conn()
    c = conn.cursor()
    c.execute(sql, params)
    conn.commit()
    lid = c.lastrowid
    conn.close()
    return lid

def get_vehicules():
    return query("SELECT id, matricule, marque, genre, commune, observation FROM vehicules ORDER BY commune, marque")

def matricule_options():
    df = get_vehicules()
    return df["matricule"].tolist() if not df.empty else []

# ─────────────────────────────────────────────
# INIT
# ─────────────────────────────────────────────
init_db()

# ─────────────────────────────────────────────
# HEADER
# ─────────────────────────────────────────────
st.markdown("""
<div class="main-header">
  <h1>🚛 Gestion de Flotte – VNSA / Mahelma</h1>
  <p>Unité de Propreté et Nettoiement · Application hors connexion</p>
</div>
""", unsafe_allow_html=True)

# ─────────────────────────────────────────────
# SIDEBAR
# ─────────────────────────────────────────────
st.sidebar.title("🚛 Menu")
section = st.sidebar.radio("", [
    "📊 Tableau de bord",
    "🚛 Fiche technique flotte",
    "🔧 Maintenance curative",
    "📅 Maintenance préventive",
    "🔨 Réparations",
    "🚿 Lavage",
    "🛢️ Huiles & Fluides",
    "⚙️ Filtres & Flexibles",
    "🔵 Pneumatiques",
    "🔋 Batteries",
    "⛽ Carburant",
    "📄 Export PDF",
    "📤 Export / Sync",
])

st.sidebar.markdown("---")
st.sidebar.markdown("💾 **Base de données locale**")
st.sidebar.markdown(f"📁 `{os.path.abspath(DB_PATH)}`")
if os.path.exists(DB_PATH):
    size = os.path.getsize(DB_PATH) / 1024
    st.sidebar.markdown(f"📦 Taille : `{size:.1f} KB`")

# ═══════════════════════════════════════════════════
# SECTION 1 – TABLEAU DE BORD
# ═══════════════════════════════════════════════════
if section == "📊 Tableau de bord":
    df_v = query("SELECT * FROM vehicules")
    total = len(df_v)
    en_marche = len(df_v[df_v["observation"] == "marche"])
    en_panne = len(df_v[df_v["observation"] == "panne"])
    taux = round(en_marche / total * 100) if total > 0 else 0

    df_cur = query("SELECT * FROM maintenance_curative WHERE statut='En cours'")
    df_prev = query("SELECT * FROM maintenance_preventive WHERE statut='Planifié'")
    df_lav = query("SELECT * FROM lavage")

    c1,c2,c3,c4,c5 = st.columns(5)
    c1.markdown(f'<div class="kpi-card"><div class="value">{total}</div><div class="label">Véhicules total</div></div>', unsafe_allow_html=True)
    c2.markdown(f'<div class="kpi-card kpi-green"><div class="value">{en_marche}</div><div class="label">En marche</div></div>', unsafe_allow_html=True)
    c3.markdown(f'<div class="kpi-card kpi-red"><div class="value">{en_panne}</div><div class="label">En panne</div></div>', unsafe_allow_html=True)
    c4.markdown(f'<div class="kpi-card kpi-orange"><div class="value">{taux}%</div><div class="label">Taux de disponibilité</div></div>', unsafe_allow_html=True)
    c5.markdown(f'<div class="kpi-card"><div class="value">{len(df_cur)}</div><div class="label">Pannes en cours</div></div>', unsafe_allow_html=True)

    st.markdown("<br>", unsafe_allow_html=True)
    col1, col2 = st.columns(2)

    with col1:
        st.markdown('<div class="section-title">État de la flotte par commune</div>', unsafe_allow_html=True)
        df_etat = df_v.groupby(["commune","observation"]).size().unstack(fill_value=0).reset_index()
        st.dataframe(df_etat, use_container_width=True, hide_index=True)

        st.markdown('<div class="section-title">Répartition par genre de véhicule</div>', unsafe_allow_html=True)
        df_genre = df_v.groupby("genre").size().reset_index(name="Nombre")
        st.dataframe(df_genre, use_container_width=True, hide_index=True)

    with col2:
        st.markdown('<div class="section-title">Véhicules en panne</div>', unsafe_allow_html=True)
        df_panne = df_v[df_v["observation"] == "panne"][["matricule","marque","genre","commune","nature_panne"]]
        df_panne.columns = ["Matricule","Marque","Genre","Commune","Nature panne"]
        st.dataframe(df_panne, use_container_width=True, hide_index=True)

        st.markdown('<div class="section-title">Alertes documents à renouveler</div>', unsafe_allow_html=True)
        today = date.today()
        df_docs = query("SELECT matricule, marque, date_ct, date_vignette, date_assurance FROM vehicules")
        alertes = []
        for _, row in df_docs.iterrows():
            for col_name, label in [("date_ct","Contrôle Technique"),("date_vignette","Vignette"),("date_assurance","Assurance")]:
                if pd.notna(row[col_name]) and row[col_name] != "":
                    try:
                        exp = pd.to_datetime(row[col_name]).date()
                        delta = (exp - today).days
                        if delta <= 60:
                            alertes.append({"Matricule": row["matricule"], "Document": label,
                                           "Expiration": str(exp), "Jours restants": delta})
                    except Exception:
                        pass
        if alertes:
            df_al = pd.DataFrame(alertes)
            st.dataframe(df_al, use_container_width=True, hide_index=True)
        else:
            st.success("✅ Aucune alerte document dans les 60 prochains jours")

    # Dernières interventions
    st.markdown('<div class="section-title">Dernières interventions (toutes catégories)</div>', unsafe_allow_html=True)
    df_rep = query("SELECT matricule, 'Réparation' as type, date_entree as date, description FROM reparations ORDER BY date_entree DESC LIMIT 5")
    df_maint = query("SELECT matricule, 'Curative' as type, date_panne as date, description_panne as description FROM maintenance_curative ORDER BY date_panne DESC LIMIT 5")
    df_recent = pd.concat([df_rep, df_maint]).sort_values("date", ascending=False).head(8)
    if not df_recent.empty:
        st.dataframe(df_recent, use_container_width=True, hide_index=True)
    else:
        st.info("Aucune intervention enregistrée pour le moment.")

# ═══════════════════════════════════════════════════
# SECTION 2 – FICHE TECHNIQUE FLOTTE
# ═══════════════════════════════════════════════════
elif section == "🚛 Fiche technique flotte":
    st.markdown('<div class="section-title">Fiche Technique – Flotte complète</div>', unsafe_allow_html=True)

    tab_liste, tab_ajout, tab_modif = st.tabs(["📋 Liste des véhicules", "➕ Ajouter un véhicule", "✏️ Modifier / Documents"])

    with tab_liste:
        commune_f = st.selectbox("Filtrer par commune", ["Tous","Mahelma","Rahmania"])
        etat_f = st.selectbox("Filtrer par état", ["Tous","marche","panne"])
        sql = "SELECT * FROM vehicules WHERE 1=1"
        params = []
        if commune_f != "Tous":
            sql += " AND commune=?"; params.append(commune_f)
        if etat_f != "Tous":
            sql += " AND observation=?"; params.append(etat_f)
        sql += " ORDER BY commune, marque"
        df_liste = query(sql, params)
        st.info(f"**{len(df_liste)} véhicules**")
        st.dataframe(df_liste, use_container_width=True, height=500)

        csv = df_liste.to_csv(index=False).encode("utf-8")
        st.download_button("⬇️ Exporter CSV", csv, "flotte_vnsa.csv", "text/csv")

    with tab_ajout:
        st.markdown("**Ajouter un nouveau véhicule**")
        col1, col2, col3 = st.columns(3)
        with col1:
            unite = st.text_input("Unité", "VNSA", key="add_unite")
            commune = st.selectbox("Commune", ["Mahelma","Rahmania","Autre"], key="add_commune")
            genre = st.selectbox("Genre", ["BENNE TASSEUSE","MICRO BENNE","MINI MICRO BENNE",
                                           "AMPU-ROLL","BENNE ENTREPRENEUR","Station Lavage",
                                           "Véhicule de service","Autre"])
            marque = st.text_input("Marque", key="add_marque")
            matricule = st.text_input("Matricule *", key="add_matricule")
        with col2:
            num_chassis = st.text_input("N° Châssis", key="add_chassis")
            volume = st.number_input("Volume m³", min_value=0.0, step=0.5)
            origine = st.selectbox("Origine", ["EXTRANET","APC","Autre"])
            annee = st.number_input("Année fabrication", min_value=1990, max_value=2030, value=2016)
            couleur = st.text_input("Couleur", key="add_couleur")
        with col3:
            chauffeur = st.text_input("Chauffeur affecté", key="add_chauffeur")
            km = st.number_input("Kilométrage actuel", min_value=0, step=100)
            date_service = st.date_input("Date mise en service")
            observation = st.selectbox("État", ["marche","panne"])
            nature_panne = st.text_input("Nature de la panne (si panne)", key="add_nature_panne")

        st.markdown("**Documents administratifs**")
        d1,d2,d3,d4 = st.columns(4)
        with d1: date_ct = st.date_input("Contrôle Technique (expiration)")
        with d2: date_vignette = st.date_input("Vignette (expiration)")
        with d3: date_assurance = st.date_input("Assurance (expiration)")
        with d4: num_assurance = st.text_input("N° Police assurance", key="add_num_assurance")

        if st.button("✅ Enregistrer le véhicule", type="primary"):
            if not matricule:
                st.error("Le matricule est obligatoire !")
            else:
                try:
                    execute("""INSERT INTO vehicules
                        (unite,commune,genre,marque,matricule,num_chassis,volume_m3,origine,
                         annee_fab,couleur,chauffeur,kilometrage,date_mise_service,observation,
                         nature_panne,date_ct,date_vignette,date_assurance,num_assurance)
                        VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                        (unite,commune,genre,marque,matricule,num_chassis,volume,origine,
                         annee,couleur,chauffeur,km,str(date_service),observation,
                         nature_panne,str(date_ct),str(date_vignette),str(date_assurance),num_assurance))
                    st.success(f"✅ Véhicule {matricule} ajouté avec succès !")
                    st.rerun()
                except Exception as e:
                    st.error(f"Erreur : {e}")

    with tab_modif:
        mats = matricule_options()
        if not mats:
            st.warning("Aucun véhicule enregistré.")
        else:
            mat_sel = st.selectbox("Sélectionner un véhicule", mats)
            df_sel = query("SELECT * FROM vehicules WHERE matricule=?", (mat_sel,))
            if not df_sel.empty:
                row = df_sel.iloc[0]
                st.markdown(f"**{row['marque']} – {row['genre']} – {row['commune']}**")

                col1, col2, col3 = st.columns(3)
                with col1:
                    new_chassis = st.text_input("N° Châssis", value=str(row["num_chassis"] or ""), key="mod_chassis")
                    new_chauffeur = st.text_input("Chauffeur", value=str(row["chauffeur"] or ""), key="mod_chauffeur")
                    new_km = st.number_input("Kilométrage", value=int(row["kilometrage"] or 0), step=100, key="mod_km")
                    new_obs = st.selectbox("État", ["marche","panne"],
                                           index=0 if row["observation"]=="marche" else 1, key="mod_obs")
                    new_panne = st.text_input("Nature panne", value=str(row["nature_panne"] or ""), key="mod_panne")
                with col2:
                    st.markdown("**Documents**")
                    new_ct = st.text_input("Contrôle Technique (date expir. AAAA-MM-JJ)",
                                           value=str(row["date_ct"] or ""), key="mod_ct")
                    new_vign = st.text_input("Vignette (date expir. AAAA-MM-JJ)",
                                             value=str(row["date_vignette"] or ""), key="mod_vign")
                    new_assur = st.text_input("Assurance (date expir. AAAA-MM-JJ)",
                                              value=str(row["date_assurance"] or ""), key="mod_assur")
                    new_num_assur = st.text_input("N° Police assurance",
                                                   value=str(row["num_assurance"] or ""), key="mod_num_assur")
                with col3:
                    st.markdown("**Fiche technique complète**")
                    for col in ["id","matricule","marque","genre","commune","unite","origine",
                                "volume_m3","annee_fab","couleur","date_mise_service"]:
                        if col in df_sel.columns:
                            st.text(f"{col}: {row[col]}")

                if st.button("💾 Mettre à jour", type="primary"):
                    execute("""UPDATE vehicules SET
                        num_chassis=?, chauffeur=?, kilometrage=?, observation=?, nature_panne=?,
                        date_ct=?, date_vignette=?, date_assurance=?, num_assurance=?,
                        updated_at=CURRENT_TIMESTAMP
                        WHERE matricule=?""",
                        (new_chassis, new_chauffeur, new_km, new_obs, new_panne,
                         new_ct, new_vign, new_assur, new_num_assur, mat_sel))
                    st.success("✅ Véhicule mis à jour !")
                    st.rerun()

# ═══════════════════════════════════════════════════
# SECTION 3 – MAINTENANCE CURATIVE
# ═══════════════════════════════════════════════════
elif section == "🔧 Maintenance curative":
    st.markdown('<div class="section-title">Maintenance Curative – Suivi des pannes</div>', unsafe_allow_html=True)
    tab1, tab2 = st.tabs(["📋 Historique", "➕ Déclarer une panne"])

    with tab1:
        df_mc = query("""SELECT mc.*, v.marque, v.genre FROM maintenance_curative mc
                         LEFT JOIN vehicules v ON mc.vehicule_id=v.id
                         ORDER BY mc.date_panne DESC""")
        if not df_mc.empty:
            statut_f = st.selectbox("Filtrer par statut", ["Tous","En cours","Réparé","Abandonné"])
            if statut_f != "Tous":
                df_mc = df_mc[df_mc["statut"] == statut_f]
            st.dataframe(df_mc, use_container_width=True, height=450)
        else:
            st.info("Aucune panne enregistrée.")

    with tab2:
        mats = matricule_options()
        col1, col2 = st.columns(2)
        with col1:
            mat = st.selectbox("Véhicule *", mats)
            date_panne = st.date_input("Date de la panne *", value=date.today())
            nature = st.selectbox("Nature de la panne", ["Mécanique","Hydraulique","Électrique",
                                                          "Hydraulique et Mécanique","Carrosserie","Autre"])
            lieu = st.text_input("Lieu de la panne", key="cur_lieu")
            km = st.number_input("Kilométrage lors de la panne", min_value=0, step=100)
        with col2:
            desc = st.text_area("Description de la panne *", height=100)
            date_debut = st.date_input("Date début réparation")
            date_fin = st.date_input("Date fin réparation (si connue)")
            statut = st.selectbox("Statut", ["En cours","Réparé","Abandonné"])
            cout = st.number_input("Coût estimé (DA)", min_value=0.0, step=100.0)
            remarques = st.text_area("Remarques", height=60, key="cur_remarques")

        if st.button("✅ Enregistrer la panne", type="primary"):
            if not mat or not desc:
                st.error("Véhicule et description sont obligatoires !")
            else:
                df_v = query("SELECT id FROM vehicules WHERE matricule=?", (mat,))
                vid = int(df_v.iloc[0]["id"]) if not df_v.empty else None
                execute("""INSERT INTO maintenance_curative
                    (vehicule_id,matricule,date_panne,description_panne,nature_panne,lieu,
                     km_panne,date_debut_reparation,date_fin_reparation,statut,cout,remarques)
                    VALUES (?,?,?,?,?,?,?,?,?,?,?,?)""",
                    (vid,mat,str(date_panne),desc,nature,lieu,km,
                     str(date_debut),str(date_fin),statut,cout,remarques))
                # Mettre à jour l'état du véhicule
                if statut == "En cours":
                    execute("UPDATE vehicules SET observation='panne', nature_panne=? WHERE matricule=?", (nature, mat))
                elif statut == "Réparé":
                    execute("UPDATE vehicules SET observation='marche', nature_panne='' WHERE matricule=?", (mat,))
                st.success("✅ Panne enregistrée !")
                st.rerun()

# ═══════════════════════════════════════════════════
# SECTION 4 – MAINTENANCE PRÉVENTIVE
# ═══════════════════════════════════════════════════
elif section == "📅 Maintenance préventive":
    st.markdown('<div class="section-title">Maintenance Préventive – Planning</div>', unsafe_allow_html=True)
    tab1, tab2 = st.tabs(["📋 Planning", "➕ Planifier une maintenance"])

    with tab1:
        df_mp = query("""SELECT mp.*, v.marque FROM maintenance_preventive mp
                         LEFT JOIN vehicules v ON mp.vehicule_id=v.id
                         ORDER BY mp.date_prevue ASC""")
        if not df_mp.empty:
            st.dataframe(df_mp, use_container_width=True, height=450)
        else:
            st.info("Aucune maintenance planifiée.")

    with tab2:
        mats = matricule_options()
        col1, col2 = st.columns(2)
        with col1:
            mat = st.selectbox("Véhicule *", mats)
            type_m = st.selectbox("Type de maintenance", [
                "Vidange moteur","Vidange boîte","Vidange pont",
                "Révision générale","Contrôle freins","Contrôle pneus",
                "Vérification hydraulique","Graissage général","Autre"])
            date_prev = st.date_input("Date prévue *", value=date.today())
            km_prev = st.number_input("Kilométrage prévu", min_value=0, step=500)
        with col2:
            date_real = st.date_input("Date réalisée (si déjà fait)")
            km_real = st.number_input("Kilométrage réalisé", min_value=0, step=500)
            statut = st.selectbox("Statut", ["Planifié","Réalisé","Annulé"])
            technicien = st.text_input("Technicien", key="prev_tech")
            cout = st.number_input("Coût (DA)", min_value=0.0, step=100.0)
            obs = st.text_area("Observations", height=80, key="prev_obs")

        if st.button("✅ Enregistrer", type="primary"):
            df_v = query("SELECT id FROM vehicules WHERE matricule=?", (mat,))
            vid = int(df_v.iloc[0]["id"]) if not df_v.empty else None
            execute("""INSERT INTO maintenance_preventive
                (vehicule_id,matricule,type_maintenance,date_prevue,date_realisee,
                 km_prevu,km_realise,statut,technicien,cout,observations)
                VALUES (?,?,?,?,?,?,?,?,?,?,?)""",
                (vid,mat,type_m,str(date_prev),str(date_real),
                 km_prev,km_real,statut,technicien,cout,obs))
            st.success("✅ Maintenance préventive enregistrée !")
            st.rerun()

# ═══════════════════════════════════════════════════
# SECTION 5 – RÉPARATIONS
# ═══════════════════════════════════════════════════
elif section == "🔨 Réparations":
    st.markdown('<div class="section-title">Réparations – Internes & Externes</div>', unsafe_allow_html=True)
    tab1, tab2 = st.tabs(["📋 Historique réparations", "➕ Nouvelle réparation"])

    with tab1:
        df_rep = query("""SELECT r.*, v.marque FROM reparations r
                          LEFT JOIN vehicules v ON r.vehicule_id=v.id
                          ORDER BY r.date_entree DESC""")
        if not df_rep.empty:
            type_f = st.selectbox("Filtrer par type", ["Tous","Interne","Externe"])
            if type_f != "Tous":
                df_rep = df_rep[df_rep["type_reparation"] == type_f]
            st.dataframe(df_rep, use_container_width=True, height=420)
            total_cout = df_rep["cout_total"].sum()
            st.info(f"💰 Coût total : **{total_cout:,.0f} DA**")
        else:
            st.info("Aucune réparation enregistrée.")

    with tab2:
        mats = matricule_options()
        col1, col2 = st.columns(2)
        with col1:
            mat = st.selectbox("Véhicule *", mats)
            type_r = st.selectbox("Type de réparation *", ["Interne","Externe"])
            date_ent = st.date_input("Date d'entrée *", value=date.today())
            date_sort = st.date_input("Date de sortie")
            desc = st.text_area("Description des travaux *", height=100)
            pieces = st.text_area("Pièces changées", height=80)
        with col2:
            prestataire = st.text_input("Prestataire (si externe)", key="rep_presta")
            bon_cmd = st.text_input("N° Bon de commande", key="rep_bon")
            technicien = st.text_input("Technicien (si interne)")
            cout_p = st.number_input("Coût pièces (DA)", min_value=0.0, step=100.0)
            cout_mo = st.number_input("Coût main d'œuvre (DA)", min_value=0.0, step=100.0)
            statut = st.selectbox("Statut", ["En cours","Terminé","En attente pièces"])
            remarques = st.text_area("Remarques", height=60, key="rep_remarques")

        cout_total = cout_p + cout_mo
        st.metric("💰 Coût total calculé", f"{cout_total:,.0f} DA")

        if st.button("✅ Enregistrer la réparation", type="primary"):
            if not mat or not desc:
                st.error("Véhicule et description sont obligatoires !")
            else:
                df_v = query("SELECT id FROM vehicules WHERE matricule=?", (mat,))
                vid = int(df_v.iloc[0]["id"]) if not df_v.empty else None
                execute("""INSERT INTO reparations
                    (vehicule_id,matricule,type_reparation,date_entree,date_sortie,description,
                     pieces_changees,prestataire,bon_commande,cout_pieces,cout_main_oeuvre,
                     cout_total,statut,technicien,remarques)
                    VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                    (vid,mat,type_r,str(date_ent),str(date_sort),desc,pieces,prestataire,
                     bon_cmd,cout_p,cout_mo,cout_total,statut,technicien,remarques))
                st.success("✅ Réparation enregistrée !")
                st.rerun()

# ═══════════════════════════════════════════════════
# SECTION 6 – LAVAGE
# ═══════════════════════════════════════════════════
elif section == "🚿 Lavage":
    st.markdown('<div class="section-title">Lavage des véhicules</div>', unsafe_allow_html=True)
    tab1, tab2 = st.tabs(["📋 Historique lavage", "➕ Enregistrer un lavage"])

    with tab1:
        df_lav = query("""SELECT l.*, v.marque FROM lavage l
                          LEFT JOIN vehicules v ON l.vehicule_id=v.id
                          ORDER BY l.date_lavage DESC""")
        if not df_lav.empty:
            st.dataframe(df_lav, use_container_width=True, height=400)
            st.info(f"Total lavages enregistrés : **{len(df_lav)}**")
        else:
            st.info("Aucun lavage enregistré.")

    with tab2:
        mats = matricule_options()
        col1, col2 = st.columns(2)
        with col1:
            mat = st.selectbox("Véhicule *", mats)
            date_lav = st.date_input("Date du lavage *", value=date.today())
            type_lav = st.selectbox("Type de lavage", [
                "Lavage extérieur","Lavage intérieur","Lavage complet",
                "Lavage haute pression","Dégraissage","Lavage châssis"])
        with col2:
            agent = st.text_input("Agent / Responsable")
            obs = st.text_area("Observations", height=100)

        if st.button("✅ Enregistrer le lavage", type="primary"):
            df_v = query("SELECT id FROM vehicules WHERE matricule=?", (mat,))
            vid = int(df_v.iloc[0]["id"]) if not df_v.empty else None
            execute("""INSERT INTO lavage (vehicule_id,matricule,date_lavage,type_lavage,agent,observations)
                       VALUES (?,?,?,?,?,?)""",
                    (vid, mat, str(date_lav), type_lav, agent, obs))
            st.success("✅ Lavage enregistré !")
            st.rerun()

# ═══════════════════════════════════════════════════
# SECTION 7 – HUILES & FLUIDES
# ═══════════════════════════════════════════════════
elif section == "🛢️ Huiles & Fluides":
    st.markdown('<div class="section-title">Huiles & Fluides – Hydraulique / Vérin / Moteur</div>', unsafe_allow_html=True)
    tab1, tab2 = st.tabs(["📋 Historique", "➕ Enregistrer une opération"])

    with tab1:
        df_h = query("""SELECT h.*, v.marque FROM huiles_fluides h
                        LEFT JOIN vehicules v ON h.vehicule_id=v.id
                        ORDER BY h.date_operation DESC""")
        if not df_h.empty:
            type_f = st.selectbox("Filtrer par type", ["Tous"] + df_h["type_operation"].unique().tolist())
            if type_f != "Tous":
                df_h = df_h[df_h["type_operation"] == type_f]
            st.dataframe(df_h, use_container_width=True, height=400)
        else:
            st.info("Aucune opération huile/fluide enregistrée.")

    with tab2:
        mats = matricule_options()
        col1, col2 = st.columns(2)
        with col1:
            mat = st.selectbox("Véhicule *", mats)
            type_op = st.selectbox("Type d'opération *", [
                "Ajout huile hydraulique",
                "Changement huile hydraulique",
                "Ajout huile vérin",
                "Changement huile vérin",
                "Vidange moteur (huile moteur)",
                "Ajout liquide de frein",
                "Ajout liquide de refroidissement",
                "Autre fluide"])
            produit = st.text_input("Produit / Référence")
            quantite = st.number_input("Quantité (litres)", min_value=0.0, step=0.5)
        with col2:
            date_op = st.date_input("Date de l'opération *", value=date.today())
            km_op = st.number_input("Kilométrage", min_value=0, step=100)
            prochain_km = st.number_input("Prochain changement (km)", min_value=0, step=500)
            technicien = st.text_input("Technicien")
            cout = st.number_input("Coût (DA)", min_value=0.0, step=100.0)
            obs = st.text_area("Observations", height=80)

        if st.button("✅ Enregistrer l'opération", type="primary"):
            df_v = query("SELECT id FROM vehicules WHERE matricule=?", (mat,))
            vid = int(df_v.iloc[0]["id"]) if not df_v.empty else None
            execute("""INSERT INTO huiles_fluides
                (vehicule_id,matricule,date_operation,type_operation,produit,quantite_litres,
                 km_operation,prochain_km,technicien,observations,cout)
                VALUES (?,?,?,?,?,?,?,?,?,?,?)""",
                (vid,mat,str(date_op),type_op,produit,quantite,km_op,prochain_km,technicien,obs,cout))
            st.success("✅ Opération huile/fluide enregistrée !")
            st.rerun()

# ═══════════════════════════════════════════════════
# SECTION 8 – FILTRES & FLEXIBLES
# ═══════════════════════════════════════════════════
elif section == "⚙️ Filtres & Flexibles":
    st.markdown('<div class="section-title">Filtres & Flexibles – Changements</div>', unsafe_allow_html=True)
    tab1, tab2 = st.tabs(["📋 Historique", "➕ Enregistrer un changement"])

    with tab1:
        df_ff = query("""SELECT f.*, v.marque FROM filtres_flexibles f
                         LEFT JOIN vehicules v ON f.vehicule_id=v.id
                         ORDER BY f.date_operation DESC""")
        if not df_ff.empty:
            st.dataframe(df_ff, use_container_width=True, height=400)
        else:
            st.info("Aucun changement filtre/flexible enregistré.")

    with tab2:
        mats = matricule_options()
        col1, col2 = st.columns(2)
        with col1:
            mat = st.selectbox("Véhicule *", mats)
            type_el = st.selectbox("Type d'élément *", [
                "Filtre à huile moteur",
                "Filtre à gasoil",
                "Filtre à air",
                "Filtre hydraulique",
                "Filtre à eau / habitacle",
                "Flexible hydraulique",
                "Flexible de frein",
                "Flexible de direction",
                "Flexible de benne",
                "Flexible de lève-benne",
                "Courroie",
                "Autre filtre / flexible"])
            reference = st.text_input("Référence / N° de pièce")
            fournisseur = st.text_input("Fournisseur")
        with col2:
            date_op = st.date_input("Date de changement *", value=date.today())
            km_ch = st.number_input("Kilométrage au changement", min_value=0, step=100)
            prochain_km = st.number_input("Prochain changement (km)", min_value=0, step=5000)
            technicien = st.text_input("Technicien")
            cout = st.number_input("Coût (DA)", min_value=0.0, step=100.0)
            obs = st.text_area("Observations", height=80)

        if st.button("✅ Enregistrer le changement", type="primary"):
            df_v = query("SELECT id FROM vehicules WHERE matricule=?", (mat,))
            vid = int(df_v.iloc[0]["id"]) if not df_v.empty else None
            execute("""INSERT INTO filtres_flexibles
                (vehicule_id,matricule,date_operation,type_element,reference,km_changement,
                 prochain_km,technicien,fournisseur,cout,observations)
                VALUES (?,?,?,?,?,?,?,?,?,?,?)""",
                (vid,mat,str(date_op),type_el,reference,km_ch,prochain_km,technicien,fournisseur,cout,obs))
            st.success("✅ Changement filtre/flexible enregistré !")
            st.rerun()

# ═══════════════════════════════════════════════════
# SECTION 9 – EXPORT / SYNCHRONISATION
# ═══════════════════════════════════════════════════
# ═══════════════════════════════════════════════════
# SECTION – PNEUMATIQUES
# ═══════════════════════════════════════════════════
elif section == "🔵 Pneumatiques":
    st.markdown('<div class="section-title">Pneumatiques – Gestion et Suivi</div>', unsafe_allow_html=True)
    tab1, tab2, tab3 = st.tabs(["📋 Historique", "➕ Enregistrer une opération", "📊 Résumé par véhicule"])

    with tab1:
        df_pneu = query("""SELECT p.*, v.marque, v.genre FROM pneumatiques p
                           LEFT JOIN vehicules v ON p.vehicule_id=v.id
                           ORDER BY p.date_operation DESC""")
        if not df_pneu.empty:
            mat_f = st.selectbox("Filtrer par matricule", ["Tous"] + sorted(df_pneu["matricule"].unique().tolist()))
            if mat_f != "Tous":
                df_pneu = df_pneu[df_pneu["matricule"] == mat_f]
            type_f = st.selectbox("Filtrer par opération", ["Tous","Montage","Démontage","Permutation","Contrôle pression","Réparation","Remplacement"])
            if type_f != "Tous":
                df_pneu = df_pneu[df_pneu["type_operation"] == type_f]
            st.dataframe(df_pneu, use_container_width=True, height=420)
            st.info(f"Total opérations : **{len(df_pneu)}** | Coût total : **{df_pneu['cout'].sum():,.0f} DA**")
        else:
            st.info("Aucune opération pneumatique enregistrée.")

    with tab2:
        mats = matricule_options()
        col1, col2 = st.columns(2)
        with col1:
            mat = st.selectbox("Véhicule *", mats)
            type_op = st.selectbox("Type d'opération *", [
                "Montage", "Démontage", "Permutation",
                "Contrôle pression", "Réparation pneu",
                "Remplacement (usure)", "Remplacement (crevaison)",
                "Remplacement (éclatement)", "Équilibrage", "Autre"])
            date_op = st.date_input("Date *", value=date.today())
            position = st.selectbox("Position sur le véhicule", [
                "Avant gauche (AG)", "Avant droit (AD)",
                "Arrière gauche intérieur (AGI)", "Arrière gauche extérieur (AGE)",
                "Arrière droit intérieur (ADI)", "Arrière droit extérieur (ADE)",
                "Roue de secours", "Toutes positions", "Autre"])
            marque_pneu = st.text_input("Marque du pneu (ex: Michelin, Continental)")
            dimension = st.text_input("Dimension (ex: 315/80 R22.5)")
            indice = st.text_input("Indice de charge/vitesse (ex: 156/150L)")
            num_serie = st.text_input("N° de série / DOT")
        with col2:
            etat_avant = st.selectbox("État avant opération", [
                "Neuf", "Bon", "Usé", "Crevé", "Éclaté", "Défectueux"])
            km_pose = st.number_input("Kilométrage à la pose", min_value=0, step=100)
            km_prevu = st.number_input("Km prévu pour remplacement", min_value=0, step=5000)
            pression_rec = st.number_input("Pression recommandée (bar)", min_value=0.0, step=0.5, value=8.5)
            pression_const = st.number_input("Pression constatée (bar)", min_value=0.0, step=0.1)
            fournisseur = st.text_input("Fournisseur")
            cout = st.number_input("Coût (DA)", min_value=0.0, step=100.0)
            technicien = st.text_input("Technicien")
            obs = st.text_area("Observations", height=80)

        if st.button("✅ Enregistrer l'opération pneumatique", type="primary"):
            df_v = query("SELECT id FROM vehicules WHERE matricule=?", (mat,))
            vid = int(df_v.iloc[0]["id"]) if not df_v.empty else None
            execute("""INSERT INTO pneumatiques
                (vehicule_id,matricule,date_operation,type_operation,position,marque_pneu,
                 dimension,indice_charge,num_serie,etat_avant,km_pose,km_prevu_remplacement,
                 pression_recommandee,pression_constatee,fournisseur,cout,technicien,observations)
                VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                (vid,mat,str(date_op),type_op,position,marque_pneu,dimension,indice,
                 num_serie,etat_avant,km_pose,km_prevu,pression_rec,pression_const,
                 fournisseur,cout,technicien,obs))
            st.success("✅ Opération pneumatique enregistrée !")
            st.rerun()

    with tab3:
        df_resume = query("""SELECT matricule, COUNT(*) as nb_operations,
                             SUM(CASE WHEN type_operation LIKE '%Remplacement%' THEN 1 ELSE 0 END) as remplacements,
                             SUM(cout) as cout_total
                             FROM pneumatiques GROUP BY matricule ORDER BY cout_total DESC""")
        if not df_resume.empty:
            df_resume.columns = ["Matricule","Nb opérations","Remplacements","Coût total (DA)"]
            st.dataframe(df_resume, use_container_width=True, hide_index=True)
            st.metric("💰 Coût total pneumatiques", f"{df_resume['Coût total (DA)'].sum():,.0f} DA")
        else:
            st.info("Aucune donnée disponible.")

# ═══════════════════════════════════════════════════
# SECTION – BATTERIES
# ═══════════════════════════════════════════════════
elif section == "🔋 Batteries":
    st.markdown('<div class="section-title">Batteries – Gestion et Suivi</div>', unsafe_allow_html=True)
    tab1, tab2, tab3 = st.tabs(["📋 Historique", "➕ Enregistrer une opération", "📊 État des batteries"])

    with tab1:
        df_bat = query("""SELECT b.*, v.marque, v.genre FROM batteries b
                          LEFT JOIN vehicules v ON b.vehicule_id=v.id
                          ORDER BY b.date_operation DESC""")
        if not df_bat.empty:
            mat_f = st.selectbox("Filtrer par matricule", ["Tous"] + sorted(df_bat["matricule"].unique().tolist()))
            if mat_f != "Tous":
                df_bat = df_bat[df_bat["matricule"] == mat_f]
            st.dataframe(df_bat, use_container_width=True, height=420)
            st.info(f"Total opérations : **{len(df_bat)}** | Coût total : **{df_bat['cout'].sum():,.0f} DA**")
        else:
            st.info("Aucune opération batterie enregistrée.")

    with tab2:
        mats = matricule_options()
        col1, col2 = st.columns(2)
        with col1:
            mat = st.selectbox("Véhicule *", mats)
            type_op = st.selectbox("Type d'opération *", [
                "Remplacement batterie",
                "Contrôle tension",
                "Recharge batterie",
                "Démarrage assisté",
                "Nettoyage bornes",
                "Test batterie",
                "Autre"])
            date_op = st.date_input("Date *", value=date.today())
            marque_bat = st.text_input("Marque de la batterie (ex: Varta, Bosch, Tudor)")
            reference = st.text_input("Référence / Modèle")
            capacite = st.number_input("Capacité (Ah)", min_value=0, step=10, value=100)
        with col2:
            tension_v = st.selectbox("Tension nominale (V)", [12, 24], index=1)
            tension_mes = st.number_input("Tension mesurée (V)", min_value=0.0, step=0.1, value=24.0)
            etat = st.selectbox("État de la batterie", [
                "Neuve", "Bonne", "Faible", "Défectueuse",
                "À remplacer", "Hors service"])
            km_pose = st.number_input("Kilométrage à la pose", min_value=0, step=100)
            date_verif = st.date_input("Prochaine vérification prévue")
            fournisseur = st.text_input("Fournisseur")
            cout = st.number_input("Coût (DA)", min_value=0.0, step=100.0)
            technicien = st.text_input("Technicien")
            obs = st.text_area("Observations", height=80)

        if st.button("✅ Enregistrer l'opération batterie", type="primary"):
            df_v = query("SELECT id FROM vehicules WHERE matricule=?", (mat,))
            vid = int(df_v.iloc[0]["id"]) if not df_v.empty else None
            execute("""INSERT INTO batteries
                (vehicule_id,matricule,date_operation,type_operation,marque_batterie,
                 reference,capacite_ah,tension_v,tension_mesuree,etat,km_pose,
                 date_prochaine_verification,fournisseur,cout,technicien,observations)
                VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                (vid,mat,str(date_op),type_op,marque_bat,reference,capacite,
                 tension_v,tension_mes,etat,km_pose,str(date_verif),
                 fournisseur,cout,technicien,obs))
            st.success("✅ Opération batterie enregistrée !")
            st.rerun()

    with tab3:
        df_etat = query("""SELECT matricule,
                           MAX(date_operation) as derniere_op,
                           marque_batterie, capacite_ah, tension_v,
                           tension_mesuree, etat, date_prochaine_verification,
                           SUM(cout) as cout_total
                           FROM batteries
                           GROUP BY matricule ORDER BY matricule""")
        if not df_etat.empty:
            st.markdown("**État actuel des batteries par véhicule**")
            # Colorer les états critiques
            def color_etat(val):
                if val in ["Défectueuse","Hors service","À remplacer"]:
                    return "background-color: #ffebee; color: #b71c1c"
                elif val == "Faible":
                    return "background-color: #fff3e0; color: #e65100"
                elif val in ["Neuve","Bonne"]:
                    return "background-color: #e8f5e9; color: #2e7d32"
                return ""
            st.dataframe(df_etat.style.applymap(color_etat, subset=["etat"]),
                        use_container_width=True, hide_index=True)

            # Alertes batteries faibles
            df_alerte = df_etat[df_etat["etat"].isin(["Défectueuse","Hors service","À remplacer","Faible"])]
            if not df_alerte.empty:
                st.warning(f"⚠️ **{len(df_alerte)} véhicule(s)** avec batterie en mauvais état !")
                st.dataframe(df_alerte[["matricule","etat","tension_mesuree","marque_batterie"]],
                            use_container_width=True, hide_index=True)
        else:
            st.info("Aucune donnée batterie disponible.")

# ═══════════════════════════════════════════════════
# SECTION – CARBURANT
# ═══════════════════════════════════════════════════
elif section == "⛽ Carburant":
    st.markdown('<div class="section-title">Carburant – Suivi des pleins et consommation</div>', unsafe_allow_html=True)
    tab1, tab2, tab3, tab4 = st.tabs(["📋 Historique", "➕ Enregistrer un plein", "📊 Statistiques", "📄 Rapport PDF"])

    with tab1:
        df_carb = query("""SELECT c.*, v.marque, v.genre FROM carburant c
                           LEFT JOIN vehicules v ON c.vehicule_id=v.id
                           ORDER BY c.date_plein DESC""")
        if not df_carb.empty:
            col_f1, col_f2, col_f3 = st.columns(3)
            with col_f1:
                mat_f = st.selectbox("Matricule", ["Tous"] + sorted(df_carb["matricule"].unique().tolist()), key="carb_mat")
            with col_f2:
                mois_list = ["Tous"] + sorted(df_carb["date_plein"].str[:7].unique().tolist(), reverse=True)
                mois_f = st.selectbox("Mois", mois_list, key="carb_mois")
            with col_f3:
                chauf_f = st.selectbox("Chauffeur", ["Tous"] + sorted(df_carb["chauffeur"].dropna().unique().tolist()), key="carb_chauf")

            df_show = df_carb.copy()
            if mat_f != "Tous": df_show = df_show[df_show["matricule"] == mat_f]
            if mois_f != "Tous": df_show = df_show[df_show["date_plein"].str[:7] == mois_f]
            if chauf_f != "Tous": df_show = df_show[df_show["chauffeur"] == chauf_f]

            cols_show = ["date_plein","matricule","marque","chauffeur","km_compteur",
                        "km_parcourus","litres","prix_litre","montant_total",
                        "consommation_100km","station","bon_numero","observations"]
            cols_show = [c for c in cols_show if c in df_show.columns]
            st.dataframe(df_show[cols_show], use_container_width=True, height=400)

            c1,c2,c3,c4 = st.columns(4)
            c1.metric("Total pleins", len(df_show))
            c2.metric("Total litres", f"{df_show['litres'].sum():,.1f} L")
            c3.metric("Coût total", f"{df_show['montant_total'].sum():,.0f} DA")
            c4.metric("Conso moy.", f"{df_show['consommation_100km'].mean():.1f} L/100km" if df_show['consommation_100km'].mean() > 0 else "N/A")
        else:
            st.info("Aucun plein enregistré.")

    with tab2:
        mats = matricule_options()
        col1, col2 = st.columns(2)
        with col1:
            mat = st.selectbox("Véhicule *", mats, key="carb_add_mat")
            # Récupérer dernier km
            df_last = query("SELECT km_compteur FROM carburant WHERE matricule=? ORDER BY date_plein DESC LIMIT 1", (mat,))
            last_km = int(df_last.iloc[0]["km_compteur"]) if not df_last.empty else 0
            if last_km > 0:
                st.info(f"Dernier kilométrage enregistré : **{last_km:,} km**")

            date_plein = st.date_input("Date du plein *", value=date.today())
            heure = st.text_input("Heure (ex: 08:30)", "08:00")
            chauffeur = st.text_input("Chauffeur *")
            type_carb = st.selectbox("Type de carburant", ["Gasoil","Sans plomb 95","Sans plomb 98","GPL","Autre"])
            plein_complet = st.checkbox("Plein complet", value=True)
        with col2:
            km_compteur = st.number_input("Kilométrage compteur actuel *", min_value=0, step=1, value=last_km)
            km_parcourus = km_compteur - last_km if last_km > 0 else st.number_input("Km parcourus depuis dernier plein", min_value=0, step=1)
            if last_km > 0 and km_compteur > last_km:
                km_parcourus = km_compteur - last_km
                st.success(f"Km parcourus calculés : **{km_parcourus:,} km**")
            litres = st.number_input("Litres *", min_value=0.0, step=0.5)
            prix_litre = st.number_input("Prix au litre (DA) *", min_value=0.0, step=0.5, value=25.0)
            montant = round(litres * prix_litre, 2)
            st.metric("💰 Montant total", f"{montant:,.0f} DA")
            conso = round((litres / km_parcourus) * 100, 2) if km_parcourus > 0 and litres > 0 else 0
            if conso > 0:
                st.metric("⛽ Consommation", f"{conso:.1f} L/100km")
            station = st.text_input("Station / Lieu ravitaillement")
            bon_num = st.text_input("N° Bon de carburant")
            obs = st.text_area("Observations", height=60)

        if st.button("✅ Enregistrer le plein", type="primary"):
            if not mat or litres == 0:
                st.error("Véhicule et litres sont obligatoires !")
            else:
                df_v = query("SELECT id FROM vehicules WHERE matricule=?", (mat,))
                vid = int(df_v.iloc[0]["id"]) if not df_v.empty else None
                execute("""INSERT INTO carburant
                    (vehicule_id,matricule,date_plein,heure,chauffeur,km_compteur,km_parcourus,
                     litres,prix_litre,montant_total,type_carburant,station,bon_numero,
                     plein_complet,consommation_100km,observations)
                    VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                    (vid,mat,str(date_plein),heure,chauffeur,km_compteur,km_parcourus,
                     litres,prix_litre,montant,type_carb,station,bon_num,
                     int(plein_complet),conso,obs))
                # Mettre à jour kilométrage véhicule
                execute("UPDATE vehicules SET kilometrage=? WHERE matricule=?", (km_compteur, mat))
                st.success(f"✅ Plein enregistré ! {litres}L → {montant:,.0f} DA")
                st.rerun()

    with tab3:
        df_stat = query("""SELECT c.matricule, v.marque,
                           COUNT(*) as nb_pleins,
                           SUM(c.litres) as total_litres,
                           SUM(c.montant_total) as cout_total,
                           AVG(c.consommation_100km) as conso_moy,
                           SUM(c.km_parcourus) as total_km
                           FROM carburant c
                           LEFT JOIN vehicules v ON c.vehicule_id=v.id
                           GROUP BY c.matricule ORDER BY cout_total DESC""")
        if not df_stat.empty:
            st.markdown("### 📊 Consommation par véhicule")
            df_stat.columns = ["Matricule","Marque","Pleins","Litres total","Coût total (DA)","Conso moy L/100","Km total"]
            df_stat["Coût/km (DA)"] = (df_stat["Coût total (DA)"] / df_stat["Km total"]).round(2)
            st.dataframe(df_stat, use_container_width=True, hide_index=True)

            st.markdown("### 📅 Consommation mensuelle")
            df_mois = query("""SELECT strftime('%Y-%m', date_plein) as mois,
                               SUM(litres) as litres, SUM(montant_total) as cout,
                               COUNT(*) as pleins
                               FROM carburant GROUP BY mois ORDER BY mois""")
            if not df_mois.empty:
                st.dataframe(df_mois, use_container_width=True, hide_index=True)
        else:
            st.info("Aucune statistique disponible.")

    with tab4:
        st.markdown("### 📄 Générer un rapport PDF carburant")
        col1, col2 = st.columns(2)
        with col1:
            mat_pdf = st.selectbox("Véhicule (ou tous)", ["Tous"] + matricule_options(), key="pdf_mat")
            periode = st.selectbox("Période", ["Ce mois", "Mois dernier", "3 derniers mois", "6 derniers mois", "Toute la période"])
        with col2:
            titre_pdf = st.text_input("Titre du rapport", "Rapport Carburant – VNSA Mahelma")
            st.markdown("<br>", unsafe_allow_html=True)
            gen_pdf = st.button("📄 Générer le rapport PDF", type="primary")

        if gen_pdf:
            from datetime import timedelta
            today_d = date.today()
            if periode == "Ce mois":
                date_debut = today_d.replace(day=1)
                date_fin = today_d
            elif periode == "Mois dernier":
                first = today_d.replace(day=1)
                date_fin = first - timedelta(days=1)
                date_debut = date_fin.replace(day=1)
            elif periode == "3 derniers mois":
                date_debut = (today_d - timedelta(days=90))
                date_fin = today_d
            elif periode == "6 derniers mois":
                date_debut = (today_d - timedelta(days=180))
                date_fin = today_d
            else:
                date_debut = date(2020,1,1)
                date_fin = today_d

            sql = "SELECT c.*, v.marque, v.genre FROM carburant c LEFT JOIN vehicules v ON c.vehicule_id=v.id WHERE c.date_plein BETWEEN ? AND ?"
            params_pdf = [str(date_debut), str(date_fin)]
            if mat_pdf != "Tous":
                sql += " AND c.matricule=?"
                params_pdf.append(mat_pdf)
            sql += " ORDER BY c.matricule, c.date_plein"
            df_pdf = query(sql, params_pdf)

            if df_pdf.empty:
                st.warning("Aucune donnée pour cette période.")
            else:
                pdf_bytes = _generate_carburant_pdf(df_pdf, titre_pdf, str(date_debut), str(date_fin))
                fname_pdf = f"rapport_carburant_{datetime.now().strftime('%Y%m%d_%H%M')}.pdf"
                st.download_button("⬇️ Télécharger le PDF", pdf_bytes, fname_pdf, "application/pdf")
                st.success(f"✅ Rapport généré : {len(df_pdf)} enregistrements")

# ═══════════════════════════════════════════════════
# SECTION – EXPORT PDF GLOBAL
# ═══════════════════════════════════════════════════
elif section == "📄 Export PDF":
    st.markdown('<div class="section-title">Export PDF – Rapports officiels</div>', unsafe_allow_html=True)

    rapport = st.selectbox("Type de rapport", [
        "Fiche technique flotte complète",
        "Rapport carburant",
        "Rapport maintenance curative",
        "Rapport réparations",
        "Rapport pneumatiques",
        "Rapport batteries",
        "Rapport filtres & flexibles",
        "Rapport lavage",
    ])

    col1, col2 = st.columns(2)
    with col1:
        mat_g = st.selectbox("Véhicule", ["Tous"] + matricule_options())
        date_du = st.date_input("Du", value=date.today().replace(day=1))
    with col2:
        titre_g = st.text_input("Titre", f"Rapport VNSA – {rapport}")
        date_au = st.date_input("Au", value=date.today())

    if st.button("📄 Générer le PDF", type="primary"):
        table_map = {
            "Fiche technique flotte complète": ("vehicules", None),
            "Rapport carburant": ("carburant", "date_plein"),
            "Rapport maintenance curative": ("maintenance_curative", "date_panne"),
            "Rapport réparations": ("reparations", "date_entree"),
            "Rapport pneumatiques": ("pneumatiques", "date_operation"),
            "Rapport batteries": ("batteries", "date_operation"),
            "Rapport filtres & flexibles": ("filtres_flexibles", "date_operation"),
            "Rapport lavage": ("lavage", "date_lavage"),
        }
        tbl, date_col = table_map[rapport]
        if date_col:
            sql = f"SELECT * FROM {tbl} WHERE {date_col} BETWEEN ? AND ?"
            params_g = [str(date_du), str(date_au)]
            if mat_g != "Tous":
                sql += " AND matricule=?"
                params_g.append(mat_g)
        else:
            sql = f"SELECT * FROM {tbl}"
            params_g = []
            if mat_g != "Tous":
                sql += " WHERE matricule=?"
                params_g.append(mat_g)

        df_g = query(sql, params_g)
        if df_g.empty:
            st.warning("Aucune donnée pour ces critères.")
        else:
            pdf_bytes = _generate_generic_pdf(df_g, titre_g, str(date_du), str(date_au))
            fname = f"rapport_{tbl}_{datetime.now().strftime('%Y%m%d_%H%M')}.pdf"
            st.download_button("⬇️ Télécharger le PDF", pdf_bytes, fname, "application/pdf")
            st.success(f"✅ {len(df_g)} enregistrements exportés en PDF")

elif section == "📤 Export / Sync":
    st.markdown('<div class="section-title">Export & Synchronisation des données</div>', unsafe_allow_html=True)

    st.info("""
    **Mode hors connexion :** Toutes les données sont stockées localement dans `flotte_vnsa.db`.
    Pour synchroniser entre plusieurs PCs, utilisez l'export/import ci-dessous.
    """)

    tables = {
        "vehicules": "Fiche technique flotte",
        "maintenance_curative": "Maintenance curative",
        "maintenance_preventive": "Maintenance préventive",
        "reparations": "Réparations",
        "lavage": "Lavage",
        "huiles_fluides": "Huiles & Fluides",
        "filtres_flexibles": "Filtres & Flexibles",
        "pneumatiques": "Pneumatiques",
        "batteries": "Batteries",
        "carburant": "Carburant",
    }

    st.markdown("### 📥 Exporter les données")
    col1, col2 = st.columns(2)
    with col1:
        table_sel = st.selectbox("Table à exporter", list(tables.keys()),
                                  format_func=lambda k: tables[k])
        fmt = st.radio("Format", ["CSV","JSON"])
    with col2:
        df_exp = query(f"SELECT * FROM {table_sel}")
        st.info(f"**{len(df_exp)} enregistrements** dans '{tables[table_sel]}'")
        if fmt == "CSV":
            data = df_exp.to_csv(index=False).encode("utf-8")
            mime = "text/csv"
            ext = "csv"
        else:
            data = df_exp.to_json(orient="records", force_ascii=False, indent=2).encode("utf-8")
            mime = "application/json"
            ext = "json"
        fname = f"flotte_{table_sel}_{datetime.now().strftime('%Y%m%d_%H%M')}.{ext}"
        st.download_button(f"⬇️ Exporter {tables[table_sel]}", data, fname, mime)

    st.markdown("---")
    st.markdown("### 📤 Exporter TOUT (backup complet JSON)")
    all_data = {}
    for tbl in tables:
        all_data[tbl] = query(f"SELECT * FROM {tbl}").to_dict(orient="records")
    backup = json.dumps(all_data, ensure_ascii=False, indent=2, default=str).encode("utf-8")
    fname_bkp = f"backup_flotte_vnsa_{datetime.now().strftime('%Y%m%d_%H%M%S')}.json"
    st.download_button("⬇️ Télécharger le backup complet", backup, fname_bkp, "application/json")

    st.markdown("---")
    st.markdown("### 📂 Importer des données (CSV)")
    table_imp = st.selectbox("Table destination", list(tables.keys()),
                              format_func=lambda k: tables[k], key="imp_table")
    uploaded = st.file_uploader("Choisir un fichier CSV", type=["csv"])
    if uploaded:
        try:
            df_imp = pd.read_csv(uploaded)
            st.dataframe(df_imp.head(5))
            if st.button("✅ Importer dans la base"):
                conn = get_conn()
                df_imp.to_sql(table_imp, conn, if_exists="append", index=False)
                conn.close()
                st.success(f"✅ {len(df_imp)} lignes importées dans '{tables[table_imp]}'")
        except Exception as e:
            st.error(f"Erreur lors de l'import : {e}")

    st.markdown("---")
    st.markdown("### 📁 Localisation de la base de données")
    st.code(os.path.abspath(DB_PATH))
    st.markdown("""
    > Pour **synchroniser** entre plusieurs postes :
    > 1. Exportez le backup complet (JSON) depuis le PC principal
    > 2. Copiez le fichier `flotte_vnsa.db` sur une clé USB
    > 3. Remplacez le fichier sur l'autre PC
    >
    > Ou utilisez un dossier **partagé réseau** / **OneDrive** / **Google Drive** comme emplacement du fichier `.db`
    """)

# FOOTER
st.markdown("---")
st.markdown(
    "<div style='text-align:center;color:#888;font-size:0.8rem'>"
    "🚛 Application Gestion de Flotte · VNSA / Mahelma · Fonctionne hors connexion · 2024"
    "</div>",
    unsafe_allow_html=True
)

