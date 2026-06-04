# ==============================================================================
# SECTION 1: IMPORTS
# ==============================================================================
# -- Modules Standard de Python --
import os
import sqlite3
import re
from datetime import datetime, date, timedelta
from io import BytesIO
import base64
import time

# -- Modules Flask --
from flask import Flask, render_template, request, redirect, url_for, flash, make_response

# -- Modules pour le traitement des fichiers --
from werkzeug.utils import secure_filename
import pandas as pd

# -- Modules pour la génération du PDF --
from xhtml2pdf import pisa

# -- Modules pour la génération des graphiques en image --
import matplotlib
matplotlib.use('Agg')  # Important: doit être avant l'import de pyplot pour les environnements sans affichage
import matplotlib.pyplot as plt

import numpy as np

# ==============================================================================
# SECTION 2: CONFIGURATION DE L'APPLICATION FLASK
# ==============================================================================
app = Flask(__name__)

# --- AJOUTEZ CE BLOC DE CODE CI-DESSOUS ---
@app.template_filter('format_date_fr')
def format_date_fr(value):
    """
    Filtre Jinja personnalisé pour formater une date 'AAAA-MM-JJ' en 'JJ-MM-AAAA'.
    """
    if not value: # Gère le cas où la date est vide ou None
        return ""
    try:
        # Convertit la chaîne de caractères en objet date
        dt_obj = datetime.strptime(str(value), '%Y-%m-%d')
        # Formate cet objet date dans le format français
        return dt_obj.strftime('%d-%m-%Y')
    except (ValueError, TypeError):
        # Si le format n'est pas bon, on retourne la valeur originale pour éviter de planter
        return value
# --- FIN DE L'AJOUT ---

# --- Définition des chemins et constantes ---
BASE_DIR = os.path.abspath(os.path.dirname(__file__))
UPLOAD_FOLDER = os.path.join(BASE_DIR, 'uploads')
DATABASE_FILE = os.path.join(BASE_DIR, 'ma_base_de_donnees.db')
ALLOWED_EXTENSIONS = {'xlsx', 'xls'}

# --- Application de la configuration à l'instance Flask ---
app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['SECRET_KEY'] = 'une-cle-secrete-tres-complexe-et-unique-a-changer' # Clé pour sécuriser les messages flash

# --- Création du dossier d'uploads au démarrage s'il n'existe pas ---
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

# ==============================================================================
# SECTION 3: FONCTIONS UTILITAIRES (Base de Données, Dates, etc.)
# ==============================================================================
def get_db_connection():
    """Crée et retourne une connexion à la base de données SQLite."""
    conn = sqlite3.connect(DATABASE_FILE)
    conn.row_factory = sqlite3.Row  # Permet d'accéder aux colonnes par leur nom
    return conn

def init_db():
    """
    Initialise la base de données et crée les tables nécessaires si elles n'existent pas.
    """
    print("Initialisation de la base de données...")
    conn = get_db_connection()
    cursor = conn.cursor()

    # --- Tables pour le module Ticketing (EXISTANTES) ---
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS ticketing_categories_stats (
            id INTEGER PRIMARY KEY AUTOINCREMENT, entity TEXT NOT NULL,
            report_year INTEGER NOT NULL, report_month INTEGER NOT NULL,
            category_name TEXT NOT NULL, ticket_count INTEGER NOT NULL,
            processed_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    ''')
    print("Table 'ticketing_categories_stats' vérifiée/créée.")
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS ticketing_global_stats (
            id INTEGER PRIMARY KEY AUTOINCREMENT, entity TEXT NOT NULL,
            report_year INTEGER NOT NULL, report_month INTEGER NOT NULL,
            indicator_type TEXT NOT NULL, ticket_count INTEGER NOT NULL,
            processed_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    ''')
    print("Table 'ticketing_global_stats' vérifiée/créée.")

    # --- Table pour le module Infrastructure : Comptes Active Directory ---
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS infra_ad_comptes_stats (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            entity TEXT NOT NULL,                 -- "Ville" ou "Agglomeration"
            report_year INTEGER NOT NULL,         -- Année du rapport (ex: 2025)
            report_month INTEGER NOT NULL,        -- Mois du rapport (ex: 4 pour Avril)
            account_type TEXT NOT NULL,           -- "Physiques", "Generiques", "Externes"
            nbre_compte INTEGER NOT NULL,         -- Nombre de comptes
            processed_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP -- Date de l'insertion
        )
    ''')
    print("Table 'infra_ad_comptes_stats' vérifiée/créée.")

    # --- Table pour le module Infrastructure : Boites de Messagerie (Exchange) ---
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS infra_exchange_stats (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            entity TEXT NOT NULL,                 -- "Ville" ou "Agglomeration"
            report_year INTEGER NOT NULL,         -- Année du rapport (ex: 2025)
            report_month INTEGER NOT NULL,        -- Mois du rapport (ex: 4 pour Avril)
            nbre_boite INTEGER,                   -- Nombre de boîtes (col: "Nombre de Bals")
            volume_boite_go REAL,                 -- Volume en Go (col: "Volume consommé par les Bals en Go")
            processed_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP -- Date de l'insertion
        )
    ''')
    print("Table 'infra_exchange_stats' vérifiée/créée.")

    # --- Table pour Infrastructure Virtuelle : Répartition des VM ---
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS infra_vm_repartition (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            report_year INTEGER NOT NULL,
            report_month INTEGER NOT NULL,
            entity TEXT NOT NULL,         -- "Ville", "Agglomeration", "Mutualisee"
            vm_type TEXT NOT NULL,        -- "Production", "Management", "Test"
            vm_count INTEGER NOT NULL,
            processed_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    ''')
    print("Table 'infra_vm_repartition' vérifiée/créée.")

    # --- Table pour Infrastructure Virtuelle : Stats OS des VM ---
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS infra_vm_os_stats (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            report_year INTEGER NOT NULL,
            report_month INTEGER NOT NULL,
            entity TEXT NOT NULL,         -- "Ville", "Agglomeration", "Mutualisee"
            os_name_raw TEXT NOT NULL,    -- Nom brut de l'OS depuis Excel
            vm_count INTEGER NOT NULL,
            processed_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    ''')
    print("Table 'infra_vm_os_stats' vérifiée/créée.")
    
    # --- Table pour la gestion des dates EOL des OS ---
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS os_eol_manager (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            os_name_normalized TEXT NOT NULL UNIQUE, -- Nom normalisé de l'OS (ex: "Windows Server 2016")
            os_family TEXT NOT NULL,                -- "Windows", "Linux", etc.
            eol_date TEXT NOT NULL,                 -- Date EOL au format "YYYY-MM-DD"
            user_notes TEXT                         -- Notes optionnelles de l'utilisateur
        )
    ''')
    print("Table 'os_eol_manager' vérifiée/créée.")
    
    # --- Table pour Infrastructure Virtuelle : VMs Créées ---
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS infra_vms_creees (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            report_year INTEGER NOT NULL,         -- Année du "mois dernier"
            report_month INTEGER NOT NULL,        -- Mois du "mois dernier"
            vm_name TEXT NOT NULL,
            entity TEXT NOT NULL,                 -- "Ville", "Agglomeration", "Mutualisee"
            usage_description TEXT,
            vm_type TEXT NOT NULL,                -- "Production", "Management", "Test", etc.
            creation_date_str TEXT,               -- Date de création de la VM au format "YYYY-MM-DD"
            processed_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    ''')
    print("Table 'infra_vms_creees' vérifiée/créée.")
    
    # --- Table pour Infrastructure : Statistiques de Stockage ---
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS infra_storage_stats (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            report_year INTEGER NOT NULL,
            report_month INTEGER NOT NULL,
            cluster_name_raw TEXT NOT NULL,       -- Ex: "Cluster GDA", "Cluster HDV"
            entity TEXT NOT NULL,                 -- Ex: "Agglomeration", "Ville" (mappé depuis cluster_name_raw)
            total_size_gb INTEGER,                -- Depuis "Somme de TotalSize"
            used_size_gb INTEGER,                 -- Depuis "Somme de UseSize"
            processed_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    ''')
    print("Table 'infra_storage_stats' vérifiée/créée.")
    
     # --- Table pour Infrastructure : Statistiques des Postes de travail ---
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS infra_workstation_stats (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            entity TEXT NOT NULL,                 -- "Ville" ou "Agglomeration"
            report_year INTEGER NOT NULL,
            report_month INTEGER NOT NULL,
            win10_ad_count INTEGER,               -- "Nombre de Windows 10 sur Active Directory"
            win10_edr_count INTEGER,              -- "Nombre de Windows 10 sur WithSecure"
            win11_ad_count INTEGER,               -- "Nombre de Windows 11 sur Active Directory"
            win11_edr_count INTEGER,              -- "Nombre de Windows 11 sur WithSecure"
            processed_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    ''')
    print("Table 'infra_workstation_stats' vérifiée/créée.")
    
    # --- Table pour l'inventaire détaillé des OS (Production) ---
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS infra_os_inventory_prod (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            report_year INTEGER NOT NULL,
            report_month INTEGER NOT NULL,
            os_name TEXT NOT NULL,          -- Depuis la colonne "Nom Os"
            os_version TEXT,                -- Depuis la colonne "Version Os"
            server_count INTEGER NOT NULL,  -- Depuis la colonne "Nombre de lignes"
            processed_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    ''')
    print("Table 'infra_os_inventory_prod' vérifiée/créée.")
    
    # --- Table pour le Suivi des Activités du Service ---
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS service_activites (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            description TEXT NOT NULL,
            entity TEXT,
            progress_percentage INTEGER DEFAULT 0,
            date_debut TEXT NOT NULL,               -- Stocké au format "YYYY-MM-DD"
            date_fin TEXT,                          -- Peut être NULL
            statut TEXT NOT NULL CHECK(statut IN ("A l'étude", "En cours", "Terminé")),
            motif_fin TEXT,                         -- Renseigné si passage de "A l'étude" à "Terminé"
            observations TEXT,
            date_creation TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            date_derniere_modif TIMESTAMP
        )
    ''')
    print("Table 'service_activites' vérifiée/créée.")
    
    # --- Table pour le Suivi des Incidents Impactants ---
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS service_incidents (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            evenement TEXT NOT NULL,
            date_incident TEXT NOT NULL,         -- Stocké au format "YYYY-MM-DD"
            duree_indisponibilite TEXT,          -- Stocké au format "HH:MM"
            est_programme TEXT NOT NULL CHECK(est_programme IN ('Oui', 'Non')),
            population_impactee TEXT,
            ticket_numero INTEGER,
            processed_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    ''')
    print("Table 'service_incidents' vérifiée/créée.")

    conn.commit()
    conn.close()
    print("Initialisation de la base de données terminée.")

def get_global_available_years_for_filter(db_conn):
    """
    Récupère toutes les années uniques de toutes les tables de données pertinentes
    pour le filtre de date global.
    """
    all_years = set() 
    tables_to_check = [
        "ticketing_categories_stats", "ticketing_global_stats", 
        "infra_ad_comptes_stats", "infra_exchange_stats",
        "infra_vm_repartition", "infra_vm_os_stats"
    ]
    cursor = db_conn.cursor()
    for table_name in tables_to_check:
        try:
            # Vérifier si la table existe d'abord pour éviter les erreurs si elle n'est pas encore créée
            cursor.execute(f"SELECT name FROM sqlite_master WHERE type='table' AND name='{table_name}';")
            if cursor.fetchone():
                cursor.execute(f"SELECT DISTINCT report_year FROM {table_name} WHERE report_year IS NOT NULL")
                years_from_table = [row['report_year'] for row in cursor.fetchall()]
                for year_val in years_from_table:
                    all_years.add(year_val)
        except sqlite3.Error as e:
            print(f"Avertissement: Impossible de lire les années de la table {table_name} - {e}")

    if not all_years:
        return [datetime.now().year] 
    return sorted(list(all_years), reverse=True)

def get_available_years_months_from_db(db_conn, table_name):
    """Récupère les années et mois distincts disponibles dans une table."""
    cursor = db_conn.cursor()
    try:
        cursor.execute(f"SELECT DISTINCT report_year, report_month FROM {table_name} ORDER BY report_year DESC, report_month DESC")
        records = cursor.fetchall()
        distinct_years = sorted(list(set(r['report_year'] for r in records)), reverse=True)
        latest_year = records[0]['report_year'] if records else None
        latest_month = records[0]['report_month'] if records else None
        return distinct_years, latest_year, latest_month
    except sqlite3.Error:
        return [], None, None

def get_previous_period(year, month):
    """Calcule l'année et le mois précédents."""
    if month == 1: return year - 1, 12
    else: return year, month - 1

def get_trend_indicator(difference):
    """Retourne un indicateur de tendance (flèche) basé sur la différence."""
    if difference > 0:
        return '↑'
    elif difference < 0:
        return '↓'
    else:
        return '→'
    
def get_last_n_months_periods(year, month, n=6):
    """
    Génère une liste des n dernières périodes (année, mois, étiquette)
    se terminant à la période year, month donnée.
    """
    periods = []
    current_y, current_m = year, month
    for _ in range(n):
        periods.append({
            "year": current_y,
            "month": current_m,
            "label": f"{current_m:02d}/{current_y}" # Format MM/AAAA
        })
        # Aller au mois précédent
        if current_m == 1:
            current_m = 12
            current_y -= 1
        else:
            current_m -= 1
    return periods[::-1] # Inverser pour avoir du plus ancien au plus récent

def fichier_autorise(filename):
    """Vérifie si l'extension du fichier est autorisée."""
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

# --- Fonctions pour récupérer des données spécifiques (Getters) ---
def get_global_ticket_stat(db_conn, entity, indicator_type, year, month):
    """Récupère une statistique globale de ticket pour une entité, un type, et une période donnés."""
    cursor = db_conn.cursor()
    cursor.execute('''
        SELECT ticket_count FROM ticketing_global_stats
        WHERE entity = ? AND indicator_type = ? AND report_year = ? AND report_month = ?
    ''', (entity, indicator_type, year, month))
    row = cursor.fetchone()
    return row['ticket_count'] if row else 0

def get_ad_comptes_stat(db_conn, entity, account_type, year, month):
    """Récupère une statistique de comptes AD pour une entité, un type de compte, et une période."""
    cursor = db_conn.cursor()
    cursor.execute('''
        SELECT nbre_compte FROM infra_ad_comptes_stats
        WHERE entity = ? AND account_type = ? AND report_year = ? AND report_month = ?
    ''', (entity, account_type, year, month))
    row = cursor.fetchone()
    return row['nbre_compte'] if row else 0
    
def get_exchange_stats_for_period(db_conn, entity, year, month):
    """
    Récupère les stats Exchange (nbre_boite, volume_boite_go) 
    pour une entité et une période données.
    Retourne un dictionnaire avec les deux valeurs, ou des zéros si pas de données.
    """
    cursor = db_conn.cursor()
    cursor.execute('''
        SELECT nbre_boite, volume_boite_go FROM infra_exchange_stats
        WHERE entity = ? AND report_year = ? AND report_month = ?
    ''', (entity, year, month))
    row = cursor.fetchone()
    if row:
        return {"nbre_boite": row['nbre_boite'], "volume_boite_go": row['volume_boite_go']}
    else:
        return {"nbre_boite": 0, "volume_boite_go": 0.0}
        
def get_vm_repartition_stat(db_conn, entity, vm_type, year, month):
    """Récupère le nombre de VM pour une entité, un type et une période donnés."""
    cursor = db_conn.cursor()
    cursor.execute('''
        SELECT vm_count FROM infra_vm_repartition
        WHERE entity = ? AND vm_type = ? AND report_year = ? AND report_month = ?
    ''', (entity, vm_type, year, month))
    row = cursor.fetchone()
    return row['vm_count'] if row else 0
    
def get_storage_stats_for_entity(db_conn, entity, year, month):
    """Récupère les stats de stockage (total et utilisé)."""
    cursor = db_conn.cursor()
    cursor.execute('''SELECT total_size_gb, used_size_gb FROM infra_storage_stats WHERE entity = ? AND report_year = ? AND report_month = ?''', (entity, year, month))
    row = cursor.fetchone()
    if row: return {"total_size_gb": row['total_size_gb'], "used_size_gb": row['used_size_gb']}
    else: return {"total_size_gb": 0, "used_size_gb": 0}

# ==============================================================================
# SECTION 4: FONCTIONS DE PARSING ET NORMALISATION DE DONNÉES
# ==============================================================================
def normalize_windows_os_name(os_name_raw):
    """
    Tente de normaliser un nom d'OS Windows et d'extraire une version "propre".
    Exemple: "Microsoft Windows Server 2016 (Standard)" -> "Windows Server 2016"
             "Microsoft Windows 10 Professionnel" -> "Windows 10"
             "Microsoft Windows 2016 or later" -> "Windows Server 2016" (par convention)
    Retourne le nom normalisé ou None si ce n'est pas un OS Windows pertinent.
    """
    os_name = os_name_raw.lower()

    # Ignorer le texte entre parenthèses
    os_name = re.sub(r'\s*\(.*\)\s*', '', os_name).strip()

    if not os_name.startswith("microsoft windows"):
        return None

    # Enlever "microsoft" au début
    os_name = os_name.replace("microsoft windows", "windows", 1).strip()

    # Cas spécifiques de normalisation (peut être étendu)
    # Pour "Windows 2016 or later" -> "Windows Server 2016"
    if "2016 or later" in os_name:
        # On suppose que c'est un serveur si "or later" est mentionné pour des versions comme 2016, 2019, 2022
        # Si le mot "server" n'est pas déjà là pour 2016, on l'ajoute.
        if "server" not in os_name and "2016" in os_name:
             os_name = os_name.replace("2016", "server 2016").replace("  ", " ") # Eviter double espace
        else: # Pour les autres "or later" (ex: 2019 or later), on garde la version principale
             os_name = re.sub(r'\s+or later.*', '', os_name, flags=re.IGNORECASE).strip()


    # Essayer de capturer des motifs courants
    # Windows Server YYYY
    server_match = re.search(r"server\s*(\d{4})", os_name, re.IGNORECASE)
    if server_match:
        return f"Windows Server {server_match.group(1)}"

    # Windows XX (ex: Windows 10, Windows 11)
    desktop_match = re.search(r"(\d{1,2}(\.\d)?(\s*pro|enterprise|home)?)", os_name, re.IGNORECASE) # Cherche 10, 11, 8.1 etc.
    if desktop_match:
        version_number = re.match(r"(\d{1,2}(\.\d)?)", desktop_match.group(1).strip()) # Ré-extraire juste le nombre
        if version_number:
            return f"Windows {version_number.group(1)}"

    # Si "server" est dans le nom mais pas de YYYY détecté, on pourrait retourner une version générique
    # ou tenter d'extraire autre chose. Pour l'instant, on est assez strict.
    # Si c'est juste "windows" sans plus de détails, on retourne None pour ne pas le classer pour l'instant.
    if os_name == "windows": # Trop générique
        return None

    # Si on n'a pas pu bien normaliser mais que ça commence par "windows", on retourne la version nettoyée.
    # Cela peut nécessiter des ajustements en fonction de la variété de vos noms.
    # Pour être plus strict, on pourrait retourner None ici si aucun motif précis n'a été trouvé.
    # Pour l'instant, retournons ce qu'on a nettoyé si ça commence par windows.
    if os_name.startswith("windows"):
        # Capitaliser "Windows" et le premier mot après (ex: Server, ou le numéro)
        parts = os_name.split(" ", 1)
        if len(parts) > 1:
            return f"Windows {parts[1].capitalize()}"
        return "Windows" # En dernier recours, si juste "windows"

    return None # Par défaut, si non reconnu comme Windows pertinent

def categorize_linux_distro(os_name_raw):
    """
    Identifie et catégorise les distributions Linux spécifiées.
    "FreeBSD" est mappé à "Other".
    Retourne le nom de la catégorie ou None.
    """
    if not isinstance(os_name_raw, str): # S'assurer que c'est une chaîne
        return None

    name_lower = os_name_raw.lower()

    # Ordre important si certains noms sont des sous-chaînes d'autres
    if "centos" in name_lower:
        return "CentOS"
    elif "debian" in name_lower:
        return "Debian"
    elif "red hat" in name_lower or "rhel" in name_lower: # Red Hat Enterprise Linux
        return "Red Hat"
    elif "ubuntu" in name_lower:
        return "Ubuntu"
    elif "oracle linux" in name_lower:
        return "Oracle Linux"
    elif "freebsd" in name_lower: # FreeBSD est explicitement mappé à "Other"
        return "Autres" 
    # Pour l'instant, nous ne mettons pas d'autres distributions dans "Other"
    # à moins qu'elles ne soient explicitement nommées "Other" dans vos données sources.
    # Si "Other" est une catégorie que vous attendez des données sources :
    elif "other" in name_lower and "linux" in name_lower: # Pour capturer "Other Linux" par exemple
         return "Autres"

    return None # Si ce n'est pas l'une des distributions ciblées
    
def normalize_linux_os_name(os_name, os_version):
    """
    Normalise le nom d'une distribution Linux en combinant nom et version
    selon des règles spécifiques (Debian, Ubuntu) pour correspondre aux clés de la table EOL.
    """
    if not isinstance(os_name, str):
        return None
    
    name_lower = os_name.lower()
    version_str = str(os_version).strip() if pd.notna(os_version) else ""

    if "debian" in name_lower:
        # Extrait la partie numérique au début de la version (ex: "10" de "10 (buster)")
        match = re.match(r"(\d+)", version_str)
        if match:
            return f"Debian {match.group(1)}"
        return "Debian" # Fallback si aucune version numérique n'est trouvée

    elif "ubuntu" in name_lower:
        # Extrait les deux premières parties numériques (ex: "20.04" de "20.04.2 LTS")
        match = re.match(r"(\d+\.\d+)", version_str)
        if match:
            return f"Ubuntu {match.group(1)}"
        return "Ubuntu" # Fallback si aucun format X.Y n'est trouvé

    # Conserver la logique pour les autres distributions
    elif "centos" in name_lower:
        match = re.match(r"(\d+)", version_str)
        if match:
            return f"CentOS {match.group(1)}" # ex: "CentOS 7"
        return "CentOS"
    
    elif "red hat" in name_lower or "rhel" in name_lower:
        return "Red Hat" # Peut être affiné plus tard si vous gérez les versions EOL de Red Hat
    
    elif "oracle linux" in name_lower:
        return "Oracle Linux"
    
    elif "freebsd" in name_lower or ("other" in name_lower and "linux" in name_lower):
        return "Autres" # Regrouper FreeBSD et "Other Linux" dans "Autres"
    
    return None

def parse_ticketing_filename(filename):
    """
    Analyse un nom de fichier pour déterminer s'il appartient au module Ticketing
    et en extrait les informations pertinentes (type, entité, date).

    Args:
        filename (str): Le nom du fichier à analyser.

    Returns:
        dict: Un dictionnaire avec 'file_type', 'entity', 'year', 'month' si le nom correspond,
              sinon None.
    """
    # Regex pour les fichiers "graphique_tickets_par_categorie_..."
    # Ex: graphique_tickets_par_categorie_du_mois_precedent_ville_2025-04-18T...xlsx
    match_categories = re.search(
        r"graphique_tickets_par_categorie.*?_(ville|agglomerations?)_(\d{4})-(\d{2})-\d{2}T.*\.xlsx?", 
        filename, 
        re.IGNORECASE  # Ignorer la casse pour "ville" / "agglomeration"
    )
    if match_categories:
        entity_raw = match_categories.group(1).lower()
        entity = "Agglomeration" if "agglomeration" in entity_raw else "Ville"
        return {
            "file_type": "ticketing_categories",
            "entity": entity,
            "year": int(match_categories.group(2)),
            "month": int(match_categories.group(3))
        }

    # Regex pour les fichiers "tickets_mois_precedent_..." (ouverts)
    # Ex: tickets_mois_precedent_ville_2025-04-18T...xlsx
    match_ouverts = re.search(
        r"tickets_mois_precedent_(?!resolus_)(ville|agglomerations?)_(\d{4})-(\d{2})-\d{2}T.*\.xlsx?", 
        filename, 
        re.IGNORECASE
    )
    if match_ouverts:
        entity_raw = match_ouverts.group(1).lower()
        entity = "Agglomeration" if "agglomeration" in entity_raw else "Ville"
        return {
            "file_type": "ticketing_global_ouverts",
            "entity": entity,
            "year": int(match_ouverts.group(2)),
            "month": int(match_ouverts.group(3))
        }

    # Regex pour les fichiers "tickets_resolus_mois_precedent_..."
    # Ex: tickets_resolus_mois_precedent_ville_2025-04-18T...xlsx
    match_resolus = re.search(
        r"tickets_resolus_mois_precedent_(ville|agglomerations?)_(\d{4})-(\d{2})-\d{2}T.*\.xlsx?", 
        filename, 
        re.IGNORECASE
    )
    if match_resolus:
        entity_raw = match_resolus.group(1).lower()
        entity = "Agglomeration" if "agglomeration" in entity_raw else "Ville"
        return {
            "file_type": "ticketing_global_resolus",
            "entity": entity,
            "year": int(match_resolus.group(2)),
            "month": int(match_resolus.group(3))
        }
        
    return None # Le nom de fichier ne correspond à aucun type de fichier Ticketing connu

def parse_ad_comptes_filename(filename):
    """Analyse un nom de fichier pour les comptes AD."""
    # Regex mise à jour pour être plus flexible sur "agglomeration"
    match = re.search(
        r"indicateurs_comptes_ad_(physiques|generiques|externes)_(ville|agglo|agglomerations?)_(\d{4})-(\d{2})-\d{2}T.*\.xlsx?",
        filename,
        re.IGNORECASE
    )
    if match:
        raw_account_type = match.group(1).lower()
        raw_entity = match.group(2).lower()
        
        account_type_map = {"physiques": "Physiques", "generiques": "Generiques", "externes": "Externes"}
        entity_map = {"ville": "Ville", "agglo": "Agglomeration", "agglomeration": "Agglomeration", "agglomerations": "Agglomeration"}

        account_type_db = account_type_map.get(raw_account_type)
        entity_db = entity_map.get(raw_entity)

        if not account_type_db or not entity_db: return None

        return {"file_module": "infra_ad_comptes", "entity": entity_db, "account_type": account_type_db, "year": int(match.group(3)), "month": int(match.group(4))}
    return None

def parse_exchange_filename(filename):
    """
    Analyse un nom de fichier pour déterminer s'il concerne les stats Exchange (boîtes de messagerie)
    et en extrait l'entité, l'année et le mois.
    """
    # Ex: indicateurs_exchange_agglomeration_2025-04-16T...xlsx
    # Ex: indicateurs_exchange_ville_2025-04-18T...xlsx
    match = re.search(
        r"indicateurs_exchange_(ville|agglomerations?)_(\d{4})-(\d{2})-\d{2}T.*\.xlsx?",
        filename,
        re.IGNORECASE
    )
    if match:
        raw_entity = match.group(1).lower()
        entity_map = {
            "ville": "Ville",
            "agglo": "Agglomeration", # Si jamais 'agglo' est utilisé dans le nom
            "agglomeration": "Agglomeration",  # << AJOUTER/MODIFIER CETTE LIGNE pour le mot complet
            "agglomerations": "Agglomeration"
        }
        entity_db = entity_map.get(raw_entity)

        if not entity_db: # Sécurité
            return None
            
        return {
            "file_module": "infra_exchange", # Pour identifier le module/type de traitement
            "entity": entity_db,
            "year": int(match.group(2)), # Année
            "month": int(match.group(3)) # Mois
        }
    return None

def parse_vm_repartition_filename(filename):
    """
    Analyse un nom de fichier pour 'repartition_machines_virtuelles_...'
    et en extrait l'année et le mois.
    L'entité et le type de VM sont dans le contenu du fichier.
    """
    # Ex: repartition_machines_virtuelles_2025-05-26T...xlsx
    match = re.search(
        r"repartition_machines_virtuelles_(\d{4})-(\d{2})-\d{2}T.*\.xlsx?",
        filename,
        re.IGNORECASE
    )
    if match:
        return {
            "file_module": "infra_vm_repartition",
            "year": int(match.group(1)),
            "month": int(match.group(2))
        }
    return None

def parse_vm_os_stats_filename(filename):
    """
    Analyse un nom de fichier pour 'repartition_os_serveurs_ENTITÉ_...'
    et en extrait l'entité, l'année et le mois.
    """
    # Ex: repartition_os_serveurs_agglomeration_2025-05-26T...xlsx
    # Ex: repartition_os_serveurs_mutualises_2025-05-26T...xlsx
    match = re.search(
        r"repartition_os_serveurs_(ville|agglo|agglomeration|agglomerations|mutualise|mutualises|mutualisee|mutualisées?)_(\d{4})-(\d{2})-\d{2}T.*\.xlsx?",
        filename,
        re.IGNORECASE
    )
    if match:
        raw_entity = match.group(1).lower()
        entity_map = {
            "ville": "Ville",
            "agglo": "Agglomeration",
            "agglomeration": "Agglomeration",
            "agglomerations": "Agglomeration",
            "mutualise": "Mutualisee",
            "mutualises": "Mutualisee",
            "mutualisee": "Mutualisee",
            "mutualisées": "Mutualisee" # Gérer l'accent et le 's'
        }
        entity_db = entity_map.get(raw_entity)

        if not entity_db:
            return None
            
        return {
            "file_module": "infra_vm_os",
            "entity": entity_db,
            "year": int(match.group(2)),
            "month": int(match.group(3))
        }
    return None

def parse_vms_creees_filename(filename):
    """
    Analyse 'liste_des_machines_virtuelles_crees_le_mois_dernier_YYYY-MM-DD...'
    et retourne le report_year et report_month (mois précédent la date du fichier).
    """
    # Ex: liste_des_machines_virtuelles_crees_le_mois_dernier_2025-04-18T...xlsx
    match = re.search(
        r"liste_des_machines_virtuelles_crees_le_mois_dernier_(\d{4})-(\d{2})-(\d{2})T.*\.xlsx?",
        filename,
        re.IGNORECASE
    )
    if match:
        report_year_val = int(match.group(1))  # Année directement depuis le nom de fichier
        report_month_val = int(match.group(2)) # Mois directement depuis le nom de fichier
        # file_day = int(match.group(3)) # Le jour n'est pas utilisé pour le report_period

        # Aucune soustraction de mois n'est faite. La période de rapport
        # correspond au mois du nom de fichier.
            
        return {
            "file_module": "infra_vms_creees",
            "report_year": report_year_val,
            "report_month": report_month_val
        }
    return None

def parse_storage_overview_filename(filename):
    """
    Analyse 'vue_de_d_ensemble_du_stockage_YYYY-MM-DD...'
    et en extrait l'année et le mois du rapport.
    """
    # Ex: vue_de_d_ensemble_du_stockage_2025-04-18T...xlsx
    match = re.search(
        r"vue_de_d_ensemble_du_stockage_(\d{4})-(\d{2})-\d{2}T.*\.xlsx?", # Le nom du fichier ne contient pas d'entité
        filename,
        re.IGNORECASE
    )
    if match:
        return {
            "file_module": "infra_storage", # Nouveau type de module
            "year": int(match.group(1)),
            "month": int(match.group(2))
        }
    return None

def parse_workstation_filename(filename):
    """
    Analyse 'indicateurs_postes_(ville|agglomeration)_...' et en extrait l'entité et la période.
    """
    match = re.search(
        r"indicateurs_postes_(ville|agglomeration)_(\d{4})-(\d{2})-\d{2}T.*\.xlsx?",
        filename,
        re.IGNORECASE
    )
    if match:
        raw_entity = match.group(1).lower()
        entity_map = {
            "ville": "Ville",
            "agglomeration": "Agglomeration"
        }
        entity_db = entity_map.get(raw_entity)
        if not entity_db:
            return None
            
        return {
            "file_module": "infra_workstation", # Nouveau type de module
            "entity": entity_db,
            "year": int(match.group(2)),
            "month": int(match.group(3))
        }
    return None
    
def parse_os_inventory_filename(filename):
    """
    Analyse 'liste_des_os_serveurs_YYYY-MM-DD...' et en extrait la période de rapport.
    """
    # Ex: liste_des_os_serveurs_2025-09-29T...xlsx
    match = re.search(
        r"liste_des_os_serveurs_(\d{4})-(\d{2})-\d{2}T.*\.xlsx?",
        filename,
        re.IGNORECASE
    )
    if match:
        return {
            "file_module": "infra_os_inventory",
            "year": int(match.group(1)),
            "month": int(match.group(2))
        }
    return None

# ==============================================================================
# SECTION 5: FONCTIONS DE TRAITEMENT DE FICHIERS (LOGIQUE MÉTIER)
# ==============================================================================
def process_ticketing_categories_file(db_conn, filepath, entity, report_year, report_month):
    """
    Traite un fichier Excel de statistiques de tickets par catégorie et insère les données
    dans la table 'ticketing_categories_stats'.
    Supprime les anciennes données pour la même entité, année et mois avant l'insertion.
    """
    try:
        df = pd.read_excel(filepath) # Lire la première feuille par défaut
        
        # Valider la présence des colonnes attendues
        if 'name' not in df.columns or 'count' not in df.columns:
            return f"Fichier {os.path.basename(filepath)}: Colonnes 'name' et/ou 'count' manquantes."

        cursor = db_conn.cursor()
        
        # Supprimer les anciennes données pour cette entité et cette période
        cursor.execute('''
            DELETE FROM ticketing_categories_stats
            WHERE entity = ? AND report_year = ? AND report_month = ?
        ''', (entity, report_year, report_month))
        
        lignes_inserees = 0
        for index, row in df.iterrows():
            category_name = str(row['name'])
            try:
                ticket_count = int(row['count'])
            except ValueError:
                flash(f"Attention: valeur non entière pour 'count' dans {os.path.basename(filepath)} à la ligne {index+2} pour la catégorie '{category_name}'. Ligne ignorée.")
                continue # Ignorer cette ligne si 'count' n'est pas un entier

            cursor.execute('''
                INSERT INTO ticketing_categories_stats (entity, report_year, report_month, category_name, ticket_count)
                VALUES (?, ?, ?, ?, ?)
            ''', (entity, report_year, report_month, category_name, ticket_count))
            lignes_inserees += 1
        
        db_conn.commit()
        return f"{lignes_inserees} lignes de catégories insérées pour {entity} ({report_month:02d}/{report_year}) depuis {os.path.basename(filepath)}."

    except Exception as e:
        db_conn.rollback() # Annuler les changements en cas d'erreur sur ce fichier
        return f"Erreur lors du traitement du fichier de catégories {os.path.basename(filepath)}: {e}"

def process_ticketing_global_file(db_conn, filepath, entity, report_year, report_month, indicator_type):
    """
    Traite un fichier Excel de statistiques globales de tickets (ouverts ou résolus)
    et insère les données dans la table 'ticketing_global_stats'.
    Supprime les anciennes données pour la même entité, année, mois et type d'indicateur.
    """
    try:
        df = pd.read_excel(filepath) # Lire la première feuille par défaut

        # Déterminer le nom de la colonne Excel attendu en fonction du type d'indicateur
        expected_excel_column_name = ""
        db_indicator_type = "" # Ce sera 'ouverts' ou 'resolus' pour la base de données

        if indicator_type == "ticketing_global_ouverts":
            expected_excel_column_name = "Nombre de tickets"
            db_indicator_type = "ouverts"
        elif indicator_type == "ticketing_global_resolus":
            expected_excel_column_name = "Nombre de tickets résolus" # << MODIFICATION ICI
            db_indicator_type = "resolus"
        else:
            # Ne devrait pas arriver si parse_ticketing_filename fonctionne correctement
            return f"Type d'indicateur global non reconnu: {indicator_type} pour le fichier {os.path.basename(filepath)}"

        # Vérifier si la colonne attendue existe
        if expected_excel_column_name not in df.columns:
            return f"Fichier {os.path.basename(filepath)}: Colonne '{expected_excel_column_name}' manquante."
        
        if df.empty:
             return f"Fichier {os.path.basename(filepath)} est vide ou la feuille ne contient pas de données."

        # Essayer de lire la valeur
        try:
            # .iloc[0] prend la valeur de la première ligne pour la colonne spécifiée
            ticket_count = int(df[expected_excel_column_name].iloc[0]) 
        except ValueError:
             return f"Fichier {os.path.basename(filepath)}: La valeur dans '{expected_excel_column_name}' n'est pas un entier valide."
        except IndexError:
             return f"Fichier {os.path.basename(filepath)}: Pas de données trouvées sous la colonne '{expected_excel_column_name}' (peut-être une feuille vide ou mal formatée)."


        cursor = db_conn.cursor()
        
        # Supprimer l'ancienne donnée pour cette entité, cette période et ce type d'indicateur
        cursor.execute('''
            DELETE FROM ticketing_global_stats
            WHERE entity = ? AND report_year = ? AND report_month = ? AND indicator_type = ?
        ''', (entity, report_year, report_month, db_indicator_type))
        
        cursor.execute('''
            INSERT INTO ticketing_global_stats (entity, report_year, report_month, indicator_type, ticket_count)
            VALUES (?, ?, ?, ?, ?)
        ''', (entity, report_year, report_month, db_indicator_type, ticket_count))
        
        db_conn.commit()
        return f"Donnée globale '{db_indicator_type}' ({ticket_count} tickets) insérée pour {entity} ({report_month:02d}/{report_year}) depuis {os.path.basename(filepath)}."

    except Exception as e:
        # Si db_conn n'est pas None et qu'une transaction a pu commencer
        if db_conn:
            db_conn.rollback()
        return f"Erreur lors du traitement du fichier global {os.path.basename(filepath)}: {e}"

def process_ad_comptes_file(db_conn, filepath, entity, report_year, report_month, account_type):
    """
    Traite un fichier Excel de comptes AD et insère les données
    dans la table 'infra_ad_comptes_stats'.
    Supprime les anciennes données pour la même entité, période, et type de compte.
    Lit maintenant la colonne "Comptes" au lieu de "NombreCompte".
    """
    try:
        df = pd.read_excel(filepath) 
        
        # MODIFICATION : Nom de la colonne attendue dans le fichier Excel
        expected_excel_column_name = "Comptes" 

        if expected_excel_column_name not in df.columns:
            # MODIFICATION : Message d'erreur mis à jour
            return f"Fichier AD {os.path.basename(filepath)}: Colonne '{expected_excel_column_name}' manquante."
        
        if df.empty:
             return f"Fichier AD {os.path.basename(filepath)} est vide."

        try:
            # MODIFICATION : Lire la valeur depuis la nouvelle colonne "Comptes"
            nbre_compte = int(df[expected_excel_column_name].iloc[0]) 
        except ValueError:
             # MODIFICATION : Message d'erreur mis à jour
             return f"Fichier AD {os.path.basename(filepath)}: La valeur dans '{expected_excel_column_name}' n'est pas un entier valide ('{df[expected_excel_column_name].iloc[0]}')."
        except IndexError:
             # MODIFICATION : Message d'erreur mis à jour
             return f"Fichier AD {os.path.basename(filepath)}: Pas de données trouvées sous la colonne '{expected_excel_column_name}'."

        cursor = db_conn.cursor()
        # Supprimer l'ancienne donnée (logique inchangée)
        cursor.execute('''
            DELETE FROM infra_ad_comptes_stats
            WHERE entity = ? AND report_year = ? AND report_month = ? AND account_type = ?
        ''', (entity, report_year, report_month, account_type))
        
        # Insérer la nouvelle donnée (logique inchangée, la variable nbre_compte contient la nouvelle valeur)
        cursor.execute('''
            INSERT INTO infra_ad_comptes_stats (entity, report_year, report_month, account_type, nbre_compte)
            VALUES (?, ?, ?, ?, ?)
        ''', (entity, report_year, report_month, account_type, nbre_compte))
        
        db_conn.commit()
        return (f"Données Comptes AD '{account_type}' ({nbre_compte} comptes) insérées pour {entity} "
                f"({report_month:02d}/{report_year}) depuis {os.path.basename(filepath)}.")

    except Exception as e:
        if db_conn:
            db_conn.rollback() # Annuler les changements en cas d'erreur majeure sur ce fichier
        return f"Erreur lors du traitement du fichier Comptes AD {os.path.basename(filepath)}: {e}"

def process_exchange_file(db_conn, filepath, entity, report_year, report_month):
    """
    Traite un fichier Excel de statistiques Exchange et insère les données
    dans la table 'infra_exchange_stats'.
    Supprime les anciennes données pour la même entité et période.
    """
    try:
        df = pd.read_excel(filepath)
        col_nbre_bals = "Nombre de Bals"
        col_volume_go = "Volume consommé par les Bals en Go"

        if col_nbre_bals not in df.columns or col_volume_go not in df.columns:
            return (f"Fichier Exchange {os.path.basename(filepath)}: Colonne '{col_nbre_bals}' "
                    f"et/ou '{col_volume_go}' manquante(s).")
        if df.empty:
             return f"Fichier Exchange {os.path.basename(filepath)} est vide."

        try:
            # Données sur la première ligne du fichier Excel
            nbre_boite = int(df[col_nbre_bals].iloc[0])
            # Remplacer la virgule par un point pour la conversion en float si vos exports Excel utilisent des virgules comme séparateur décimal
            volume_str = str(df[col_volume_go].iloc[0]).replace(',', '.')
            volume_boite_go = float(volume_str)
        except ValueError as ve:
             return (f"Fichier Exchange {os.path.basename(filepath)}: Vérifiez les formats des nombres. "
                     f"'{col_nbre_bals}' doit être un entier, '{col_volume_go}' un nombre. Détail: {ve}")
        except IndexError:
             return f"Fichier Exchange {os.path.basename(filepath)}: Pas de données trouvées (fichier vide ou mal formaté)."

        cursor = db_conn.cursor()
        # Supprimer l'ancienne donnée
        cursor.execute('''
            DELETE FROM infra_exchange_stats
            WHERE entity = ? AND report_year = ? AND report_month = ?
        ''', (entity, report_year, report_month))
        
        # Insérer la nouvelle donnée
        cursor.execute('''
            INSERT INTO infra_exchange_stats (entity, report_year, report_month, nbre_boite, volume_boite_go)
            VALUES (?, ?, ?, ?, ?)
        ''', (entity, report_year, report_month, nbre_boite, volume_boite_go))
        
        db_conn.commit()
        return (f"Données Exchange ({nbre_boite} boîtes, {volume_boite_go:.2f} Go) insérées pour {entity} "
                f"({report_month:02d}/{report_year}) depuis {os.path.basename(filepath)}.")  
    
    except Exception as e:
        if db_conn:
            db_conn.rollback()
        return f"Erreur lors du traitement du fichier Exchange {os.path.basename(filepath)}: {e}"

def process_vm_repartition_file(db_conn, filepath, report_year, report_month):
    """
    Traite 'repartition_machines_virtuelles_....xlsx'.
    Lit les entités, types de VM et comptes.
    Supprime les anciennes données pour le mois/année et insère les nouvelles.
    """
    try:
        df = pd.read_excel(filepath)
        col_collect_machine = "Collect Machine" # Entité
        col_dossier_machine = "Dossier Machine" # Type de VM
        col_nombre_lignes = "Nombre de lignes"  # Compte de VM

        # Vérifier la présence des colonnes
        if not all(col in df.columns for col in [col_collect_machine, col_dossier_machine, col_nombre_lignes]):
            missing_cols = [col for col in [col_collect_machine, col_dossier_machine, col_nombre_lignes] if col not in df.columns]
            return f"Fichier VM Répartition {os.path.basename(filepath)}: Colonne(s) manquante(s): {', '.join(missing_cols)}."

        # Mapping pour les valeurs d'entité et de type de VM
        entity_value_map = {
            "ville": "Ville", # On normalise en mettant en minuscule avant de comparer
            "agglomération": "Agglomeration", # Gérer l'accent
            "mutualisée": "Mutualisee" # Gérer l'accent
        }
        vm_type_value_map = {
            "management": "Management",
            "production": "Production",
            "test": "Test"
        }

        cursor = db_conn.cursor()
        # Supprimer toutes les anciennes données pour ce mois/année, car le fichier est censé être complet
        cursor.execute('''
            DELETE FROM infra_vm_repartition
            WHERE report_year = ? AND report_month = ?
        ''', (report_year, report_month))
        
        lignes_inserees = 0
        erreurs_ligne = []
        for index, row in df.iterrows():
            try:
                raw_entity_excel = str(row[col_collect_machine]).lower().strip()
                raw_vm_type_excel = str(row[col_dossier_machine]).lower().strip()
                
                entity_db = entity_value_map.get(raw_entity_excel)
                vm_type_db = vm_type_value_map.get(raw_vm_type_excel)
                vm_count = int(row[col_nombre_lignes])

                if not entity_db:
                    erreurs_ligne.append(f"Ligne {index+2}: Entité '{row[col_collect_machine]}' non reconnue.")
                    continue
                if not vm_type_db:
                    erreurs_ligne.append(f"Ligne {index+2}: Type de VM '{row[col_dossier_machine]}' non reconnu.")
                    continue
                
                cursor.execute('''
                    INSERT INTO infra_vm_repartition (report_year, report_month, entity, vm_type, vm_count)
                    VALUES (?, ?, ?, ?, ?)
                ''', (report_year, report_month, entity_db, vm_type_db, vm_count))
                lignes_inserees += 1
            except ValueError:
                erreurs_ligne.append(f"Ligne {index+2}: '{col_nombre_lignes}' n'est pas un entier valide ('{row[col_nombre_lignes]}').")
            except Exception as e_row:
                erreurs_ligne.append(f"Ligne {index+2}: Erreur inattendue - {e_row}")
        
        db_conn.commit()
        
        message_final = f"{lignes_inserees} lignes de répartition VM insérées pour {report_month:02d}/{report_year} depuis {os.path.basename(filepath)}."
        if erreurs_ligne:
            message_final += " Erreurs sur lignes: " + "; ".join(erreurs_ligne)
        return message_final

    except Exception as e:
        if db_conn: db_conn.rollback()
        return f"Erreur lors du traitement du fichier VM Répartition {os.path.basename(filepath)}: {e}"

def process_vm_os_stats_file(db_conn, filepath, entity_from_filename, report_year, report_month):
    """
    Traite 'repartition_os_serveurs_ENTITÉ_....xlsx'.
    Lit les OS et leurs comptes pour une entité donnée.
    Supprime les anciennes données pour cette entité/mois/année et insère les nouvelles.
    """
    try:
        df = pd.read_excel(filepath)
        col_os_name = "Système d'exploitation"
        col_vm_count = "Nombre de machines virtuelles"

        if not all(col in df.columns for col in [col_os_name, col_vm_count]):
            missing_cols = [col for col in [col_os_name, col_vm_count] if col not in df.columns]
            return f"Fichier VM OS {os.path.basename(filepath)}: Colonne(s) manquante(s): {', '.join(missing_cols)}."

        cursor = db_conn.cursor()
        # Supprimer les anciennes données pour CETTE entité et ce mois/année
        cursor.execute('''
            DELETE FROM infra_vm_os_stats
            WHERE entity = ? AND report_year = ? AND report_month = ?
        ''', (entity_from_filename, report_year, report_month))
        
        lignes_inserees = 0
        erreurs_ligne = []
        for index, row in df.iterrows():
            try:
                os_name_raw = str(row[col_os_name]).strip()
                vm_count = int(row[col_vm_count])

                if not os_name_raw: # Ignorer les lignes avec un nom d'OS vide
                    erreurs_ligne.append(f"Ligne {index+2}: Nom d'OS vide.")
                    continue

                cursor.execute('''
                    INSERT INTO infra_vm_os_stats (report_year, report_month, entity, os_name_raw, vm_count)
                    VALUES (?, ?, ?, ?, ?)
                ''', (report_year, report_month, entity_from_filename, os_name_raw, vm_count))
                lignes_inserees += 1
            except ValueError:
                erreurs_ligne.append(f"Ligne {index+2}: '{col_vm_count}' n'est pas un entier valide ('{row[col_vm_count]}').")
            except Exception as e_row:
                erreurs_ligne.append(f"Ligne {index+2}: Erreur inattendue - {e_row}")

        db_conn.commit()
        message_final = (f"{lignes_inserees} lignes de stats OS VM insérées pour {entity_from_filename} "
                         f"({report_month:02d}/{report_year}) depuis {os.path.basename(filepath)}.")
        if erreurs_ligne:
            message_final += " Erreurs sur lignes: " + "; ".join(erreurs_ligne)
        return message_final

    except Exception as e:
        if db_conn: db_conn.rollback()
        return f"Erreur lors du traitement du fichier VM OS {os.path.basename(filepath)}: {e}"

def process_vms_creees_file(db_conn, filepath, report_year, report_month):
    """
    Traite le fichier Excel listant les VMs créées "le mois dernier".
    Les données sont insérées pour le report_year et report_month calculés.
    """
    try:
        df = pd.read_excel(filepath)
        
        # Noms des colonnes attendues dans le fichier Excel
        col_vm_name = "Nom Machine virtuelle"
        col_collectivite = "Collectivité"
        col_usage = "Description usage"
        col_type_vm = "Type"
        col_date_creation = "Date de création"

        required_cols = [col_vm_name, col_collectivite, col_type_vm, col_date_creation] # Usage peut être optionnel
        if not all(col in df.columns for col in required_cols):
            missing_cols = [col for col in required_cols if col not in df.columns]
            return f"Fichier VMs Créées {os.path.basename(filepath)}: Colonne(s) manquante(s): {', '.join(missing_cols)}."

        # Mappings (similaires à ceux de infra_vm_repartition, à adapter/factoriser si possible)
        entity_value_map = {
            "ville": "Ville", 
            "agglomération": "Agglomeration", # Gérer l'accent et la casse
            "agglo": "Agglomeration", # Au cas où
            "mutualisée": "Mutualisee", # Gérer l'accent et la casse
            "mutualise": "Mutualisee" 
        }
        vm_type_value_map = {
            "production": "Production",
            "management": "Management",
            "test": "Test"
            # Ajoutez d'autres types si nécessaire
        }

        cursor = db_conn.cursor()
        # Supprimer toutes les anciennes données pour ce mois/année de rapport
        cursor.execute('''
            DELETE FROM infra_vms_creees
            WHERE report_year = ? AND report_month = ?
        ''', (report_year, report_month))
        
        lignes_inserees = 0
        erreurs_ligne = []

        for index, row in df.iterrows():
            try:
                vm_name_val = str(row[col_vm_name]).strip()
                if not vm_name_val: # Nom de VM obligatoire
                    erreurs_ligne.append(f"Ligne {index+2}: Nom de Machine virtuelle manquant.")
                    continue

                raw_entity_excel = str(row[col_collectivite]).lower().strip()
                entity_db = entity_value_map.get(raw_entity_excel, raw_entity_excel.capitalize()) # Garde une valeur par défaut

                raw_vm_type_excel = str(row[col_type_vm]).lower().strip()
                vm_type_db = vm_type_value_map.get(raw_vm_type_excel, raw_vm_type_excel.capitalize()) # Garde une valeur par défaut

                usage_description_val = str(row.get(col_usage, '')).strip() # get() pour les colonnes optionnelles

                creation_date_excel = row[col_date_creation]
                creation_date_db_str = None
                if pd.notna(creation_date_excel):
                    if isinstance(creation_date_excel, datetime): # Si Pandas l'a déjà converti en datetime
                        creation_date_db_str = creation_date_excel.strftime('%Y-%m-%d')
                    else: # Sinon, essayer de parser depuis une chaîne jj/mm/aaaa
                        try:
                            # Prendre seulement la partie date si heure présente (ex: "jj/mm/aaaa HH:MM:SS")
                            date_part = str(creation_date_excel).split(' ')[0]
                            dt_obj = datetime.strptime(date_part, '%d/%m/%Y')
                            creation_date_db_str = dt_obj.strftime('%Y-%m-%d')
                        except ValueError:
                            erreurs_ligne.append(f"Ligne {index+2}: Format de '{col_date_creation}' invalide ('{creation_date_excel}'). Attendu jj/mm/aaaa.")
                            continue # Passer à la ligne suivante
                else: # Date de création manquante
                    erreurs_ligne.append(f"Ligne {index+2}: '{col_date_creation}' manquante.")
                    continue # Passer à la ligne suivante

                cursor.execute('''
                    INSERT INTO infra_vms_creees (report_year, report_month, vm_name, entity, usage_description, vm_type, creation_date_str)
                    VALUES (?, ?, ?, ?, ?, ?, ?)
                ''', (report_year, report_month, vm_name_val, entity_db, usage_description_val, vm_type_db, creation_date_db_str))
                lignes_inserees += 1
            
            except KeyError as ke: # Si une colonne requise (non vérifiée par .get) manque
                erreurs_ligne.append(f"Ligne {index+2}: Colonne attendue non trouvée dans le fichier Excel - {ke}.")
            except Exception as e_row:
                erreurs_ligne.append(f"Ligne {index+2}: Erreur inattendue - {e_row}.")
        
        db_conn.commit()
        
        message_final = f"{lignes_inserees} VM créées insérées pour la période {report_month:02d}/{report_year} depuis {os.path.basename(filepath)}."
        if erreurs_ligne:
            message_final += " Erreurs sur lignes: " + "; ".join(erreurs_ligne)
        return message_final

    except Exception as e:
        if db_conn: db_conn.rollback()
        return f"Erreur lors du traitement du fichier VMs Créées {os.path.basename(filepath)}: {e}"

def process_storage_overview_file(db_conn, filepath, report_year, report_month):
    """
    Traite le fichier Excel 'vue_de_d_ensemble_du_stockage_....xlsx'.
    Lit les clusters, leurs tailles totales et utilisées, mappe les clusters aux entités,
    et insère les données dans infra_storage_stats.
    Supprime les anciennes données pour le mois/année avant l'insertion.
    """
    try:
        df = pd.read_excel(filepath)
        
        col_cluster = "Cluster"
        col_total_size = "Somme de TotalSize"
        col_used_size = "Somme de UseSize"

        required_cols = [col_cluster, col_total_size, col_used_size]
        if not all(col in df.columns for col in required_cols):
            missing_cols = [col for col in required_cols if col not in df.columns]
            return f"Fichier Stockage {os.path.basename(filepath)}: Colonne(s) manquante(s): {', '.join(missing_cols)}."

        # Mapping des noms de cluster bruts vers les entités standardisées
        cluster_to_entity_map = {
            "cluster gda": "Agglomeration", # Comparaison insensible à la casse
            "cluster hdv": "Ville"
            # Ajoutez d'autres mappings ici si nécessaire
        }

        cursor = db_conn.cursor()
        # Supprimer toutes les anciennes données de stockage pour ce mois/année,
        # car le fichier est censé être la source complète pour cette période.
        cursor.execute('''
            DELETE FROM infra_storage_stats
            WHERE report_year = ? AND report_month = ?
        ''', (report_year, report_month))
        
        lignes_inserees = 0
        erreurs_ligne = []

        for index, row in df.iterrows():
            try:
                cluster_name_raw_excel = str(row[col_cluster]).strip()
                entity_db = cluster_to_entity_map.get(cluster_name_raw_excel.lower()) # Utilise .lower() pour le mapping

                if not entity_db:
                    erreurs_ligne.append(f"Ligne {index+2}: Nom de cluster '{cluster_name_raw_excel}' non reconnu/mappé.")
                    continue # Passer à la ligne suivante si le cluster n'est pas mappé

                total_size_gb_val = int(row[col_total_size])
                used_size_gb_val = int(row[col_used_size])
                
                cursor.execute('''
                    INSERT INTO infra_storage_stats 
                    (report_year, report_month, cluster_name_raw, entity, total_size_gb, used_size_gb)
                    VALUES (?, ?, ?, ?, ?, ?)
                ''', (report_year, report_month, cluster_name_raw_excel, entity_db, total_size_gb_val, used_size_gb_val))
                lignes_inserees += 1
            
            except ValueError:
                erreurs_ligne.append(f"Ligne {index+2}: 'TotalSize' ou 'UseSize' n'est pas un entier valide.")
            except Exception as e_row:
                erreurs_ligne.append(f"Ligne {index+2}: Erreur inattendue - {e_row}.")
        
        db_conn.commit()
        
        message_final = f"{lignes_inserees} lignes de statistiques de stockage insérées pour {report_month:02d}/{report_year} depuis {os.path.basename(filepath)}."
        if erreurs_ligne:
            message_final += " Erreurs sur lignes: " + "; ".join(erreurs_ligne)
        return message_final

    except Exception as e:
        if db_conn: db_conn.rollback()
        return f"Erreur lors du traitement du fichier de stockage {os.path.basename(filepath)}: {e}"

def process_workstation_file(db_conn, filepath, entity, report_year, report_month):
    """
    Traite le fichier Excel des postes de travail et insère les données
    dans la table 'infra_workstation_stats'.
    """
    try:
        df = pd.read_excel(filepath)
        
        # Noms des colonnes attendues
        col_w10_edr = "Nombre de Windows 10 sur WithSecure"
        col_w10_ad = "Nombre de Windows 10 sur Active Directory"
        col_w11_edr = "Nombre de Windows 11 sur WithSecure"
        col_w11_ad = "Nombre de Windows 11 sur Active Directory"

        required_cols = [col_w10_edr, col_w10_ad, col_w11_edr, col_w11_ad]
        if not all(col in df.columns for col in required_cols):
            missing_cols = [col for col in required_cols if col not in df.columns]
            return f"Fichier Postes de travail {os.path.basename(filepath)}: Colonne(s) manquante(s): {', '.join(missing_cols)}."
        
        if df.empty:
            return f"Fichier Postes de travail {os.path.basename(filepath)} est vide."

        # Lecture des données depuis la première ligne
        win10_edr = int(df[col_w10_edr].iloc[0])
        win10_ad = int(df[col_w10_ad].iloc[0])
        win11_edr = int(df[col_w11_edr].iloc[0])
        win11_ad = int(df[col_w11_ad].iloc[0])

        cursor = db_conn.cursor()
        # Supprimer les anciennes données pour cette entité et période
        cursor.execute('''
            DELETE FROM infra_workstation_stats
            WHERE entity = ? AND report_year = ? AND report_month = ?
        ''', (entity, report_year, report_month))
        
        # Insérer les nouvelles données
        cursor.execute('''
            INSERT INTO infra_workstation_stats 
            (entity, report_year, report_month, win10_ad_count, win10_edr_count, win11_ad_count, win11_edr_count)
            VALUES (?, ?, ?, ?, ?, ?, ?)
        ''', (entity, report_year, report_month, win10_ad, win10_edr, win11_ad, win11_edr))
        
        db_conn.commit()
        return (f"Données Postes de travail pour '{entity}' insérées pour la période {report_month:02d}/{report_year}.")

    except (ValueError, TypeError) as e:
        return f"Erreur de type de données dans le fichier {os.path.basename(filepath)}: une des colonnes ne contient pas un nombre entier valide. Détail : {e}"
    
    except Exception as e:
        if db_conn:
            db_conn.rollback()
        return f"Erreur lors du traitement du fichier Postes de travail {os.path.basename(filepath)}: {e}"

def process_os_inventory_file(db_conn, filepath, report_year, report_month):
    """
    Traite le fichier Excel d'inventaire OS et insère les données
    dans la table 'infra_os_inventory_prod'.
    Supprime les anciennes données pour le mois/année avant l'insertion.
    """
    try:
        df = pd.read_excel(filepath)
        
        col_os_name = "Nom Os"
        col_os_version = "Version Os"
        col_server_count = "Nombre de lignes"

        required_cols = [col_os_name, col_os_version, col_server_count]
        if not all(col in df.columns for col in required_cols):
            missing_cols = [col for col in required_cols if col not in df.columns]
            return f"Fichier Inventaire OS {os.path.basename(filepath)}: Colonne(s) manquante(s): {', '.join(missing_cols)}."

        cursor = db_conn.cursor()
        # Supprimer toutes les anciennes données pour ce mois/année de rapport
        cursor.execute('''
            DELETE FROM infra_os_inventory_prod
            WHERE report_year = ? AND report_month = ?
        ''', (report_year, report_month))
        
        lignes_inserees = 0
        erreurs_ligne = []
        for index, row in df.iterrows():
            try:
                os_name = str(row[col_os_name]).strip()
                os_version = str(row[col_os_version]).strip()
                server_count = int(row[col_server_count])

                if not os_name: # Ignorer les lignes avec un nom d'OS vide
                    continue

                cursor.execute('''
                    INSERT INTO infra_os_inventory_prod (report_year, report_month, os_name, os_version, server_count)
                    VALUES (?, ?, ?, ?, ?)
                ''', (report_year, report_month, os_name, os_version, server_count))
                lignes_inserees += 1
            except (ValueError, TypeError):
                erreurs_ligne.append(f"Ligne {index+2}: '{col_server_count}' n'est pas un entier valide ('{row[col_server_count]}').")
            except Exception as e_row:
                erreurs_ligne.append(f"Ligne {index+2}: Erreur inattendue - {e_row}")
        
        db_conn.commit()
        
        message_final = f"{lignes_inserees} lignes d'inventaire OS insérées pour {report_month:02d}/{report_year} depuis {os.path.basename(filepath)}."
        if erreurs_ligne:
            message_final += " Erreurs sur lignes: " + "; ".join(erreurs_ligne)
        return message_final

    except Exception as e:
        if db_conn: db_conn.rollback()
        return f"Erreur lors du traitement du fichier d'inventaire OS {os.path.basename(filepath)}: {e}"

# ==============================================================================
# SECTION 6: FONCTIONS DE GÉNÉRATION D'IMAGES POUR LES GRAPHIQUES PDF
# ==============================================================================
def generate_line_chart_image(chart_data, y_axis_label='Valeur', title='Évolution'):
    """Génère une image de graphique en courbe avec Matplotlib."""
    if not chart_data or not chart_data.get('datasets') or not any(d.get('data') for d in chart_data['datasets']): return None
    try:
        fig, ax = plt.subplots(figsize=(10, 4.5), dpi=110)
        for dataset in chart_data['datasets']:
            ax.plot(chart_data.get('labels', []), dataset.get('data', []), label=dataset.get('label', ''), color=dataset.get('borderColor'), marker='o', markersize=4, linewidth=2)
        ax.set_ylabel(y_axis_label, fontsize=10); ax.set_title(title, fontsize=14, pad=15); ax.grid(True, linestyle='--', alpha=0.6)
        ax.legend(fontsize='small'); plt.xticks(rotation=30, ha='right', fontsize=9)
        fig.tight_layout()
        buf = BytesIO(); fig.savefig(buf, format="png", transparent=True); plt.close(fig)
        return f"data:image/png;base64,{base64.b64encode(buf.getbuffer()).decode('ascii')}"
    except Exception as e: print(f"Erreur Matplotlib (Line Chart) '{title}': {e}"); return None

def generate_doughnut_chart_image(chart_data, center_text_line1="", center_text_line2="", use_percent=False):
    """Génère une image de graphique en anneau avec Matplotlib, avec des labels améliorés."""
    if not chart_data or not chart_data.get('values') or sum(chart_data.get('values', [])) == 0: return None
    try:
        fig, ax = plt.subplots(figsize=(5, 5), dpi=110)
        values = chart_data['values']; labels = chart_data['labels']; total = sum(values)
        
        wedges, _ = ax.pie(values, wedgeprops=dict(width=0.45, edgecolor='w'), startangle=90, colors=chart_data.get('colors'))

        # Datalabels à l'intérieur, positionnés plus intelligemment
        for i, p in enumerate(wedges):
            ang = (p.theta2 - p.theta1)/2. + p.theta1
            y = p.r * 0.7 * np.sin(np.deg2rad(ang))
            x = p.r * 0.7 * np.cos(np.deg2rad(ang))
            
            label_text = labels[i]
            if label_text == "Agglomeration": label_text = "Agglo"
            if label_text == "Mutualisee": label_text = "Mutu."
            
            value_text = f'{values[i]/total*100:.1f}%' if use_percent else f'{values[i]:.0f}'
            ax.text(x, y, f"{label_text}\n{value_text}", ha='center', va='center', size=8, weight='bold', color='black')

        ax.text(0, 0.15, center_text_line1, ha='center', va='center', fontsize=18, weight='bold')
        ax.text(0, -0.15, center_text_line2, ha='center', va='center', fontsize=12, color='#444')
        
        ax.axis('equal');
        buf = BytesIO(); fig.savefig(buf, format="png", transparent=True); plt.close(fig)
        return f"data:image/png;base64,{base64.b64encode(buf.getbuffer()).decode('ascii')}"
    except Exception as e: print(f"Erreur Matplotlib (Doughnut Chart) : {e}"); return None

def generate_stacked_bar_chart_image(chart_data, title='Répartition'):
    """Génère une image d'histogramme empilé avec Matplotlib."""
    if not chart_data or not chart_data.get('datasets'): return None
    try:
        labels = chart_data['labels']
        datasets = chart_data['datasets']
        # Utiliser np.zeros pour initialiser, nécessite numpy
        bottoms = np.zeros(len(labels))
        fig, ax = plt.subplots(figsize=(8, 5), dpi=110)

        for dataset in datasets:
            # Correction: convertir en série pandas, puis en array numpy après nettoyage
            data_values = pd.to_numeric(dataset['data'], errors='coerce').fillna(0).to_numpy()
            bars = ax.bar(labels, data_values, label=dataset['label'], color=dataset.get('backgroundColor'), bottom=bottoms, width=0.6)
            ax.bar_label(bars, label_type='center', color='white', fontsize=8, fmt='%d', weight='bold')
            bottoms += data_values

        ax.set_ylabel('Nombre de VM'); ax.set_title(title, fontsize=14, pad=15); ax.legend(fontsize='small'); fig.tight_layout()
        buf = BytesIO(); fig.savefig(buf, format="png", transparent=True); plt.close(fig)
        return f"data:image/png;base64,{base64.b64encode(buf.getbuffer()).decode('ascii')}"
    except Exception as e:
        print(f"Erreur Matplotlib (Stacked Bar) '{title}': {e}"); return None

def generate_grouped_bar_chart_image(chart_data, title='Stockage'):
    """Génère une image d'histogramme groupé avec Matplotlib."""
    if not chart_data or not chart_data.get('datasets'): return None
    try:
        labels = chart_data['labels']; datasets = chart_data['datasets'];
        x = np.arange(len(labels)); width = 0.35;
        fig, ax = plt.subplots(figsize=(8, 5), dpi=110)
        
        rects1 = ax.bar(x - width/2, pd.to_numeric(datasets[0]['data'], errors='coerce'), width, label=datasets[0]['label'], color=datasets[0].get('backgroundColor'))
        rects2 = ax.bar(x + width/2, pd.to_numeric(datasets[1]['data'], errors='coerce'), width, label=datasets[1]['label'], color=datasets[1].get('backgroundColor'))

        ax.set_ylabel('Taille en Go'); ax.set_title(title, fontsize=14, pad=15); ax.set_xticks(x, labels); ax.legend(fontsize='small');
        ax.bar_label(rects1, padding=3, fmt='%d', fontsize=9)
        ax.bar_label(rects2, padding=3, fmt='%d', fontsize=9)
        ax.grid(True, axis='y', linestyle='--', alpha=0.6)
        fig.tight_layout()
        buf = BytesIO(); fig.savefig(buf, format="png", transparent=True); plt.close(fig)
        return f"data:image/png;base64,{base64.b64encode(buf.getbuffer()).decode('ascii')}"
    except Exception as e: print(f"Erreur Matplotlib (Grouped Bar) '{title}': {e}"); return None

# ==============================================================================
# SECTION 7: FONCTION D'AIDE PRINCIPALE POUR LA PRÉPARATION DES DONNÉES
# ==============================================================================
def prepare_doughnut_chart_data(db_conn, entity, year, month): # Note: cette fonction est spécifique au ticketing, mais c'est une fonction de préparation de données
    CHART_COLORS = [
    '#3498db', '#e74c3c', '#f1c40f', '#2ecc71',
    '#9b59b6', '#1abc9c', '#e67e22', '#95a5a6' 
    ]

    """
    Prépare les données pour un graphique en anneau 'Tickets par Catégorie'
    ET pour une légende HTML personnalisée.
    """
    cursor = db_conn.cursor()
    cursor.execute('''
        SELECT category_name, SUM(ticket_count) as total_tickets_per_category
        FROM ticketing_categories_stats
        WHERE entity = ? AND report_year = ? AND report_month = ?
        GROUP BY category_name
        ORDER BY total_tickets_per_category DESC
    ''', (entity, year, month))
    
    category_data_rows = cursor.fetchall()
    
    if not category_data_rows:
        return {
            "chart_labels": [], "chart_values": [], "chart_colors": [],
            "legend_items": [], "total_tickets": 0
        }

    chart_labels_for_graph = []
    chart_values_for_graph = []
    chart_colors_for_graph = []
    legend_items_for_html = []
    
    total_tickets_for_entity = sum(row['total_tickets_per_category'] for row in category_data_rows)
    
    other_sum = 0
    other_categories_count = 0
    # Utiliser une copie des couleurs pour s'assurer de ne pas dépasser l'index si plus de 8 items au total (7 + Autres)
    available_colors = list(CHART_COLORS) 

    for i, row in enumerate(category_data_rows):
        current_value = row['total_tickets_per_category']
        percentage_val = f"{(current_value / total_tickets_for_entity * 100):.1f}" if total_tickets_for_entity > 0 else "0.0"
        
        if i < 7: # Les 7 premières catégories
            label = row['category_name']
            color = available_colors[i % len(available_colors)] 

            chart_labels_for_graph.append(label)
            chart_values_for_graph.append(current_value)
            chart_colors_for_graph.append(color)
            legend_items_for_html.append({
                "label": label, "value": current_value,
                "percentage": percentage_val, "color": color
            })
        else: # Regrouper le reste dans "Autres"
            other_sum += current_value
            other_categories_count += 1
            
    if other_categories_count > 0:
        other_percentage_val = f"{(other_sum / total_tickets_for_entity * 100):.1f}" if total_tickets_for_entity > 0 else "0.0"
        # Le label pour le graphique peut être simple "Autres"
        # Le label pour la légende HTML peut être plus descriptif
        legend_label_autres = f"Autres ({other_categories_count} cat.)"
        chart_label_autres = "Autres" # Pour le graphique
        
        color_autres = available_colors[7 % len(available_colors)] # 8ème couleur (index 7)

        chart_labels_for_graph.append(chart_label_autres)
        chart_values_for_graph.append(other_sum)
        chart_colors_for_graph.append(color_autres)
        legend_items_for_html.append({
            "label": legend_label_autres, "value": other_sum,
            "percentage": other_percentage_val, "color": color_autres
        })
        
    return {
        "chart_labels": chart_labels_for_graph,
        "chart_values": chart_values_for_graph,
        "chart_colors": chart_colors_for_graph,
        "legend_items": legend_items_for_html,
        "total_tickets": total_tickets_for_entity
    }

def prepare_principal_dashboard_data(conn, selected_year, selected_month):
    """
    Prépare TOUTES les données nécessaires pour le Dashboard Principal et son export PDF.
    Retourne un dictionnaire de contexte contenant toutes les données des indicateurs.
    """
    # --- 1. PRÉPARATION DES VARIABLES COMMUNES ---
    prev_year, prev_month = get_previous_period(selected_year, selected_month)
    entities = ["Ville", "Agglomeration", "Mutualisee"]
    entity_keys_normalized = [e.lower().replace("é", "e").replace("ô","o").replace("ë","e") for e in entities]
    line_chart_periods = get_last_n_months_periods(selected_year, selected_month, n=6)
    line_chart_labels = [p["label"] for p in line_chart_periods]
    cursor = conn.cursor()

    # --- 2. RÉCUPÉRATION DES DONNÉES BRUTES OS (utilisées par plusieurs sections) ---
    cursor.execute("SELECT entity, os_name_raw, vm_count FROM infra_vm_os_stats WHERE report_year = ? AND report_month = ?", (selected_year, selected_month)); 
    current_month_os_rows = cursor.fetchall()
    cursor.execute("SELECT entity, os_name_raw, vm_count FROM infra_vm_os_stats WHERE report_year = ? AND report_month = ?", (prev_year, prev_month)); 
    previous_month_os_rows = cursor.fetchall()

    # --- 3. PRÉPARATION DES DONNÉES PAR RUBRIQUE ---

    # SECTION TICKETING
    data_ville_categories = prepare_doughnut_chart_data(conn, "Ville", selected_year, selected_month)
    data_agglo_categories = prepare_doughnut_chart_data(conn, "Agglomeration", selected_year, selected_month)
    summary_ticket_data = {"ouverts": {"ville": {}, "agglomeration": {}, "total": 0, "total_previous": 0}, "resolus": {"ville": {}, "agglomeration": {}, "total": 0, "total_previous": 0}}
    for entity_name_db_t, entity_key_t in [("Ville", "ville"), ("Agglomeration", "agglomeration")]:
        for indicator_db_t, indicator_key_t in [("ouverts", "ouverts"), ("resolus", "resolus")]:
            current_count_t = get_global_ticket_stat(conn, entity_name_db_t, indicator_db_t, selected_year, selected_month)
            previous_count_t = get_global_ticket_stat(conn, entity_name_db_t, indicator_db_t, prev_year, prev_month)
            difference_t = current_count_t - previous_count_t; trend_t = get_trend_indicator(difference_t)
            summary_ticket_data[indicator_key_t][entity_key_t] = {"current": current_count_t, "difference": difference_t, "trend": trend_t, "previous": previous_count_t}
            summary_ticket_data[indicator_key_t]["total"] += current_count_t
            summary_ticket_data[indicator_key_t]["total_previous"] += previous_count_t
    for indicator_key_t in ["ouverts", "resolus"]:
        total_difference_t = summary_ticket_data[indicator_key_t]["total"] - summary_ticket_data[indicator_key_t]["total_previous"]
        summary_ticket_data[indicator_key_t]["total_trend"] = get_trend_indicator(total_difference_t)
        summary_ticket_data[indicator_key_t]["total_difference_value"] = total_difference_t
    evolution_ville_data_ticketing = { "labels": line_chart_labels, "datasets": [ {"label": "Tickets Ouverts - Ville", "data": [], "borderColor": "#3498db", "tension": 0.1, "fill": False}, {"label": "Tickets Résolus - Ville", "data": [], "borderColor": "#2ecc71", "tension": 0.1, "fill": False} ]}
    evolution_agglo_data_ticketing = { "labels": line_chart_labels, "datasets": [ {"label": "Tickets Ouverts - Agglo", "data": [], "borderColor": "#e74c3c", "tension": 0.1, "fill": False}, {"label": "Tickets Résolus - Agglo", "data": [], "borderColor": "#9b59b6", "tension": 0.1, "fill": False} ]}
    for period_t in line_chart_periods:
        ouverts_ville_t = get_global_ticket_stat(conn, "Ville", "ouverts", period_t["year"], period_t["month"]); resolus_ville_t = get_global_ticket_stat(conn, "Ville", "resolus", period_t["year"], period_t["month"])
        evolution_ville_data_ticketing["datasets"][0]["data"].append(ouverts_ville_t); evolution_ville_data_ticketing["datasets"][1]["data"].append(resolus_ville_t)
        ouverts_agglo_t = get_global_ticket_stat(conn, "Agglomeration", "ouverts", period_t["year"], period_t["month"]); resolus_agglo_t = get_global_ticket_stat(conn, "Agglomeration", "resolus", period_t["year"], period_t["month"])
        evolution_agglo_data_ticketing["datasets"][0]["data"].append(ouverts_agglo_t); evolution_agglo_data_ticketing["datasets"][1]["data"].append(resolus_agglo_t)

    # SECTION INFRASTRUCTURE : COMPTES AD
    ad_summary_data = {} 
    account_types_for_ad_table = ["Physiques", "Generiques", "Externes"]
    ad_entities_for_table = ["Agglomeration", "Ville"]
    ad_entity_keys_for_table = [e.lower().replace("é", "e").replace("ô","o").replace("ë","e") for e in ad_entities_for_table]
    for entity_idx, entity_name_db_ad in enumerate(ad_entities_for_table):
        entity_key_ad = ad_entity_keys_for_table[entity_idx]
        entity_data_ad = {"total_comptes": {"current":0, "difference":0, "trend":"→", "previous":0}}
        current_total_comptes_sum_ad = 0; previous_total_comptes_sum_ad = 0
        for acc_type_ad in account_types_for_ad_table:
            current_count_ad = get_ad_comptes_stat(conn, entity_name_db_ad, acc_type_ad, selected_year, selected_month)
            previous_count_ad = get_ad_comptes_stat(conn, entity_name_db_ad, acc_type_ad, prev_year, prev_month)
            difference_ad = current_count_ad - previous_count_ad; trend_ad = get_trend_indicator(difference_ad)
            entity_data_ad[acc_type_ad.lower()] = {"current": current_count_ad, "difference": difference_ad, "trend": trend_ad, "previous": previous_count_ad}
            current_total_comptes_sum_ad += current_count_ad; previous_total_comptes_sum_ad += previous_count_ad
        total_diff_ad = current_total_comptes_sum_ad - previous_total_comptes_sum_ad; total_trend_ad = get_trend_indicator(total_diff_ad)
        entity_data_ad["total_comptes"] = {"current": current_total_comptes_sum_ad, "difference": total_diff_ad, "trend": total_trend_ad, "previous": previous_total_comptes_sum_ad}
        ad_summary_data[entity_key_ad] = entity_data_ad
    ad_line_chart_colors = { "Total Comptes": "#3e95cd", "Comptes Physiques": "#8e5ea2", "Comptes Génériques": "#3cba9f", "Comptes Externes": "#e8c3b9" }
    ad_ville_line_chart_data = {"labels": line_chart_labels, "datasets": [ {"label": "Total Comptes - Ville", "data": [], "borderColor": ad_line_chart_colors["Total Comptes"], "tension": 0.1, "fill": False}, {"label": "Comptes Physiques - Ville", "data": [], "borderColor": ad_line_chart_colors["Comptes Physiques"], "tension": 0.1, "fill": False}, {"label": "Comptes Génériques - Ville", "data": [], "borderColor": ad_line_chart_colors["Comptes Génériques"], "tension": 0.1, "fill": False}, {"label": "Comptes Externes - Ville", "data": [], "borderColor": ad_line_chart_colors["Comptes Externes"], "tension": 0.1, "fill": False} ]}
    ad_agglo_line_chart_data = {"labels": line_chart_labels, "datasets": [ {"label": "Total Comptes - Agglo", "data": [], "borderColor": ad_line_chart_colors["Total Comptes"], "tension": 0.1, "fill": False}, {"label": "Comptes Physiques - Agglo", "data": [], "borderColor": ad_line_chart_colors["Comptes Physiques"], "tension": 0.1, "fill": False}, {"label": "Comptes Génériques - Agglo", "data": [], "borderColor": ad_line_chart_colors["Comptes Génériques"], "tension": 0.1, "fill": False}, {"label": "Comptes Externes - Agglo", "data": [], "borderColor": ad_line_chart_colors["Comptes Externes"], "tension": 0.1, "fill": False} ]}
    for period in line_chart_periods:
        for entity_name_ad_lc, chart_data_ad_lc in [("Ville", ad_ville_line_chart_data), ("Agglomeration", ad_agglo_line_chart_data)]:
            phys = get_ad_comptes_stat(conn, entity_name_ad_lc, "Physiques", period["year"], period["month"]); gene = get_ad_comptes_stat(conn, entity_name_ad_lc, "Generiques", period["year"], period["month"]); exte = get_ad_comptes_stat(conn, entity_name_ad_lc, "Externes", period["year"], period["month"]); total = phys + gene + exte
            chart_data_ad_lc["datasets"][0]["data"].append(total); chart_data_ad_lc["datasets"][1]["data"].append(phys); chart_data_ad_lc["datasets"][2]["data"].append(gene); chart_data_ad_lc["datasets"][3]["data"].append(exte)

    # --- SECTION INFRASTRUCTURE : BOITES DE MESSAGERIE EXCHANGE ---
    exchange_summary_data = { "nbre_boites": {}, "volume_boites": {} }
    exchange_indicators_map = { "nbre_boites": "nbre_boite", "volume_boites": "volume_boite_go" }
    for entity_name_db_exch in ad_entities_for_table:
        entity_key_exch = entity_name_db_exch.lower().replace("é", "e").replace("ô","o").replace("ë","e")
        current_stats_exch = get_exchange_stats_for_period(conn, entity_name_db_exch, selected_year, selected_month)
        previous_stats_exch = get_exchange_stats_for_period(conn, entity_name_db_exch, prev_year, prev_month)
        for display_key, data_key in exchange_indicators_map.items():
            if display_key not in exchange_summary_data: exchange_summary_data[display_key] = {}
            if entity_key_exch not in exchange_summary_data[display_key]: exchange_summary_data[display_key][entity_key_exch] = {}
            current_val = current_stats_exch.get(data_key, 0); previous_val = previous_stats_exch.get(data_key, 0); difference = current_val - previous_val; trend = get_trend_indicator(difference)
            exchange_summary_data[display_key][entity_key_exch] = { "current": current_val, "difference": difference, "trend": trend, "previous": previous_val }
    
    exchange_line_colors = {"nbre_boite": "#ff6384", "volume_boite_go": "#36a2eb"}
    evolution_exchange_ville_data = {"labels": line_chart_labels, "datasets": [ {"label": "Nbre Boîtes - Ville", "data": [], "borderColor": exchange_line_colors["nbre_boite"], "yAxisID": "yNbre", "tension": 0.1, "fill": False}, {"label": "Volume (Go) - Ville", "data": [], "borderColor": exchange_line_colors["volume_boite_go"], "yAxisID": "yVolume", "tension": 0.1, "fill": False} ]}
    evolution_exchange_agglo_data = {"labels": line_chart_labels, "datasets": [ {"label": "Nbre Boîtes - Agglo", "data": [], "borderColor": exchange_line_colors["nbre_boite"], "yAxisID": "yNbre", "tension": 0.1, "fill": False}, {"label": "Volume (Go) - Agglo", "data": [], "borderColor": exchange_line_colors["volume_boite_go"], "yAxisID": "yVolume", "tension": 0.1, "fill": False} ]}
    for period in line_chart_periods:
        for entity_name_exch_lc, chart_data_exch_lc in [("Ville", evolution_exchange_ville_data), ("Agglomeration", evolution_exchange_agglo_data)]:
            stats_exch_period = get_exchange_stats_for_period(conn, entity_name_exch_lc, period["year"], period["month"])
            chart_data_exch_lc["datasets"][0]["data"].append(stats_exch_period.get("nbre_boite", 0))
            chart_data_exch_lc["datasets"][1]["data"].append(stats_exch_period.get("volume_boite_go", 0.0))
    
    # --- SECTION INFRASTRUCTURE : POSTES DE TRAVAIL ---
    workstation_summary_data = {}
    workstation_evolution_data = {}
    
    for entity in ["Ville", "Agglomeration"]:
        # Données pour le tableau récapitulatif
        current_ws = conn.cursor().execute("SELECT * FROM infra_workstation_stats WHERE entity = ? AND report_year = ? AND report_month = ?", (entity, selected_year, selected_month)).fetchone()
        previous_ws = conn.cursor().execute("SELECT * FROM infra_workstation_stats WHERE entity = ? AND report_year = ? AND report_month = ?", (entity, prev_year, prev_month)).fetchone()

        # Calculs pour Windows 10
        w10_ad_diff = (current_ws['win10_ad_count'] if current_ws else 0) - (previous_ws['win10_ad_count'] if previous_ws else 0)
        w10_edr_diff = (current_ws['win10_edr_count'] if current_ws else 0) - (previous_ws['win10_edr_count'] if previous_ws else 0)
        
        # Calculs pour Windows 11
        w11_ad_diff = (current_ws['win11_ad_count'] if current_ws else 0) - (previous_ws['win11_ad_count'] if previous_ws else 0)
        w11_edr_diff = (current_ws['win11_edr_count'] if current_ws else 0) - (previous_ws['win11_edr_count'] if previous_ws else 0)

        # Calcul du Total (Max entre AD et EDR pour chaque OS)
        total_current = max(current_ws['win10_ad_count'] if current_ws else 0, current_ws['win10_edr_count'] if current_ws else 0) + \
                        max(current_ws['win11_ad_count'] if current_ws else 0, current_ws['win11_edr_count'] if current_ws else 0)
        total_previous = max(previous_ws['win10_ad_count'] if previous_ws else 0, previous_ws['win10_edr_count'] if previous_ws else 0) + \
                         max(previous_ws['win11_ad_count'] if previous_ws else 0, previous_ws['win11_edr_count'] if previous_ws else 0)
        total_diff = total_current - total_previous
        
        workstation_summary_data[entity.lower()] = {
            "win10": {"ad": current_ws['win10_ad_count'] if current_ws else 0, "edr": current_ws['win10_edr_count'] if current_ws else 0, "ad_trend": get_trend_indicator(w10_ad_diff), "edr_trend": get_trend_indicator(w10_edr_diff)},
            "win11": {"ad": current_ws['win11_ad_count'] if current_ws else 0, "edr": current_ws['win11_edr_count'] if current_ws else 0, "ad_trend": get_trend_indicator(w11_ad_diff), "edr_trend": get_trend_indicator(w11_edr_diff)},
            "total": {"current": total_current, "trend": get_trend_indicator(total_diff)}
        }

        # Données pour les graphiques d'évolution
        win10_evo_ad, win10_evo_edr = [], []
        win11_evo_ad, win11_evo_edr = [], []
        for period in line_chart_periods:
            period_ws = conn.cursor().execute("SELECT * FROM infra_workstation_stats WHERE entity = ? AND report_year = ? AND report_month = ?", (entity, period["year"], period["month"])).fetchone()
            win10_evo_ad.append(period_ws['win10_ad_count'] if period_ws else 0)
            win10_evo_edr.append(period_ws['win10_edr_count'] if period_ws else 0)
            win11_evo_ad.append(period_ws['win11_ad_count'] if period_ws else 0)
            win11_evo_edr.append(period_ws['win11_edr_count'] if period_ws else 0)
            
        workstation_evolution_data[entity.lower()] = {
            "win10": {"labels": line_chart_labels, "datasets": [{"label": "Nbre AD", "data": win10_evo_ad, "borderColor": "#3e95cd"}, {"label": "Nbre EDR", "data": win10_evo_edr, "borderColor": "#8e5ea2"}]},
            "win11": {"labels": line_chart_labels, "datasets": [{"label": "Nbre AD", "data": win11_evo_ad, "borderColor": "#3cba9f"}, {"label": "Nbre EDR", "data": win11_evo_edr, "borderColor": "#e8c3b9"}]}
        }
    
    # --- SECTION INFRASTRUCTURE : INFRASTRUCTURE VIRTUELLE ---
    vm_prod_doughnut_data = { "labels": [], "values": [], "colors": ['#2ecc71', '#3498db', '#f1c40f'], "total_current_prod_vms": 0, "trend_total_prod_vms": "", "difference_total_prod_vms": 0 }
    total_prod_vms_current_month_for_doughnut = 0; total_prod_vms_previous_month_for_doughnut = 0
    for entity_name_dn in entities:
        current_prod_count_dn = get_vm_repartition_stat(conn, entity_name_dn, "Production", selected_year, selected_month); previous_prod_count_dn = get_vm_repartition_stat(conn, entity_name_dn, "Production", prev_year, prev_month)
        vm_prod_doughnut_data["labels"].append(entity_name_dn); vm_prod_doughnut_data["values"].append(current_prod_count_dn)
        total_prod_vms_current_month_for_doughnut += current_prod_count_dn; total_prod_vms_previous_month_for_doughnut += previous_prod_count_dn
    vm_prod_doughnut_data["total_current_prod_vms"] = total_prod_vms_current_month_for_doughnut; diff_total_prod_dn = total_prod_vms_current_month_for_doughnut - total_prod_vms_previous_month_for_doughnut
    vm_prod_doughnut_data["difference_total_prod_vms"] = diff_total_prod_dn; vm_prod_doughnut_data["trend_total_prod_vms"] = get_trend_indicator(diff_total_prod_dn)

    vm_types_for_stacked_bar = ["Production", "Management", "Test"]; stacked_bar_colors = { "Production": "rgba(46, 204, 113, 0.7)", "Management": "rgba(52, 152, 219, 0.7)", "Test": "rgba(241, 196, 15, 0.7)" }
    datasets_stacked_bar = []; overall_total_vms_for_stacked_bar = 0 
    for vm_type_sb in vm_types_for_stacked_bar:
        data_for_this_type_sb = []
        for entity_name_sb in entities:
            count_sb = get_vm_repartition_stat(conn, entity_name_sb, vm_type_sb, selected_year, selected_month)
            data_for_this_type_sb.append(count_sb); overall_total_vms_for_stacked_bar += count_sb
        datasets_stacked_bar.append({ "label": vm_type_sb, "data": data_for_this_type_sb, "backgroundColor": stacked_bar_colors.get(vm_type_sb) })
    vm_type_stacked_bar_data = { "labels": entities, "datasets": datasets_stacked_bar }

    ms_os_table_data = []; aggregated_ms_os_stats = {}
    db_eol_dates = {row['os_name_normalized']: date.fromisoformat(row['eol_date']) for row in conn.cursor().execute("SELECT os_name_normalized, eol_date FROM os_eol_manager WHERE os_family = 'Windows'").fetchall() if row['eol_date']}
    for row in current_month_os_rows:
        normalized_os = normalize_windows_os_name(row['os_name_raw'])
        if normalized_os:
            if normalized_os not in aggregated_ms_os_stats: aggregated_ms_os_stats[normalized_os] = {ekey: {"current": 0, "previous": 0} for ekey in entity_keys_normalized}
            entity_key_norm_row = row['entity'].lower().replace("é", "e").replace("ô","o").replace("ë","e")
            if entity_key_norm_row in aggregated_ms_os_stats[normalized_os]: aggregated_ms_os_stats[normalized_os][entity_key_norm_row]["current"] += row['vm_count']
    for row in previous_month_os_rows:
        normalized_os = normalize_windows_os_name(row['os_name_raw'])
        if normalized_os:
            if normalized_os not in aggregated_ms_os_stats: aggregated_ms_os_stats[normalized_os] = {ekey: {"current": 0, "previous": 0} for ekey in entity_keys_normalized}
            entity_key_norm_row = row['entity'].lower().replace("é", "e").replace("ô","o").replace("ë","e")
            if entity_key_norm_row in aggregated_ms_os_stats[normalized_os]: aggregated_ms_os_stats[normalized_os][entity_key_norm_row]["previous"] += row['vm_count']
    sorted_os_versions = sorted(aggregated_ms_os_stats.keys()); today = date.today(); one_year_from_today = today + timedelta(days=365)
    for os_version in sorted_os_versions:
        row_data = {"os_version": os_version}; has_data_for_this_os = False; eol_date = db_eol_dates.get(os_version); support_status = "unknown"
        if eol_date:
            if eol_date < today: support_status = "unsupported"
            elif today <= eol_date < one_year_from_today: support_status = "approaching_eol"
            else: support_status = "well_supported"
        row_data["support_status"] = support_status
        for entity_name_for_display in entities:
            entity_key_for_dict = entity_name_for_display.lower().replace("é", "e").replace("ô","o").replace("ë","e")
            stats = aggregated_ms_os_stats[os_version].get(entity_key_for_dict, {"current": 0, "previous": 0}); diff = stats["current"] - stats["previous"]; trend = get_trend_indicator(diff)
            row_data[entity_key_for_dict] = { "current": stats["current"], "difference": diff, "trend": trend, "previous": stats["previous"] }; 
            if stats["current"] > 0 or stats["previous"] > 0: has_data_for_this_os = True
        if has_data_for_this_os: ms_os_table_data.append(row_data)

    linux_distro_table_data = []; aggregated_linux_stats = {}; target_linux_distros = ["CentOS", "Debian", "Red Hat", "Ubuntu", "Oracle Linux", "Autres"]
    for row in current_month_os_rows: 
        distro_category = categorize_linux_distro(row['os_name_raw'])
        if distro_category:
            if distro_category not in aggregated_linux_stats: aggregated_linux_stats[distro_category] = {ekey: {"current": 0, "previous": 0} for ekey in entity_keys_normalized}
            entity_key_norm_row = row['entity'].lower().replace("é", "e").replace("ô","o").replace("ë","e")
            if entity_key_norm_row in aggregated_linux_stats[distro_category]: aggregated_linux_stats[distro_category][entity_key_norm_row]["current"] += row['vm_count']
    for row in previous_month_os_rows:
        distro_category = categorize_linux_distro(row['os_name_raw'])
        if distro_category:
            if distro_category not in aggregated_linux_stats: aggregated_linux_stats[distro_category] = {ekey: {"current": 0, "previous": 0} for ekey in entity_keys_normalized}
            entity_key_norm_row = row['entity'].lower().replace("é", "e").replace("ô","o").replace("ë","e")
            if entity_key_norm_row in aggregated_linux_stats[distro_category]: aggregated_linux_stats[distro_category][entity_key_norm_row]["previous"] += row['vm_count']
    ordered_linux_distros_for_display = [d for d in target_linux_distros if d in aggregated_linux_stats]
    for distro_name in ordered_linux_distros_for_display:
        row_data = {"distro_name": distro_name}; has_data_for_this_distro = False
        for entity_name_for_display in entities:
            entity_key_for_dict = entity_name_for_display.lower().replace("é", "e").replace("ô","o").replace("ë","e")
            stats = aggregated_linux_stats[distro_name].get(entity_key_for_dict, {"current": 0, "previous": 0}); diff = stats["current"] - stats["previous"]; trend = get_trend_indicator(diff)
            row_data[entity_key_for_dict] = { "current": stats["current"], "difference": diff, "trend": trend, "previous": stats["previous"] }; 
            if stats["current"] > 0 or stats["previous"] > 0: has_data_for_this_distro = True
        if has_data_for_this_distro: linux_distro_table_data.append(row_data)

    percentage_split_data = { "microsoft": {"current_percentage": 0, "current_count": 0, "trend": "", "diff_percentage": 0}, "linux": {"current_percentage": 0, "current_count": 0, "trend": "", "diff_percentage": 0}, "total_os_vms_current": 0, "total_os_vms_previous": 0 }
    current_ms_count_split, current_linux_count_split, current_total_os_vms_split = 0, 0, 0
    for row in current_month_os_rows: 
        current_total_os_vms_split += row['vm_count']; 
        if normalize_windows_os_name(row['os_name_raw']): current_ms_count_split += row['vm_count']
        elif categorize_linux_distro(row['os_name_raw']): current_linux_count_split += row['vm_count']
    percentage_split_data["microsoft"]["current_count"] = current_ms_count_split; percentage_split_data["linux"]["current_count"] = current_linux_count_split; percentage_split_data["total_os_vms_current"] = current_total_os_vms_split
    if current_total_os_vms_split > 0: percentage_split_data["microsoft"]["current_percentage"] = (current_ms_count_split / current_total_os_vms_split) * 100; percentage_split_data["linux"]["current_percentage"] = (current_linux_count_split / current_total_os_vms_split) * 100
    previous_ms_count_split, previous_linux_count_split, previous_total_os_vms_split = 0, 0, 0
    for row in previous_month_os_rows: 
        previous_total_os_vms_split += row['vm_count'];
        if normalize_windows_os_name(row['os_name_raw']): previous_ms_count_split += row['vm_count']
        elif categorize_linux_distro(row['os_name_raw']): previous_linux_count_split += row['vm_count']
    percentage_split_data["total_os_vms_previous"] = previous_total_os_vms_split
    previous_ms_percentage = (previous_ms_count_split / previous_total_os_vms_split) * 100 if previous_total_os_vms_split > 0 else 0
    previous_linux_percentage = (previous_linux_count_split / previous_total_os_vms_split) * 100 if previous_total_os_vms_split > 0 else 0
    diff_ms_perc_split = percentage_split_data["microsoft"]["current_percentage"] - previous_ms_percentage; percentage_split_data["microsoft"]["diff_percentage"] = diff_ms_perc_split; percentage_split_data["microsoft"]["trend"] = get_trend_indicator(diff_ms_perc_split)
    diff_linux_perc_split = percentage_split_data["linux"]["current_percentage"] - previous_linux_percentage; percentage_split_data["linux"]["diff_percentage"] = diff_linux_perc_split; percentage_split_data["linux"]["trend"] = get_trend_indicator(diff_linux_perc_split)
    
    storage_chart_data = {"labels": [], "datasets": []}; overall_configured_storage_gb = 0; entities_for_storage_chart = ["Ville", "Agglomeration"]
    storage_chart_data["labels"] = entities_for_storage_chart; data_total_size = []; data_used_size = []; trend_info_total_size = []; trend_info_used_size = []
    for entity_name_storage in entities_for_storage_chart:
        current_storage = get_storage_stats_for_entity(conn, entity_name_storage, selected_year, selected_month); previous_storage = get_storage_stats_for_entity(conn, entity_name_storage, prev_year, prev_month)
        data_total_size.append(current_storage["total_size_gb"]); data_used_size.append(current_storage["used_size_gb"]); overall_configured_storage_gb += current_storage["total_size_gb"]
        diff_total_st = current_storage["total_size_gb"] - previous_storage["total_size_gb"]; trend_total_st = get_trend_indicator(diff_total_st)
        trend_info_total_size.append({"diff": diff_total_st, "trend": trend_total_st, "previous": previous_storage["total_size_gb"]})
        diff_used_st = current_storage["used_size_gb"] - previous_storage["used_size_gb"]; trend_used_st = get_trend_indicator(diff_used_st)
        trend_info_used_size.append({"diff": diff_used_st, "trend": trend_used_st, "previous": previous_storage["used_size_gb"]})
    storage_chart_data["datasets"].append({ "label": "Capacité Total Configurée (Go)", "data": data_total_size, "backgroundColor": "#76bd57", "borderColor": "#6aa84f", "borderWidth": 1, "trend_info": trend_info_total_size })
    storage_chart_data["datasets"].append({ "label": "Capacité Consommée (Go)", "data": data_used_size, "backgroundColor": "#85cbdb", "borderColor": "#6d9eeb", "borderWidth": 1, "trend_info": trend_info_used_size })
    overall_configured_storage_tb = overall_configured_storage_gb / 1000

    newly_created_vms_list = conn.cursor().execute("SELECT vm_name, entity, usage_description, vm_type, creation_date_str FROM infra_vms_creees WHERE report_year = ? AND report_month = ? ORDER BY creation_date_str DESC, vm_name ASC", (selected_year, selected_month)).fetchall()
    
    # --- NOUVEAU : Données pour les graphiques d'évolution du Stockage (6 mois) ---
    prod_os_table_data = []
    aggregated_prod_os_stats = {}
    
    cursor = conn.cursor()
    cursor.execute("SELECT os_name, os_version, server_count FROM infra_os_inventory_prod WHERE report_year = ? AND report_month = ?", (selected_year, selected_month))
    current_month_prod_os_rows = cursor.fetchall()

    cursor.execute("SELECT os_name, os_version, server_count FROM infra_os_inventory_prod WHERE report_year = ? AND report_month = ?", (prev_year, prev_month))
    previous_month_prod_os_rows = cursor.fetchall()
    
    # Processus pour le mois courant
    for row in current_month_prod_os_rows:
        full_os_name = f"{row['os_name']} {row['os_version']}"
        # Tenter de normaliser/catégoriser pour regrouper de manière plus propre
        category = normalize_windows_os_name(full_os_name) or categorize_linux_distro(full_os_name) or row['os_name']
        
        if category not in aggregated_prod_os_stats:
            aggregated_prod_os_stats[category] = {"current": 0, "previous": 0}
        aggregated_prod_os_stats[category]["current"] += row['server_count']

    # Processus pour le mois précédent
    for row in previous_month_prod_os_rows:
        full_os_name = f"{row['os_name']} {row['os_version']}"
        category = normalize_windows_os_name(full_os_name) or categorize_linux_distro(full_os_name) or row['os_name']
        
        if category not in aggregated_prod_os_stats:
            aggregated_prod_os_stats[category] = {"current": 0, "previous": 0}
        aggregated_prod_os_stats[category]["previous"] += row['server_count']
        
    # Transformer en liste pour le template
    for os_category, stats in sorted(aggregated_prod_os_stats.items()):
        if stats["current"] == 0 and stats["previous"] == 0:
            continue # Ne pas afficher les OS qui n'ont aucun compte sur les deux périodes
        
        diff = stats["current"] - stats["previous"]
        trend = get_trend_indicator(diff)
        prod_os_table_data.append({
            "os_name": os_category,
            "current": stats["current"],
            "difference": diff,
            "trend": trend,
            "previous": stats["previous"]
        })

    # 11b. Préparation pour la répartition en pourcentage MS vs Linux (Production)
    prod_percentage_split_data = {
        "microsoft": {"current_percentage": 0, "current_count": 0, "trend": "", "diff_percentage": 0},
        "linux": {"current_percentage": 0, "current_count": 0, "trend": "", "diff_percentage": 0},
        "total_vms_current": 0
    }
    
    current_ms_count_prod, current_linux_count_prod = 0, 0
    previous_ms_count_prod, previous_linux_count_prod = 0, 0

    for category, stats in aggregated_prod_os_stats.items():
        # Heuristique simple pour décider si une catégorie est Windows ou Linux
        if "windows" in category.lower():
            current_ms_count_prod += stats["current"]
            previous_ms_count_prod += stats["previous"]
        else: # On suppose que tout ce qui n'est pas Windows est une variante de Linux/Unix pour ce calcul
            current_linux_count_prod += stats["current"]
            previous_linux_count_prod += stats["previous"]
    
    current_total_prod_vms = current_ms_count_prod + current_linux_count_prod
    # --- CORRECTION APPLIQUÉE ICI ---
    # Au lieu de .update() qui écrase les clés, nous mettons à jour les valeurs individuellement.
    prod_percentage_split_data["total_vms_current"] = current_total_prod_vms
    prod_percentage_split_data["microsoft"]["current_count"] = current_ms_count_prod
    prod_percentage_split_data["linux"]["current_count"] = current_linux_count_prod
    # --- FIN DE LA CORRECTION ---

    if current_total_prod_vms > 0:
        prod_percentage_split_data["microsoft"]["current_percentage"] = (current_ms_count_prod / current_total_prod_vms) * 100
        prod_percentage_split_data["linux"]["current_percentage"] = (current_linux_count_prod / current_total_prod_vms) * 100
    
    previous_total_prod_vms = previous_ms_count_prod + previous_linux_count_prod
    previous_ms_percentage_prod = (previous_ms_count_prod / previous_total_prod_vms) * 100 if previous_total_prod_vms > 0 else 0
    previous_linux_percentage_prod = (previous_linux_count_prod / previous_total_prod_vms) * 100 if previous_total_prod_vms > 0 else 0

    diff_ms_perc_prod = prod_percentage_split_data["microsoft"]["current_percentage"] - previous_ms_percentage_prod
    prod_percentage_split_data["microsoft"]["diff_percentage"] = diff_ms_perc_prod
    prod_percentage_split_data["microsoft"]["trend"] = get_trend_indicator(diff_ms_perc_prod)

    diff_linux_perc_prod = prod_percentage_split_data["linux"]["current_percentage"] - previous_linux_percentage_prod
    prod_percentage_split_data["linux"]["diff_percentage"] = diff_linux_perc_prod
    prod_percentage_split_data["linux"]["trend"] = get_trend_indicator(diff_linux_perc_prod)

    # --- 12. Préparation pour le tableau de synthèse global du support des OS ---
    global_os_support_table_data = []
    
    # Étape A: Charger toutes les dates EOL depuis la base de données (INCHANGÉ)
    cursor = conn.cursor()
    cursor.execute("SELECT os_name_normalized, eol_date FROM os_eol_manager")
    db_eol_dates_rows = cursor.fetchall()
    db_eol_dates = {row['os_name_normalized']: date.fromisoformat(row['eol_date']) for row in db_eol_dates_rows if row['eol_date']}

    # NOUVEAU : Créer un dictionnaire pour une recherche insensible à la casse et sans espaces superflus
    db_eol_dates_case_insensitive = {
        row['os_name_normalized'].strip().lower(): date.fromisoformat(row['eol_date']) 
        for row in db_eol_dates_rows if row['eol_date']
    }
    
    # Étape B: Agréger les données d'inventaire OS avec la NOUVELLE logique de normalisation
    aggregated_prod_os_stats = {}
    
    cursor.execute("SELECT os_name, os_version, server_count FROM infra_os_inventory_prod WHERE report_year = ? AND report_month = ?", (selected_year, selected_month))
    current_month_prod_os_rows = cursor.fetchall()

    cursor.execute("SELECT os_name, os_version, server_count FROM infra_os_inventory_prod WHERE report_year = ? AND report_month = ?", (prev_year, prev_month))
    previous_month_prod_os_rows = cursor.fetchall()
    
    # Processus pour le mois courant
    for row in current_month_prod_os_rows:
        # Tenter de normaliser/catégoriser pour regrouper de manière plus propre
        full_os_name_for_win = f"{row['os_name']} {row['os_version']}"
        
        # Essayer d'abord la normalisation Windows
        category = normalize_windows_os_name(full_os_name_for_win)
        # Si ce n'est pas Windows, essayer la nouvelle normalisation Linux
        if not category:
            category = normalize_linux_os_name(row['os_name'], row['os_version'])
        # Si toujours pas reconnu, utiliser le nom de base comme fallback
        if not category:
            category = row['os_name']
            
        if category not in aggregated_prod_os_stats:
            aggregated_prod_os_stats[category] = {"current": 0, "previous": 0}
        aggregated_prod_os_stats[category]["current"] += row['server_count']

    # Processus pour le mois précédent (même logique de normalisation)
    for row in previous_month_prod_os_rows:
        full_os_name_for_win = f"{row['os_name']} {row['os_version']}"
        category = normalize_windows_os_name(full_os_name_for_win)
        if not category:
            category = normalize_linux_os_name(row['os_name'], row['os_version'])
        if not category:
            category = row['os_name']
        
        if category not in aggregated_prod_os_stats:
            aggregated_prod_os_stats[category] = {"current": 0, "previous": 0}
        aggregated_prod_os_stats[category]["previous"] += row['server_count']
        
    # Étape C: Construire la structure de données finale pour le tableau
    today = date.today()
    one_year_from_today = today + timedelta(days=365)
    
    for os_category, stats in sorted(aggregated_prod_os_stats.items()):
        if stats["current"] == 0 and stats["previous"] == 0:
            continue
        
        diff = stats["current"] - stats["previous"]
        trend = get_trend_indicator(diff)
        
        # MODIFIÉ : Utiliser la recherche insensible à la casse et sans espaces superflus
        lookup_key = os_category.strip().lower()
        eol_date = db_eol_dates_case_insensitive.get(lookup_key)
        
        support_status = "unknown"
        if eol_date:
            if eol_date < today:
                support_status = "unsupported"
            elif today <= eol_date < one_year_from_today:
                support_status = "approaching_eol"
            else:
                support_status = "well_supported"
        
        global_os_support_table_data.append({
            "os_name": os_category, # On garde le nom avec la bonne casse pour l'affichage
            "current_count": stats["current"],
            "difference": diff,
            "trend": trend,
            "eol_date_str": eol_date.strftime('%d/%m/%Y') if eol_date else "N/A",
            "support_status": support_status
        })
   
    # Données pour les graphiques d'évolution du Stockage (6 mois) ---
    storage_line_colors = {"total": "#76bd57", "used": "#85cbdb"} # Couleurs cohérentes avec l'histogramme

    storage_evolution_ville_data = {
        "labels": line_chart_labels,
        "datasets": [
            {"label": "Capacité Total Configurée (Go)", "data": [], "borderColor": storage_line_colors["total"], "tension": 0.1, "fill": False},
            {"label": "Capacité Consommée (Go)", "data": [], "borderColor": storage_line_colors["used"], "tension": 0.1, "fill": False}
        ]
    }
    storage_evolution_agglo_data = {
        "labels": line_chart_labels,
        "datasets": [
            {"label": "Capacité Total Configurée (Go)", "data": [], "borderColor": storage_line_colors["total"], "tension": 0.1, "fill": False},
            {"label": "Capacité Consommée (Go)", "data": [], "borderColor": storage_line_colors["used"], "tension": 0.1, "fill": False}
        ]
    }

    for period in line_chart_periods:
        # Données pour Ville
        ville_storage_stats = get_storage_stats_for_entity(conn, "Ville", period["year"], period["month"])
        storage_evolution_ville_data["datasets"][0]["data"].append(ville_storage_stats["total_size_gb"])
        storage_evolution_ville_data["datasets"][1]["data"].append(ville_storage_stats["used_size_gb"])

        # Données pour Agglomération
        agglo_storage_stats = get_storage_stats_for_entity(conn, "Agglomeration", period["year"], period["month"])
        storage_evolution_agglo_data["datasets"][0]["data"].append(agglo_storage_stats["total_size_gb"])
        storage_evolution_agglo_data["datasets"][1]["data"].append(agglo_storage_stats["used_size_gb"])
    
    # Récupération des données pour le tableau Kanban des activités ---
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM service_activites WHERE statut = 'A l''étude' ORDER BY date_debut DESC")
    activites_a_letude = cursor.fetchall()

    cursor.execute("SELECT * FROM service_activites WHERE statut = 'En cours' ORDER BY date_debut DESC")
    activites_en_cours = cursor.fetchall()

    # On affiche les 10 dernières activités terminées pour ne pas surcharger
    cursor.execute("SELECT * FROM service_activites WHERE statut = 'Terminé' ORDER BY date_fin DESC LIMIT 10") 
    activites_terminees = cursor.fetchall()
    
    # --- NOUVEAU : 12. Récupération des incidents des deux derniers mois pour le dashboard ---
    
    # Calculer la date de début de la période (il y a 2 mois)
    # Pour la simplicité, on prend le 1er jour du mois précédent le mois dernier.
    # Ex: si nous sommes le 14/10/2025, on prend les données depuis le 01/08/2025.
    today = date.today()
    # Le mois dernier
    first_day_of_current_month = today.replace(day=1)
    last_day_of_previous_month = first_day_of_current_month - timedelta(days=1)
    # Le mois d'avant
    first_day_of_previous_month = last_day_of_previous_month.replace(day=1)
    last_day_of_month_before = first_day_of_previous_month - timedelta(days=1)
    start_date_for_incidents = last_day_of_month_before.replace(day=1)

    start_date_str = start_date_for_incidents.isoformat() # Format "YYYY-MM-DD"

    cursor = conn.cursor()
    cursor.execute('''
        SELECT * FROM service_incidents 
        WHERE date_incident >= ? 
        ORDER BY date_incident DESC
    ''', (start_date_str,))
    
    recent_incidents = cursor.fetchall()
    # --- FIN de la nouvelle section ---
    
    
    # --- 4. RETOURNER LE DICTIONNAIRE DE CONTEXTE FINAL ---
    context_data = {
        "data_ville_categories": data_ville_categories, "data_agglo_categories": data_agglo_categories,
        "summary_ticket_data": summary_ticket_data,
        "evolution_ville_data_ticketing": evolution_ville_data_ticketing, "evolution_agglo_data_ticketing": evolution_agglo_data_ticketing,
        "ad_summary_data": ad_summary_data, "ad_ville_line_chart_data": ad_ville_line_chart_data, "ad_agglo_line_chart_data": ad_agglo_line_chart_data,
        "exchange_summary_data": exchange_summary_data, "evolution_exchange_ville_data": evolution_exchange_ville_data, "evolution_exchange_agglo_data": evolution_exchange_agglo_data,
        "vm_prod_doughnut_data": vm_prod_doughnut_data,
        "vm_type_stacked_bar_data": vm_type_stacked_bar_data,
        "overall_total_vms_for_stacked_bar": overall_total_vms_for_stacked_bar,
        "ms_os_table_data": ms_os_table_data,
        "linux_distro_table_data": linux_distro_table_data,
        "percentage_split_data": percentage_split_data,
        "storage_chart_data": storage_chart_data,
        "overall_configured_storage_tb": overall_configured_storage_tb,
        "newly_created_vms_list": newly_created_vms_list,
        "storage_evolution_ville_data": storage_evolution_ville_data,
        "storage_evolution_agglo_data": storage_evolution_agglo_data,
        "workstation_summary_data": workstation_summary_data,
        "workstation_evolution_data": workstation_evolution_data,
        "prod_os_table_data": prod_os_table_data,
        "prod_percentage_split_data": prod_percentage_split_data,
        "global_os_support_table_data": global_os_support_table_data,
        "activites_a_letude": activites_a_letude,
        "activites_en_cours": activites_en_cours,
        "activites_terminees": activites_terminees,
        "recent_incidents": recent_incidents
    }
    
    return context_data


# ==============================================================================
# SECTION 8: ROUTES FLASK (LES PAGES DE L'APPLICATION)
# ==============================================================================
@app.route('/')
def index_page():
    """Page d'accueil simple qui utilise le layout global."""
    conn = get_db_connection()
    global_years = get_global_available_years_for_filter(conn)
    # Pour la page d'accueil, on peut prendre l'année la plus récente ou l'année actuelle par défaut
    s_year = request.args.get('year', default=global_years[0] if global_years else datetime.now().year, type=int)
    s_month = request.args.get('month', default=datetime.now().month, type=int)
    conn.close()
    
    return render_template('index_home.html',
                           title="Accueil",
                           global_available_years=global_years,
                           global_selected_year=s_year,
                           global_selected_month=s_month)

@app.route('/reports/activities_kanban')
def report_activities_kanban():
    """
    Cette route ne retourne que le fragment HTML du tableau Kanban des activités
    pour être affiché dans une fenêtre modale.
    """
    conn = None
    try:
        conn = get_db_connection()
        # Récupérer l'année et le mois depuis les paramètres de l'URL
        selected_year = request.args.get('year', datetime.now().year, type=int)
        selected_month = request.args.get('month', datetime.now().month, type=int)
        
        # Récupérer les données des activités (logique similaire à prepare_principal_dashboard_data)
        cursor = conn.cursor()
        cursor.execute("SELECT * FROM service_activites WHERE statut = 'A l''étude' ORDER BY date_debut DESC")
        activites_a_letude = cursor.fetchall()
        cursor.execute("SELECT * FROM service_activites WHERE statut = 'En cours' ORDER BY date_debut DESC")
        activites_en_cours = cursor.fetchall()
        cursor.execute("SELECT * FROM service_activites WHERE statut = 'Terminé' ORDER BY date_fin DESC LIMIT 10")
        activites_terminees = cursor.fetchall()

        # Rendre un template "partiel" qui ne contient que le Kanban
        return render_template(
            '_report_kanban_activities.html', # Notez le "_" au début, une convention pour les partiels
            activites_a_letude=activites_a_letude,
            activites_en_cours=activites_en_cours,
            activites_terminees=activites_terminees
        )
    finally:
        if conn:
            conn.close()

@app.route('/back_office', methods=['GET', 'POST'])
def back_office_page():
    """
    Gère l'affichage du Back-Office et le traitement de tous les formulaires.
    """
    conn = None
    try:
        conn = get_db_connection()
        global_years = get_global_available_years_for_filter(conn)
        s_year = request.args.get('year', default=global_years[0] if global_years else datetime.now().year, type=int)
        s_month = request.args.get('month', default=datetime.now().month, type=int)

        if request.method == 'POST':
            
            # --- CAS 1 : FORMULAIRE DE MISE À JOUR EOL ---
            if 'submit_eol_update' in request.form:
                os_name_to_update = request.form.get('os_name_select')
                manual_os_name = request.form.get('os_name_manual', '').strip()
                if manual_os_name:
                    os_name_to_update = manual_os_name
                
                eol_date_str = request.form.get('eol_date')
                os_family = request.form.get('os_family', 'Windows') 
                notes = request.form.get('os_notes', '')

                if not os_name_to_update:
                    flash("Veuillez sélectionner ou saisir un nom d'OS.", "error")
                elif not eol_date_str:
                    flash("Veuillez saisir une date de fin de support.", "error")
                else:
                    try:
                        date.fromisoformat(eol_date_str)
                        cursor = conn.cursor()
                        cursor.execute('INSERT OR REPLACE INTO os_eol_manager (os_name_normalized, os_family, eol_date, user_notes) VALUES (?, ?, ?, ?)', 
                                       (os_name_to_update, os_family, eol_date_str, notes))
                        conn.commit()
                        flash(f"Date EOL pour '{os_name_to_update}' mise à jour/ajoutée.", "success")
                    except ValueError:
                        flash("Format de date invalide pour EOL. Veuillez utiliser AAAA-MM-JJ.", "error")
                    except sqlite3.Error as e:
                        flash(f"Erreur base de données lors de la mise à jour EOL : {e}", "error")
                
                return redirect(url_for('back_office_page', year=s_year, month=s_month))

            # --- CAS 2 : FORMULAIRE DE MISE À JOUR D'ACTIVITÉ ---
            elif 'submit_update_activity' in request.form:
                activity_id = request.form.get('submit_update_activity')
                new_description = request.form.get(f'description_{activity_id}', '').strip()
                new_entity = request.form.get(f'entity_{activity_id}')
                new_status = request.form.get(f'statut_{activity_id}')
                new_date_fin = request.form.get(f'date_fin_{activity_id}')
                new_motif = request.form.get(f'motif_fin_{activity_id}', '').strip()
                new_observations = request.form.get(f'observations_{activity_id}', '').strip()
                new_progress = request.form.get(f'progress_percentage_{activity_id}', 0, type=int)
                
                cursor = conn.cursor()
                cursor.execute("SELECT statut FROM service_activites WHERE id = ?", (activity_id,))
                current_activity = cursor.fetchone()

                if not current_activity:
                    flash(f"Erreur : Activité avec l'ID {activity_id} non trouvée.", "error")
                else:
                    current_status = current_activity['statut']
                    final_date_fin = new_date_fin if new_date_fin else None
                    final_motif = new_motif

                    if current_status == "A l'étude" and new_status == "Terminé" and not new_motif:
                        flash(f"Erreur sur l'activité ID {activity_id}: Le 'motif de fin' est obligatoire pour terminer une tâche 'A l'étude'.", "error")
                    else:
                        if new_date_fin and new_status != "Terminé":
                            new_status = "Terminé"
                            flash(f"Info (ID {activity_id}): Statut mis à 'Terminé' car une date de fin a été renseignée.", "info")
                        if new_status == "Terminé" and not final_date_fin:
                            final_date_fin = date.today().isoformat()
                        if new_status != "Terminé":
                            final_date_fin = None
                            final_motif = None
                        if new_status == "Terminé":
                            new_progress = 100
                        try:
                            cursor.execute('''
                                UPDATE service_activites
                                SET description = ?, entity = ?, progress_percentage = ?, statut = ?, date_fin = ?, motif_fin = ?, observations = ?, date_derniere_modif = ?
                                WHERE id = ?
                            ''', (new_description, new_entity, new_progress, new_status, final_date_fin, final_motif, new_observations, datetime.now(), activity_id))
                            conn.commit()
                            flash(f"Activité ID {activity_id} mise à jour.", "success")
                        except sqlite3.Error as e:
                            flash(f"Erreur DB lors de la MAJ ID {activity_id}: {e}", "error")
                
                return redirect(url_for('back_office_page', year=s_year, month=s_month))
            
            # --- CAS 3 : FORMULAIRE DE SUPPRESSION D'ACTIVITÉ ---
            elif 'submit_delete_activity' in request.form:
                activity_id_to_delete = request.form.get('activity_id_to_delete')
                try:
                    cursor = conn.cursor()
                    cursor.execute("DELETE FROM service_activites WHERE id = ?", (activity_id_to_delete,))
                    conn.commit()
                    flash(f"Activité ID {activity_id_to_delete} supprimée.", "success")
                except sqlite3.Error as e:
                    flash(f"Erreur DB lors de la suppression ID {activity_id_to_delete}: {e}", "error")
                
                return redirect(url_for('back_office_page', year=s_year, month=s_month))
            
            # --- CAS 4 : FORMULAIRE D'AJOUT D'ACTIVITÉ (CORRIGÉ) ---
            elif 'submit_new_activity' in request.form:
                description = request.form.get('description', '').strip()
                entity = request.form.get('entity')
                date_debut = request.form.get('date_debut')
                statut_initial = request.form.get('statut_initial')
                observations = request.form.get('observations', '').strip()
                # --- CORRECTION : AJOUT DE CETTE LIGNE ---
                progress = request.form.get('progress_percentage', 0, type=int) 

                if not description or not date_debut or not statut_initial:
                    flash("Description, date de début et statut sont obligatoires.", "error")
                else:
                    try:
                        cursor = conn.cursor()
                        # --- CORRECTION : AJOUT DE 'progress_percentage' ET 'progress' ---
                        cursor.execute('''
                            INSERT INTO service_activites 
                            (description, entity, progress_percentage, date_debut, statut, observations, date_derniere_modif)
                            VALUES (?, ?, ?, ?, ?, ?, ?)
                        ''', (description, entity, progress, date_debut, statut_initial, observations, datetime.now()))
                        conn.commit()
                        flash("Nouvelle activité ajoutée avec succès.", "success")
                    except sqlite3.Error as e:
                        flash(f"Erreur base de données lors de l'ajout de l'activité : {e}", "error")
                
                return redirect(url_for('back_office_page', year=s_year, month=s_month))
            
            # --- GESTION DES FORMULAIRES D'INCIDENTS (AJOUT, MISE À JOUR, SUPPRESSION) ---
            elif 'submit_new_incident' in request.form:
                cursor = conn.cursor()
                cursor.execute('INSERT INTO service_incidents (evenement, date_incident, duree_indisponibilite, est_programme, population_impactee, ticket_numero) VALUES (?, ?, ?, ?, ?, ?)',
                               (request.form.get('evenement'), request.form.get('date_incident'), request.form.get('duree_indisponibilite'), request.form.get('est_programme'), request.form.get('population_impactee'), request.form.get('ticket_numero')))
                conn.commit()
                flash("Nouvel incident ajouté avec succès.", "success")
                return redirect(url_for('back_office_page', year=s_year, month=s_month))

            elif 'submit_update_incident' in request.form:
                incident_id = request.form.get('incident_id')
                evenement = request.form.get('evenement')
                date_incident = request.form.get('date_incident')
                duree_indisponibilite = request.form.get('duree_indisponibilite')
                est_programme = request.form.get('est_programme')
                population_impactee = request.form.get('population_impactee')
                ticket_numero = request.form.get('ticket_numero')
                try:
                    cursor = conn.cursor()
                    cursor.execute('UPDATE service_incidents SET evenement = ?, date_incident = ?, duree_indisponibilite = ?, est_programme = ?, population_impactee = ?, ticket_numero = ? WHERE id = ?',
                                   (evenement, date_incident, duree_indisponibilite, est_programme, population_impactee, ticket_numero, incident_id))
                    conn.commit()
                    flash(f"Incident ID {incident_id} mis à jour avec succès.", "success")
                except sqlite3.Error as e:
                    flash(f"Erreur base de données lors de la mise à jour de l'incident : {e}", "error")
                return redirect(url_for('back_office_page', year=s_year, month=s_month))
            
            elif 'submit_delete_incident' in request.form:
                incident_id = request.form.get('incident_id_to_delete') # Nom corrigé
                try:
                    cursor = conn.cursor()
                    cursor.execute("DELETE FROM service_incidents WHERE id = ?", (incident_id,))
                    conn.commit()
                    flash(f"Incident ID {incident_id} supprimé avec succès.", "success")
                except sqlite3.Error as e:
                     flash(f"Erreur DB lors de la suppression de l'incident : {e}", "error")
                return redirect(url_for('back_office_page', year=s_year, month=s_month))  

            # --- CAS 5 : FORMULAIRE DE TÉLÉVERSEMENT DE FICHIERS ---
            elif 'fichiers_excel' in request.files and request.files.getlist('fichiers_excel')[0].filename != '':
                fichiers_televerses = request.files.getlist('fichiers_excel')
                fichiers_traites_avec_succes_compteur = 0

                for fichier_upload in fichiers_televerses:
                    if not (fichier_upload and fichier_autorise(fichier_upload.filename)):
                        continue

                    nom_fichier_original = fichier_upload.filename
                    nom_fichier_secu = secure_filename(nom_fichier_original)
                    chemin_enregistrement = os.path.join(app.config['UPLOAD_FOLDER'], nom_fichier_secu)
                    
                    try:
                        fichier_upload.save(chemin_enregistrement)
                        flash(f"Fichier '{nom_fichier_original}' téléversé.", "info")
                        
                        message_traitement_donnees = ""
                        donnees_traitees_avec_succes = False
                        parsed_info = None

                        # Liste des fonctions de parsing (votre code)
                        parsers = [
                            parse_ticketing_filename, parse_ad_comptes_filename, parse_exchange_filename, 
                            parse_vm_repartition_filename, parse_vm_os_stats_filename, 
                            parse_vms_creees_filename, parse_storage_overview_filename,
                            parse_workstation_filename, parse_os_inventory_filename
                        ]
                        
                        for parser in parsers:
                            parsed_info = parser(nom_fichier_original)
                            if parsed_info:
                                break 

                        # Traiter le fichier si reconnu (votre code)
                        if parsed_info:
                            if parsed_info.get("file_type") == "ticketing_categories":
                                message_traitement_donnees = process_ticketing_categories_file(conn, chemin_enregistrement, parsed_info["entity"], parsed_info["year"], parsed_info["month"])
                            elif parsed_info.get("file_type") in ["ticketing_global_ouverts", "ticketing_global_resolus"]:
                                message_traitement_donnees = process_ticketing_global_file(conn, chemin_enregistrement, parsed_info["entity"], parsed_info["year"], parsed_info["month"], parsed_info["file_type"])
                            elif parsed_info.get("file_module") == "infra_ad_comptes":
                                message_traitement_donnees = process_ad_comptes_file(conn, chemin_enregistrement, parsed_info["entity"], parsed_info["year"], parsed_info["month"], parsed_info["account_type"])
                            elif parsed_info.get("file_module") == "infra_exchange":
                                message_traitement_donnees = process_exchange_file(conn, chemin_enregistrement, parsed_info["entity"], parsed_info["year"], parsed_info["month"])
                            elif parsed_info.get("file_module") == "infra_vm_repartition":
                                message_traitement_donnees = process_vm_repartition_file(conn, chemin_enregistrement, parsed_info["year"], parsed_info["month"])
                            elif parsed_info.get("file_module") == "infra_vm_os":
                                message_traitement_donnees = process_vm_os_stats_file(conn, chemin_enregistrement, parsed_info["entity"], parsed_info["year"], parsed_info["month"])
                            elif parsed_info.get("file_module") == "infra_vms_creees":
                                message_traitement_donnees = process_vms_creees_file(conn, chemin_enregistrement, parsed_info["report_year"], parsed_info["report_month"])
                            elif parsed_info.get("file_module") == "infra_storage":
                                message_traitement_donnees = process_storage_overview_file(conn, chemin_enregistrement, parsed_info["year"], parsed_info["month"])
                            elif parsed_info.get("file_module") == "infra_workstation":
                                message_traitement_donnees = process_workstation_file(conn, chemin_enregistrement, parsed_info["entity"], parsed_info["year"], parsed_info["month"])
                            elif parsed_info.get("file_module") == "infra_os_inventory":
                                message_traitement_donnees = process_os_inventory_file(conn, chemin_enregistrement, parsed_info["year"], parsed_info["month"])
                            
                            flash(message_traitement_donnees, "info")
                            if "erreur" not in message_traitement_donnees.lower():
                                donnees_traitees_avec_succes = True
                        else:
                            flash(f"Le fichier '{nom_fichier_original}' n'a pas été reconnu.", "warning")

                        # Logique de suppression du fichier source (votre code)
                        if donnees_traitees_avec_succes:
                            fichiers_traites_avec_succes_compteur += 1
                            try:
                                os.remove(chemin_enregistrement)
                                flash(f"Fichier source '{nom_fichier_original}' supprimé.", "success")
                            except Exception as e_delete:
                                flash(f"Données de '{nom_fichier_original}' traitées, mais échec de la suppression : {e_delete}", "warning")
                        elif parsed_info and not donnees_traitees_avec_succes:
                            flash(f"Données de '{nom_fichier_original}' non traitées. Fichier source non supprimé.", "warning")
                    
                    except Exception as e_save_process:
                        flash(f"Erreur majeure lors du traitement du fichier '{nom_fichier_original}': {e_save_process}", "error")

                if fichiers_traites_avec_succes_compteur > 0:
                    flash(f"{fichiers_traites_avec_succes_compteur} fichier(s) ont été traités avec succès.", "success")
                
                return redirect(url_for('back_office_page', year=s_year, month=s_month))
        
        # --- LOGIQUE POUR LA MÉTHODE GET (votre code existant) ---
        cursor = conn.cursor()
        
        # Données pour la section EOL
        cursor.execute("SELECT DISTINCT os_name_raw FROM infra_vm_os_stats")
        raw_os_names_from_stats = [row['os_name_raw'] for row in cursor.fetchall()]
        discovered_normalized_os_names = set()
        for raw_name in raw_os_names_from_stats:
            norm_win = normalize_windows_os_name(raw_name) 
            if norm_win: discovered_normalized_os_names.add(norm_win)
        
        cursor.execute("SELECT id, os_name_normalized, os_family, eol_date, user_notes FROM os_eol_manager ORDER BY os_family, os_name_normalized")
        current_eol_data = cursor.fetchall() 
        os_names_in_eol_table = {row['os_name_normalized'] for row in current_eol_data}
        all_manageable_os_names = sorted(list(discovered_normalized_os_names.union(os_names_in_eol_table)))
        
        # Données pour la section Activités
        cursor.execute("SELECT * FROM service_activites WHERE statut = 'A l''étude' ORDER BY date_debut DESC")
        activites_a_letude = cursor.fetchall()
        cursor.execute("SELECT * FROM service_activites WHERE statut = 'En cours' ORDER BY date_debut DESC")
        activites_en_cours = cursor.fetchall()
        cursor.execute("SELECT * FROM service_activites WHERE statut = 'Terminé' ORDER BY date_fin DESC LIMIT 20")
        activites_terminees = cursor.fetchall()
        
        # Données pour la section Incidents
        cursor.execute("SELECT * FROM service_incidents ORDER BY date_incident DESC")
        incidents = cursor.fetchall()
                
        return render_template('back_office.html', 
                               title="Administration",
                               global_available_years=global_years,
                               global_selected_year=s_year,
                               global_selected_month=s_month,
                               current_eol_data=current_eol_data, 
                               discovered_os_names=all_manageable_os_names,
                               today_date=date.today().isoformat(),
                               activites_a_letude=activites_a_letude,
                               activites_en_cours=activites_en_cours,
                               activites_terminees=activites_terminees,
                               incidents=incidents)
    except Exception as e_main:
        flash(f"Une erreur générale est survenue sur la page Back-Office: {e_main}", "error")
        app.logger.error(f"Erreur dans back_office_page: {e_main}", exc_info=True)
        return redirect(url_for('index_page'))
    finally:
        if conn:
            conn.close()

@app.route('/dashboard_principal', methods=['GET'])
def principal_dashboard_page():
    """Affiche le tableau de bord consolidé principal."""
    conn = None
    # Initialiser les variables pour éviter les erreurs si la préparation échoue
    global_years = [datetime.now().year]
    selected_year = datetime.now().year
    selected_month = datetime.now().month
    final_context = {
        "title": "Dashboard Principal",
        "global_available_years": global_years,
        "global_selected_year": selected_year,
        "global_selected_month": selected_month,
    }

    try:
        conn = get_db_connection()
        
        # --- 1. GESTION DE LA SÉLECTION DE DATE ---
        global_years = get_global_available_years_for_filter(conn)
        # Logique pour trouver la date par défaut la plus récente
        default_year = global_years[0] if global_years else datetime.now().year
        default_month = datetime.now().month
        latest_all_dates = []
        all_tables_for_date_check = ["ticketing_global_stats", "infra_ad_comptes_stats", "infra_exchange_stats", "infra_vm_repartition", "infra_vm_os_stats", "infra_vms_creees", "infra_storage_stats"]
        for table_name in all_tables_for_date_check:
            _, latest_y, latest_m = get_available_years_months_from_db(conn, table_name)
            if latest_y and latest_m:
                latest_all_dates.append((latest_y, latest_m))
        if latest_all_dates:
            latest_all_dates.sort(key=lambda x: (x[0], x[1]), reverse=True)
            default_year = latest_all_dates[0][0]
            default_month = latest_all_dates[0][1]
        selected_year = request.args.get('year', default=default_year, type=int)
        selected_month = request.args.get('month', default=default_month, type=int)

        # --- 2. APPEL À LA FONCTION D'AIDE POUR PRÉPARER TOUTES LES DONNÉES ---
        indicator_data = prepare_principal_dashboard_data(conn, selected_year, selected_month)

        # --- 3. CONSTRUIRE LE CONTEXTE FINAL POUR LE TEMPLATE ---
        final_context.update(indicator_data)
        final_context["global_available_years"] = global_years
        final_context["global_selected_year"] = selected_year
        final_context["global_selected_month"] = selected_month
        
        return render_template('dashboard_principal.html', **final_context)

    except Exception as e_main:
        app.logger.error(f"Erreur dans principal_dashboard_page: {e_main}", exc_info=True)
        flash(f"Une erreur majeure est survenue lors de la préparation du Dashboard Principal: {e_main}", "error")
        # En cas d'erreur, on redirige vers une page sûre
        return redirect(url_for('back_office_page'))
    finally:
        if conn:
            conn.close()

@app.route('/export/pdf/principal')
def export_principal_pdf():
    """
    Génère un export PDF complet du dashboard principal, incluant les images des graphiques.
    """
    conn = None
    try:
        conn = get_db_connection()

        # --- 1. RÉCUPÉRATION DES PARAMÈTRES DE DATE DE L'URL ---
        # Si aucun paramètre n'est fourni, utilise la date actuelle par défaut.
        selected_year = request.args.get('year', default=datetime.now().year, type=int)
        selected_month = request.args.get('month', default=datetime.now().month, type=int)
        
        # --- 2. PRÉPARATION DE TOUTES LES DONNÉES ---
        # Appel à notre fonction d'aide qui centralise toute la logique de préparation des données.
        context_data = prepare_principal_dashboard_data(conn, selected_year, selected_month)

        # --- 3. GÉNÉRATION DES IMAGES DES GRAPHIQUES AVEC MATPLOTLIB ---
        print("PDF Export: Démarrage de la génération des images des graphiques...")
        chart_images = {}
        
        # Graphiques Ticketing (maintenant avec pourcentages sur l'anneau)
        chart_images['principalTicketingVilleCategoriesChart'] = generate_doughnut_chart_image(context_data.get('data_ville_categories'), "Tickets - Ville", f"Total: {context_data.get('data_ville_categories', {}).get('total_tickets', '')}", use_percent=True)
        chart_images['principalTicketingAggloCategoriesChart'] = generate_doughnut_chart_image(context_data.get('data_agglo_categories'), "Tickets - Agglomération", f"Total: {context_data.get('data_agglo_categories', {}).get('total_tickets', '')}", use_percent=True)
        chart_images['principalTicketingVilleEvolutionChart'] = generate_line_chart_image(context_data.get('evolution_ville_data_ticketing'), title="Évolution Tickets - Ville", y_axis_label="Nombre de Tickets")
        chart_images['principalTicketingAggloEvolutionChart'] = generate_line_chart_image(context_data.get('evolution_agglo_data_ticketing'), title="Évolution Tickets - Agglomération", y_axis_label="Nombre de Tickets")
        
        # Générer les graphiques pour la rubrique Infrastructure - Comptes AD
        chart_images['principalAdVilleEvolutionChart'] = generate_line_chart_image(context_data.get('ad_ville_line_chart_data'), title="Évolution Comptes AD - Ville", y_axis_label="Nombre de Comptes")
        chart_images['principalAdAggloEvolutionChart'] = generate_line_chart_image(context_data.get('ad_agglo_line_chart_data'), title="Évolution Comptes AD - Agglomération", y_axis_label="Nombre de Comptes")
        
        # Générer les graphiques pour la rubrique Infrastructure - Exchange
        # Note : ces graphiques ont deux axes Y, ce qui n'est pas géré par notre generate_line_chart_image simple.
        # Pour l'instant, ils ne seront pas générés. Nous pourrons créer un helper spécifique plus tard.
        print("Avertissement: La génération d'images pour les graphiques Exchange à double axe n'est pas encore implémentée.")

        # Générer les graphiques pour la rubrique Infrastructure Virtuelle
        doughnut_center_line1 = f"Total Prod : {context_data.get('vm_prod_doughnut_data', {}).get('total_current_prod_vms')}"
        doughnut_center_line2 = f"({context_data.get('vm_prod_doughnut_data', {}).get('difference_total_prod_vms')}) {context_data.get('vm_prod_doughnut_data', {}).get('trend_total_prod_vms')}"
        chart_images['vmProdDoughnutChart'] = generate_doughnut_chart_image(context_data.get('vm_prod_doughnut_data'), doughnut_center_line1, doughnut_center_line2, use_percent=False)
        chart_images['vmTypeStackedBarChart'] = generate_stacked_bar_chart_image(context_data.get('vm_type_stacked_bar_data'), title="Répartition VM par Type")
        chart_images['principalStorageUsageGroupedBarChart'] = generate_grouped_bar_chart_image(context_data.get('storage_chart_data'), title="Utilisation du Stockage")

        print("Génération des images terminée.")

        # --- 4. PRÉPARATION DU CONTEXTE FINAL POUR LE TEMPLATE PDF ---
        context_data["chart_images"] = chart_images
        context_data['title'] = f"Rapport d'Indicateurs - {selected_month:02d}/{selected_year}"
        context_data['generation_date'] = datetime.now().strftime("%d/%m/%Y %H:%M:%S")

        # --- 5. RENDU DU TEMPLATE HTML ET CONVERSION EN PDF ---
        print("Rendu du template PDF et conversion...")
        html_for_pdf = render_template('dashboard_principal_pdf.html', **context_data)
        pdf_buffer = BytesIO()
        
        def link_callback(uri, rel):
            """Aide xhtml2pdf à trouver les fichiers statiques comme les logos."""
            static_url_path = url_for('static', filename='')
            if uri.startswith(static_url_path):
                path_part = uri[len(static_url_path):]
                return os.path.join(app.static_folder, path_part)
            return uri

        pisa_status = pisa.CreatePDF(html_for_pdf, dest=pdf_buffer, link_callback=link_callback)

        if pisa_status.err:
            raise Exception(f"Erreur de génération PDF avec xhtml2pdf: {pisa_status.err}")

        pdf_bytes = pdf_buffer.getvalue()
        pdf_buffer.close()
        print("Génération du PDF terminée avec succès.")

        # --- 6. RETOUR DE LA RÉPONSE PDF ---
        response = make_response(pdf_bytes)
        response.headers['Content-Type'] = 'application/pdf'
        response.headers['Content-Disposition'] = f'attachment; filename="Rapport_Principal_{selected_year}_{selected_month:02d}.pdf"'
        return response

    except Exception as e_export:
        app.logger.error(f"Erreur majeure dans export_principal_pdf: {e_export}", exc_info=True)
        flash(f"Une erreur générale majeure est survenue lors de la création du PDF: {e_export}", "error")
        return redirect(url_for('principal_dashboard_page', year=request.args.get('year'), month=request.args.get('month')))
    finally:
        if conn:
            conn.close()


# ==============================================================================
# SECTION 9: BLOC D'EXÉCUTION DE L'APPLICATION
# ==============================================================================
if __name__ == '__main__':
    init_db()
    # Version simplifiée et recommandée sans Selenium :
    app.run(debug=True, port=5001)