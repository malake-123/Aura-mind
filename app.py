import os

import re

import uuid

import sqlite3

import smtplib

import mimetypes

import random

import unicodedata

from functools import wraps

from pathlib import Path

from datetime import datetime

from email.message import EmailMessage



from flask import Flask, render_template, request, jsonify, session, send_file

from werkzeug.utils import secure_filename

from werkzeug.security import generate_password_hash, check_password_hash



import pandas as pd



try:

          import requests

except ImportError:

          requests = None



# Lit le fichier .env (python -m pip install python-dotenv)
try:

          from dotenv import load_dotenv

          load_dotenv()

except ImportError:

          pass



# =====================================================
#     CONFIGURATION     (tout se met dans le fichier .env)
#
#     Exemple de contenu du fichier .env :
#
#     SECRET_KEY=une_phrase_longue_et_secrete
#     GROQ_API_KEY=gsk_xxxxxxxxxxxxxxxx
#
#     Chaque utilisateur enregistre lui-même son mot de passe
#     d'application Gmail dans la page "Mon profil".
# =====================================================
# Assistant IA : Groq (gratuit). Clé sur https://console.groq.com
GROQ_API_KEY = os.getenv("GROQ_API_KEY", "").strip()

GROQ_MODEL = os.getenv("GROQ_MODEL", "openai/gpt-oss-120b")

GROQ_URL = "https://api.groq.com/openai/v1/chat/completions"



ROOT = Path(__file__).resolve().parent

DATA_DIR = ROOT / "auramind_data"

CV_DIR = DATA_DIR / "cv"

DATA_DIR.mkdir(exist_ok=True)

CV_DIR.mkdir(exist_ok=True)



DB_PATH = DATA_DIR / "auramind_v2.db"



app = Flask(__name__)

app.secret_key = os.getenv("SECRET_KEY", "auramind-local-secret")

app.config["MAX_CONTENT_LENGTH"] = 12 * 1024 * 1024



ALLOWED_EXTENSIONS = {"pdf", "docx", "txt", "doc"}

EXCEL_EXTENSIONS = (".xlsx", ".xls", ".csv")



# Noms de colonnes acceptés dans ton fichier Excel
ALIASES = {

          "name": ["name", "nom", "entreprise", "company", "société", "societe",

                                  "nom entreprise", "nom de l'entreprise", "raison sociale"],

          "city": ["city", "ville", "localisation", "ville / région",

                                  "ville / region", "région", "region"],

          "address": ["address", "adresse"],

          "website": ["website", "site", "site web", "url", "web"],

          "email": ["email", "e-mail", "mail", "courriel",

                                   "email_recrutement", "adresse_email", "email candidature"],

          "phone": ["phone", "telephone", "téléphone", "tel", "tél", "numero",

                                   "numéro", "gsm"],

          "sector": ["sector", "secteur", "domaine", "activité", "activite",

                                       "secteur / spécialité", "secteur / specialite", "spécialité"],

}



EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")





# ---------------- DATABASE ----------------
def db():

          con = sqlite3.connect(DB_PATH)

          con.row_factory = sqlite3.Row

          return con





def now():

          return datetime.now().isoformat(timespec="seconds")





def init_db():

          con = db()

          con.executescript("""

          CREATE TABLE IF NOT EXISTS users (

                    id INTEGER PRIMARY KEY AUTOINCREMENT,

                    email TEXT UNIQUE NOT NULL,

                    password_hash TEXT NOT NULL,

                    gmail_app_password TEXT DEFAULT '',

                    created_at TEXT

          );



          CREATE TABLE IF NOT EXISTS companies (

                    id INTEGER PRIMARY KEY AUTOINCREMENT,

                    user_id INTEGER NOT NULL,

                    name TEXT NOT NULL,

                    city TEXT DEFAULT '',

                    address TEXT DEFAULT '',

                    website TEXT DEFAULT '',

                    email TEXT DEFAULT '',

                    phone TEXT DEFAULT '',

                    sector TEXT DEFAULT '',

                    created_at TEXT

          );



          CREATE TABLE IF NOT EXISTS applications (

                    id INTEGER PRIMARY KEY AUTOINCREMENT,

                    user_id INTEGER NOT NULL,

                    company TEXT NOT NULL,

                    position TEXT DEFAULT '',

                    email TEXT DEFAULT '',

                    status TEXT DEFAULT 'À préparer',

                    notes TEXT DEFAULT '',

                    created_at TEXT

          );



          CREATE TABLE IF NOT EXISTS favorites (

                    id INTEGER PRIMARY KEY AUTOINCREMENT,

                    user_id INTEGER NOT NULL,

                    title TEXT,

                    company TEXT,

                    location TEXT,

                    url TEXT,

                    created_at TEXT

          );



          CREATE TABLE IF NOT EXISTS profile (

                    user_id INTEGER PRIMARY KEY,

                    name TEXT DEFAULT '',

                    city TEXT DEFAULT 'Marrakech',

                    target TEXT DEFAULT 'Intelligence Artificielle & Data Science',

                    skills TEXT DEFAULT 'Python, SQL, Machine Learning, Data Analysis',

                    cv_filename TEXT DEFAULT ''

          );



          CREATE TABLE IF NOT EXISTS email_logs (

                    id INTEGER PRIMARY KEY AUTOINCREMENT,

                    user_id INTEGER NOT NULL,

                    recipient TEXT,

                    subject TEXT,

                    status TEXT,

                    resend_id TEXT DEFAULT '',

                    error TEXT DEFAULT '',

                    created_at TEXT

          );

          """)



          # Nouvelles colonnes du profil (ajoutées sans effacer les anciennes données)
          for col in ("formation", "phone", "cv_docx_filename"):

                    try:

                              con.execute(f"ALTER TABLE profile ADD COLUMN {col} TEXT DEFAULT ''")

                    except sqlite3.OperationalError:

                              pass



          con.commit()

          con.close()





def rows_to_list(rows):

          return [dict(row) for row in rows]





def json_error(message, code=400):

          return jsonify({"success": False, "error": message}), code





# ---------------- AUTHENTIFICATION ----------------
def uid():

          return session["uid"]





def login_required(f):

          @wraps(f)

          def wrapper(*args, **kwargs):

                    if not session.get("uid"):

                              return json_error("Connexion requise.", 401)

                    return f(*args, **kwargs)

          return wrapper





def get_profile():

          con = db()

          row = con.execute("SELECT * FROM profile WHERE user_id=?", (uid(),)).fetchone()

          con.close()

          return dict(row) if row else {}





def allowed_file(filename):

          return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED_EXTENSIONS





# ---------------- EXCEL ----------------
def find_excel_file():

          """Cherche ton fichier Excel dans le dossier du projet

          ou dans auramind_data (le premier trouvé)."""

          for folder in (ROOT, DATA_DIR):

                    for path in sorted(folder.iterdir()):

                              if (

                                        path.is_file()

                                        and path.suffix.lower() in EXCEL_EXTENSIONS

                                        and not path.name.startswith(("~$", "."))

                              ):

                                        return path

          return None





def read_table(source, extension):

          if extension == ".csv":

                    try:

                              return pd.read_csv(source, sep=None, engine="python",

                                                                               encoding="utf-8-sig")

                    except UnicodeDecodeError:

                              if hasattr(source, "seek"):

                                        source.seek(0)

                              return pd.read_csv(source, sep=None, engine="python",

                                                                               encoding="latin-1")

          raw = pd.read_excel(source, header=None)

          return use_detected_header(raw)





def use_detected_header(raw):

          """Ton fichier a un titre au-dessus des colonnes : on cherche

          automatiquement la ligne qui contient 'Nom', 'Ville', 'Email'..."""

          known = {a for aliases in ALIASES.values() for a in aliases}

          header_row = 0



          for i in range(min(len(raw), 15)):

                    cells = {str(v).strip().lower() for v in raw.iloc[i] if pd.notna(v)}

                    if len(cells & known) >= 3:

                              header_row = i

                              break



          frame = raw.iloc[header_row + 1:].copy()

          frame.columns = [str(c).strip() for c in raw.iloc[header_row]]

          return frame.reset_index(drop=True)





def find_value(row, key):

          for alias in ALIASES[key]:

                    if alias in row.index:

                              value = row[alias]

                              if pd.notna(value):

                                        text = str(value).strip()

                                        # On ne garde que de vrais emails (pas "Page Careers", etc.)
                                        if key == "email" and not EMAIL_RE.match(text):

                                                  return ""

                                        return text

          return ""





def import_frame(frame, user_id):

          """Insère les lignes du tableau dans la base de cet utilisateur,

          sans doublons."""

          frame.columns = [str(c).strip().lower() for c in frame.columns]



          con = db()

          existing = {

                    (r["name"].lower(), (r["email"] or "").lower())

                    for r in con.execute(

                              "SELECT name, email FROM companies WHERE user_id=?", (user_id,)

                    )

          }



          added = 0

          skipped = 0



          for _, row in frame.iterrows():

                    name = find_value(row, "name")

                    if not name:

                              skipped += 1

                              continue



                    email = find_value(row, "email")

                    key = (name.lower(), email.lower())

                    if key in existing:

                              skipped += 1

                              continue



                    con.execute("""

                              INSERT INTO companies

                              (user_id, name, city, address, website, email, phone, sector, created_at)

                              VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)

                    """, (

                              user_id,

                              name,

                              find_value(row, "city"),

                              find_value(row, "address"),

                              find_value(row, "website"),

                              email,

                              find_value(row, "phone"),

                              find_value(row, "sector"),

                              now()

                    ))

                    existing.add(key)

                    added += 1



          con.commit()

          con.close()

          return added, skipped





def load_excel_from_disk(user_id):

          path = find_excel_file()

          if path is None:

                    return None, 0, 0

          frame = read_table(path, path.suffix.lower())

          added, skipped = import_frame(frame, user_id)

          return path.name, added, skipped





init_db()





# ---------------- HOME ----------------
@app.route("/")

def home():

          return render_template("index.html")





# ---------------- AUTH ROUTES ----------------
@app.route("/api/auth/register", methods=["POST"])

def register():

          data = request.get_json(silent=True) or {}

          email = data.get("email", "").strip().lower()

          password = data.get("password", "")

          name = data.get("name", "").strip()

          phone = data.get("phone", "").strip()

          city = data.get("city", "").strip()

          formation = data.get("formation", "").strip()

          target = data.get("target", "").strip()

          skills = data.get("skills", "").strip()



          if not name:

                    return json_error("Le nom complet est obligatoire.")

          if not EMAIL_RE.match(email):

                    return json_error("Email invalide.")

          if len(password) < 6:

                    return json_error("Mot de passe : 6 caractères minimum.")

          if password != data.get("confirm", ""):

                    return json_error("Les mots de passe ne correspondent pas.")



          con = db()

          if con.execute("SELECT 1 FROM users WHERE email=?", (email,)).fetchone():

                    con.close()

                    return json_error("Cet email a déjà un compte.", 409)



          cur = con.execute(

                    "INSERT INTO users (email, password_hash, created_at) VALUES (?, ?, ?)",

                    (email, generate_password_hash(password), now())

          )

          user_id = cur.lastrowid

          con.execute("""

                    INSERT INTO profile (user_id, name, phone, city, formation, target, skills)

                    VALUES (?, ?, ?, ?, ?, ?, ?)

          """, (

                    user_id, name, phone,

                    city or "Marrakech",

                    formation,

                    target or "Intelligence Artificielle & Data Science",

                    skills or "Python, SQL, Machine Learning, Data Analysis",

          ))

          con.commit()

          con.close()



          try:

                    load_excel_from_disk(user_id)

          except Exception as exc:

                    print(" [!] Erreur lecture Excel :", exc)



          session["uid"] = user_id

          return jsonify({"success": True, "email": email})





@app.route("/api/auth/login", methods=["POST"])

def login():

          data = request.get_json(silent=True) or {}

          email = data.get("email", "").strip().lower()



          con = db()

          user = con.execute("SELECT * FROM users WHERE email=?", (email,)).fetchone()

          con.close()



          if not user or not check_password_hash(user["password_hash"], data.get("password", "")):

                    return json_error("Email ou mot de passe incorrect.", 401)



          session["uid"] = user["id"]

          return jsonify({"success": True, "email": user["email"]})





@app.route("/api/auth/logout", methods=["POST"])

def logout():

          session.clear()

          return jsonify({"success": True})





@app.route("/api/auth/me")

def me():

          if not session.get("uid"):

                    return jsonify({"logged_in": False})



          con = db()

          user = con.execute(

                    "SELECT email, gmail_app_password FROM users WHERE id=?", (uid(),)

          ).fetchone()

          con.close()



          if not user:

                    session.clear()

                    return jsonify({"logged_in": False})



          return jsonify({

                    "logged_in": True,

                    "email": user["email"],

                    "gmail_set": bool(user["gmail_app_password"])

          })





@app.route("/api/auth/gmail", methods=["POST"])

@login_required

def save_gmail():

          pwd = (request.get_json(silent=True) or {}).get("password", "")

          pwd = pwd.replace(" ", "").strip()



          con = db()

          con.execute("UPDATE users SET gmail_app_password=? WHERE id=?", (pwd, uid()))

          con.commit()

          con.close()

          return jsonify({"success": True})





# ---------------- DASHBOARD ----------------
@app.route("/api/dashboard")

@login_required

def dashboard():

          con = db()

          u = uid()

          companies_count = con.execute(

                    "SELECT COUNT(*) FROM companies WHERE user_id=?", (u,)).fetchone()[0]

          applications_count = con.execute(

                    "SELECT COUNT(*) FROM applications WHERE user_id=?", (u,)).fetchone()[0]

          interviews = con.execute(

                    "SELECT COUNT(*) FROM applications WHERE user_id=? AND status='Entretien'",

                    (u,)).fetchone()[0]

          favorites_count = con.execute(

                    "SELECT COUNT(*) FROM favorites WHERE user_id=?", (u,)).fetchone()[0]

          recent = con.execute(

                    "SELECT * FROM applications WHERE user_id=? ORDER BY id DESC LIMIT 5",

                    (u,)).fetchall()

          con.close()



          return jsonify({

                    "companies": companies_count,

                    "applications": applications_count,

                    "interviews": interviews,

                    "favorites": favorites_count,

                    "recent": rows_to_list(recent)

          })





# ---------------- PROFILE ----------------
@app.route("/api/profile", methods=["GET", "POST"])

@login_required

def profile():

          con = db()



          if request.method == "GET":

                    row = con.execute("SELECT * FROM profile WHERE user_id=?", (uid(),)).fetchone()

                    con.close()

                    return jsonify(dict(row) if row else {})



          data = request.get_json(silent=True) or {}

          con.execute("""

                    UPDATE profile SET name=?, city=?, target=?, skills=?, formation=?, phone=?

                    WHERE user_id=?

          """, (

                    data.get("name", ""),

                    data.get("city", "Marrakech"),

                    data.get("target", ""),

                    data.get("skills", ""),

                    data.get("formation", ""),

                    data.get("phone", ""),

                    uid()

          ))

          con.commit()

          con.close()

          return jsonify({"success": True})





# ---------------- COMPANIES ----------------
@app.route("/api/companies", methods=["GET", "POST"])

@login_required

def companies():

          con = db()



          if request.method == "GET":

                    q = request.args.get("q", "").strip()

                    if q:

                              like = f"%{q}%"

                              rows = con.execute("""

                                        SELECT * FROM companies

                                        WHERE user_id=? AND (name LIKE ? OR city LIKE ? OR sector LIKE ?)

                                        ORDER BY id DESC

                              """, (uid(), like, like, like)).fetchall()

                    else:

                              rows = con.execute(

                                        "SELECT * FROM companies WHERE user_id=? ORDER BY id DESC",

                                        (uid(),)).fetchall()

                    con.close()

                    return jsonify(rows_to_list(rows))



          data = request.get_json(silent=True) or {}

          name = data.get("name", "").strip()

          if not name:

                    con.close()

                    return json_error("Le nom de l'entreprise est obligatoire.")



          con.execute("""

                    INSERT INTO companies

                    (user_id, name, city, address, website, email, phone, sector, created_at)

                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)

          """, (

                    uid(),

                    name,

                    data.get("city", ""),

                    data.get("address", ""),

                    data.get("website", ""),

                    data.get("email", ""),

                    data.get("phone", ""),

                    data.get("sector", ""),

                    now()

          ))

          con.commit()

          con.close()

          return jsonify({"success": True})





@app.route("/api/companies/<int:company_id>", methods=["DELETE"])

@login_required

def delete_company(company_id):

          con = db()

          con.execute("DELETE FROM companies WHERE id=? AND user_id=?", (company_id, uid()))

          con.commit()

          con.close()

          return jsonify({"success": True})





# ---------------- IMPORT EXCEL / CSV ----------------
@app.route("/api/import", methods=["POST"])

@login_required

def import_companies():

          """Import manuel : tu envoies ton fichier depuis la page."""

          file = request.files.get("file")

          if not file or not file.filename:

                    return json_error("Aucun fichier sélectionné.")



          extension = "." + secure_filename(file.filename).rsplit(".", 1)[-1].lower()

          if extension not in EXCEL_EXTENSIONS:

                    return json_error("Format accepté : Excel (.xlsx, .xls) ou CSV.")



          try:

                    frame = read_table(file, extension)

                    added, skipped = import_frame(frame, uid())

                    return jsonify({"success": True, "imported": added, "skipped": skipped})

          except Exception as exc:

                    return json_error(f"Erreur import : {exc}")





@app.route("/api/excel/reload", methods=["POST", "GET"])

@login_required

def reload_excel():

          """Relit le fichier Excel du dossier (après l'avoir modifié)."""

          try:

                    filename, added, skipped = load_excel_from_disk(uid())

                    if filename is None:

                              return json_error("Aucun fichier Excel trouvé dans le dossier du projet.")

                    return jsonify({

                              "success": True,

                              "file": filename,

                              "imported": added,

                              "skipped": skipped

                    })

          except Exception as exc:

                    return json_error(f"Erreur lecture Excel : {exc}")





# ---------------- APPLICATIONS ----------------
@app.route("/api/applications", methods=["GET", "POST"])

@login_required

def applications():

          con = db()



          if request.method == "GET":

                    rows = con.execute(

                              "SELECT * FROM applications WHERE user_id=? ORDER BY id DESC",

                              (uid(),)).fetchall()

                    con.close()

                    return jsonify(rows_to_list(rows))



          data = request.get_json(silent=True) or {}

          company = data.get("company", "").strip()

          if not company:

                    con.close()

                    return json_error("Le nom de l'entreprise est obligatoire.")



          con.execute("""

                    INSERT INTO applications

                    (user_id, company, position, email, status, notes, created_at)

                    VALUES (?, ?, ?, ?, ?, ?, ?)

          """, (

                    uid(),

                    company,

                    data.get("position", ""),

                    data.get("email", ""),

                    data.get("status", "À préparer"),

                    data.get("notes", ""),

                    now()

          ))

          con.commit()

          con.close()

          return jsonify({"success": True})





@app.route("/api/applications/<int:application_id>", methods=["PATCH", "DELETE"])

@login_required

def edit_application(application_id):

          con = db()



          if request.method == "DELETE":

                    con.execute("DELETE FROM applications WHERE id=? AND user_id=?",

                                                  (application_id, uid()))

          else:

                    data = request.get_json(silent=True) or {}

                    con.execute("""

                              UPDATE applications SET

                              status=COALESCE(?, status),

                              notes=COALESCE(?, notes)

                              WHERE id=? AND user_id=?

                    """, (data.get("status"), data.get("notes"), application_id, uid()))



          con.commit()

          con.close()

          return jsonify({"success": True})





# ---------------- FAVORITES ----------------
@app.route("/api/favorites", methods=["GET", "POST"])

@login_required

def favorites():

          con = db()



          if request.method == "GET":

                    rows = con.execute(

                              "SELECT * FROM favorites WHERE user_id=? ORDER BY id DESC",

                              (uid(),)).fetchall()

                    con.close()

                    return jsonify(rows_to_list(rows))



          data = request.get_json(silent=True) or {}

          con.execute("""

                    INSERT INTO favorites (user_id, title, company, location, url, created_at)

                    VALUES (?, ?, ?, ?, ?, ?)

          """, (

                    uid(),

                    data.get("title", ""),

                    data.get("company", ""),

                    data.get("location", ""),

                    data.get("url", ""),

                    now()

          ))

          con.commit()

          con.close()

          return jsonify({"success": True})





@app.route("/api/favorites/<int:item_id>", methods=["DELETE"])

@login_required

def delete_favorite(item_id):

          con = db()

          con.execute("DELETE FROM favorites WHERE id=? AND user_id=?", (item_id, uid()))

          con.commit()

          con.close()

          return jsonify({"success": True})





# ---------------- CV UPLOAD ----------------
@app.route("/api/cv/upload", methods=["POST"])

@login_required

def upload_cv():

          file = request.files.get("file")



          if not file or not file.filename:

                    return json_error("Sélectionne un CV.")



          if not allowed_file(file.filename):

                    return json_error("Format accepté : PDF, DOCX, DOC, TXT.")



          unique_name = f"{uuid.uuid4().hex}_{secure_filename(file.filename)}"

          file.save(CV_DIR / unique_name)



          con = db()

          con.execute("UPDATE profile SET cv_filename=?, cv_docx_filename='' WHERE user_id=?",

                                        (unique_name, uid()))

          con.commit()

          con.close()



          return jsonify({"success": True, "filename": unique_name})





# ---------------- CV ANALYSIS ----------------
@app.route("/api/cv/analyze", methods=["POST"])

@login_required

def analyze_cv():

          profile_data = get_profile()

          filename = profile_data.get("cv_filename", "")



          if not filename:

                    return json_error("Charge ton CV d'abord.")



          path = CV_DIR / secure_filename(filename)

          if not path.exists():

                    return json_error("Le fichier CV est introuvable.")



          try:

                    suffix = path.suffix.lower()



                    if suffix == ".txt":

                              text_content = path.read_text(encoding="utf-8", errors="ignore")



                    elif suffix == ".pdf":

                              from pypdf import PdfReader

                              reader = PdfReader(str(path))

                              text_content = "\n".join(p.extract_text() or "" for p in reader.pages)



                    elif suffix == ".docx":

                              from docx import Document

                              document = Document(str(path))

                              text_content = "\n".join(p.text for p in document.paragraphs)



                    else:

                              return json_error(

                                        "L'analyse des fichiers .doc n'est pas prise en charge. "

                                        "Utilise un PDF ou un DOCX."

                              )



          except Exception as exc:

                    return json_error(f"Erreur lecture CV : {exc}")



          skills = [s.strip() for s in profile_data.get("skills", "").split(",") if s.strip()]

          lowered = text_content.lower()

          found = [s for s in skills if s.lower() in lowered]



          return jsonify({

                    "success": True,

                    "characters": len(text_content),

                    "skills_found": found,

                    "skills_missing": [s for s in skills if s not in found],

                    "text_preview": text_content[:3000]

          })







# ---------------- CREATION AUTOMATIQUE DU CV ----------------

def _cv_clean(value, limit=5000):
    """Nettoie les champs saisis avant de les intégrer au CV."""
    return str(value or "").strip()[:limit]


def _cv_sections(data):
    """Construit les sections sans inventer d'expérience ou de diplôme."""
    sections = []
    mapping = [
        ("Profil", "summary"),
        ("Formation", "formation"),
        ("Expériences professionnelles", "experience"),
        ("Projets", "projects"),
        ("Compétences", "skills"),
        ("Langues", "languages"),
        ("Certifications", "certifications"),
    ]
    for title, key in mapping:
        value = _cv_clean(data.get(key), 4000)
        if value:
            sections.append((title, value))
    return sections


@app.route("/api/cv/generate", methods=["POST"])
@login_required
def generate_cv():
    data = request.get_json(silent=True) or {}
    profile_data = get_profile()

    con = db()
    account = con.execute(
        "SELECT email FROM users WHERE id=?", (uid(),)
    ).fetchone()
    con.close()

    cv_data = {
        "name": _cv_clean(data.get("name") or profile_data.get("name"), 160),
        "email": _cv_clean(data.get("email") or (account["email"] if account else ""), 200),
        "phone": _cv_clean(data.get("phone") or profile_data.get("phone"), 80),
        "city": _cv_clean(data.get("city") or profile_data.get("city"), 120),
        "target": _cv_clean(data.get("target") or profile_data.get("target"), 180),
        "formation": _cv_clean(data.get("formation") or profile_data.get("formation"), 1500),
        "skills": _cv_clean(data.get("skills") or profile_data.get("skills"), 1500),
        "summary": _cv_clean(data.get("summary"), 2500),
        "experience": _cv_clean(data.get("experience"), 4000),
        "projects": _cv_clean(data.get("projects"), 4000),
        "languages": _cv_clean(data.get("languages"), 1000),
        "certifications": _cv_clean(data.get("certifications"), 1500),
    }

    if not cv_data["name"]:
        return json_error("Ajoute ton nom dans Mon profil avant de créer le CV.")
    if not cv_data["target"] and not cv_data["formation"]:
        return json_error("Ajoute au moins une formation ou un objectif professionnel.")

    # Dépendances utilisées uniquement lors de la création du CV.
    try:
        from docx import Document
        from docx.shared import Inches, Pt, RGBColor
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn
        from reportlab.lib import colors
        from reportlab.lib.enums import TA_LEFT, TA_CENTER
        from reportlab.lib.pagesizes import A4
        from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
        from reportlab.lib.units import mm
        from reportlab.platypus import (
            SimpleDocTemplate, Paragraph, Spacer, HRFlowable, KeepTogether,
            Table, TableStyle
        )
        from xml.sax.saxutils import escape as xml_escape
    except ImportError as exc:
        return json_error(
            "Pour créer les fichiers Word et PDF, installe ces bibliothèques : "
            "python -m pip install python-docx reportlab. Détail : " + str(exc),
            500
        )

    token = uuid.uuid4().hex
    pdf_name = f"CV_AuraMind_{token}.pdf"
    docx_name = f"CV_AuraMind_{token}.docx"
    pdf_path = CV_DIR / pdf_name
    docx_path = CV_DIR / docx_name
    sections = _cv_sections(cv_data)

    try:
        # -------- Version Word : mise en page moderne --------
        document = Document()
        section = document.sections[0]
        section.top_margin = Inches(0.55)
        section.bottom_margin = Inches(0.55)
        section.left_margin = Inches(0.68)
        section.right_margin = Inches(0.68)
        normal = document.styles["Normal"]
        normal.font.name = "Aptos"
        normal.font.size = Pt(9.5)
        normal.font.color.rgb = RGBColor(48, 57, 76)
        normal.paragraph_format.space_after = Pt(3)

        header = document.add_table(rows=1, cols=1)
        header.alignment = WD_TABLE_ALIGNMENT.CENTER
        cell = header.cell(0, 0)
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        shade = OxmlElement('w:shd'); shade.set(qn('w:fill'), '172B4D'); cell._tc.get_or_add_tcPr().append(shade)
        p = cell.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(13); p.paragraph_format.space_after = Pt(5)
        r = p.add_run(cv_data["name"]); r.bold = True; r.font.name = "Aptos Display"; r.font.size = Pt(25); r.font.color.rgb = RGBColor(255,255,255)
        if cv_data["target"]:
            p = cell.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_after = Pt(8)
            r = p.add_run(cv_data["target"]); r.bold = True; r.font.size = Pt(11); r.font.color.rgb = RGBColor(244,185,58)
        contact = "   •   ".join(x for x in [cv_data["email"], cv_data["phone"], cv_data["city"]] if x)
        if contact:
            p = document.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(7); p.paragraph_format.space_after = Pt(8)
            r = p.add_run(contact); r.font.size = Pt(8.5); r.font.color.rgb = RGBColor(91,103,126)

        for title, content in sections:
            p = document.add_paragraph()
            p.paragraph_format.space_before = Pt(9); p.paragraph_format.space_after = Pt(4)
            r = p.add_run(title.upper()); r.bold = True; r.font.name = "Aptos Display"; r.font.size = Pt(10.5); r.font.color.rgb = RGBColor(35,75,130)
            ppr = p._p.get_or_add_pPr(); borders = OxmlElement('w:pBdr'); bottom = OxmlElement('w:bottom')
            bottom.set(qn('w:val'),'single'); bottom.set(qn('w:sz'),'8'); bottom.set(qn('w:space'),'3'); bottom.set(qn('w:color'),'F4B93A'); borders.append(bottom); ppr.append(borders)
            for line in content.splitlines():
                line = line.strip()
                if line:
                    p = document.add_paragraph(line)
                    p.paragraph_format.left_indent = Inches(0.04)
                    p.paragraph_format.space_after = Pt(2)
        document.save(str(docx_path))

        # -------- Version PDF : en-tête bleu nuit et sections structurées --------
        navy = colors.HexColor("#172B4D")
        blue = colors.HexColor("#24538A")
        gold = colors.HexColor("#F4B93A")
        styles = getSampleStyleSheet()
        title_style = ParagraphStyle("CVTitle", parent=styles["Title"], fontName="Helvetica-Bold", fontSize=23, leading=27, textColor=colors.white, alignment=TA_CENTER, spaceAfter=4)
        target_style = ParagraphStyle("CVTarget", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=10.5, leading=14, textColor=gold, alignment=TA_CENTER, spaceAfter=2)
        contact_style = ParagraphStyle("CVContact", parent=styles["Normal"], fontSize=8, leading=11, textColor=colors.HexColor("#5B677E"), alignment=TA_CENTER, spaceAfter=8)
        section_style = ParagraphStyle("CVSection", parent=styles["Heading2"], fontName="Helvetica-Bold", fontSize=10.5, leading=13, textColor=blue, spaceBefore=7, spaceAfter=4)
        body_style = ParagraphStyle("CVBody", parent=styles["BodyText"], fontName="Helvetica", fontSize=9, leading=12, textColor=colors.HexColor("#30394C"), spaceAfter=2)

        header_content = [Paragraph(xml_escape(cv_data["name"]), title_style)]
        if cv_data["target"]:
            header_content.append(Paragraph(xml_escape(cv_data["target"]), target_style))
        header_table = Table([[header_content]], colWidths=[172*mm])
        header_table.setStyle(TableStyle([
            ("BACKGROUND", (0,0), (-1,-1), navy), ("BOX", (0,0), (-1,-1), 0, navy),
            ("LEFTPADDING", (0,0), (-1,-1), 12), ("RIGHTPADDING", (0,0), (-1,-1), 12),
            ("TOPPADDING", (0,0), (-1,-1), 13), ("BOTTOMPADDING", (0,0), (-1,-1), 12),
        ]))
        story = [header_table, Spacer(1, 7)]
        contact_items = [xml_escape(x) for x in [cv_data["email"], cv_data["phone"], cv_data["city"]] if x]
        if contact_items:
            story.append(Paragraph("  •  ".join(contact_items), contact_style))
        story.append(HRFlowable(width="100%", thickness=1.5, color=gold, spaceBefore=1, spaceAfter=5))
        for title, content in sections:
            block = [Paragraph(xml_escape(title.upper()), section_style), HRFlowable(width="100%", thickness=0.5, color=colors.HexColor("#DCE4EF"), spaceAfter=4)]
            for line in content.splitlines():
                line = line.strip()
                if line:
                    block.append(Paragraph(xml_escape(line), body_style))
            story.append(KeepTogether(block))

        pdf = SimpleDocTemplate(str(pdf_path), pagesize=A4, rightMargin=19*mm, leftMargin=19*mm, topMargin=13*mm, bottomMargin=15*mm, title=f"CV - {cv_data['name']}", author="AuraMind AI")
        pdf.build(story)

        # Le PDF devient le CV principal : il sera joint automatiquement aux emails.
        con = db()
        con.execute(
            "UPDATE profile SET cv_filename=?, cv_docx_filename=? WHERE user_id=?",
            (pdf_name, docx_name, uid())
        )
        con.commit()
        con.close()

    except Exception as exc:
        for generated_path in (pdf_path, docx_path):
            try:
                generated_path.unlink(missing_ok=True)
            except Exception:
                pass
        return json_error(f"Impossible de créer le CV : {exc}", 500)

    return jsonify({
        "success": True,
        "message": "CV créé avec succès. Le PDF est maintenant ton CV principal.",
        "pdf_url": "/api/cv/download/pdf",
        "docx_url": "/api/cv/download/docx"
    })


@app.route("/api/cv/download/<file_format>")
@login_required
def download_cv(file_format):
    if file_format not in ("pdf", "docx"):
        return json_error("Format de téléchargement invalide.", 400)

    profile_data = get_profile()
    key = "cv_filename" if file_format == "pdf" else "cv_docx_filename"
    filename = profile_data.get(key, "")
    if not filename:
        return json_error("Aucun CV créé dans ce format.", 404)

    path = CV_DIR / secure_filename(filename)
    if not path.exists():
        return json_error("Le fichier CV est introuvable.", 404)

    return send_file(
        path,
        as_attachment=True,
        download_name=f"CV_{secure_filename(profile_data.get('name') or 'AuraMind')}.{file_format}"
    )



# ---------------- LETTRE (modèle, sans IA) ----------------
def build_letter(company, position, profile_data):

          name = profile_data.get("name") or "[Ton nom]"

          target = profile_data.get("target") or "Intelligence Artificielle & Data Science"

          skills = profile_data.get("skills") or ""

          position = position or "Stage"



          subject = f"Candidature spontanée - {position}"

          body = (

                    f"Madame, Monsieur,\n\n"

                    f"Actuellement en formation en {target}, je souhaite vous proposer "

                    f"ma candidature pour un poste de {position} au sein de {company}.\n\n"

                    f"Mes compétences portent notamment sur : {skills}. "

                    f"Je suis motivé(e), rigoureux(se) et désireux(se) de mettre ces "

                    f"compétences au service de votre équipe tout en continuant à apprendre.\n\n"

                    f"Vous trouverez mon CV en pièce jointe. Je reste disponible pour un "

                    f"entretien à votre convenance.\n\n"

                    f"Dans l'attente de votre retour, je vous prie d'agréer, Madame, "

                    f"Monsieur, mes salutations distinguées.\n\n"

                    f"{name}"

          )

          return subject, body





@app.route("/api/ai/letter", methods=["POST"])

@login_required

def ai_letter():

          data = request.get_json(silent=True) or {}

          subject, body = build_letter(

                    data.get("company", "votre entreprise"),

                    data.get("position", "Stage"),

                    get_profile()

          )

          return jsonify({

                    "success": True,

                    "subject": subject,

                    "letter": f"Objet : {subject}\n\n{body}"

          })





# ---------------- ASSISTANT IA (chat, Groq) ----------------
@app.route("/api/ai/chat", methods=["POST"])

@login_required

def ai_chat():

          data = request.get_json(silent=True) or {}

          history = data.get("messages") or []



          messages = [

                    {"role": m["role"], "content": str(m["content"])[:4000]}

                    for m in history

                    if isinstance(m, dict)

                    and m.get("role") in ("user", "assistant")

                    and str(m.get("content", "")).strip()

          ][-12:]



          if not messages or messages[-1]["role"] != "user":

                    return json_error("Écris un message.")



          if requests is None:

                    return json_error(

                              "Installe requests : python -m pip install requests", 500

                    )



          if not GROQ_API_KEY:

                    return json_error("Clé Groq manquante dans .env.", 500)



          profile_data = get_profile()



          con = db()

          total = con.execute(

                    "SELECT COUNT(*) FROM companies WHERE user_id=?", (uid(),)

          ).fetchone()[0]

          con.close()



          system_prompt = (

                    "Tu es AuraMind AI, un assistant personnel pour la recherche "

                    "de stage et d'emploi au Maroc. Tu aides aussi pour les études, "

                    "la programmation, la culture générale et la rédaction. "

                    "Réponds clairement dans la langue de l'utilisateur "

                    "(français, arabe ou darija). Sois honnête et n'invente rien.\n\n"

                    f"Profil : {profile_data.get('name') or 'inconnu'}, "

                    f"ville : {profile_data.get('city') or 'inconnue'}, "

                    f"formation : {profile_data.get('formation') or 'non précisée'}, "

                    f"objectif : {profile_data.get('target') or 'non précisé'}, "

                    f"compétences : {profile_data.get('skills') or 'non précisées'}. "

                    f"La base contient {total} entreprises marocaines."

          )



          session_http = requests.Session()

          session_http.trust_env = False

          response = None



          try:

                    response = session_http.post(

                              GROQ_URL,

                              headers={

                                        "Authorization": f"Bearer {GROQ_API_KEY}",

                                        "Content-Type": "application/json"

                              },

                              json={

                                        "model": GROQ_MODEL,

                                        "messages": [

                                                  {"role": "system", "content": system_prompt}

                                        ] + messages,

                                        "temperature": 0.6,

                                        "max_tokens": 1024

                              },

                              timeout=(20, 90)

                    )



                    response.raise_for_status()



                    result = response.json()

                    answer = (

                              result["choices"][0]["message"].get("content") or ""

                    ).strip()



                    if not answer:

                              return json_error(

                                        "Groq n'a retourné aucun texte. Réessaie.", 502

                              )



                    return jsonify({

                              "success": True,

                              "answer": answer

                    })



          except requests.exceptions.Timeout:

                    return json_error(

                              "Groq met trop de temps à répondre. Réessaie.", 504

                    )



          except requests.exceptions.HTTPError:

                    status = response.status_code



                    if status == 401:

                              return json_error("Clé Groq refusée.", 401)



                    if status == 429:

                              return json_error(

                                        "Limite Groq atteinte. Réessaie plus tard.", 429

                              )



                    return json_error(

                              f"Erreur Groq {status}: {response.text[:500]}", 502

                    )



          except requests.exceptions.RequestException as exc:

                    return json_error(f"Connexion Groq impossible : {exc}", 502)



          except (KeyError, IndexError, TypeError, ValueError):

                    return json_error("Réponse Groq inattendue.", 502)



          finally:

                    session_http.close()





# ---------------- ENVOI EMAIL AVEC CV (Gmail de l'utilisateur) ----------------
def log_email(recipient, subject, status, error=""):

          con = db()

          con.execute("""

                    INSERT INTO email_logs (user_id, recipient, subject, status, error, created_at)

                    VALUES (?, ?, ?, ?, ?, ?)

          """, (uid(), recipient, subject, status, error, now()))

          con.commit()

          con.close()





@app.route("/api/email/send", methods=["POST"])

@login_required

def send_email():

          data = request.get_json(silent=True) or {}



          recipient = data.get("to", "").strip()

          subject = data.get("subject", "").strip()

          message = data.get("message", "").strip()

          attach_cv = data.get("attach_cv", True)



          if not EMAIL_RE.match(recipient):

                    return json_error("Adresse email invalide.")

          if not subject or not message:

                    return json_error("Objet et message obligatoires.")



          con = db()

          user = con.execute(

                    "SELECT email, gmail_app_password FROM users WHERE id=?", (uid(),)

          ).fetchone()

          con.close()



          sender = user["email"]

          app_pwd = user["gmail_app_password"]



          if not app_pwd:

                    return json_error(

                              "Ajoute ton mot de passe d'application Gmail dans « Mon profil ».", 400

                    )



          msg = EmailMessage()

          msg["From"] = sender

          msg["To"] = recipient

          msg["Subject"] = subject

          msg.set_content(message)



          if attach_cv:

                    cv_name = get_profile().get("cv_filename", "")

                    if not cv_name:

                              return json_error("Charge ton CV d'abord (page Mon CV).")



                    cv_path = CV_DIR / secure_filename(cv_name)

                    if not cv_path.exists():

                              return json_error("CV introuvable. Recharge-le.")



                    mime, _ = mimetypes.guess_type(cv_path.name)

                    maintype, subtype = (mime or "application/octet-stream").split("/", 1)

                    clean_name = cv_path.name.split("_", 1)[-1]



                    msg.add_attachment(

                              cv_path.read_bytes(),

                              maintype=maintype,

                              subtype=subtype,

                              filename=clean_name

                    )



          try:

                    with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=30) as server:

                              server.login(sender, app_pwd)

                              server.send_message(msg)

          except smtplib.SMTPAuthenticationError:

                    error = "Gmail a refusé la connexion. Vérifie le mot de passe d'application."

                    log_email(recipient, subject, "Erreur", error)

                    return json_error(error, 401)

          except Exception as exc:

                    log_email(recipient, subject, "Erreur", str(exc))

                    return json_error(f"Erreur envoi : {exc}", 502)



          log_email(recipient, subject, "Envoyé")

          return jsonify({"success": True, "message": "Email envoyé avec le CV."})





@app.route("/api/email/logs")

@login_required

def email_logs():

          con = db()

          rows = con.execute(

                    "SELECT * FROM email_logs WHERE user_id=? ORDER BY id DESC", (uid(),)

          ).fetchall()

          con.close()

          return jsonify(rows_to_list(rows))





# ---------------- CARTE DES ENTREPRISES ----------------
# Coordonnées des villes marocaines (noms sans accents, en minuscules)
CITY_COORDS = {

          "marrakech": (31.6295, -7.9811), "marrakesh": (31.6295, -7.9811),

          "casablanca": (33.5731, -7.5898), "rabat": (34.0209, -6.8416),

          "sale": (34.0531, -6.7985), "temara": (33.9287, -6.9067),

          "tanger": (35.7595, -5.8340), "tangier": (35.7595, -5.8340),

          "fes": (34.0331, -5.0003), "meknes": (33.8935, -5.5473),

          "agadir": (30.4278, -9.5981), "oujda": (34.6814, -1.9086),

          "kenitra": (34.2610, -6.5802), "tetouan": (35.5785, -5.3684),

          "safi": (32.2994, -9.2372), "el jadida": (33.2316, -8.5007),

          "essaouira": (31.5085, -9.7595), "nador": (35.1681, -2.9335),

          "beni mellal": (32.3373, -6.3498), "laayoune": (27.1536, -13.2033),

          "settat": (33.0010, -7.6166), "mohammedia": (33.6866, -7.3830),

          "ouarzazate": (30.9335, -6.9370), "berrechid": (33.2655, -7.5875),

          "khouribga": (32.8811, -6.9063), "benguerir": (32.2358, -7.9533),

          "ben guerir": (32.2358, -7.9533), "taroudant": (30.4703, -8.8770),

          "errachidia": (31.9314, -4.4244), "al hoceima": (35.2517, -3.9372),

          "larache": (35.1932, -6.1557), "dakhla": (23.6848, -15.9580),

}





def normalize_text(text):

          """Minuscules + suppression des accents (Fès -> fes)."""

          text = unicodedata.normalize("NFD", str(text or "").lower())

          return "".join(c for c in text if unicodedata.category(c) != "Mn")





def find_city_coords(*texts):

          """Cherche une ville connue dans la ville, puis dans l'adresse."""

          for text in texts:

                    t = normalize_text(text)

                    best = None

                    for key, coords in CITY_COORDS.items():

                              m = re.search(rf"\b{re.escape(key)}\b", t)

                              if m and (best is None or m.start() < best[0]):

                                        best = (m.start(), coords)

                    if best:

                              return best[1]

          return None





@app.route("/api/map")

@login_required

def companies_map():

          con = db()

          rows = con.execute("""

                    SELECT id, name, city, address, sector, website

                    FROM companies WHERE user_id=? ORDER BY id

          """, (uid(),)).fetchall()

          con.close()



          points, unknown = [], 0

          for r in rows:

                    coords = find_city_coords(r["city"], r["address"])

                    if not coords:

                              unknown += 1

                              continue

                    # petit décalage fixe pour que les entreprises d'une même ville
                    # ne soient pas empilées au même point
                    rnd = random.Random(r["id"])

                    points.append({

                              "id": r["id"],

                              "name": r["name"],

                              "city": r["city"],

                              "sector": r["sector"],

                              "website": r["website"],

                              "lat": coords[0] + rnd.uniform(-0.012, 0.012),

                              "lng": coords[1] + rnd.uniform(-0.012, 0.012),

                    })



          return jsonify({"points": points, "unknown": unknown, "total": len(rows)})





# ---------------- ANALYSE : GRAPHIQUES + BIVARIÉE ----------------
STATUS_ORDER = ["À préparer", "Envoyée", "Relance", "Entretien", "Acceptée", "Refusée"]





def clean_label(value, limit=26):

          text = str(value or "").strip()

          if not text or text.lower() == "nan":

                    return "Non renseigné"

          return text if len(text) <= limit else text[:limit - 1] + "…"





def city_label(value):

          """'marrakech / safi' -> 'Marrakech' (première ville, bien écrite)."""

          text = re.split(r"[/,;(]", str(value or ""))[0].strip()

          return clean_label(text.title() if text else "")





def cramers_v(table):

          """Force de la liaison entre deux variables qualitatives (0 à 1)."""

          table = table.loc[table.sum(axis=1) > 0, table.sum(axis=0) > 0]

          t = table.values.astype(float)

          n = t.sum()

          if n == 0 or min(t.shape) < 2:

                    return None, None

          expected = t.sum(axis=1, keepdims=True) * t.sum(axis=0, keepdims=True) / n

          mask = expected > 0

          chi2 = (((t - expected) ** 2)[mask] / expected[mask]).sum()

          v = (chi2 / (n * (min(t.shape) - 1))) ** 0.5

          return round(float(v), 3), round(float(chi2), 2)





def strength(v):

          if v is None:

                    return "non calculable"

          if v < 0.1:

                    return "négligeable"

          if v < 0.3:

                    return "faible"

          if v < 0.5:

                    return "modérée"

          return "forte"





@app.route("/api/analytics")

@login_required

def analytics():

          con = db()

          comp = pd.read_sql_query(

                    "SELECT name, city, sector, email FROM companies WHERE user_id=?",

                    con, params=(uid(),))

          apps = pd.read_sql_query(

                    "SELECT company, status, created_at FROM applications WHERE user_id=?",

                    con, params=(uid(),))

          con.close()



          comp["city_l"] = comp["city"].map(city_label)

          comp["sector_l"] = comp["sector"].map(clean_label)

          comp["has_email"] = comp["email"].fillna("").astype(str).str.strip() != ""



          out = {

                    "total_companies": int(len(comp)),

                    "total_applications": int(len(apps)),

          }



          # ---------- Analyse univariée ----------
          cities = comp["city_l"].value_counts().head(8)

          sectors = comp["sector_l"].value_counts().head(8)

          with_email = int(comp["has_email"].sum())



          out["cities"] = {"labels": list(cities.index), "values": [int(v) for v in cities.values]}

          out["sectors"] = {"labels": list(sectors.index), "values": [int(v) for v in sectors.values]}

          out["email"] = {"with": with_email, "without": int(len(comp)) - with_email}



          status_counts = apps["status"].value_counts()

          out["status"] = {

                    "labels": STATUS_ORDER,

                    "values": [int(status_counts.get(s, 0)) for s in STATUS_ORDER],

          }



          days = pd.to_datetime(apps["created_at"], errors="coerce").dt.strftime("%Y-%m-%d").dropna()

          per_day = days.value_counts().sort_index().tail(14)

          out["timeline"] = {"labels": list(per_day.index), "values": [int(v) for v in per_day.values]}



          # ---------- Bivariée 1 : ville x secteur ----------
          top_c = list(comp["city_l"].value_counts().head(6).index)

          top_s = list(comp["sector_l"].value_counts().head(6).index)

          sub = comp[comp["city_l"].isin(top_c) & comp["sector_l"].isin(top_s)]

          cross = pd.crosstab(sub["city_l"], sub["sector_l"]).reindex(

                    index=top_c, columns=top_s, fill_value=0

          )

          v, chi2 = cramers_v(cross)

          out["city_sector"] = {

                    "rows": top_c, "cols": top_s,

                    "matrix": cross.values.tolist(),

                    "n": int(cross.values.sum()),

                    "v": v, "chi2": chi2, "strength": strength(v),

          }



          # ---------- Bivariée 2 : ville x présence d'un email ----------
          rate = (

                    comp[comp["city_l"].isin(top_c)]

                    .groupby("city_l")["has_email"].agg(["mean", "count"])

                    .reindex(top_c).dropna()

          )

          out["email_by_city"] = {

                    "labels": list(rate.index),

                    "rates": [round(float(x) * 100, 1) for x in rate["mean"]],

                    "counts": [int(x) for x in rate["count"]],

          }



          # ---------- Bivariée 3 : secteur x statut des candidatures ----------
          out["status_by_sector"] = {"labels": [], "datasets": [], "n": 0, "v": None,

                                                                               "chi2": None, "strength": strength(None)}

          if not apps.empty:

                    keys = (

                              comp.assign(key=comp["name"].astype(str).str.strip().str.lower())

                              .drop_duplicates("key")[["key", "sector_l"]]

                    )

                    a = apps.assign(key=apps["company"].fillna("").astype(str).str.strip().str.lower())

                    a = a.merge(keys, on="key", how="left")

                    a["sector_l"] = a["sector_l"].fillna("Hors liste")

                    top = list(a["sector_l"].value_counts().head(6).index)

                    a = a[a["sector_l"].isin(top)]

                    cross2 = pd.crosstab(a["sector_l"], a["status"]).reindex(

                              index=top, columns=STATUS_ORDER, fill_value=0

                    )

                    v2, chi2_2 = cramers_v(cross2)

                    out["status_by_sector"] = {

                              "labels": top,

                              "datasets": [

                                        {"label": s, "data": [int(cross2.loc[sec, s]) for sec in top]}

                                        for s in STATUS_ORDER

                              ],

                              "n": int(cross2.values.sum()),

                              "v": v2, "chi2": chi2_2, "strength": strength(v2),

                    }



          return jsonify(out)





# ---------------- ERROR HANDLERS ----------------
@app.errorhandler(413)

def too_large(error):

          return jsonify({"success": False, "error": "Le fichier dépasse 12 MB."}), 413





@app.errorhandler(404)

def not_found(error):

          return jsonify({"success": False, "error": "Route introuvable."}), 404





# ---------------- START ----------------
if __name__ == "__main__":

          print("===================================")

          print(" AuraMind AI démarre...")

          print(" http://127.0.0.1:5000")

          print(" IA (Groq)     :", "OK" if GROQ_API_KEY else "clé manquante (.env)")

          print(" Connexion     : activée (chaque utilisateur a son compte)")

          print("===================================")

          app.run(host="127.0.0.1", port=5000, debug=True, use_reloader=False)