from datetime import datetime
import html
import sqlite3
import altair as alt
import pandas as pd
import streamlit as st

DB_PATH = "evrp_data.db"


def get_logo_source():
    for fname in ["images.jfif", "images.png", "logo_cevital.png"]:
        try:
            with open(fname, "rb"):
                return fname
        except OSError:
            continue
    return None


LOGO_SRC = get_logo_source()

st.set_page_config(
    page_title="EVRP — Cevital",
    page_icon=LOGO_SRC if LOGO_SRC is not None else "🦺",
    layout="wide",
)

CEVITAL_BLUE = "#004A99"
CEVITAL_BLUE_DARK = "#003366"
CEVITAL_YELLOW = "#F5E027"
CEVITAL_BG = "#F4F8FC"
CEVITAL_CARD_BORDER = "#CBDDF2"

TEXTS = {
    "FR": {
        "rtl": False,
        "lang_label": "Langue / Language / اللغة",
        "title": "Outil EVRP — Matrice de Criticité (R = G × P)",
        "subtitle": "Rachef Boubekeur et Mokraoui Aya",
        "zone_badge": "UNITÉ ÉTUDIÉE",
        "zone_section": "Unité étudiée",
        "zone_input": "Nom de l'unité",
        "zone_default": "Raffinerie d'huile",
        "import_section": "Importer Excel / CSV",
        "import_label": "Fichier (.xlsx ou .csv)",
        "add_section": "Ajouter un risque",
        "code_id": "Code / ID",
        "poste": "Poste de travail",
        "poste_ph": "Ex. : Zone de désodorisation",
        "exposes": "Nombre de travailleurs exposés",
        "danger": "Danger",
        "danger_ph": "Ex. : Huile chaude, soude caustique, bruit",
        "risque": "Risque",
        "risque_ph": "Ex. : Brûlure thermique, brûlure chimique",
        "gravite": "Gravité (G)",
        "proba": "Probabilité (P)",
        "btn_add": "Ajouter le risque",
        "err_fields": "Renseigne le poste de travail, le danger et le risque.",
        "added_ok": "Risque ajouté.",
        "imported_ok": "Fichier importé.",
        "g_labels": {1: "1 - Faible", 2: "2 - Modéré", 3: "3 - Grave", 4: "4 - Très grave"},
        "p_labels": {1: "1 - Très rare", 2: "2 - Peu probable", 3: "3 - Probable", 4: "4 - Fréquent"},
        "colors": {
            "Vert": "Vert — Faible",
            "Jaune": "Jaune — Modéré",
            "Orange": "Orange — Élevé",
            "Rouge": "Rouge — Critique",
        },
        "color_names": {"Vert": "Vert", "Jaune": "Jaune", "Orange": "Orange", "Rouge": "Rouge"},
        "table_title": "1. Tableau d'évaluation des risques",
        "empty_table": "Aucun risque enregistré pour cette unité.",
        "edit_expander": "Modifier ou supprimer des lignes",
        "btn_save_edit": "Appliquer les modifications",
        "edit_ok": "Modifications appliquées.",
        "matrix_title": "2. Matrice de criticité (G × P)",
        "matrix_corner": "Gravité (G) \\ Probabilité (P)",
        "inspect_title": "Détails d'une case",
        "score_lbl": "Score",
        "level_lbl": "Niveau",
        "empty_cell": "Aucun risque dans cette case.",
        "charts_title": "3. Analyse des risques & Aide au choix de prévention / protection",
        "chart_donut_title": "Répartition par niveau de criticité",
        "chart_poste_crit_title": "Criticité maximale par poste de travail",
        "chart_poste_exp_title": "Travailleurs exposés par poste de travail",
        "chart_bubble_title": "Priorisation : Criticité (R) vs Travailleurs exposés",
        "chart_empty": "Ajoutez des risques pour afficher les graphiques et recommandations.",
        "reco_title": "Aide au choix des méthodes de prévention et de protection",
        "reco_subtitle": "Recommandations générées selon la criticité (R), le nombre de travailleurs exposés et la nature du danger :",
        "reco_cols": {
            "ID": "ID",
            "Poste de travail": "Poste de travail",
            "Niveau": "Niveau",
            "Priorité": "Priorité d'action",
            "Stratégie": "Méthode de prévention recommandée",
            "Moyens": "Moyens EPC / EPI suggérés",
        },
        "history_title": "4. Historique des changements",
        "history_empty": "Aucun changement enregistré pour le moment.",
        "clear_history": "Vider l'historique",
        "export_csv": "Exporter en CSV",
        "cols": {
            "ID": "ID",
            "Poste de travail": "Poste de travail",
            "Exposés": "Nombre de travailleurs exposés",
            "Danger": "Danger",
            "Risque": "Risque",
            "G": "Gravité (G)",
            "P": "Probabilité (P)",
            "Criticité (R)": "Criticité (R)",
            "Couleur": "Niveau",
        },
        "hist_cols": {"Date / Heure": "Date / Heure", "Action": "Action", "Détail": "Détail"},
    },
    "EN": {
        "rtl": False,
        "lang_label": "Langue / Language / اللغة",
        "title": "EVRP Tool — Risk Matrix (R = G × P)",
        "subtitle": "Rachef Boubekeur et Mokraoui Aya",
        "zone_badge": "STUDY UNIT",
        "zone_section": "Study unit",
        "zone_input": "Unit name",
        "zone_default": "Oil Refinery",
        "import_section": "Import Excel / CSV",
        "import_label": "File (.xlsx or .csv)",
        "add_section": "Add a risk",
        "code_id": "Code / ID",
        "poste": "Workstation",
        "poste_ph": "E.g. : Deodorization unit",
        "exposes": "Exposed workers",
        "danger": "Hazard",
        "danger_ph": "E.g. : Hot oil, caustic soda, noise",
        "risque": "Risk",
        "risque_ph": "E.g. : Thermal burn, chemical burn",
        "gravite": "Severity (G)",
        "proba": "Probability (P)",
        "btn_add": "Add risk",
        "err_fields": "Please enter workstation, hazard, and risk.",
        "added_ok": "Risk added.",
        "imported_ok": "File imported.",
        "g_labels": {1: "1 - Low", 2: "2 - Moderate", 3: "3 - Serious", 4: "4 - Very serious"},
        "p_labels": {1: "1 - Very rare", 2: "2 - Unlikely", 3: "3 - Likely", 4: "4 - Frequent"},
        "colors": {
            "Vert": "Green — Low",
            "Jaune": "Yellow — Moderate",
            "Orange": "Orange — High",
            "Rouge": "Red — Critical",
        },
        "color_names": {"Vert": "Green", "Jaune": "Yellow", "Orange": "Orange", "Rouge": "Red"},
        "table_title": "1. Risk Assessment Table",
        "empty_table": "No risk recorded for this unit.",
        "edit_expander": "Edit or delete rows",
        "btn_save_edit": "Apply changes",
        "edit_ok": "Changes applied.",
        "matrix_title": "2. Risk Matrix (G × P)",
        "matrix_corner": "Severity (G) \\ Probability (P)",
        "inspect_title": "Cell details",
        "score_lbl": "Score",
        "level_lbl": "Level",
        "empty_cell": "No risk in this cell.",
        "charts_title": "3. Risk Analysis & Prevention / Protection Decision Support",
        "chart_donut_title": "Distribution by criticality level",
        "chart_poste_crit_title": "Max criticality by workstation",
        "chart_poste_exp_title": "Exposed workers by workstation",
        "chart_bubble_title": "Prioritization: Criticality (R) vs Exposed workers",
        "chart_empty": "Add risks to display charts and recommendations.",
        "reco_title": "Prevention & Protection Method Selection Guide",
        "reco_subtitle": "Recommendations generated from criticality (R), number of exposed workers, and hazard type:",
        "reco_cols": {
            "ID": "ID",
            "Poste de travail": "Workstation",
            "Niveau": "Level",
            "Priorité": "Action priority",
            "Stratégie": "Recommended prevention method",
            "Moyens": "Suggested CPE / PPE",
        },
        "history_title": "4. Change history",
        "history_empty": "No changes recorded yet.",
        "clear_history": "Clear history",
        "export_csv": "Export CSV",
        "cols": {
            "ID": "ID",
            "Poste de travail": "Workstation",
            "Exposés": "Exposed workers",
            "Danger": "Hazard",
            "Risque": "Risk",
            "G": "Severity (G)",
            "P": "Probability (P)",
            "Criticité (R)": "Criticality (R)",
            "Couleur": "Level",
        },
        "hist_cols": {"Date / Heure": "Date / Time", "Action": "Action", "Détail": "Details"},
    },
    "AR": {
        "rtl": True,
        "lang_label": "Langue / Language / اللغة",
        "title": "أداة تقييم المخاطر المهنية (EVRP) — مصفوفة الحرجية (R = G × P)",
        "subtitle": "Rachef Boubekeur et Mokraoui Aya",
        "zone_badge": "الوحدة المدروسة",
        "zone_section": "الوحدة المدروسة",
        "zone_input": "اسم الوحدة",
        "zone_default": "مصفاة تكرير الزيت",
        "import_section": "استيراد ملف Excel / CSV",
        "import_label": "ملف (.xlsx أو .csv)",
        "add_section": "إضافة خطر",
        "code_id": "الرمز / المعرف",
        "poste": "منصب العمل",
        "poste_ph": "مثال: وحدة إزالة الروائح",
        "exposes": "عدد العمال المعرضين",
        "danger": "الخطر (مصدر الخطر)",
        "danger_ph": "مثال: زيت ساخن، صودا كاوية، ضجيج",
        "risque": "الخطر المحتمل (الضرر)",
        "risque_ph": "مثال: حروق حرارية، حروق كيميائية",
        "gravite": "الخطورة (G)",
        "proba": "الاحتمال (P)",
        "btn_add": "إضافة الخطر",
        "err_fields": "يرجى إدخال منصب العمل والخطر والضرر.",
        "added_ok": "تمت إضافة الخطر.",
        "imported_ok": "تم استيراد الملف.",
        "g_labels": {1: "1 - ضعيف", 2: "2 - متوسط", 3: "3 - خطير", 4: "4 - خطير جداً"},
        "p_labels": {1: "1 - نادر جداً", 2: "2 - غير محتمل", 3: "3 - محتمل", 4: "4 - متكرر"},
        "colors": {
            "Vert": "أخضر — ضعيف",
            "Jaune": "أصفر — متوسط",
            "Orange": "برتقالي — مرتفع",
            "Rouge": "أحمر — حرج",
        },
        "color_names": {"Vert": "أخضر", "Jaune": "أصفر", "Orange": "برتقالي", "Rouge": "أحمر"},
        "table_title": "1. جدول تقييم المخاطر",
        "empty_table": "لا توجد مخاطر مسجلة لهذه الوحدة.",
        "edit_expander": "تعديل أو حذف الأسطر",
        "btn_save_edit": "تطبيق التعديلات",
        "edit_ok": "تم تطبيق التعديلات.",
        "matrix_title": "2. مصفوفة الحرجية (G × P)",
        "matrix_corner": "الخطورة (G) \\ الاحتمال (P)",
        "inspect_title": "تفاصيل الخانة",
        "score_lbl": "النتيجة",
        "level_lbl": "المستوى",
        "empty_cell": "لا يوجد خطر في هذه الخانة.",
        "charts_title": "3. تحليل المخاطر والمساعدة في اختيار طرق الوقاية والحماية",
        "chart_donut_title": "توزيع المخاطر حسب مستوى الحرجية",
        "chart_poste_crit_title": "الحرجية القصوى حسب منصب العمل",
        "chart_poste_exp_title": "العمال المعرضون حسب منصب العمل",
        "chart_bubble_title": "تحديد الأولويات: الحرجية (R) مقابل العمال المعرضين",
        "chart_empty": "أضف مخاطر لعرض الرسوم البيانية والتوصيات.",
        "reco_title": "دليل المساعدة في اختيار طرق الوقاية والحماية",
        "reco_subtitle": "توصيات مستخلصة حسب الحرجية (R) وعدد العمال المعرضين وطبيعة الخطر:",
        "reco_cols": {
            "ID": "المعرف",
            "Poste de travail": "منصب العمل",
            "Niveau": "المستوى",
            "Priorité": "أولوية التدخل",
            "Stratégie": "طريقة الوقاية الموصى بها",
            "Moyens": "وسائل الحماية المقترحة (جماعية/فردية)",
        },
        "history_title": "4. سجل التغييرات",
        "history_empty": "لا توجد تغييرات مسجلة حالياً.",
        "clear_history": "مسح السجل",
        "export_csv": "تصدير CSV",
        "cols": {
            "ID": "المعرف",
            "Poste de travail": "منصب العمل",
            "Exposés": "عدد العمال المعرضين",
            "Danger": "الخطر",
            "Risque": "الضرر المحتمل",
            "G": "الخطورة (G)",
            "P": "الاحتمال (P)",
            "Criticité (R)": "الحرجية (R)",
            "Couleur": "المستوى",
        },
        "hist_cols": {"Date / Heure": "التاريخ / الوقت", "Action": "الإجراء", "Détail": "التفاصيل"},
    },
}

COULEURS_PALETTE = {
    "Vert": "#dcfce7",
    "Jaune": "#fef9c3",
    "Orange": "#ffedd5",
    "Rouge": "#fee2e2",
}

COULEURS_CHART = {
    "Vert": "#22c55e",
    "Jaune": "#eab308",
    "Orange": "#f97316",
    "Rouge": "#ef4444",
}

COULEURS_TEXT = {
    "Vert": "#166534",
    "Jaune": "#854d0e",
    "Orange": "#9a3412",
    "Rouge": "#991b1b",
}


def init_rows() -> list[dict]:
    return [
        {
            "ID": "R-01",
            "Poste de travail": "Unité de neutralisation (Soude / Acide)",
            "Exposés": 4,
            "Danger": "Manipulation de soude caustique et acide phosphorique",
            "Risque": "Brûlure chimique cutanée ou oculaire",
            "G": 4,
            "P": 2,
        },
        {
            "ID": "R-02",
            "Poste de travail": "Section désodorisation",
            "Exposés": 3,
            "Danger": "Conduites d'huile chaude et vapeur haute température (> 200 °C)",
            "Risque": "Brûlure thermique grave",
            "G": 4,
            "P": 3,
        },
        {
            "ID": "R-03",
            "Poste de travail": "Zone filtration et décoloration",
            "Exposés": 5,
            "Danger": "Fuite d'huile au sol et poussières de terre décolorante",
            "Risque": "Chute de plain-pied / Gêne respiratoire",
            "G": 2,
            "P": 4,
        },
        {
            "ID": "R-04",
            "Poste de travail": "Ligne de conditionnement huile",
            "Exposés": 8,
            "Danger": "Bruit continu des embouteilleuses (> 85 dB) et cadences",
            "Risque": "Surdité professionnelle / TMS",
            "G": 2,
            "P": 3,
        },
        {
            "ID": "R-05",
            "Poste de travail": "Stockage & pompage huile brute",
            "Exposés": 2,
            "Danger": "Vapeurs / atmosphère confinée en cuve",
            "Risque": "Intoxication / Asphyxie",
            "G": 4,
            "P": 1,
        },
    ]


# ==========================================
# BASE DE DONNÉES SQLITE
# ==========================================
def get_db_connection() -> sqlite3.Connection:
    return sqlite3.connect(DB_PATH, check_same_thread=False)


def init_db() -> None:
    with get_db_connection() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS settings (
                key TEXT PRIMARY KEY,
                value TEXT NOT NULL
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS risks (
                id_row INTEGER PRIMARY KEY AUTOINCREMENT,
                code_id TEXT NOT NULL,
                poste TEXT NOT NULL,
                exposes INTEGER NOT NULL,
                danger TEXT NOT NULL,
                risque TEXT NOT NULL,
                g INTEGER NOT NULL,
                p INTEGER NOT NULL
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS history (
                id_row INTEGER PRIMARY KEY AUTOINCREMENT,
                date_heure TEXT NOT NULL,
                action TEXT NOT NULL,
                detail TEXT NOT NULL
            )
            """
        )

        cur = conn.execute("SELECT value FROM settings WHERE key = 'initialized'")
        if cur.fetchone() is None:
            seed = init_rows()
            conn.executemany(
                """
                INSERT INTO risks (code_id, poste, exposes, danger, risque, g, p)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                """,
                [
                    (
                        r["ID"],
                        r["Poste de travail"],
                        int(r["Exposés"]),
                        r["Danger"],
                        r["Risque"],
                        int(r["G"]),
                        int(r["P"]),
                    )
                    for r in seed
                ],
            )
            conn.execute(
                "INSERT OR REPLACE INTO settings (key, value) VALUES ('zone_etude', ?)",
                (TEXTS["FR"]["zone_default"],),
            )
            conn.execute(
                "INSERT INTO history (date_heure, action, detail) VALUES (?, ?, ?)",
                (
                    datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    "Initialisation",
                    f"Chargement initial — Raffinerie d'huile ({len(seed)} risques)",
                ),
            )
            conn.execute(
                "INSERT OR REPLACE INTO settings (key, value) VALUES ('initialized', '1')"
            )
        conn.commit()


def get_setting(key: str, default: str) -> str:
    with get_db_connection() as conn:
        row = conn.execute("SELECT value FROM settings WHERE key = ?", (key,)).fetchone()
        return row[0] if row is not None else default


def set_setting(key: str, value: str) -> None:
    with get_db_connection() as conn:
        conn.execute(
            "INSERT OR REPLACE INTO settings (key, value) VALUES (?, ?)",
            (key, value),
        )
        conn.commit()


def load_risks_from_db() -> pd.DataFrame:
    with get_db_connection() as conn:
        rows = conn.execute(
            "SELECT code_id, poste, exposes, danger, risque, g, p FROM risks ORDER BY id_row ASC"
        ).fetchall()
    cols = ["ID", "Poste de travail", "Exposés", "Danger", "Risque", "G", "P"]
    return pd.DataFrame(rows, columns=cols)


def save_risks_to_db(df: pd.DataFrame) -> None:
    with get_db_connection() as conn:
        conn.execute("DELETE FROM risks")
        if not df.empty:
            records = []
            for _, r in df.iterrows():
                records.append(
                    (
                        str(r.get("ID", "—")),
                        str(r.get("Poste de travail", "—")),
                        int(pd.to_numeric(r.get("Exposés", 1), errors="coerce") or 1),
                        str(r.get("Danger", "—")),
                        str(r.get("Risque", "—")),
                        int(pd.to_numeric(r.get("G", 1), errors="coerce") or 1),
                        int(pd.to_numeric(r.get("P", 1), errors="coerce") or 1),
                    )
                )
            conn.executemany(
                """
                INSERT INTO risks (code_id, poste, exposes, danger, risque, g, p)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                """,
                records,
            )
        conn.commit()


def load_history_from_db() -> list[dict]:
    with get_db_connection() as conn:
        rows = conn.execute(
            "SELECT date_heure, action, detail FROM history ORDER BY id_row DESC"
        ).fetchall()
    return [
        {"Date / Heure": r[0], "Action": r[1], "Détail": r[2]}
        for r in rows
    ]


def log_change(action: str, detail: str) -> None:
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with get_db_connection() as conn:
        conn.execute(
            "INSERT INTO history (date_heure, action, detail) VALUES (?, ?, ?)",
            (now_str, action, detail),
        )
        conn.commit()
    st.session_state.history.insert(
        0,
        {
            "Date / Heure": now_str,
            "Action": action,
            "Détail": detail,
        },
    )


def clear_history_db() -> None:
    with get_db_connection() as conn:
        conn.execute("DELETE FROM history")
        conn.commit()
    st.session_state.history = []


def classer_couleur_cle(score: int, gravite: int) -> str:
    if score >= 12 or (gravite == 4 and score >= 8):
        return "Rouge"
    if score >= 6 or gravite == 4:
        return "Orange"
    if score >= 3:
        return "Jaune"
    return "Vert"


def enrich_df(df: pd.DataFrame, t: dict) -> pd.DataFrame:
    if df.empty:
        return pd.DataFrame()
    out = df.copy()
    for col in ["G", "P", "Exposés"]:
        if col not in out.columns:
            out[col] = 1
        out[col] = pd.to_numeric(out[col], errors="coerce").fillna(1).astype(int)

    for col in ["ID", "Poste de travail", "Danger", "Risque"]:
        if col not in out.columns:
            out[col] = "—"

    out["Criticité (R)"] = out["G"] * out["P"]
    out["_coul_key"] = [
        classer_couleur_cle(r, g) for r, g in zip(out["Criticité (R)"], out["G"])
    ]
    out["Couleur"] = [t["color_names"][k] for k in out["_coul_key"]]
    return out


def build_recommendations(df: pd.DataFrame, lang: str, t: dict) -> pd.DataFrame:
    rows = []
    for _, r in df.sort_values(["Criticité (R)", "Exposés"], ascending=[False, False]).iterrows():
        coul_key = r["_coul_key"]
        exposes = int(r["Exposés"])
        text_blob = f"{r['Danger']} {r['Risque']} {r['Poste de travail']}".lower()

        if lang == "FR":
            if coul_key == "Rouge":
                prio = "🔴 Immédiate (Action urgente)"
                strat = "Éliminer / Substituer à la source + Protection collective (EPC) prioritaire + Consignation"
            elif coul_key == "Orange":
                prio = "🟠 Court terme (Prioritaire)"
                strat = "Combattre à la source + Protection collective (EPC) + EPI obligatoires"
            elif coul_key == "Jaune":
                prio = "🟡 Moyen terme (Planifiée)"
                strat = "Améliorer l'organisation / EPC + Formation et port des EPI"
            else:
                prio = "🟢 Surveillance (Maintien)"
                strat = "Maintenir les consignes de sécurité et vérifications périodiques"

            if exposes >= 4 and coul_key in ("Rouge", "Orange", "Jaune"):
                strat += " (Impact collectif élevé → privilégier EPC)"

            moyens = []
            if any(k in text_blob for k in ["soude", "acide", "chim", "solvant", "hexane", "corrosif"]):
                moyens.append("EPC : Aspiration/ventilation, douche & rince-œil | EPI : Lunettes/visière, gants chimiques, tablier")
            if any(k in text_blob for k in ["chaud", "therm", "vapeur", "brûlure", "200", "température"]):
                moyens.append("EPC : Calorifugeage des conduites, écrans thermiques | EPI : Gants anti-chaleur, visière")
            if any(k in text_blob for k in ["bruit", "db", "sonore", "surdité"]):
                moyens.append("EPC : Capotage acoustique des machines | EPI : Casque ou bouchons antibruit")
            if any(k in text_blob for k in ["huile", "gliss", "chute", "sol"]):
                moyens.append("EPC : Bac de rétention, nettoyage immédiat, sol antidérapant | EPI : Chaussures S3 antidérapantes")
            if any(k in text_blob for k in ["poussière", "fumée", "vapeur", "asphyx", "intox", "confin", "cuve"]):
                moyens.append("EPC : Détecteur gaz/O2, ventilation forcée, permis de pénétrer | EPI : Masque respiratoire / ARI")
            if any(k in text_blob for k in ["charge", "manutention", "tms", "cadence", "lombalgie"]):
                moyens.append("EPC : Aide à la manutention (transpalette, palan), rotation de poste | Formation gestes & postures")
            if not moyens:
                moyens.append("EPC : Sécurisation / balisage de zone | EPI : Équipements standards adaptés + consignes")

        elif lang == "EN":
            if coul_key == "Rouge":
                prio = "🔴 Immediate (Urgent action)"
                strat = "Eliminate / Substitute at source + Priority Collective Protection (CPE) + Lockout"
            elif coul_key == "Orange":
                prio = "🟠 Short term (Priority)"
                strat = "Control at source + Collective Protection (CPE) + Mandatory PPE"
            elif coul_key == "Jaune":
                prio = "🟡 Medium term (Planned)"
                strat = "Organizational control / CPE + Training & PPE"
            else:
                prio = "🟢 Monitoring (Maintain)"
                strat = "Maintain safety instructions and periodic checks"

            if exposes >= 4 and coul_key in ("Rouge", "Orange", "Jaune"):
                strat += " (High group exposure → prioritize CPE)"

            moyens = []
            if any(k in text_blob for k in ["soude", "acide", "chim", "solvant", "hexane", "caustic", "acid", "chem"]):
                moyens.append("CPE: Local exhaust ventilation, eyewash & safety shower | PPE: Chemical goggles/shield, gloves, apron")
            if any(k in text_blob for k in ["chaud", "therm", "vapeur", "brûlure", "hot", "steam", "burn"]):
                moyens.append("CPE: Pipe insulation, thermal barriers | PPE: Heat-resistant gloves, face shield")
            if any(k in text_blob for k in ["bruit", "db", "sonore", "noise", "hearing"]):
                moyens.append("CPE: Acoustic enclosure | PPE: Earplugs or earmuffs")
            if any(k in text_blob for k in ["huile", "gliss", "chute", "oil", "slip", "fall"]):
                moyens.append("CPE: Drip trays, anti-slip flooring, immediate spill cleanup | PPE: Anti-slip safety shoes")
            if any(k in text_blob for k in ["poussière", "vapeur", "asphyx", "intox", "confin", "dust", "gas"]):
                moyens.append("CPE: Gas/O2 detector, forced ventilation, confined space permit | PPE: Respirator / SCBA")
            if any(k in text_blob for k in ["charge", "manutention", "tms", "load", "ergonomic"]):
                moyens.append("CPE: Lifting aids, job rotation | Ergonomics training")
            if not moyens:
                moyens.append("CPE: Machine guarding / area marking | PPE: Standard protective equipment + SOPs")

        else:
            if coul_key == "Rouge":
                prio = "🔴 فوري (تدخل عاجل)"
                strat = "الإزالة / التعويض من المصدر + أولوية الحماية الجماعية (EPC) + العزل"
            elif coul_key == "Orange":
                prio = "🟠 قصير المدى (أولوية)"
                strat = "المكافحة من المصدر + الحماية الجماعية (EPC) + معدات الحماية الفردية (EPI)"
            elif coul_key == "Jaune":
                prio = "🟡 متوسط المدى (مخطط)"
                strat = "تحسين التنظيم / الحماية الجماعية + التكوين ومعدات الحماية الفردية"
            else:
                prio = "🟢 مراقبة (متابعة)"
                strat = "الحفاظ على تعليمات السلامة والفحوصات الدورية"

            if exposes >= 4 and coul_key in ("Rouge", "Orange", "Jaune"):
                strat += " (تعرض جماعي مرتفع ← أولوية للحماية الجماعية)"

            moyens = []
            if any(k in text_blob for k in ["soude", "acide", "chim", "solvant", "hexane", "كيميائ", "صودا"]):
                moyens.append("جماعية: تهوية وشفط الأبخرة، دوش الطوارئ وغسل العين | فردية: نظارات/واقي وجه، قفازات كيميائية")
            if any(k in text_blob for k in ["chaud", "therm", "vapeur", "brûlure", "ساخن", "حرار"]):
                moyens.append("جماعية: عزل حراري للأنابيب، حواجز واقية | فردية: قفازات عازلة للحرارة، واقي وجه")
            if any(k in text_blob for k in ["bruit", "db", "sonore", "ضجيج", "سمع"]):
                moyens.append("جماعية: عزل صوتي للآلات | فردية: واقيات السمع")
            if any(k in text_blob for k in ["huile", "gliss", "chute", "زيت", "انزلاق"]):
                moyens.append("جماعية: أحواض تجميع الزيوت، أرضية مانعة للانزلاق | فردية: أحذية أمان مانعة للانزلاق")
            if any(k in text_blob for k in ["poussière", "vapeur", "asphyx", "intox", "confin", "غبار", "تسمم"]):
                moyens.append("جماعية: كاشف غازات، تهوية قسرية، تصريح دخول | فردية: قناع تنفسي")
            if not moyens:
                moyens.append("جماعية: تأمين المنطقة وتحديدها | فردية: معدات الحماية الفردية المناسبة + تعليمات")

        rows.append(
            {
                t["reco_cols"]["ID"]: r["ID"],
                t["reco_cols"]["Poste de travail"]: r["Poste de travail"],
                t["reco_cols"]["Niveau"]: r["Couleur"],
                t["reco_cols"]["Priorité"]: prio,
                t["reco_cols"]["Stratégie"]: strat,
                t["reco_cols"]["Moyens"]: " ; ".join(moyens),
            }
        )
    return pd.DataFrame(rows)


def style_couleur_cell(val: str) -> str:
    val_str = str(val)
    for key, label_fr in TEXTS["FR"]["color_names"].items():
        label_en = TEXTS["EN"]["color_names"][key]
        label_ar = TEXTS["AR"]["color_names"][key]
        if val_str in (key, label_fr, label_en, label_ar):
            return (
                f"background-color: {COULEURS_PALETTE[key]}; "
                f"color: {COULEURS_TEXT[key]}; font-weight: 700; text-align: center;"
            )
    return ""


def render_matrix_html(df_risks: pd.DataFrame, t: dict) -> str:
    headers_html = (
        f'<th class="g-header">{html.escape(t["matrix_corner"])}</th>'
        + "".join(
            f"<th>{html.escape(t['p_labels'][p])}</th>" for p in [1, 2, 3, 4]
        )
    )
    rows_html = []
    for g in [4, 3, 2, 1]:
        row_cells = [f'<th class="g-header">{html.escape(t["g_labels"][g])}</th>']
        for p in [1, 2, 3, 4]:
            score = g * p
            coul_key = classer_couleur_cle(score, g)
            coul_disp = t["color_names"][coul_key]
            bg = COULEURS_PALETTE[coul_key]
            fg = COULEURS_TEXT[coul_key]
            matching = (
                df_risks[(df_risks["G"] == g) & (df_risks["P"] == p)]
                if not df_risks.empty
                else pd.DataFrame()
            )

            if not matching.empty:
                tags = "".join(
                    f'<span class="risk-tag" title="{html.escape(str(r["Poste de travail"]))} — {html.escape(str(r["Danger"]))}">'
                    f'{html.escape(str(r["ID"]))}'
                    f"</span>"
                    for _, r in matching.iterrows()
                )
            else:
                tags = '<span class="empty-note">—</span>'

            cell_html = (
                f'<td class="matrix-cell" style="background-color:{bg};color:{fg};">'
                f'<div class="cell-top"><span>{html.escape(coul_disp)}</span><span>R = {score}</span></div>'
                f"{tags}</td>"
            )
            row_cells.append(cell_html)
        rows_html.append(f"<tr>{''.join(row_cells)}</tr>")

    return (
        f'<div class="matrix-wrap">'
        f'<table class="evrp-matrix"><thead><tr>{headers_html}</tr></thead>'
        f'<tbody>{"".join(rows_html)}</tbody></table></div>'
    )


init_db()

if "lang" not in st.session_state:
    st.session_state.lang = get_setting("lang", "FR")

if "zone_etude" not in st.session_state:
    st.session_state.zone_etude = get_setting("zone_etude", TEXTS["FR"]["zone_default"])

if "evrp_df" not in st.session_state:
    st.session_state.evrp_df = load_risks_from_db()

if "history" not in st.session_state:
    st.session_state.history = load_history_from_db()

t = TEXTS[st.session_state.lang]
rtl_css = "direction: rtl; text-align: right;" if t["rtl"] else "direction: ltr; text-align: left;"

st.markdown(
    f"""
    <style>
        .stApp {{
            background-color: {CEVITAL_BG};
            {rtl_css}
        }}
        .cevital-header {{
            background: linear-gradient(90deg, {CEVITAL_BLUE_DARK} 0%, {CEVITAL_BLUE} 75%, #0B63C4 100%);
            border-bottom: 4px solid {CEVITAL_YELLOW};
            border-radius: 12px;
            padding: 16px 22px;
            color: #FFFFFF;
            margin-bottom: 16px;
        }}
        .cevital-header h1 {{
            color: #FFFFFF !important;
            margin: 0;
            font-size: 1.55rem;
        }}
        .cevital-header p {{
            color: #E6F0FA;
            margin: 4px 0 0 0;
            font-size: 0.92rem;
        }}
        .cevital-pill {{
            display: inline-block;
            background-color: {CEVITAL_YELLOW};
            color: {CEVITAL_BLUE_DARK};
            font-weight: 700;
            padding: 3px 10px;
            border-radius: 999px;
            font-size: 0.8rem;
            margin-bottom: 6px;
        }}
        div[data-testid="stMetric"] {{
            background-color: #FFFFFF;
            border: 1px solid {CEVITAL_CARD_BORDER};
            border-top: 4px solid {CEVITAL_BLUE};
            border-radius: 10px;
            padding: 10px 14px;
        }}
        .matrix-wrap {{
            background: #FFFFFF;
            border: 1px solid {CEVITAL_CARD_BORDER};
            border-radius: 12px;
            padding: 14px;
            overflow-x: auto;
        }}
        table.evrp-matrix {{
            width: 100%;
            border-collapse: separate;
            border-spacing: 6px;
            table-layout: fixed;
        }}
        table.evrp-matrix th {{
            background-color: {CEVITAL_BLUE_DARK};
            color: #FFFFFF;
            padding: 10px 8px;
            border-radius: 8px;
            font-size: 0.85rem;
            text-align: center;
        }}
        table.evrp-matrix th.g-header {{
            background-color: {CEVITAL_BLUE};
            width: 145px;
        }}
        table.evrp-matrix td.matrix-cell {{
            border-radius: 8px;
            padding: 8px 9px;
            vertical-align: top;
            height: 96px;
            border: 1px solid rgba(0, 0, 0, 0.12);
            font-size: 0.78rem;
            line-height: 1.28;
        }}
        .cell-top {{
            display: flex;
            justify-content: space-between;
            align-items: center;
            font-weight: 700;
            font-size: 0.76rem;
            margin-bottom: 5px;
            border-bottom: 1px solid rgba(0, 0, 0, 0.10);
            padding-bottom: 3px;
        }}
        .risk-tag {{
            display: block;
            background: rgba(255, 255, 255, 0.78);
            border-radius: 5px;
            padding: 2px 5px;
            margin-top: 3px;
            font-weight: 600;
            color: #111827;
            white-space: nowrap;
            overflow: hidden;
            text-overflow: ellipsis;
        }}
        .empty-note {{
            opacity: 0.72;
            font-style: italic;
            font-size: 0.74rem;
        }}
    </style>
    """,
    unsafe_allow_html=True,
)

# Barre latérale
with st.sidebar:
    chosen_lang = st.selectbox(
        t["lang_label"],
        options=["FR", "EN", "AR"],
        index=["FR", "EN", "AR"].index(st.session_state.lang),
    )
    if chosen_lang != st.session_state.lang:
        old_lang = st.session_state.lang
        st.session_state.lang = chosen_lang
        set_setting("lang", chosen_lang)
        log_change("Langue", f"{old_lang} → {chosen_lang}")
        st.rerun()

    if LOGO_SRC is not None:
        st.image(LOGO_SRC, use_container_width=True)

    st.markdown("---")
    st.header(t["zone_section"])
    nouvelle_zone = st.text_input(t["zone_input"], value=st.session_state.zone_etude)
    if nouvelle_zone != st.session_state.zone_etude:
        old_z = st.session_state.zone_etude
        st.session_state.zone_etude = nouvelle_zone
        set_setting("zone_etude", nouvelle_zone)
        log_change("Unité", f"'{old_z}' → '{nouvelle_zone}'")

    st.markdown("---")
    st.header(t["import_section"])
    uploaded_file = st.file_uploader(t["import_label"], type=["xlsx", "csv"])
    if uploaded_file is not None:
        file_key = f"{uploaded_file.name}_{uploaded_file.size}"
        if st.session_state.get("last_imported_file") != file_key:
            imported_df = (
                pd.read_csv(uploaded_file)
                if uploaded_file.name.endswith(".csv")
                else pd.read_excel(uploaded_file)
            )
            st.session_state.evrp_df = imported_df
            st.session_state.last_imported_file = file_key
            save_risks_to_db(imported_df)
            log_change("Import", f"{uploaded_file.name} ({len(imported_df)} lignes)")
            st.success(t["imported_ok"])

    st.markdown("---")
    st.header(t["add_section"])
    with st.form("form_ajout_risque", clear_on_submit=True):
        next_num = len(st.session_state.evrp_df) + 1
        risk_id = st.text_input(t["code_id"], value=f"R-{next_num:02d}")
        poste = st.text_input(t["poste"], placeholder=t["poste_ph"])
        exposes = st.number_input(t["exposes"], min_value=1, max_value=500, value=3)
        danger = st.text_input(t["danger"], placeholder=t["danger_ph"])
        risque = st.text_input(t["risque"], placeholder=t["risque_ph"])

        col_g, col_p = st.columns(2)
        with col_g:
            gravite = st.selectbox(t["gravite"], [1, 2, 3, 4], format_func=lambda x: t["g_labels"][x])
        with col_p:
            proba = st.selectbox(t["proba"], [1, 2, 3, 4], format_func=lambda x: t["p_labels"][x])

        if st.form_submit_button(t["btn_add"]):
            if not poste.strip() or not danger.strip() or not risque.strip():
                st.error(t["err_fields"])
            else:
                new_id = risk_id.strip() or f"R-{next_num:02d}"
                new_row = {
                    "ID": new_id,
                    "Poste de travail": poste.strip(),
                    "Exposés": int(exposes),
                    "Danger": danger.strip(),
                    "Risque": risque.strip(),
                    "G": int(gravite),
                    "P": int(proba),
                }
                st.session_state.evrp_df = pd.concat(
                    [st.session_state.evrp_df, pd.DataFrame([new_row])],
                    ignore_index=True,
                )
                save_risks_to_db(st.session_state.evrp_df)
                log_change("Ajout", f"{new_id} — {poste.strip()} : {danger.strip()} (G={gravite}, P={proba})")
                st.success(t["added_ok"])

# En-tête principal
h_logo, h_title = st.columns([1, 5], vertical_alignment="center")
with h_logo:
    if LOGO_SRC is not None:
        st.image(LOGO_SRC, use_container_width=True)

with h_title:
    st.markdown(
        f"""
        <div class="cevital-header">
            <span class="cevital-pill">{html.escape(t["zone_badge"])} : {html.escape(st.session_state.zone_etude.upper())}</span>
            <h1>{html.escape(t["title"])}</h1>
            <p>{html.escape(t["subtitle"])}</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

# Légende couleurs
leg_cols = st.columns(4)
for idx, key in enumerate(["Vert", "Jaune", "Orange", "Rouge"]):
    leg_cols[idx].markdown(
        f"<div style='background:{COULEURS_PALETTE[key]};color:{COULEURS_TEXT[key]};padding:8px 12px;"
        f"border-radius:8px;font-weight:700;text-align:center;border:1px solid rgba(0,0,0,0.08);'>"
        f"{html.escape(t['colors'][key])}</div>",
        unsafe_allow_html=True,
    )

df_full = enrich_df(st.session_state.evrp_df, t)

# Compteurs par couleur
c1, c2, c3, c4 = st.columns(4)
c1.metric(t["colors"]["Vert"], int((df_full["_coul_key"] == "Vert").sum()) if not df_full.empty else 0)
c2.metric(t["colors"]["Jaune"], int((df_full["_coul_key"] == "Jaune").sum()) if not df_full.empty else 0)
c3.metric(t["colors"]["Orange"], int((df_full["_coul_key"] == "Orange").sum()) if not df_full.empty else 0)
c4.metric(t["colors"]["Rouge"], int((df_full["_coul_key"] == "Rouge").sum()) if not df_full.empty else 0)

# ==========================================
# 1. TABLEAU D'ÉVALUATION DES RISQUES
# ==========================================
st.subheader(t["table_title"])
if not df_full.empty:
    cols_internal = [
        "ID",
        "Poste de travail",
        "Exposés",
        "Danger",
        "Risque",
        "G",
        "P",
        "Criticité (R)",
        "Couleur",
    ]
    disp_df = df_full[cols_internal].rename(columns=t["cols"])
    coul_col = t["cols"]["Couleur"]
    st.dataframe(
        disp_df.style.map(style_couleur_cell, subset=[coul_col]),
        use_container_width=True,
    )
else:
    st.info(t["empty_table"])

with st.expander(t["edit_expander"]):
    edited = st.data_editor(
        st.session_state.evrp_df,
        num_rows="dynamic",
        use_container_width=True,
        key="editor_df",
    )
    if st.button(t["btn_save_edit"]):
        old_len = len(st.session_state.evrp_df)
        st.session_state.evrp_df = edited.copy()
        save_risks_to_db(st.session_state.evrp_df)
        log_change("Édition", f"{len(edited)} ligne(s) enregistrée(s) (avant : {old_len})")
        st.success(t["edit_ok"])
        st.rerun()

# ==========================================
# 2. MATRICE DE CRITICITÉ
# ==========================================
st.subheader(f"{t['matrix_title']} — {st.session_state.zone_etude}")
col_mat, col_insp = st.columns([5, 2])

with col_mat:
    st.markdown(render_matrix_html(df_full, t), unsafe_allow_html=True)

with col_insp:
    st.markdown(f"**{t['inspect_title']}**")
    g_sel = st.selectbox(t["gravite"], [4, 3, 2, 1], format_func=lambda x: t["g_labels"][x], key="g_insp")
    p_sel = st.selectbox(t["proba"], [1, 2, 3, 4], format_func=lambda x: t["p_labels"][x], key="p_insp")
    score_case = g_sel * p_sel
    coul_case = t["color_names"][classer_couleur_cle(score_case, g_sel)]
    st.markdown(f"**{t['score_lbl']} : {score_case}** — {t['level_lbl']} : **{coul_case}**")

    items = (
        df_full[(df_full["G"] == g_sel) & (df_full["P"] == p_sel)]
        if not df_full.empty
        else pd.DataFrame()
    )
    if items.empty:
        st.caption(t["empty_cell"])
    else:
        for _, r in items.iterrows():
            st.info(
                f"**{r['ID']} — {r['Poste de travail']}**\n\n"
                f"- **{t['cols']['Danger']} :** {r['Danger']}\n"
                f"- **{t['cols']['Risque']} :** {r['Risque']}\n"
                f"- **{t['cols']['Exposés']} :** {r['Exposés']}"
            )

# ==========================================
# 3. ANALYSE & AIDE AU CHOIX DE PRÉVENTION / PROTECTION
# ==========================================
st.subheader(t["charts_title"])
if not df_full.empty:
    color_scale = alt.Scale(
        domain=[t["color_names"][k] for k in ["Vert", "Jaune", "Orange", "Rouge"]],
        range=[COULEURS_CHART[k] for k in ["Vert", "Jaune", "Orange", "Rouge"]],
    )

    ch1, ch2, ch3 = st.columns(3)

    with ch1:
        st.markdown(f"**{t['chart_donut_title']}**")
        donut_df = (
            df_full.groupby(["_coul_key", "Couleur"])
            .size()
            .reset_index(name="Nombre")
        )
        donut_chart = (
            alt.Chart(donut_df)
            .mark_arc(innerRadius=55, outerRadius=95)
            .encode(
                theta=alt.Theta(field="Nombre", type="quantitative"),
                color=alt.Color(field="Couleur", type="nominal", scale=color_scale, legend=alt.Legend(orient="bottom")),
                tooltip=["Couleur", "Nombre"],
            )
            .properties(height=280)
        )
        st.altair_chart(donut_chart, use_container_width=True)

    with ch2:
        st.markdown(f"**{t['chart_poste_crit_title']}**")
        poste_crit_df = (
            df_full.groupby("Poste de travail", as_index=False)
            .agg({"Criticité (R)": "max"})
            .sort_values("Criticité (R)", ascending=False)
        )
        bar_crit = (
            alt.Chart(poste_crit_df)
            .mark_bar(cornerRadiusTopLeft=6, cornerRadiusTopRight=6, color=CEVITAL_BLUE)
            .encode(
                x=alt.X("Poste de travail:N", sort="-y", title=None),
                y=alt.Y("Criticité (R):Q", title=t["cols"]["Criticité (R)"]),
                tooltip=["Poste de travail", "Criticité (R)"],
            )
            .properties(height=280)
        )
        st.altair_chart(bar_crit, use_container_width=True)

    with ch3:
        st.markdown(f"**{t['chart_poste_exp_title']}**")
        poste_exp_df = (
            df_full.groupby("Poste de travail", as_index=False)
            .agg({"Exposés": "sum"})
            .sort_values("Exposés", ascending=False)
        )
        bar_exp = (
            alt.Chart(poste_exp_df)
            .mark_bar(cornerRadiusTopLeft=6, cornerRadiusTopRight=6, color="#0B63C4")
            .encode(
                x=alt.X("Poste de travail:N", sort="-y", title=None),
                y=alt.Y("Exposés:Q", title=t["cols"]["Exposés"]),
                tooltip=["Poste de travail", "Exposés"],
            )
            .properties(height=280)
        )
        st.altair_chart(bar_exp, use_container_width=True)

    # Graphique de priorisation (Criticité vs Travailleurs exposés)
    st.markdown(f"**{t['chart_bubble_title']}**")
    bubble_chart = (
        alt.Chart(df_full)
        .mark_circle(opacity=0.85, stroke="#1e293b", strokeWidth=1)
        .encode(
            x=alt.X("Exposés:Q", title=t["cols"]["Exposés"]),
            y=alt.Y("Criticité (R):Q", title=t["cols"]["Criticité (R)"]),
            size=alt.Size("Criticité (R):Q", scale=alt.Scale(range=[120, 900]), legend=None),
            color=alt.Color("Couleur:N", scale=color_scale, legend=alt.Legend(orient="bottom")),
            tooltip=["ID", "Poste de travail", "Danger", "Risque", "Exposés", "Criticité (R)", "Couleur"],
        )
        .properties(height=290)
    )
    st.altair_chart(bubble_chart, use_container_width=True)

    # Guide d'aide au choix des méthodes de prévention et de protection
    st.markdown(f"### {t['reco_title']}")
    st.caption(t["reco_subtitle"])
    reco_df = build_recommendations(df_full, st.session_state.lang, t)
    st.dataframe(
        reco_df.style.map(style_couleur_cell, subset=[t["reco_cols"]["Niveau"]]),
        use_container_width=True,
    )
else:
    st.info(t["chart_empty"])

# ==========================================
# 4. HISTORIQUE DES CHANGEMENTS & EXPORT
# ==========================================
st.subheader(t["history_title"])
if st.session_state.history:
    hist_df = pd.DataFrame(st.session_state.history).rename(columns=t["hist_cols"])
    st.dataframe(hist_df, use_container_width=True)
    if st.button(t["clear_history"]):
        clear_history_db()
        st.rerun()
else:
    st.caption(t["history_empty"])

st.download_button(
    t["export_csv"],
    data=df_full.drop(columns=["_coul_key"], errors="ignore").to_csv(index=False).encode("utf-8"),
    file_name="evrp_raffinerie_huile.csv",
    mime="text/csv",
)
