"""
app.py  –  דאשבורד חינוך חירום | שאגת הארי
מתעדכן אוטומטית עם כל שמירה של קובץ האקסל.
"""

import os, sqlite3, io, hashlib, tempfile
from datetime import datetime

import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import openpyxl
import requests

# ─────────────────────────────────────────────────────────────
# 0.  PAGE CONFIG  (חייב להיות הראשון)
# ─────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="דאשבורד חינוך חירום – שאגת הארי",
    page_icon="🏘",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown("""
<style>
/* RTL */
html, body, [class*="css"] { direction: rtl; font-family: 'Segoe UI', Arial, sans-serif; }
h1,h2,h3,h4 { text-align: right; }
.stMetric { direction: rtl; }
div[data-testid="metric-container"] {
    background: white; border-radius: 10px; padding: 14px;
    box-shadow: 0 2px 8px rgba(0,0,0,0.08);
}
div[data-testid="stSidebarContent"] { direction: rtl; }
/* hide default streamlit footer */
footer { visibility: hidden; }
/* badge */
.badge {
    display:inline-block; padding:3px 10px; border-radius:12px;
    font-size:12px; font-weight:600;
}
.tag { font-size:11px; padding:2px 8px; border-radius:8px; background:#eee; }
</style>
""", unsafe_allow_html=True)


# ─────────────────────────────────────────────────────────────
# 1.  LOCATE FILES  (עובד מקומית ובענן)
# ─────────────────────────────────────────────────────────────
IS_LOCAL = os.name == "nt" and os.path.exists(r"C:\Users\dorons")

def _find_local_xlsx():
    base = r"C:\Users\dorons"
    for f in os.listdir(base):
        full = os.path.join(base, f)
        if os.path.isdir(full) and any(ord(c) > 127 for c in f):
            for sub in os.listdir(full):
                if sub.endswith(".xlsx") and len(sub) > 15:
                    return os.path.join(full, sub)
    return None

def _local_project_dir():
    base = r"C:\Users\dorons"
    for f in os.listdir(base):
        full = os.path.join(base, f)
        if os.path.isdir(full) and any(ord(c) > 127 for c in f):
            return full
    return base

def _download_onedrive(url: str) -> bytes:
    """הורדה מ-OneDrive / SharePoint."""
    headers = {"User-Agent": "Mozilla/5.0"}
    sep = "&" if "?" in url else "?"
    for attempt_url in [url + sep + "download=1", url]:
        r = requests.get(attempt_url, timeout=30, allow_redirects=True, headers=headers)
        if r.ok and r.content[:2] == b"PK":
            return r.content
    raise ValueError("לא ניתן להוריד את הקובץ מה-URL שסופק.")

# DB תמיד ב-/tmp (עובד גם בענן)
DB_PATH = os.path.join(tempfile.gettempdir(), "chirrom.db")

if IS_LOCAL:
    XLSX_PATH = _find_local_xlsx()
    _PROJECT_DIR = _local_project_dir()
else:
    XLSX_PATH = None   # יוגדר ב-session_state אחרי קבלת קובץ/URL


# ─────────────────────────────────────────────────────────────
# 2.  COORDINATES  (קואורדינטות קיבוצי עמק החולה)
# ─────────────────────────────────────────────────────────────
COORDS = {
    "אילת השחר":  (33.143, 35.608),
    "ברעם":       (33.074, 35.432),
    "גדות":       (33.224, 35.643),
    "גונן":       (33.162, 35.633),
    "דן":         (33.248, 35.651),
    "דפנה":       (33.243, 35.645),
    "הגושרים":    (33.229, 35.637),
    "חולתה":      (33.082, 35.599),
    "יפתח":       (33.098, 35.516),
    "יראון":      (33.108, 35.490),
    "כפר בלום":   (33.175, 35.616),
    "כפר גלעדי":  (33.220, 35.571),
    "כפר הנשיא":  (33.010, 35.643),
    "כפר סאלד":   (33.122, 35.553),
    "להבות הבשן": (33.192, 35.671),
    "מחניים":     (33.062, 35.583),
    "מלכיה":      (33.093, 35.483),
    "מנרה":       (33.231, 35.548),
    "מעין ברוך":  (33.223, 35.620),
    "משגב עם":    (33.225, 35.513),
    "נאות מרדכי": (33.183, 35.628),
    "סאסא":       (33.034, 35.423),
    "עמיעד":      (32.999, 35.633),
    "עמיר":       (33.201, 35.612),
    "צבעון":      (33.024, 35.669),
    "קדרים":      (33.022, 35.580),
    "שדה נחמיה":  (33.213, 35.637),
    "שמיר":       (33.221, 35.595),
    "שניר":       (33.237, 35.644),
    "גן אור":     (33.075, 35.573),
}


# ─────────────────────────────────────────────────────────────
# 3.  BUILD DB FROM EXCEL
#     מחשב hash של הקובץ – מרענן אוטומטית כשיש שינוי
# ─────────────────────────────────────────────────────────────
def _excel_hash(path):
    if not path or not os.path.exists(path):
        return ""
    with open(path, "rb") as f:
        return hashlib.md5(f.read()).hexdigest()

def _is_inactive(val):
    if val is None or val == 0 or val == "0":
        return 0
    return 0 if str(val).strip() in ("0", "", "סגור") else 1

@st.cache_data(show_spinner=False)
def build_db(xlsx_hash: str):
    """מבנה את ה-DB מחדש אם ה-hash השתנה."""
    if not XLSX_PATH or not os.path.exists(XLSX_PATH):
        return False

    wb = openpyxl.load_workbook(XLSX_PATH, read_only=True, data_only=True)
    ws = wb["דאשבורד חירום"]
    rows = list(ws.iter_rows(values_only=True))
    data_rows = rows[4:34]   # 30 קיבוצים

    if os.path.exists(DB_PATH):
        os.remove(DB_PATH)

    con = sqlite3.connect(DB_PATH)
    cur = con.cursor()

    cur.executescript("""
    PRAGMA foreign_keys = ON;

    CREATE TABLE kibbutzim (
        id       INTEGER PRIMARY KEY AUTOINCREMENT,
        shem     TEXT NOT NULL UNIQUE,
        malleve  TEXT,
        tzrachim TEXT,
        hearot   TEXT
    );

    CREATE TABLE talmidim (
        id         INTEGER PRIMARY KEY AUTOINCREMENT,
        kibbutz_id INTEGER NOT NULL REFERENCES kibbutzim(id),
        kvutza     TEXT NOT NULL,
        toshavim   INTEGER,
        chitsonim  INTEGER,
        total      INTEGER
    );

    CREATE TABLE maanot (
        id               INTEGER PRIMARY KEY AUTOINCREMENT,
        kibbutz_id       INTEGER NOT NULL REFERENCES kibbutzim(id),
        sug_maen         TEXT NOT NULL,
        mitiveh_peula    TEXT,
        zminiut_tzevet   TEXT,
        zminiut_misgarot TEXT,
        paeil            INTEGER
    );

    CREATE TABLE koach_ezer (
        id         INTEGER PRIMARY KEY AUTOINCREMENT,
        kibbutz_id INTEGER NOT NULL REFERENCES kibbutzim(id),
        sug        TEXT NOT NULL,
        mispar     INTEGER,
        hearot     TEXT
    );

    CREATE INDEX idx_maanot_kibbutz ON maanot(kibbutz_id);
    CREATE INDEX idx_maanot_sug     ON maanot(sug_maen);
    CREATE INDEX idx_koach_kibbutz  ON koach_ezer(kibbutz_id);
    """)

    for row in data_rows:
        name = row[0]
        if not name:
            continue

        cur.execute(
            "INSERT INTO kibbutzim (shem, malleve, tzrachim, hearot) VALUES (?,?,?,?)",
            (str(name).strip(), row[22], row[28], row[33])
        )
        kid = cur.lastrowid

        # תלמידים
        cur.execute("INSERT INTO talmidim(kibbutz_id,kvutza,toshavim,chitsonim) VALUES(?,?,?,?)",
                    (kid, "לידה-3", row[1], row[2]))
        cur.execute("INSERT INTO talmidim(kibbutz_id,kvutza,toshavim,chitsonim) VALUES(?,?,?,?)",
                    (kid, "גן", row[3], row[4]))
        for i, k in enumerate(["א","ב","ג","ד","ה","ו"]):
            cur.execute("INSERT INTO talmidim(kibbutz_id,kvutza,total) VALUES(?,?,?)",
                        (kid, k, row[7+i]))
        for i, k in enumerate(["ז'","ח'","ט'","י'","יא'","יב'"]):
            cur.execute("INSERT INTO talmidim(kibbutz_id,kvutza,total) VALUES(?,?,?)",
                        (kid, k, row[14+i]))

        # מענים
        cur.execute("INSERT INTO maanot(kibbutz_id,sug_maen,mitiveh_peula,paeil) VALUES(?,?,?,?)",
                    (kid, "גיל_רך", row[6], _is_inactive(row[6])))
        cur.execute("INSERT INTO maanot(kibbutz_id,sug_maen,mitiveh_peula,zminiut_tzevet,zminiut_misgarot,paeil) VALUES(?,?,?,?,?,?)",
                    (kid, "יסודי", row[23], row[25], row[27], _is_inactive(row[23])))
        cur.execute("INSERT INTO maanot(kibbutz_id,sug_maen,mitiveh_peula,zminiut_tzevet,zminiut_misgarot,paeil) VALUES(?,?,?,?,?,?)",
                    (kid, "תיכון", row[24], row[26], row[27], _is_inactive(row[24])))

        studio_val = row[34]
        studio_p = None
        if studio_val is not None and studio_val != 0:
            studio_p = 1 if str(studio_val).strip().lower() in ("כן", "1") else 0
        cur.execute("INSERT INTO maanot(kibbutz_id,sug_maen,mitiveh_peula,paeil) VALUES(?,?,?,?)",
                    (kid, "סטודיו_פתוח", row[35], studio_p))
        cur.execute("INSERT INTO maanot(kibbutz_id,sug_maen,mitiveh_peula,paeil) VALUES(?,?,?,?)",
                    (kid, "נוער_בסיכון", row[38], _is_inactive(row[37])))

        # כח עזר
        for sug, val in [("ש\"ש", row[29]), ("חיילים", row[30]),
                         ("תנועות_נוער", row[31]), ("מכינה", row[32])]:
            n = int(val) if isinstance(val, (int, float)) and val else None
            cur.execute("INSERT INTO koach_ezer(kibbutz_id,sug,mispar) VALUES(?,?,?)",
                        (kid, sug, n))

    con.commit()
    con.close()
    wb.close()
    return True


# ─────────────────────────────────────────────────────────────
# 4.  QUERY HELPERS
# ─────────────────────────────────────────────────────────────
def query(sql, params=()):
    con = sqlite3.connect(DB_PATH)
    con.row_factory = sqlite3.Row
    df = pd.read_sql_query(sql, con, params=params)
    con.close()
    return df

@st.cache_data(show_spinner=False)
def load_summary(_xlsx_hash):
    """טבלת סיכום לכל קיבוץ – row אחד לכל קיבוץ."""
    df_k = query("SELECT id, shem, malleve, tzrachim, hearot FROM kibbutzim")

    # סה"כ תלמידים
    df_tot = query("""
        SELECT kibbutz_id,
               SUM(CASE WHEN kvutza IN ('א','ב','ג','ד','ה','ו') THEN COALESCE(total,0) END) as yesodi,
               SUM(CASE WHEN kvutza IN ("ז'","ח'","ט'","י'","יא'","יב'") THEN COALESCE(total,0) END) as tichon,
               SUM(CASE WHEN kvutza = 'לידה-3' THEN COALESCE(toshavim,0)+COALESCE(chitsonim,0) END) as lida,
               SUM(CASE WHEN kvutza = 'גן' THEN COALESCE(toshavim,0)+COALESCE(chitsonim,0) END) as gan
        FROM talmidim GROUP BY kibbutz_id
    """)

    # מענים פעילים
    df_m = query("""
        SELECT kibbutz_id,
               SUM(paeil) as maanot_active,
               COUNT(*) as maanot_total
        FROM maanot GROUP BY kibbutz_id
    """)

    # כח עזר
    df_ke = query("""
        SELECT kibbutz_id,
               SUM(CASE WHEN sug='ש\"ש' THEN COALESCE(mispar,0) END) as ssh,
               SUM(CASE WHEN sug='חיילים' THEN COALESCE(mispar,0) END) as chayalim,
               SUM(CASE WHEN sug='תנועות_נוער' THEN COALESCE(mispar,0) END) as tenuot,
               SUM(CASE WHEN sug='מכינה' THEN COALESCE(mispar,0) END) as mechina,
               SUM(COALESCE(mispar,0)) as koach_total
        FROM koach_ezer GROUP BY kibbutz_id
    """)

    # נוער בסיכון
    df_nb = query("""
        SELECT kibbutz_id, mitiveh_peula as noar_peulot
        FROM maanot WHERE sug_maen='נוער_בסיכון'
    """)

    df = df_k.merge(df_tot.set_index("kibbutz_id"), left_on="id", right_index=True, how="left") \
             .merge(df_m.set_index("kibbutz_id"),   left_on="id", right_index=True, how="left") \
             .merge(df_ke.set_index("kibbutz_id"),  left_on="id", right_index=True, how="left") \
             .merge(df_nb.set_index("kibbutz_id"),  left_on="id", right_index=True, how="left")

    df["total_students"] = df[["yesodi","tichon","lida","gan"]].fillna(0).sum(axis=1).astype(int)
    df["koach_total"]    = df["koach_total"].fillna(0).astype(int)
    df["maanot_active"]  = df["maanot_active"].fillna(0).astype(int)
    df["ssh"]      = df["ssh"].fillna(0).astype(int)
    df["chayalim"] = df["chayalim"].fillna(0).astype(int)
    df["tenuot"]   = df["tenuot"].fillna(0).astype(int)
    df["mechina"]  = df["mechina"].fillna(0).astype(int)
    df["yesodi"]   = df["yesodi"].fillna(0).astype(int)
    df["tichon"]   = df["tichon"].fillna(0).astype(int)
    df["lat"] = df["shem"].map(lambda s: COORDS.get(s, (None, None))[0])
    df["lon"] = df["shem"].map(lambda s: COORDS.get(s, (None, None))[1])
    return df

@st.cache_data(show_spinner=False)
def load_maanot_for_kibbutz(_xlsx_hash, kibbutz_id):
    return query("""
        SELECT sug_maen, mitiveh_peula, zminiut_tzevet, zminiut_misgarot, paeil
        FROM maanot WHERE kibbutz_id = ?
    """, params=(kibbutz_id,))

@st.cache_data(show_spinner=False)
def load_talmidim_for_kibbutz(_xlsx_hash, kibbutz_id):
    return query("""
        SELECT kvutza, toshavim, chitsonim, total
        FROM talmidim WHERE kibbutz_id = ?
    """, params=(kibbutz_id,))

@st.cache_data(show_spinner=False)
def load_koach_for_kibbutz(_xlsx_hash, kibbutz_id):
    return query("""
        SELECT sug, mispar, hearot
        FROM koach_ezer WHERE kibbutz_id = ? AND mispar > 0
    """, params=(kibbutz_id,))


# ─────────────────────────────────────────────────────────────
# 5.  INIT  – קבלת קובץ + בניית DB
# ─────────────────────────────────────────────────────────────

xlsx_bytes = None   # bytes של הקובץ

if IS_LOCAL and XLSX_PATH and os.path.exists(XLSX_PATH):
    # ── מקומי: קרא ישירות מהדיסק ──────────────────────────────
    with open(XLSX_PATH, "rb") as f:
        xlsx_bytes = f.read()

else:
    # ── ענן: נסה secrets, אחר-כך file uploader ─────────────────
    onedrive_url = st.secrets.get("ONEDRIVE_URL", "") if hasattr(st, "secrets") else ""

    if onedrive_url:
        try:
            xlsx_bytes = _download_onedrive(onedrive_url)
        except Exception as e:
            st.warning(f"⚠️ לא הצלחתי להוריד מ-OneDrive: {e}")

    if xlsx_bytes is None:
        st.markdown("### 📂 העלה את קובץ האקסל")
        uploaded = st.file_uploader(
            "גרור לכאן את קובץ `שאגת הארי דאשבורד חינוך.xlsx`",
            type=["xlsx"],
            key="xlsx_upload"
        )
        if uploaded:
            xlsx_bytes = uploaded.read()
            st.session_state["xlsx_bytes_cache"] = xlsx_bytes
        elif "xlsx_bytes_cache" in st.session_state:
            xlsx_bytes = st.session_state["xlsx_bytes_cache"]
        else:
            st.info("ממתין לקובץ… או הגדר **ONEDRIVE_URL** ב-Secrets.")
            st.stop()

# ── חשב hash ובנה DB אם צריך ──────────────────────────────────
xlsx_hash = hashlib.md5(xlsx_bytes).hexdigest() if xlsx_bytes else ""
last_hash  = st.session_state.get("last_hash", "")

if xlsx_hash and xlsx_hash != last_hash:
    with st.spinner("🔄 טוען נתונים מהקובץ…"):
        # שמור bytes לקובץ זמני שה-build_db יכול לקרוא
        _tmp_xlsx = os.path.join(tempfile.gettempdir(), "dashboard_tmp.xlsx")
        with open(_tmp_xlsx, "wb") as f:
            f.write(xlsx_bytes)
        # החלף את XLSX_PATH הגלובלי זמנית
        import builtins as _b
        _orig = globals().get("XLSX_PATH")
        globals()["XLSX_PATH"] = _tmp_xlsx
        build_db(xlsx_hash)
        globals()["XLSX_PATH"] = _orig
        load_summary.clear()
        load_maanot_for_kibbutz.clear()
        load_talmidim_for_kibbutz.clear()
        load_koach_for_kibbutz.clear()
    st.session_state["last_hash"] = xlsx_hash

if not os.path.exists(DB_PATH):
    st.error("שגיאה בבניית בסיס הנתונים.")
    st.stop()

df_all = load_summary(xlsx_hash)


# ─────────────────────────────────────────────────────────────
# 6.  SIDEBAR  – ניווט + פילטרים
# ─────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("## 🏘 שאגת הארי")
    st.markdown("**דאשבורד חינוך חירום**")
    st.markdown("---")

    page = st.radio(
        "ניווט",
        ["📊 סיכום כללי", "🔍 פירוט קיבוץ", "🗺 מפה"],
        label_visibility="collapsed"
    )

    st.markdown("---")
    st.markdown("### פילטרים")

    # סינון לפי קיבוץ
    all_kibbutzim = sorted(df_all["shem"].tolist())
    sel_kibbutzim = st.multiselect(
        "קיבוצים:",
        options=all_kibbutzim,
        default=[],
        placeholder="כל הקיבוצים"
    )

    # סינון לפי סוג מען
    all_sugim = ["גיל_רך", "יסודי", "תיכון", "סטודיו_פתוח", "נוער_בסיכון"]
    sug_labels = {
        "גיל_רך": "👶 גיל רך",
        "יסודי": "📚 יסודי",
        "תיכון": "🎓 תיכון",
        "סטודיו_פתוח": "🎨 סטודיו פתוח",
        "נוער_בסיכון": "⚠️ נוער בסיכון",
    }
    sel_sugim = st.multiselect(
        "סוג מען:",
        options=all_sugim,
        default=[],
        format_func=lambda x: sug_labels.get(x, x),
        placeholder="כל המענים"
    )

    # פעיל בלבד
    only_active = st.toggle("מענים פעילים בלבד", value=False)

    st.markdown("---")
    if IS_LOCAL and XLSX_PATH and os.path.exists(XLSX_PATH):
        ts_mod = datetime.fromtimestamp(os.path.getmtime(XLSX_PATH)).strftime("%d/%m %H:%M")
        st.caption(f"📄 קובץ עודכן: {ts_mod}")
    else:
        st.caption("☁️ מצב ענן")
    if st.button("🔄 רענן עכשיו", use_container_width=True):
        build_db.clear()
        load_summary.clear()
        load_maanot_for_kibbutz.clear()
        load_talmidim_for_kibbutz.clear()
        load_koach_for_kibbutz.clear()
        st.session_state["last_hash"] = ""
        st.rerun()


# ─────────────────────────────────────────────────────────────
# 7.  APPLY FILTERS
# ─────────────────────────────────────────────────────────────
df = df_all.copy()
if sel_kibbutzim:
    df = df[df["shem"].isin(sel_kibbutzim)]


# ─────────────────────────────────────────────────────────────
# 8.  PAGE: סיכום כללי
# ─────────────────────────────────────────────────────────────
if page == "📊 סיכום כללי":
    st.markdown("# 📊 סיכום כללי")
    st.caption(f"מציג {len(df)} קיבוצים מתוך {len(df_all)}")

    # ── KPI CARDS ────────────────────────────────────────────
    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric("סה\"כ קיבוצים",       len(df))
    k2.metric("סה\"כ תלמידים",        int(df["total_students"].sum()))
    k3.metric("מענים פעילים",         int(df["maanot_active"].sum()))
    k4.metric("כוח עזר כולל",         int(df["koach_total"].sum()))
    k5.metric("חיילים + ש\"ש",        int(df["ssh"].sum() + df["chayalim"].sum()))

    st.markdown("---")

    # ── ROW 1: תלמידים + מענים ───────────────────────────────
    col1, col2 = st.columns(2)

    with col1:
        st.subheader("תלמידים לפי קיבוץ")
        fig_students = px.bar(
            df.sort_values("total_students", ascending=True),
            x="total_students", y="shem",
            orientation="h",
            color="yesodi",
            color_continuous_scale="Blues",
            labels={"total_students": "סה\"כ תלמידים", "shem": "קיבוץ", "yesodi": "יסודי"},
            text="total_students",
        )
        fig_students.update_traces(textposition="outside")
        fig_students.update_layout(
            height=500, margin=dict(t=10,b=10,l=5,r=30),
            yaxis_title="", xaxis_title="",
            coloraxis_showscale=False
        )
        st.plotly_chart(fig_students, use_container_width=True)

    with col2:
        st.subheader("מענים פעילים לפי קיבוץ")

        # פירוט מענים לכל קיבוץ (flat)
        df_m_all = query("""
            SELECT k.shem, m.sug_maen, m.paeil
            FROM maanot m JOIN kibbutzim k ON k.id = m.kibbutz_id
        """)
        if sel_kibbutzim:
            df_m_all = df_m_all[df_m_all["shem"].isin(sel_kibbutzim)]
        if sel_sugim:
            df_m_all = df_m_all[df_m_all["sug_maen"].isin(sel_sugim)]
        if only_active:
            df_m_all = df_m_all[df_m_all["paeil"] == 1]

        df_m_pivot = df_m_all[df_m_all["paeil"] == 1].groupby(
            ["shem", "sug_maen"]).size().reset_index(name="cnt")

        if not df_m_pivot.empty:
            color_map = {
                "גיל_רך":       "#6EC6F5",
                "יסודי":        "#2980b9",
                "תיכון":        "#1a5276",
                "סטודיו_פתוח":  "#27ae60",
                "נוער_בסיכון":  "#e74c3c",
            }
            fig_m = px.bar(
                df_m_pivot,
                x="cnt", y="shem",
                color="sug_maen",
                orientation="h",
                color_discrete_map=color_map,
                labels={"cnt": "", "shem": "", "sug_maen": "סוג מען"},
            )
            fig_m.update_layout(
                height=500, margin=dict(t=10,b=10,l=5,r=10),
                legend_title="סוג מען", barmode="stack"
            )
            st.plotly_chart(fig_m, use_container_width=True)
        else:
            st.info("אין נתוני מענים להצגה")

    st.markdown("---")

    # ── ROW 2: כח עזר + פאי ──────────────────────────────────
    col3, col4 = st.columns([2, 1])

    with col3:
        st.subheader("כוח עזר לפי קיבוץ וסוג")
        df_ke_plot = df[df["koach_total"] > 0].sort_values("koach_total", ascending=False)
        if not df_ke_plot.empty:
            fig_ke = go.Figure()
            colors = {"ssh": "#3498db", "chayalim": "#2ecc71", "tenuot": "#e67e22", "mechina": "#9b59b6"}
            labels = {"ssh": 'ש"ש', "chayalim": "חיילים", "tenuot": "תנועות נוער", "mechina": "מכינה"}
            for col_name, color in colors.items():
                fig_ke.add_trace(go.Bar(
                    name=labels[col_name],
                    x=df_ke_plot["shem"],
                    y=df_ke_plot[col_name],
                    marker_color=color,
                ))
            fig_ke.update_layout(
                barmode="stack", height=320,
                margin=dict(t=10,b=10,l=5,r=10),
                legend_title="סוג", xaxis_title="", yaxis_title=""
            )
            st.plotly_chart(fig_ke, use_container_width=True)
        else:
            st.info("אין כוח עזר בסינון הנוכחי")

    with col4:
        st.subheader("סוגי מענים")
        sug_counts = query("""
            SELECT sug_maen, SUM(paeil) as cnt FROM maanot GROUP BY sug_maen
        """)
        sug_counts["label"] = sug_counts["sug_maen"].map(sug_labels)
        fig_pie = go.Figure(go.Pie(
            labels=sug_counts["label"],
            values=sug_counts["cnt"],
            hole=0.5,
            textinfo="label+value",
            marker_colors=["#6EC6F5","#2980b9","#1a5276","#27ae60","#e74c3c"],
        ))
        fig_pie.update_layout(
            height=320, showlegend=False,
            margin=dict(t=10,b=10,l=10,r=10)
        )
        st.plotly_chart(fig_pie, use_container_width=True)

    st.markdown("---")

    # ── COMPARISON TABLE ─────────────────────────────────────
    st.subheader(f"📋 טבלת השוואה – {len(df)} קיבוצים")

    TH = "padding:9px 12px;font-weight:600;color:#444;text-align:right;border-bottom:2px solid #dee;background:#f8f9fa;white-space:nowrap;"
    TD = "padding:8px 12px;text-align:right;border-bottom:1px solid #f0f0f0;font-size:13px;"

    headers = ["קיבוץ", "מלווה", "יסודי", "תיכון", "סה\"כ תלמידים",
               "מענים פעילים", 'ש"ש', "חיילים", "כוח עזר כולל"]

    html = '<div style="direction:rtl;overflow-x:auto;font-family:Segoe UI,Arial,sans-serif;">'
    html += '<table style="width:100%;border-collapse:collapse;">'
    html += "<thead><tr>" + "".join(f'<th style="{TH}">{h}</th>' for h in headers) + "</tr></thead><tbody>"

    for _, row in df.sort_values("total_students", ascending=False).iterrows():
        bg = "#fff" if int(row["maanot_active"]) >= 3 else "#fffde7"
        cells = [
            f"<strong>{row['shem']}</strong>",
            row["malleve"] or "—",
            str(int(row["yesodi"])) if row["yesodi"] else "—",
            str(int(row["tichon"])) if row["tichon"] else "—",
            f"<strong>{int(row['total_students'])}</strong>",
            f'<span style="color:{"#27ae60" if row["maanot_active"]>=3 else "#e67e22"};font-weight:700;">'
            f'{int(row["maanot_active"])}</span>',
            str(int(row["ssh"])) if row["ssh"] else "—",
            str(int(row["chayalim"])) if row["chayalim"] else "—",
            f"<strong>{int(row['koach_total'])}</strong>",
        ]
        html += f'<tr style="background:{bg};">'
        html += "".join(f'<td style="{TD}">{c}</td>' for c in cells)
        html += "</tr>"
    html += "</tbody></table></div>"
    st.markdown(html, unsafe_allow_html=True)


# ─────────────────────────────────────────────────────────────
# 9.  PAGE: פירוט קיבוץ
# ─────────────────────────────────────────────────────────────
elif page == "🔍 פירוט קיבוץ":
    st.markdown("# 🔍 פירוט קיבוץ")

    kibbutz_list = sorted(df_all["shem"].tolist())
    chosen = st.selectbox("בחר קיבוץ:", kibbutz_list)

    row = df_all[df_all["shem"] == chosen].iloc[0]
    kid = int(row["id"])

    # KPI
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("תלמידים כולל",   int(row["total_students"]))
    k2.metric("יסודי",          int(row["yesodi"]))
    k3.metric("תיכון",          int(row["tichon"]))
    k4.metric("כוח עזר",        int(row["koach_total"]))

    if row["malleve"]:
        st.info(f"👤 **מלווה:** {row['malleve']}")
    if row["tzrachim"] and str(row["tzrachim"]) not in ("None", "0", ""):
        st.warning(f"⚠️ **צרכים ואתגרים:** {row['tzrachim']}")
    if row["hearot"] and str(row["hearot"]) not in ("None", "0", ""):
        st.info(f"📝 **הערות:** {row['hearot']}")

    st.markdown("---")
    col_l, col_r = st.columns(2)

    # ── תלמידים ──────────────────────────────────────────────
    with col_l:
        st.subheader("👦 תלמידים לפי שנתון")
        df_tal = load_talmidim_for_kibbutz(xlsx_hash, kid)

        order = ["לידה-3","גן","א","ב","ג","ד","ה","ו","ז'","ח'","ט'","י'","יא'","יב'"]
        df_tal["kvutza"] = pd.Categorical(df_tal["kvutza"], categories=order, ordered=True)
        df_tal = df_tal.sort_values("kvutza")

        df_tal["_total"] = df_tal.apply(
            lambda r: (r["toshavim"] or 0) + (r["chitsonim"] or 0) if r["total"] is None
                      else r["total"], axis=1
        )
        fig_t = px.bar(
            df_tal, x="kvutza", y="_total",
            color="kvutza",
            text="_total",
            labels={"kvutza": "שנתון", "_total": "תלמידים"},
            color_discrete_sequence=px.colors.qualitative.Pastel
        )
        fig_t.update_traces(textposition="outside", showlegend=False)
        fig_t.update_layout(height=300, margin=dict(t=10,b=5,l=5,r=5),
                            xaxis_title="", yaxis_title="")
        st.plotly_chart(fig_t, use_container_width=True)

    # ── כח עזר ────────────────────────────────────────────────
    with col_r:
        st.subheader("👥 כוח עזר")
        df_ke = load_koach_for_kibbutz(xlsx_hash, kid)
        if not df_ke.empty:
            ke_labels = {"ש\"ש": 'ש"ש', "חיילים": "חיילים", "תנועות_נוער": "תנועות נוער", "מכינה": "מכינה"}
            df_ke["sug_label"] = df_ke["sug"].map(ke_labels).fillna(df_ke["sug"])
            fig_ke = go.Figure(go.Pie(
                labels=df_ke["sug_label"], values=df_ke["mispar"],
                hole=0.4, textinfo="label+value",
                marker_colors=["#3498db","#2ecc71","#e67e22","#9b59b6"]
            ))
            fig_ke.update_layout(height=300, showlegend=False,
                                  margin=dict(t=10,b=10,l=10,r=10))
            st.plotly_chart(fig_ke, use_container_width=True)
        else:
            st.info("אין כוח עזר רשום לקיבוץ זה")

    # ── מענים ─────────────────────────────────────────────────
    st.markdown("---")
    st.subheader("📋 מענים")

    df_mn = load_maanot_for_kibbutz(xlsx_hash, kid)
    if sel_sugim:
        df_mn = df_mn[df_mn["sug_maen"].isin(sel_sugim)]
    if only_active:
        df_mn = df_mn[df_mn["paeil"] == 1]

    TH2 = "padding:9px 12px;font-weight:600;color:#444;text-align:right;border-bottom:2px solid #dee;background:#f8f9fa;"
    TD2 = "padding:8px 12px;text-align:right;border-bottom:1px solid #f0f0f0;font-size:13px;vertical-align:top;"

    html2 = '<div style="direction:rtl;overflow-x:auto;">'
    html2 += '<table style="width:100%;border-collapse:collapse;">'
    html2 += f'<thead><tr>'
    for h in ["סוג מען","מתווה פעילות","זמינות צוות","זמינות מסגרות","סטטוס"]:
        html2 += f'<th style="{TH2}">{h}</th>'
    html2 += '</tr></thead><tbody>'

    status_style = {
        1: ('background:#d5f5e3;color:#1a7a44', '✅ פעיל'),
        0: ('background:#fdedec;color:#922b21', '❌ לא פעיל'),
    }

    for _, mr in df_mn.iterrows():
        sug_nice = sug_labels.get(mr["sug_maen"], mr["sug_maen"])
        paeil_v  = int(mr["paeil"]) if mr["paeil"] is not None else -1
        sty, lbl = status_style.get(paeil_v, ('background:#f0f0f0;color:#888', '— לא ידוע'))
        mitiveh  = str(mr["mitiveh_peula"] or "—").replace("\n","<br>")
        zmet     = str(mr["zminiut_tzevet"] or "—").replace("\n","<br>")
        zmis     = str(mr["zminiut_misgarot"] or "—").replace("\n","<br>")
        html2 += f'<tr>'
        html2 += f'<td style="{TD2}"><strong>{sug_nice}</strong></td>'
        html2 += f'<td style="{TD2};max-width:280px">{mitiveh}</td>'
        html2 += f'<td style="{TD2};max-width:220px">{zmet}</td>'
        html2 += f'<td style="{TD2};max-width:220px">{zmis}</td>'
        html2 += f'<td style="{TD2}"><span style="padding:3px 10px;border-radius:12px;font-size:12px;font-weight:600;{sty}">{lbl}</span></td>'
        html2 += '</tr>'
    html2 += '</tbody></table></div>'
    st.markdown(html2, unsafe_allow_html=True)


# ─────────────────────────────────────────────────────────────
# 10.  PAGE: מפה
# ─────────────────────────────────────────────────────────────
elif page == "🗺 מפה":
    st.markdown("# 🗺 מפת קיבוצים")

    try:
        import pydeck as pdk

        df_map = df.dropna(subset=["lat","lon"]).copy()
        df_map["maanot_active"]  = df_map["maanot_active"].astype(int)
        df_map["total_students"] = df_map["total_students"].astype(int)
        df_map["koach_total"]    = df_map["koach_total"].astype(int)

        # צבע לפי מספר מענים פעילים (0-5)
        def color_by_maanot(n):
            if n >= 4: return [39, 174, 96, 200]   # ירוק
            if n >= 2: return [243, 156, 18, 200]   # כתום
            return [231, 76, 60, 200]               # אדום

        df_map["color"]  = df_map["maanot_active"].apply(color_by_maanot)
        df_map["radius"] = (df_map["total_students"] / df_map["total_students"].max() * 800 + 300).astype(int)
        df_map["tooltip_text"] = df_map.apply(
            lambda r: f"{r['shem']} | תלמידים: {r['total_students']} | מענים: {r['maanot_active']}",
            axis=1
        )

        layer = pdk.Layer(
            "ScatterplotLayer",
            data=df_map,
            get_position=["lon", "lat"],
            get_color="color",
            get_radius="radius",
            pickable=True,
        )

        text_layer = pdk.Layer(
            "TextLayer",
            data=df_map,
            get_position=["lon", "lat"],
            get_text="shem",
            get_size=14,
            get_color=[50, 50, 50],
            get_alignment_baseline="'bottom'",
        )

        view = pdk.ViewState(
            latitude=df_map["lat"].mean(),
            longitude=df_map["lon"].mean(),
            zoom=9,
            pitch=0,
        )

        deck = pdk.Deck(
            layers=[layer, text_layer],
            initial_view_state=view,
            tooltip={"text": "{tooltip_text}"},
            map_style="mapbox://styles/mapbox/light-v9",
        )

        st.pydeck_chart(deck, use_container_width=True, height=580)

        # אגדה
        st.markdown("""
        <div style="direction:rtl; display:flex; gap:24px; margin-top:8px; font-size:13px;">
          <span>⬤ <span style="color:#27ae60">4+ מענים פעילים</span></span>
          <span>⬤ <span style="color:#f39c12">2–3 מענים</span></span>
          <span>⬤ <span style="color:#e74c3c">0–1 מענים</span></span>
          <span style="color:#888">• גודל הנקודה = מספר תלמידים</span>
        </div>
        """, unsafe_allow_html=True)

    except ImportError:
        # fallback: Plotly scatter mapbox
        df_map = df.dropna(subset=["lat","lon"]).copy()

        fig_map = px.scatter_mapbox(
            df_map,
            lat="lat", lon="lon",
            hover_name="shem",
            hover_data={"total_students": True, "maanot_active": True,
                        "koach_total": True, "lat": False, "lon": False},
            size="total_students",
            color="maanot_active",
            color_continuous_scale=["#e74c3c","#f39c12","#27ae60"],
            size_max=28,
            zoom=9,
            mapbox_style="open-street-map",
            labels={"maanot_active": "מענים פעילים", "total_students": "תלמידים"},
            height=580,
        )
        fig_map.update_layout(margin=dict(t=0,b=0,l=0,r=0))
        st.plotly_chart(fig_map, use_container_width=True)

    # ── טבלה קצרה מתחת למפה ───────────────────────────────────
    st.markdown("---")
    st.subheader("סיכום לפי קיבוץ")
    tbl = df[["shem","total_students","maanot_active","koach_total","malleve"]].copy()
    tbl.columns = ["קיבוץ","תלמידים","מענים פעילים","כוח עזר","מלווה"]
    tbl = tbl.sort_values("תלמידים", ascending=False).reset_index(drop=True)
    st.dataframe(tbl, use_container_width=True, hide_index=True)
