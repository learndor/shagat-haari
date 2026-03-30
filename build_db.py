"""
build_db.py
יוצר בסיס נתונים SQLite מגיליון "דאשבורד חירום"
טבלאות: kibbutzim, maanot, talmidim, koach_ezer
"""

import os
import sqlite3
import openpyxl

# ── נתיבים ──────────────────────────────────────────────────────────────────
BASE = r'C:\Users\dorons'
XLSX_PATH = None
DB_PATH = None

for f in os.listdir(BASE):
    full = os.path.join(BASE, f)
    if os.path.isdir(full) and any(ord(c) > 127 for c in f):
        for sub in os.listdir(full):
            if sub.endswith('.xlsx') and len(sub) > 15:
                XLSX_PATH = os.path.join(full, sub)
        DB_PATH = os.path.join(full, 'chirrom.db')
        break

print(f"קובץ מקור: {XLSX_PATH}")
print(f"בסיס נתונים: {DB_PATH}")

# ── קריאת הגיליון ────────────────────────────────────────────────────────────
wb = openpyxl.load_workbook(XLSX_PATH, read_only=True, data_only=True)
ws = wb['דאשבורד חירום']
rows = list(ws.iter_rows(values_only=True))

# שורת כותרות = שורה 4 (index 3)
# שורות נתוני קיבוצים = שורות 5–34 (index 4–33)
DATA_ROWS = rows[4:34]   # 30 קיבוצים

# ── יצירת DB ─────────────────────────────────────────────────────────────────
if os.path.exists(DB_PATH):
    os.remove(DB_PATH)

con = sqlite3.connect(DB_PATH)
cur = con.cursor()

# ── DDL ───────────────────────────────────────────────────────────────────────
cur.executescript("""
PRAGMA foreign_keys = ON;

-- טבלת קיבוצים: מידע כללי + מלווה
CREATE TABLE kibbutzim (
    id          INTEGER PRIMARY KEY AUTOINCREMENT,
    shem        TEXT NOT NULL UNIQUE,   -- שם הקיבוץ
    malleve     TEXT,                   -- מלווה
    tzrachim    TEXT,                   -- צרכים ואתגרים מרכזיים
    hearot      TEXT                    -- הערות להמשך
);

-- תלמידים: ספירה לפי שנתון וקיבוץ
CREATE TABLE talmidim (
    id          INTEGER PRIMARY KEY AUTOINCREMENT,
    kibbutz_id  INTEGER NOT NULL REFERENCES kibbutzim(id),
    kvutza      TEXT NOT NULL,   -- 'לידה-3' / 'גן' / 'א' / 'ב' / ... / 'יב'
    toshavim    INTEGER,         -- ילדי תושבים
    chitsonim   INTEGER,         -- ילדים חיצוניים
    total       INTEGER          -- סה"כ (מחושב כשאין חלוקה)
);

-- מענים: שורה אחת לכל סוג מען × קיבוץ
CREATE TABLE maanot (
    id                  INTEGER PRIMARY KEY AUTOINCREMENT,
    kibbutz_id          INTEGER NOT NULL REFERENCES kibbutzim(id),
    sug_maen            TEXT NOT NULL,  -- 'גיל_רך' / 'יסודי' / 'תיכון' / 'סטודיו_פתוח' / 'נוער_בסיכון'
    mitiveh_peula       TEXT,           -- תיאור מתווה הפעילות
    zminiut_tzevet      TEXT,           -- זמינות צוותים
    zminiut_misgarot    TEXT,           -- זמינות מסגרות תומכות (ש"ש/חיילים)
    paeil               INTEGER         -- 1=פעיל, 0=לא פעיל / NULL=לא ידוע
);

-- כח עזר: שורה לכל סוג כח × קיבוץ
CREATE TABLE koach_ezer (
    id          INTEGER PRIMARY KEY AUTOINCREMENT,
    kibbutz_id  INTEGER NOT NULL REFERENCES kibbutzim(id),
    sug         TEXT NOT NULL,  -- 'ש"ש' / 'חיילים' / 'תנועות_נוער' / 'מכינה'
    mispar      INTEGER,        -- כמות
    hearot      TEXT            -- הערות
);

-- אינדקסים לשאילתות מהירות
CREATE INDEX idx_talmidim_kibbutz  ON talmidim(kibbutz_id);
CREATE INDEX idx_maanot_kibbutz    ON maanot(kibbutz_id);
CREATE INDEX idx_maanot_sug        ON maanot(sug_maen);
CREATE INDEX idx_koach_kibbutz     ON koach_ezer(kibbutz_id);
""")

# ── עזר: האם מחרוזת מעידה על "לא פעיל" ──────────────────────────────────────
def is_inactive(val):
    if val is None or val == 0 or val == '0':
        return 0
    s = str(val).strip()
    if s in ('0', '', 'סגור'):
        return 0
    return 1

# ── הכנסת נתונים ──────────────────────────────────────────────────────────────
for row in DATA_ROWS:
    name = row[0]
    if not name:
        continue

    # עמודות (0-based):
    # 0=קיבוץ, 1=לידה-3 תושב, 2=לידה-3 חוץ, 3=גן תושב, 4=גן חוץ,
    # 5=סה"כ עד 6, 6=סטטוס גיל רך,
    # 7..13 = א,ב,ג,ד,ה,ו,סה"כ יסודי
    # 14..20 = ז,ח,ט,י,יא,יב,סה"כ תיכון
    # 21=סה"כ חנ"ר, 22=מלווה
    # 23=מתווה יסודי, 24=מתווה נוער
    # 25=זמינות צוות יסודי, 26=זמינות צוות נוער
    # 27=זמינות מסגרות, 28=צרכים/אתגרים
    # 29=ש"ש, 30=חיילים, 31=תנועות נוער, 32=מכינה, 33=הערות
    # 34=סטודיו-התקיימה, 35=סטודיו-מתי, 36=סטודיו-קבוצות
    # 37=נוער-מספר, 38=נוער-פעולות

    malleve  = row[22]
    tzrachim = row[28]
    hearot   = row[33]

    cur.execute(
        "INSERT INTO kibbutzim (shem, malleve, tzrachim, hearot) VALUES (?,?,?,?)",
        (str(name).strip(), malleve, tzrachim, hearot)
    )
    kib_id = cur.lastrowid

    # ── תלמידים ──────────────────────────────────────────────────────────────
    # גיל רך
    cur.execute("INSERT INTO talmidim (kibbutz_id, kvutza, toshavim, chitsonim) VALUES (?,?,?,?)",
                (kib_id, 'לידה-3', row[1], row[2]))
    cur.execute("INSERT INTO talmidim (kibbutz_id, kvutza, toshavim, chitsonim) VALUES (?,?,?,?)",
                (kib_id, 'גן', row[3], row[4]))

    # יסודי
    for i, k in enumerate(['א', 'ב', 'ג', 'ד', 'ה', 'ו']):
        cur.execute("INSERT INTO talmidim (kibbutz_id, kvutza, total) VALUES (?,?,?)",
                    (kib_id, k, row[7 + i]))

    # תיכון
    for i, k in enumerate(["ז'", "ח'", "ט'", "י'", "יא'", "יב'"]):
        cur.execute("INSERT INTO talmidim (kibbutz_id, kvutza, total) VALUES (?,?,?)",
                    (kib_id, k, row[14 + i]))

    # ── מענים ────────────────────────────────────────────────────────────────
    # גיל רך
    cur.execute("""
        INSERT INTO maanot (kibbutz_id, sug_maen, mitiveh_peula, paeil)
        VALUES (?,?,?,?)""",
        (kib_id, 'גיל_רך', row[6], is_inactive(row[6])))

    # יסודי
    cur.execute("""
        INSERT INTO maanot (kibbutz_id, sug_maen, mitiveh_peula, zminiut_tzevet, zminiut_misgarot, paeil)
        VALUES (?,?,?,?,?,?)""",
        (kib_id, 'יסודי', row[23], row[25], row[27], is_inactive(row[23])))

    # תיכון / נוער
    cur.execute("""
        INSERT INTO maanot (kibbutz_id, sug_maen, mitiveh_peula, zminiut_tzevet, zminiut_misgarot, paeil)
        VALUES (?,?,?,?,?,?)""",
        (kib_id, 'תיכון', row[24], row[26], row[27], is_inactive(row[24])))

    # סטודיו פתוח
    studio_val = row[34]
    studio_paeil = None
    if studio_val is not None and studio_val != 0:
        studio_paeil = 1 if str(studio_val).strip().lower() in ('כן', '1') else 0
    cur.execute("""
        INSERT INTO maanot (kibbutz_id, sug_maen, mitiveh_peula, paeil)
        VALUES (?,?,?,?)""",
        (kib_id, 'סטודיו_פתוח', row[35], studio_paeil))

    # נוער בסיכון
    noar_val = row[37]
    cur.execute("""
        INSERT INTO maanot (kibbutz_id, sug_maen, mitiveh_peula, paeil)
        VALUES (?,?,?,?)""",
        (kib_id, 'נוער_בסיכון', row[38], is_inactive(noar_val)))

    # ── כח עזר ───────────────────────────────────────────────────────────────
    for sug, val in [("ש\"ש", row[29]), ("חיילים", row[30]),
                     ("תנועות_נוער", row[31]), ("מכינה", row[32])]:
        n = None
        if isinstance(val, (int, float)):
            n = int(val)
        elif isinstance(val, str) and val.strip().isdigit():
            n = int(val.strip())
        cur.execute("INSERT INTO koach_ezer (kibbutz_id, sug, mispar, hearot) VALUES (?,?,?,?)",
                    (kib_id, sug, n, None))

con.commit()

# ── אימות ────────────────────────────────────────────────────────────────────
print("\n=== אימות ===")
for tbl in ['kibbutzim', 'talmidim', 'maanot', 'koach_ezer']:
    c = cur.execute(f"SELECT COUNT(*) FROM {tbl}").fetchone()[0]
    print(f"  {tbl}: {c} שורות")

print("\n=== שאילתת דוגמה: קיבוצים + מלווים ===")
for r in cur.execute("SELECT shem, malleve FROM kibbutzim ORDER BY shem LIMIT 10"):
    print(f"  {r[0]:20} | {r[1]}")

print("\n=== שאילתת דוגמה: מענים פעילים לפי סוג ===")
for r in cur.execute("""
    SELECT sug_maen, COUNT(*) as cnt
    FROM maanot WHERE paeil = 1
    GROUP BY sug_maen ORDER BY cnt DESC
"""):
    print(f"  {r[0]:20} | {r[1]} קיבוצים פעילים")

print("\n=== שאילתת דוגמה: כח עזר — ש\"ש לפי קיבוץ ===")
for r in cur.execute("""
    SELECT k.shem, ke.mispar
    FROM koach_ezer ke JOIN kibbutzim k ON k.id = ke.kibbutz_id
    WHERE ke.sug = 'ש"ש' AND ke.mispar > 0
    ORDER BY ke.mispar DESC
"""):
    print(f"  {r[0]:20} | {r[1]} ש\"ש")

con.close()
print(f"\nהושלם! {DB_PATH}")
