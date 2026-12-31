"""
app.py — שבצ"ק: מערכת שיבוץ כוחות

הרצה מקומית:
    pip install -r requirements.txt
    streamlit run app.py

הגדרות שנקבעות מחוץ לקוד (ב-Streamlit Cloud: Settings → Secrets):
    ADMIN_PASSWORD = "..."      סיסמת המשתמש admin, שרואה את מסך הניהול
    DATABASE_URL   = "..."      שורת החיבור לבסיס נתונים חיצוני (Postgres).
                                בלי השורה הזו הנתונים נשמרים בקובץ מקומי, שנמחק באתחול השרת.

קבצים:  scheduler.py (האלגוריתם) · database.py (בסיס הנתונים) · test_scheduler.py (בדיקות)
"""
import datetime
import io
import os
import traceback

import pandas as pd
import plotly.express as px
import streamlit as st
from streamlit import config as _st_config

import database as db
import scheduler as sc

# המסך נשאר בהיר גם כשהדפדפן של המשתמש במצב כהה (אחרת הצבעים נשברים)
try:
    _changed = False
    for _k, _v in {'theme.base': 'light', 'theme.primaryColor': '#2d5a27'}.items():
        if _st_config.get_option(_k) != _v:
            _st_config.set_option(_k, _v)
            _changed = True
    if _changed:
        st.rerun()
except Exception:
    pass

st.set_page_config(page_title='שבצ"ק חכם', page_icon="🪖", layout="wide")

# רוחב מלא — תואם גם לגרסאות ישנות וגם לחדשות של Streamlit
_VER = tuple(int(x) for x in st.__version__.split('.')[:2])
FULL = {'width': 'stretch'} if _VER >= (1, 52) else {'use_container_width': True}

# צבעי המשימות בתרשים (סדר קבוע; משימה תשיעית ומעלה מקבלת אפור)
TASK_COLORS = ['#2a78d6', '#eb6834', '#1baf7a', '#eda100', '#e87ba4', '#008300', '#6250d6', '#e34948']
OTHER_COLOR, SHORT_COLOR, BRAND = '#8a8a86', '#d03b3b', '#2d5a27'
EVENT_COLORS = {'כניסה': '#2a78d6', 'הרצת שיבוץ': '#eb6834', 'הרשמה': '#1baf7a'}
COOKIE = 'shavtzak_session'


# ══════════════════════════════════════════════════════════════════
# עיצוב
# ══════════════════════════════════════════════════════════════════
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Heebo:wght@300;400;500;600;700;800;900&display=swap');
html,body{direction:rtl}
.stApp,[data-testid="stAppViewContainer"],.main,.block-container,
.stMarkdown,p,span,li,label,div,
[data-testid="stText"],[data-testid="stMarkdownContainer"],
[data-testid="stAlert"],[data-testid="stExpander"] summary,
[data-testid="stFileUploader"] label,[data-testid="stFileUploader"] div,
[data-testid="stSlider"] label,[data-testid="stSelectbox"] label{
  font-family:'Heebo',sans-serif!important;direction:rtl!important;text-align:right!important}
/* האייקונים של Streamlit הם גופן; בלי השורה הזו הם מוצגים כטקסט ("upload") */
[data-testid="stIconMaterial"],.material-symbols-rounded{font-family:'Material Symbols Rounded'!important;direction:ltr!important}
.stApp{background:#f2f5f2}.block-container{padding:3.6rem 2.5rem 3rem;max-width:1400px}
button[kind="primary"],[data-testid="stBaseButton-primary"]{background:#2d5a27!important;
  border-color:#2d5a27!important;color:white!important;font-weight:700!important}
button[kind="primary"] p,[data-testid="stBaseButton-primary"] p{color:white!important;font-size:17px}
button[kind="primary"]:hover,[data-testid="stBaseButton-primary"]:hover{background:#1a3d17!important}
.app-header{background:linear-gradient(135deg,#1a3d17 0%,#2d5a27 60%,#3d7a35 100%);
  border-radius:16px;padding:26px 32px;margin-bottom:24px;
  box-shadow:0 4px 20px rgba(45,90,39,.25);text-align:right}
.app-header h1{font-size:clamp(22px,4vw,34px);font-weight:900;color:white;margin:0 0 6px;letter-spacing:-.5px}
.app-header p{font-size:15px;color:rgba(255,255,255,.88);margin:0}
[data-testid="stTabs"] [data-baseweb="tab-list"]{gap:10px}
[data-testid="stTabs"] [data-baseweb="tab"]{font-weight:600;padding:8px 14px;height:auto;white-space:nowrap}
[data-testid="stTabs"] [data-baseweb="tab"] p{font-size:15px;color:#5a7a57}
[data-testid="stTabs"] [aria-selected="true"] p{color:#1a3d17!important;font-weight:800}
/* תרשימים וטבלאות-נתונים מצוירים על canvas/SVG ואינם תומכים בכיוון RTL: בלי זה מספרים נחתכים */
[data-testid="stDataFrame"],[data-testid="stDataFrame"] *,
[data-testid="stPlotlyChart"],[data-testid="stPlotlyChart"] *,.js-plotly-plot,.js-plotly-plot *{
  direction:ltr!important;text-align:left!important}
[data-testid="stTable"] table{width:100%;border-collapse:collapse;font-size:14px;background:white;direction:rtl}
[data-testid="stTable"] th{background:#2d5a27!important;color:white!important;padding:9px 12px!important;
  font-weight:600!important;text-align:right!important}
[data-testid="stTable"] tbody th{background:#f4f8f3!important;color:#1a3d17!important;
  border-bottom:1px solid #eef1ee!important}
[data-testid="stTable"] td{padding:8px 12px!important;border-bottom:1px solid #eef1ee!important;text-align:right!important}
.metric-row{display:flex;flex-direction:row;gap:16px;margin:18px 0;flex-wrap:wrap}
.metric-card{flex:1;min-width:150px;background:white;border-radius:14px;padding:20px;
  border:1px solid #dde8dc;box-shadow:0 2px 8px rgba(45,90,39,.07);text-align:right;direction:rtl}
.mc-label{font-size:12px;color:#5f7d5c;font-weight:700;margin-bottom:6px}
.mc-value{font-size:32px;font-weight:900;color:#1a3d17;line-height:1}
.mc-sub{font-size:12px;color:#7d957a;margin-top:6px}
[data-testid="stFileUploader"]{background:white;border-radius:12px;padding:14px 16px;
  border:2px dashed #c0d8bc;direction:rtl;text-align:right}
.info-box{background:#edf5ec;border-right:5px solid #2d5a27;padding:14px 18px;margin:14px 0;
  font-size:14px;color:#1a3d17;line-height:1.8;direction:rtl;text-align:right;border-radius:0 10px 10px 0}
.warn-box{background:#fff8e6;border-right:5px solid #e67e22;padding:14px 18px;margin:14px 0;
  font-size:14px;color:#7a4500;line-height:1.8;direction:rtl;text-align:right;border-radius:0 10px 10px 0}
.error-box{background:#fdecea;border-right:5px solid #c0392b;padding:14px 18px;margin:14px 0;
  font-size:14px;color:#7a0010;line-height:1.8;direction:rtl;text-align:right;border-radius:0 10px 10px 0}
</style>
""", unsafe_allow_html=True)


def small_table(df: pd.DataFrame, limit: int = 40):
    """טבלה קצרה מוצגת כטבלת HTML (מימין לשמאל); ארוכה — כטבלת נתונים נגללת"""
    if len(df) <= limit:
        st.table(df.reset_index(drop=True).set_index(df.columns[0]))
    else:
        st.dataframe(df, hide_index=True, **FULL)


def box(kind: str, html: str):
    st.markdown(f'<div class="{kind}-box">{html}</div>', unsafe_allow_html=True)


def run_js(code: str):
    try:
        st.html(f'<script>{code}</script>', unsafe_allow_javascript=True)
    except Exception:
        try:
            import streamlit.components.v1 as components
            components.html(f'<script>{code.replace("document.cookie", "window.parent.document.cookie")}</script>',
                            height=0)
        except Exception:
            pass


# ══════════════════════════════════════════════════════════════════
# אתחול: בסיס נתונים ומשתמש מנהל
# ══════════════════════════════════════════════════════════════════
def _secret(name: str, env: str):
    val = os.environ.get(env)
    if val:
        return val
    try:
        val = st.secrets.get(name)
        return str(val) if val is not None else None
    except Exception:
        return None


# גרסת האתר. משנים אותה בכל עדכון שמשנה את מבנה בסיס הנתונים: היא חלק ממפתח האתחול,
# ולכן אחרי עדכון האתחול רץ שוב ומוסיף לבסיס הנתונים את העמודות החדשות.
APP_VERSION = '2026-12-29'


@st.cache_resource
def _boot(database_url, admin_pw, app_version):
    # הפרמטרים הם חלק מהמפתח: שינוי ב-Secrets או בגרסה מפעיל את האתחול מחדש
    db.configure(database_url)
    db.init_db()
    db.ensure_admin(admin_pw)
    return True


_db_url = _secret('DATABASE_URL', 'DATABASE_URL')
try:
    _boot(_db_url, _secret('ADMIN_PASSWORD', 'SHAVTZAK_ADMIN_PASSWORD'), APP_VERSION)
except Exception as e:
    if _db_url:
        st.error('לא הצלחתי להתחבר לבסיס הנתונים. בדקו ששורת החיבור DATABASE_URL ב-Secrets הועתקה במלואה, '
                 'בתוך מירכאות.')
    else:
        st.error('לא הצלחתי לפתוח את בסיס הנתונים. בדקו שכל קובצי האתר ב-GitHub הם מאותה גרסה '
                 '(app.py, database.py, scheduler.py), ואז הפעילו מחדש את האתר (Reboot app).')
    st.code(str(e))
    st.stop()

ss = st.session_state
ss.setdefault('user', None)
ss.setdefault('view', None)


# ══════════════════════════════════════════════════════════════════
# תבניות ונתוני דוגמה
# ══════════════════════════════════════════════════════════════════
# הסדר כאן הוא סדר העמודות בתבנית ובטבלאות העריכה. העמודות הראשונות הן החשובות;
# כל השאר לא חובה, ותא ריק מקבל ברירת מחדל סבירה.
S_COLS = {'full_name': 'שם מלא', 'roles': 'הסמכות', 'team': 'צוות', 'exemptions': 'פטורים',
          'blocked_hours': 'שעות חסימה', 'absences': 'ימי היעדרות', 'personal_id': 'מספר אישי'}
T_COLS = {'name': 'שם המשימה', 'required': 'כמה אנשים', 'shift_hours': 'משך משמרת (שעות)',
          'active_hours': 'שעות פעילות', 'required_roles': 'הסמכה נדרשת', 'group': 'קבוצה',
          'shared': 'יכולה לחפוף עם', 'same_team': 'מאותו צוות',
          'rest_hours': 'מנוחה אחרי משמרת (שעות)', 'intensity': 'עצימות (1-10)',
          'priority': 'קריטיות (1-10)', 'blocked_roles': 'תפקידים חסומים', 'task_no': 'מס"ד'}
S_REQUIRED, T_REQUIRED = ('full_name',), ('name', 'required')


def demo_rows():
    names = ['נועם לוי', 'איתי כהן', 'יובל מזרחי', 'עומר פרץ', 'דניאל ביטון', 'רועי אברהם',
             'אורי פרידמן', 'עידו דהן', 'תומר אזולאי', 'גיא שפירא', 'אלון חדד', 'יונתן גבאי',
             'ניר סויסה', 'שחר אוחיון', 'עמית קליין', 'מתן רוזן', 'ליאור נחום', 'אביב שלום',
             'בן וקנין', 'אסף מלכה', 'טל גולן', 'דור ברק', 'יאיר סגל', 'רן אשכנזי']
    roles = {0: 'מפקד', 6: 'מפקד', 12: 'מפקד', 18: 'מפקד',
             1: 'נהג', 7: 'נהג', 13: 'נהג', 19: 'נהג', 4: 'נהג,חובש', 10: 'חובש'}
    blocked = {3: '08:30-12:00', 9: '14:00-18:00', 15: '06:00-10:30'}
    exempt = {5: 'מטבח', 20: 'שמירה היקפית'}
    # ימי היעדרות משפיעים רק בשבצ"ק של כמה ימים: יום שלם, טווח ימים, או שעות ביום מסוים
    absences = {2: '3-4', 5: '2(8-12)', 14: '6-7', 20: '5', 22: '1(14-20), 7'}
    teams = ['צוות א', 'צוות ב', 'צוות ג']
    s_rows = [{'personal_id': '', 'full_name': n, 'exemptions': exempt.get(i, ''),
               'roles': roles.get(i, ''), 'team': teams[i // 8], 'blocked_hours': blocked.get(i, ''),
               'absences': absences.get(i, '')}
              for i, n in enumerate(names)]
    t = lambda name, req, shift, hours, rr, group, ov, team, rest, inten, pr: {
        'task_no': '', 'name': name, 'required': req, 'shift_hours': shift, 'active_hours': hours,
        'required_roles': rr, 'group': group, 'shared': ov, 'same_team': team, 'rest_hours': rest,
        'intensity': inten, 'blocked_roles': '', 'priority': pr}
    t_rows = [
        t('ש"ג', 2, 4, '', '', 'עמדות', '', False, 8, 6, 9),
        t('תצפית', 1, 3, '', '', 'עמדות', '', False, 6, 5, 7),
        t('שמירה היקפית', 1, 4, '22-6', '', 'עמדות', '', False, 8, 7, 8),
        t('סיור', 3, 6, '', 'מפקד,נהג', 'משימות', '', False, 8, 8, 8),
        t('מטבח', 2, 7, '06:00-20:00', '', 'משימות', '', False, 4, 4, 3),
        t('כוננות', 4, '', '', 'מפקד,נהג', 'כוננות', 'עמדות', True, 0, 1, 6),
    ]
    return s_rows, t_rows


def _ov_text(v) -> str:
    if v is True:
        return 'הכל'
    if v is False or v is None:
        return ''
    t = str(v).strip()
    return '' if t.lower() in ('false', '0', '0.0', 'nan', 'none', 'לא') else ('הכל' if t.lower() in ('true', '1', '1.0', 'כן') else t)


def _truthy(v) -> bool:
    return v is True or str(v).strip().lower() in ('true', '1', '1.0', 'כן', 'yes', 'v')


def rows_to_frames(s_rows, t_rows):
    """שורות (כמו שנשמרו) → טבלאות עם הכותרות העבריות של התבנית"""
    def txt(v):
        if v is None or (isinstance(v, float) and v != v):
            return ''
        t = str(v).strip()
        t = t[:-2] if t.endswith('.0') else t
        return '' if t.lower() in ('nan', 'none') else t
    s_df = pd.DataFrame([{S_COLS[k]: txt(r.get(k, '')) for k in S_COLS} for r in s_rows],
                        columns=list(S_COLS.values()))
    t_out = []
    for r in t_rows:
        row = {}
        for k, col in T_COLS.items():
            v = r.get(k, '')
            if k == 'shared':
                row[col] = _ov_text(v)
            elif k == 'same_team':
                row[col] = _truthy(v)
            elif k == 'task_no':
                row[col] = '' if txt(v) in ('', '0') else txt(v)
            else:
                row[col] = txt(v)
        t_out.append(row)
    t_df = pd.DataFrame(t_out, columns=list(T_COLS.values()))
    t_df[T_COLS['same_team']] = t_df[T_COLS['same_team']].astype(bool)
    return s_df, t_df


def frames_to_rows(s_df, t_df):
    """טבלאות (מקובץ או מטבלת העריכה באתר) → שורות. עמודה שחסרה פשוט נשארת ריקה."""
    s_df = s_df.dropna(how='all') if s_df is not None else pd.DataFrame(columns=list(S_COLS.values()))
    t_df = t_df.dropna(how='all') if t_df is not None else pd.DataFrame(columns=list(T_COLS.values()))
    return sc.rows_from_excel(s_df, t_df)


def to_excel(sheets: dict) -> bytes:
    """כמה טבלאות לקובץ Excel אחד, מימין לשמאל, עם כותרות מעוצבות"""
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine='xlsxwriter') as w:
        for name, df in sheets.items():
            if isinstance(df, dict) and df.get('kind') == 'board':
                ws = w.book.add_worksheet(name)
                write_board_sheet(w.book, ws, df)
                continue
            if isinstance(df, dict) and df.get('kind') == 'cards':
                ws = w.book.add_worksheet(name)
                write_cards_sheet(w.book, ws, df)
                continue
            df.to_excel(w, index=False, sheet_name=name)
            wb, ws = w.book, w.sheets[name]
            ws.right_to_left()
            ws.freeze_panes(1, 1)
            head = wb.add_format({'bold': True, 'fg_color': BRAND, 'font_color': 'white',
                                  'border': 1, 'align': 'right', 'valign': 'vcenter'})
            for ci, col in enumerate(df.columns):
                ws.write(0, ci, col, head)
                longest = max([len(str(col))] + [len(str(v)) for v in df[col].head(300)])
                ws.set_column(ci, ci, min(longest + 3, 45))
    return out.getvalue()



# ══════════════════════════════════════════════════════════════════
# תצוגת "לוח" — כמו שבצ"ק שנכתב ביד
# ══════════════════════════════════════════════════════════════════
_NAMED = [('צהוב', '#ffd966', '#1f1f1f', '#fff2cc'), ('כחול', '#4a86e8', '#ffffff', '#dbe7fb'),
          ('ירוק', '#6aa84f', '#ffffff', '#d9ead3'), ('אדום', '#c00000', '#ffffff', '#f4cccc'),
          ('אדומ', '#c00000', '#ffffff', '#f4cccc'), ('כתום', '#e69138', '#ffffff', '#fce5cd'),
          ('כתומ', '#e69138', '#ffffff', '#fce5cd'), ('סגול', '#8e7cc3', '#ffffff', '#e4dff3'),
          ('ש"ג', '#a6a6a6', '#1f1f1f', '#eeeeee')]
_CYCLE = [('#7f9cbf', '#ffffff', '#e3eaf3'), ('#b4a7d6', '#1f1f1f', '#ece8f6'), ('#93c47d', '#1f1f1f', '#e6f1e1'),
          ('#f6b26b', '#1f1f1f', '#fdebd8'), ('#76a5af', '#ffffff', '#e1eef0'), ('#c27ba0', '#ffffff', '#f3e1ea')]
_SIDE = ('#1c3557', '#ffffff')          # כותרת של עמודות הצד (סיור, חמ"ל, מטבח)
_ROLE = {'מפקד': ('#3c78d8', '#ffffff'), 'נהג': ('#6aa84f', '#ffffff')}


def now_il() -> datetime.datetime:
    """השעה בישראל. השרת של Streamlit Cloud עובד לפי UTC."""
    try:
        from zoneinfo import ZoneInfo
        return datetime.datetime.now(ZoneInfo('Asia/Jerusalem'))
    except Exception:
        return datetime.datetime.now()


_HEB_DAYS = ['ב׳', 'ג׳', 'ד׳', 'ה׳', 'ו׳', 'ש׳', 'א׳']      # date.weekday(): 0 = יום שני


def day_labels(n_days: int, start_date=None) -> dict:
    """שם לכל יום בשבצ"ק: 'א׳ 03/01' אם יש תאריך התחלה, אחרת 'יום 1'"""
    if isinstance(start_date, str) and start_date:
        try:
            start_date = datetime.date.fromisoformat(start_date)
        except ValueError:
            start_date = None
    out = {}
    for d in range(1, n_days + 1):
        if isinstance(start_date, datetime.date):
            day = start_date + datetime.timedelta(days=d - 1)
            out[d] = f'יום {_HEB_DAYS[day.weekday()]} {day:%d/%m}'
        else:
            out[d] = f'יום {d}'
    return out


def span(start_min: int, end_min: int, day_start: int) -> str:
    """'08:00–12:00', או 'מ-16:00 ל-24 שעות' למשמרת של יממה שלמה"""
    a, b = sc.fmt_clock(start_min, day_start), sc.fmt_clock(end_min, day_start)
    if end_min - start_min > sc.DAY:
        return f'\u200f{(end_min - start_min) // 60} שעות מ-{a}'
    if end_min - start_min == sc.DAY:
        return f'\u200fיממה מ-{a}'                 # הסימן בהתחלה שומר על כיוון ימין-לשמאל באקסל
    return f'{a}–{b}'


def short_role(role) -> str:
    """'נהג סוואנה / נהג טיגריס' → 'נהג'. הסמכה רגילה נשארת כמו שהיא."""
    if not role:
        return ''
    opts = sc.role_options(role) if hasattr(sc, 'role_options') else [role]
    if len(opts) > 1:
        first = {o.split()[0] for o in opts}
        return first.pop() if len(first) == 1 else ' / '.join(opts)
    return str(role)


def make_board(rows: list, day_start: int) -> dict:
    """
    השבצ"ק בתצוגת "לוח", כמו שמפקדים כותבים אותו ביד (עותק של sc.board, כדי שהאתר לא ייפול
    אם scheduler.py שבשרת ישן יותר):
      • שורה לכל שעת התחלה של משמרת, מקובצות לפי ימים.
      • עמודה לכל משימה עם משמרות קצרות מ-12 שעות, מסודרות לפי קבוצת המשימה. X = לא פעילה בשעה הזו.
      • משימות של יום שלם (משמרת של 12 שעות ומעלה) מופיעות בצד, כרשימה אחת לכל יום.
    """
    is_side = lambda r: (r['end_min'] - r['start_min']) >= 12 * 60
    cols, side, grp, order = {}, {}, {}, []
    for r in rows:
        target = side if is_side(r) else cols
        target.setdefault(r['task_no'], r['task_name'])
        g = r.get('group') or ''
        grp.setdefault(r['task_no'], g)
        if g not in order:
            order.append(g)
    rank = {g: i for i, g in enumerate(order)}
    key = lambda k: (rank[grp.get(k, '')], k)
    cols = [{'task_no': k, 'name': cols[k], 'group': grp.get(k, '')} for k in sorted(cols, key=key)]
    side = [{'task_no': k, 'name': side[k], 'group': grp.get(k, '')} for k in sorted(side, key=key)]
    days = []
    for d in range(1, sc.num_days_of(rows) + 1):
        day_rows = sc.rows_of_day(rows, d)
        grid = [r for r in day_rows if not is_side(r)]
        times = sorted({r['start_min'] for r in grid if 0 <= r['start_min'] < sc.DAY})
        cells = {}
        for c in cols:
            mine = [r for r in grid if r['task_no'] == c['task_no']]
            for t in times:
                here = [r for r in mine if r['start_min'] <= t < r['end_min']]
                if not here:
                    cells[c['task_no'], t] = None                       # המשימה לא פעילה בשעה הזו: X
                    continue
                started = [r for r in here if r['start_min'] == t]
                use = started or here
                cells[c['task_no'], t] = {
                    'names': [r['soldier_name'] for r in use if r['soldier_name']],
                    'missing': sum(1 for r in use if not r['personal_id']),
                    'cont': not started,                                # המשך של משמרת שהתחילה קודם
                }
        lists = {}
        for c in side:
            mine = sorted([r for r in day_rows if r['task_no'] == c['task_no']],
                          key=lambda r: (r['start_min'], r['role'] is None, r['role'] or '', r['soldier_name'] or ''))
            several = len({r['start_min'] for r in mine}) > 1
            items = []
            for r in mine:
                when = f"{sc.fmt_clock(r['start_min'], day_start)}–{sc.fmt_clock(r['end_min'], day_start)}" if several else ''
                items.append({'role': r['role'] or '', 'when': when, 'start': sc.fmt_clock(r['start_min'], day_start),
                              'span': span(r['start_min'], r['end_min'], day_start),
                              'name': r['soldier_name'] or '', 'missing': not r['personal_id']})
            lists[c['task_no']] = items
        days.append({'day': d, 'times': times, 'labels': {t: sc.fmt_clock(t, day_start) for t in times},
                     'cells': cells, 'side': lists})
    return {'kind': 'board', 'columns': cols, 'side': side, 'days': days}


def board_header_groups(b) -> list:
    """שורת הכותרת העליונה של הלוח: [(שם, כמה עמודות)], לפי קבוצות המשימות"""
    out = []
    for c in b['columns']:
        g = c.get('group') or 'עמדות'
        if out and out[-1][0] == g:
            out[-1][1] += 1
        else:
            out.append([g, 1])
    if b['side']:
        out.append(['משימות ליום שלם', len(b['side'])])
    return [tuple(x) for x in out]


def board_colors(cols):
    """(רקע כותרת, צבע טקסט בכותרת, רקע תאים) לכל עמודה"""
    out, k = {}, 0
    for c in cols:
        hit = next((v[1:] for v in _NAMED if v[0] in c['name']), None)
        if hit is None:
            hit = _CYCLE[k % len(_CYCLE)]
            k += 1
        out[c['task_no']] = hit
    return out


def board_html(b) -> str:
    """הלוח כטבלת HTML. כל הימים בטבלה אחת, כמו בשבצ"ק שנכתב ביד."""
    if not b['columns'] and not b['side']:
        return ''
    e = lambda x: str(x).replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
    colr = board_colors(b['columns'])
    bd = 'border:1px solid #c8cfc6;'
    th = f'{bd}padding:6px 8px;font-weight:700;text-align:center;white-space:nowrap;'
    td = f'{bd}padding:4px 8px;text-align:center;white-space:nowrap;font-size:14px;'
    h = ['<div style="overflow-x:auto;direction:rtl"><table style="border-collapse:collapse;'
         'font-family:Heebo,Arial,sans-serif;direction:rtl;margin:4px 0 8px">', '<thead>']
    groups = board_header_groups(b)
    if len(groups) > 1:
        h.append(f'<tr><th colspan="2" style="{th}background:#1c3557;color:#fff"></th>')
        for i, (g, n) in enumerate(groups):
            sep = 'border-right:3px solid #ffffff;' if i else ''
            h.append(f'<th colspan="{n}" style="{th}{sep}background:#1c3557;color:#fff;font-size:17px">{e(g)}</th>')
        h.append('</tr>')
    h.append(f'<tr><th style="{th}background:#9fb7d1">יום</th><th style="{th}background:#9fb7d1">שעה</th>')
    for c in b['columns']:
        bg, fg, _ = colr[c['task_no']]
        h.append(f'<th style="{th}background:{bg};color:{fg}">{e(c["name"])}</th>')
    for c in b['side']:
        h.append(f'<th style="{th}background:{_SIDE[0]};color:{_SIDE[1]}">{e(c["name"])}</th>')
    h.append('</tr></thead><tbody>')
    for d in b['days']:
        times = d['times'] or [None]
        n = len(times)
        for i, t in enumerate(times):
            top = 'border-top:3px solid #1c3557;' if i == 0 else ''
            h.append('<tr>')
            if i == 0:
                lab = (b.get('day_labels') or {}).get(d['day'], f'יום {d["day"]}')
                h.append(f'<td rowspan="{n}" style="{td}{top}background:#f2f5f2;font-weight:800;font-size:16px">{e(lab)}</td>')
            h.append(f'<td style="{td}{top}background:#e8eef5;font-weight:600">{d["labels"].get(t, "") if t is not None else ""}</td>')
            for c in b['columns']:
                cell = d['cells'].get((c['task_no'], t)) if t is not None else None
                _, _, light = colr[c['task_no']]
                if cell is None:
                    h.append(f'<td style="{td}{top}background:#e6e6e6;color:#8a8a8a">X</td>')
                    continue
                txt = '<br>'.join(e(x) for x in cell['names'])
                style = 'color:#6b6b6b;font-style:italic;' if cell['cont'] else ''
                if cell['missing']:
                    txt += ('<br>' if txt else '') + (f'<b style="color:#a4161a">למילוי'
                                                      f'{" ×" + str(cell["missing"]) if cell["missing"] > 1 else ""}</b>')
                    light, style = '#f8d7da', 'outline:2px dashed #a4161a;outline-offset:-3px;'
                h.append(f'<td style="{td}{top}background:{light};{style}">{txt}</td>')
            if i == 0:
                for c in b['side']:
                    items = d['side'].get(c['task_no'], [])
                    parts = []
                    spans = {it['span'] for it in items}
                    if len(spans) == 1:
                        parts.append(f'<div style="color:#5d6e5a;font-size:12px;margin-bottom:4px">{e(spans.pop())}</div>')
                    for it in items:
                        when = f'<span style="color:#5d6e5a;font-size:12px">{e(it["when"])} </span>' if it['when'] else ''
                        role = short_role(it['role'])
                        if it['missing']:
                            parts.append(f'<div style="margin:2px 0;background:#f8d7da;color:#a4161a;font-weight:800;'
                                         f'border-radius:3px;padding:1px 6px">{when}{e(role) + ": " if role else ""}למילוי</div>')
                        elif role:
                            parts.append(f'<div style="margin:2px 0">{when}<b>{e(it["name"])}</b> '
                                         f'<span style="color:#5d6e5a;font-size:12px">({e(role)})</span></div>')
                        else:
                            parts.append(f'<div style="margin:2px 0">{when}{e(it["name"])}</div>')
                    h.append(f'<td rowspan="{n}" style="{td}{top}vertical-align:middle;background:#ffffff;min-width:120px">'
                             f'{"".join(parts) or "—"}</td>')
            h.append('</tr>')
    h.append('</tbody></table></div>')
    return ''.join(h)


def _comment(ws, r, c, reasons):
    txt = 'משבצת ריקה: לא נמצא חייל שעומד בכל התנאים.'
    if reasons:
        txt += '\n' + '\n'.join(dict.fromkeys(reasons))
    txt += '\nממלאים לפי שיקול דעת המפקד.'
    ws.write_comment(r, c, txt, {'x_scale': 2.2, 'y_scale': 1.6, 'font_name': 'Arial'})


def write_board_sheet(wb, ws, b):
    """הלוח כגיליון Excel מעוצב: כותרות צבעוניות, יום ממוזג, X לעמדה לא פעילה, ורשימות בצד.
    משבצת שלא אוישה נשארת ריקה, צבועה באדום, ועם הערה שמסבירה למה (עומדים עליה עם העכבר)."""
    reasons = b.get('reasons') or {}
    ws.right_to_left()
    F = lambda **k: wb.add_format({'border': 1, 'align': 'center', 'valign': 'vcenter', 'font_name': 'Arial', **k})
    colr = board_colors(b['columns'])
    nc, ns = len(b['columns']), len(b['side'])
    title = F(bold=True, font_size=14, fg_color='#1c3557', font_color='#ffffff')
    ws.merge_range(0, 0, 0, 1, '', title)
    col = 2
    for g, n in board_header_groups(b):
        if n > 1:
            ws.merge_range(0, col, 0, col + n - 1, g, title)
        else:
            ws.write(0, col, g, title)
        col += n
    head = F(bold=True, fg_color='#9fb7d1')
    ws.write(1, 0, 'יום', head)
    ws.write(1, 1, 'שעה', head)
    for j, c in enumerate(b['columns']):
        bg, fg, _ = colr[c['task_no']]
        ws.write(1, 2 + j, '\u200f' + c['name'] + '\u200f', F(bold=True, fg_color=bg, font_color=fg))
    for j, c in enumerate(b['side']):
        ws.write(1, 2 + nc + j, '\u200f' + c['name'] + '\u200f', F(bold=True, fg_color=_SIDE[0], font_color=_SIDE[1]))
    xfmt = F(fg_color='#e6e6e6', font_color='#8a8a8a')
    tfmt = F(bold=True, fg_color='#e8eef5')
    dfmt = F(bold=True, font_size=12, fg_color='#f2f5f2', text_wrap=True)
    sfmt = F(text_wrap=True, fg_color='#ffffff')
    cell_fmt = {k: F(fg_color=v[2], text_wrap=True) for k, v in colr.items()}
    cont_fmt = {k: F(fg_color=v[2], text_wrap=True, italic=True, font_color='#6b6b6b') for k, v in colr.items()}
    miss_fmt = {k: F(fg_color='#f8d7da', text_wrap=True, bold=True, font_color='#a4161a') for k in colr}
    smiss = F(text_wrap=True, fg_color='#f8d7da', font_color='#a4161a', bold=True)
    rich_f = {'ok': wb.add_format({'font_name': 'Arial', 'font_size': 11}),
              'head': wb.add_format({'font_name': 'Arial', 'font_size': 9, 'font_color': '#5d6e5a'}),
              'miss': wb.add_format({'font_name': 'Arial', 'font_size': 11, 'bold': True, 'font_color': '#c00000'})}
    r = 2
    for d in b['days']:
        times = d['times'] or [None]
        n = len(times)
        label = (b.get('day_labels') or {}).get(d['day'], f'יום {d["day"]}')
        if n > 1:
            ws.merge_range(r, 0, r + n - 1, 0, label, dfmt)
        else:
            ws.write(r, 0, label, dfmt)
        for i, t in enumerate(times):
            ws.write(r + i, 1, d['labels'].get(t, '') if t is not None else '', tfmt)
            for j, c in enumerate(b['columns']):
                cell = d['cells'].get((c['task_no'], t)) if t is not None else None
                if cell is None:
                    ws.write(r + i, 2 + j, 'X', xfmt)
                    continue
                txt = '\n'.join(cell['names'])
                if cell['missing'] and txt:
                    txt += '\n' + '\n'.join(['____'] * cell['missing'])     # מקום לכתוב שם
                fmt = miss_fmt if cell['missing'] else (cont_fmt if cell['cont'] else cell_fmt)
                ws.write(r + i, 2 + j, txt, fmt[c['task_no']])
                if cell['missing'] and not cell['cont']:
                    _comment(ws, r + i, 2 + j, reasons.get((d['day'], c['name'], d['labels'].get(t, ''))))
        for j, c in enumerate(b['side']):
            items = d['side'].get(c['task_no'], [])
            parts, miss = [], []                    # [(טקסט, האם ריק)]
            spans = {it['span'] for it in items}
            if len(spans) == 1:
                parts.append(('\u200f' + spans.pop(), 'head'))
            for it in items:
                role = short_role(it['role'])
                pre = (it['when'] + ' ') if it['when'] else ''
                if it['missing']:
                    parts.append((f'{pre}{role + ": " if role else ""}________', 'miss'))
                    miss += reasons.get((d['day'], c['name'], it.get('start', '')), [])
                else:
                    parts.append((f'{pre}{it["name"]}{f" ({role})" if role else ""}', 'ok'))
            col = 2 + nc + j
            if n > 1:
                ws.merge_range(r, col, r + n - 1, col, '', sfmt)
            if not parts:
                ws.write(r, col, '—', sfmt)
            elif len(parts) == 1:
                ws.write(r, col, '\u200f' + parts[0][0], smiss if parts[0][1] == 'miss' else sfmt)
            else:
                rich = []
                for k, (txt, kind) in enumerate(parts):
                    rich += [rich_f[kind], '\u200f' + txt + ('\n' if k < len(parts) - 1 else '')]
                ws.write_rich_string(r, col, *rich, sfmt)
            if miss or any(kind == 'miss' for _, kind in parts):
                _comment(ws, r, col, miss)
        r += n
    ws.set_column(0, 0, 13)
    ws.set_column(1, 1, 8)
    ws.set_column(2, 1 + nc, 13)
    if ns:
        ws.set_column(2 + nc, 1 + nc + ns, 20)
    ws.freeze_panes(2, 2)
    ws.fit_to_pages(1, 0)
    ws.set_landscape()

def _merged(rows) -> list:
    """משמרת שנמשכת כמה ימים (למשל 48 שעות) מופיעה לחייל כשורה אחת"""
    out = []
    for r in sorted((r for r in rows if r['personal_id']), key=lambda r: (r['soldier_name'], r['start_min'])):
        prev = out[-1] if out else None
        if prev and prev['soldier_name'] == r['soldier_name'] and prev['task_no'] == r['task_no'] \
                and prev['end_min'] == r['start_min'] and r['end_min'] - r['start_min'] >= sc.DAY:
            out[-1] = dict(prev, end_min=r['end_min'])
        else:
            out.append(dict(r))
    return out


def soldier_cards(rows, roster, day_start, labels=None) -> dict:
    """לו"ז אישי: לכל חייל רשימה קצרה של המשמרות שלו, לפי הסדר"""
    multi = sc.num_days_of(rows) > 1
    labels = labels or day_labels(sc.num_days_of(rows))
    mine = {}
    for r in sorted(_merged(rows), key=lambda r: r['start_min']):
        d = sc.row_day(r)
        mine.setdefault(r['soldier_name'], []).append({
            'day': labels.get(d, f'יום {d}'),
            'when': span(r['start_min'], r['end_min'], day_start),
            'what': r['task_name'] + (f" ({short_role(r['role'])})" if r['role'] else '')})
    names = sorted({n for _, n in roster})
    return {'kind': 'cards', 'multi': multi, 'soldiers': [(n, mine.get(n, [])) for n in names]}


def write_cards_sheet(wb, ws, c, per_row: int = 4):
    """כרטיס קטן לכל חייל: השם למעלה, ומתחתיו מתי ומה. החיילים לפי א"ב מלמעלה למטה בכל עמודה,
    כך שמוצאים את עצמך כמו בספר טלפונים. בשבצ"ק של כמה ימים יש עמודת יום."""
    ws.right_to_left()
    F = lambda **k: wb.add_format({'font_name': 'Arial', 'valign': 'vcenter', 'border': 1, **k})
    name_f = F(bold=True, font_size=13, fg_color='#1c3557', font_color='#ffffff', align='center')
    head_f = F(bold=True, font_size=10, fg_color='#e8eef5', font_color='#1c3557', align='center')
    day_f = F(bold=True, align='center', fg_color='#f2f5f2', font_size=10, text_wrap=True)
    when_f = F(bold=True, align='center', font_size=11)
    what_f = F(align='right', font_size=11, text_wrap=True)
    none_f = F(italic=True, align='center', font_color='#8a8a8a')
    width = 3 if c['multi'] else 2                     # עמודות בכרטיס (בלי הרווח)
    cards = c['soldiers']
    per_col = -(-len(cards) // per_row) if cards else 0
    for k in range(per_row):
        col = k * (width + 1)
        r = 0
        for name, items in cards[k * per_col:(k + 1) * per_col]:
            ws.merge_range(r, col, r, col + width - 1, name, name_f)
            heads = (['יום'] if c['multi'] else []) + ['מתי', 'מה']
            for i, h_ in enumerate(heads):
                ws.write(r + 1, col + i, h_, head_f)
            r += 2
            if not items:
                ws.merge_range(r, col, r, col + width - 1, 'אין משמרות', none_f)
                r += 1
            i = 0
            while i < len(items):
                j = i
                while j < len(items) and items[j]['day'] == items[i]['day']:
                    j += 1
                if c['multi']:
                    if j - i > 1:
                        ws.merge_range(r, col, r + (j - i) - 1, col, items[i]['day'], day_f)
                    else:
                        ws.write(r, col, items[i]['day'], day_f)
                for it in items[i:j]:
                    ws.write(r, col + width - 2, it['when'], when_f)
                    ws.write(r, col + width - 1, '\u200f' + it['what'] + '\u200f', what_f)
                    r += 1
                i = j
            r += 1
        if c['multi']:
            ws.set_column(col, col, 11)
        ws.set_column(col + width - 2, col + width - 2, 15)
        ws.set_column(col + width - 1, col + width - 1, 19)
        ws.set_column(col + width, col + width, 2)
    ws.set_landscape()
    ws.fit_to_pages(1, 0)


# ══════════════════════════════════════════════════════════════════
# תרשימים
# ══════════════════════════════════════════════════════════════════
def _plot_layout(fig, height):
    fig.update_layout(
        height=height, plot_bgcolor='white', paper_bgcolor='rgba(0,0,0,0)',
        font=dict(family='Heebo', size=13, color='#2b2b28'),
        margin=dict(t=40, b=40, l=20, r=20),
        legend=dict(orientation='h', yanchor='bottom', y=1.02, xanchor='right', x=1, title_text=''),
        hoverlabel=dict(font_family='Heebo', align='right'))
    fig.update_xaxes(gridcolor='#ecece8', linecolor='#d9d9d4', zeroline=False)
    fig.update_yaxes(gridcolor='#ecece8', linecolor='#d9d9d4', zeroline=False)
    return fig


def timeline_chart(rows, roster, day_start):
    """ציר זמן: שורה לכל חייל, מקטע לכל משמרת. כוננות מוצגת כפס שקוף ברקע."""
    base = datetime.datetime(2000, 1, 1) + datetime.timedelta(minutes=day_start)
    seen, label = {}, {}
    for sid, name in roster:
        seen[name] = seen.get(name, 0) + 1
    for sid, name in roster:
        label[str(sid)] = f'{name} ({sid})' if seen[name] > 1 else name
    short_label = '⚠️ חוסר כוח אדם'

    recs = []
    for r in rows:
        who = label.get(str(r['personal_id']), r['soldier_name']) if r['personal_id'] else short_label
        recs.append({
            'חייל': who,
            'משימה': r['task_name'] if r['personal_id'] else 'חוסר',
            'התחלה': base + datetime.timedelta(minutes=r['start_min']),
            'סיום': base + datetime.timedelta(minutes=r['end_min']),
            'שעות': f"{sc.fmt_clock(r['start_min'], day_start)}–{sc.fmt_clock(r['end_min'], day_start)}",
            'פירוט': r['task_name'] + (f" · {r['role']}" if r['role'] else ''),
        })
    df = pd.DataFrame(recs)
    if df.empty:
        return None

    tasks_order, shared_names = [], set()
    for r in sorted(rows, key=lambda x: (not x['shared'], x['task_no'])):
        if r['task_name'] not in tasks_order:
            tasks_order.append(r['task_name'])
        if r['shared']:
            shared_names.add(r['task_name'])
    by_number = sorted({(r['task_no'], r['task_name']) for r in rows})
    colors = {name: (TASK_COLORS[i] if i < len(TASK_COLORS) else OTHER_COLOR)
              for i, (_, name) in enumerate(by_number)}
    colors['חוסר'] = SHORT_COLOR

    y_order = [label[str(sid)] for sid, _ in roster]
    if (df['חייל'] == short_label).any():
        y_order.append(short_label)

    fig = px.timeline(
        df, x_start='התחלה', x_end='סיום', y='חייל', color='משימה',
        color_discrete_map=colors,
        category_orders={'חייל': y_order, 'משימה': tasks_order + ['חוסר']},
        custom_data=['פירוט', 'שעות'])
    for tr in fig.data:
        tr.hovertemplate = '<b>%{y}</b><br>%{customdata[0]}<br>%{customdata[1]}<extra></extra>'
        tr.marker.line = dict(color='white', width=2)
        if tr.name in shared_names:
            tr.opacity, tr.width = 0.28, 0.9
        else:
            tr.width = 0.62
    _plot_layout(fig, max(400, 26 * len(y_order) + 150))
    fig.update_layout(barmode='overlay', margin=dict(t=95, l=130),
                      legend=dict(orientation='h', yanchor='bottom', y=1.07, xanchor='left', x=0))
    fig.update_xaxes(tickformat='%H:%M', dtick=2 * 3600 * 1000, side='top', title_text='',
                     range=[base, base + datetime.timedelta(hours=24)])
    fig.update_yaxes(title_text='', categoryorder='array', categoryarray=y_order[::-1],
                     autorange=True, automargin=True, ticksuffix='  ')
    return fig


def load_chart(summary_df):
    df = summary_df.sort_values('עומס משוקלל', ascending=False)
    fig = px.bar(df, x='שם', y='עומס משוקלל', custom_data=['שעות במשימות', 'מתוכן בלילה', 'שעות כוננות'])
    fig.update_traces(
        marker_color=BRAND, width=0.55,
        hovertemplate='<b>%{x}</b><br>עומס משוקלל: %{y}<br>שעות במשימות: %{customdata[0]}'
                      '<br>מתוכן בלילה: %{customdata[1]}<br>כוננות: %{customdata[2]}<extra></extra>')
    avg = df['עומס משוקלל'].mean()
    fig.add_hline(y=avg, line_width=1, line_color='#6b6b66',
                  annotation_text=f'ממוצע {avg:.1f}', annotation_position='top right',
                  annotation_font_color='#4a4a45')
    _plot_layout(fig, 380)
    fig.update_xaxes(title_text='', tickangle=-40)
    fig.update_yaxes(title_text='עומס משוקלל (שעות × עצימות)')
    return fig


def usage_chart(daily):
    df = daily[daily['event'].isin(EVENT_COLORS)]
    if df.empty:
        return None
    fig = px.line(df, x='day', y='n', color='event', markers=True, color_discrete_map=EVENT_COLORS,
                  category_orders={'event': list(EVENT_COLORS)})
    fig.update_traces(line_width=2, marker_size=8,
                      hovertemplate='%{x}<br>%{fullData.name}: %{y}<extra></extra>')
    _plot_layout(fig, 340)
    fig.update_xaxes(title_text='', type='category')
    fig.update_yaxes(title_text='מספר פעולות ביום', rangemode='tozero', tickformat=',d',
                     dtick=1 if df['n'].max() <= 10 else None)
    return fig


# ══════════════════════════════════════════════════════════════════
# כניסה, הרשמה והתחברות שנשמרת אחרי רענון
# ══════════════════════════════════════════════════════════════════
def sign_in(user: dict):
    ss.user = user
    try:
        ss.cookie_job = ('set', db.create_session(user['id']))
    except Exception:
        ss.cookie_job = None
    st.rerun()


def _cookie_token():
    try:
        return st.context.cookies.get(COOKIE)
    except Exception:
        return None


def sign_out():
    try:
        db.delete_session(ss.get('token') or _cookie_token())
    except Exception:
        pass
    for k in ('user', 'view', 'roster', 'runs', 'run_cache', 'token', 'admin_ov'):
        ss[k] = None
    ss.cookie_job = ('clear', '')
    st.rerun()


def flush_cookie_job():
    """כותב או מוחק את עוגיית ההתחברות בדפדפן (פעם אחת, אחרי כניסה או יציאה)"""
    job = ss.get('cookie_job')
    if not job:
        return
    ss.cookie_job = None
    kind, token = job
    if kind == 'set':
        ss.token = token
        age = db.SESSION_DAYS * 86400
        run_js(f"document.cookie='{COOKIE}={token}; path=/; max-age={age}; SameSite=Lax'"
               "+(location.protocol==='https:'?'; Secure':'');")
    else:
        run_js(f"document.cookie='{COOKIE}=; path=/; max-age=0; SameSite=Lax';")


if ss.user is None and not ss.get('cookie_checked'):
    ss.cookie_checked = True
    _tok = _cookie_token()
    if _tok:
        try:
            _u = db.user_from_session(_tok)
        except Exception:
            _u = None
        if _u:
            ss.user, ss.token = _u, _tok


def auth_screen():
    st.markdown("""
    <div class="app-header">
      <h1>🪖 שבצ"ק — מערכת שיבוץ כוחות חכמה</h1>
      <p>בונה שבצ"ק ליום אחד או לשבוע שלם: כל עמדה מאוישת, מנוחה רצופה לחיילים, וחלוקת עומס הוגנת</p>
    </div>""", unsafe_allow_html=True)
    _, mid, _ = st.columns([1, 1.4, 1])
    with mid:
        t_in, t_new = st.tabs(["כניסה", "הרשמה"])
        with t_in:
            with st.form('login'):
                u = st.text_input('שם משתמש')
                p = st.text_input('סיסמה', type='password')
                if st.form_submit_button('כניסה', **FULL):
                    user = db.authenticate(u, p)
                    if user:
                        sign_in(user)
                    st.error('שם משתמש או סיסמה שגויים.')
        with t_new:
            with st.form('register'):
                u = st.text_input('שם משתמש (3 תווים לפחות)')
                unit = st.text_input('שם היחידה / המסגרת')
                p = st.text_input('סיסמה (6 תווים לפחות)', type='password')
                p2 = st.text_input('אימות סיסמה', type='password')
                if st.form_submit_button('יצירת חשבון', **FULL):
                    if p != p2:
                        st.error('הסיסמאות אינן זהות.')
                    else:
                        user, err = db.create_user(u, p, unit)
                        if err:
                            st.error(err)
                        else:
                            sign_in(user)
        box('info', 'הנתונים שתזינו נשמרים בחשבון שלכם בלבד. '
                    'מומלץ לעבוד עם שמות ומספרים שאינם מזהים חיילים אמיתיים.')
    flush_cookie_job()


if ss.user is None:
    auth_screen()
    st.stop()

USER = ss.user


# ── נתונים שמורים: נשמרים גם בזיכרון הגלישה, כדי לא לפנות לבסיס הנתונים בכל לחיצה ──
def get_roster():
    if ss.get('roster') is None:
        ss.roster = db.load_roster(USER['id'])
    return ss.roster


def set_roster(s_rows, t_rows, event: str, details: str = ''):
    db.save_roster(USER['id'], s_rows, t_rows)
    db.log_event(USER['id'], event, details)
    ss.roster = None


def get_runs():
    if ss.get('runs') is None:
        ss.runs = db.list_runs(USER['id'])
    return ss.runs


def get_run(run_id: int):
    cache = ss.get('run_cache') or {}
    if run_id not in cache:
        cache[run_id] = db.load_run(run_id, USER['id'])
        ss.run_cache = cache
    return cache[run_id]


# ══════════════════════════════════════════════════════════════════
# הרצת שיבוץ
# ══════════════════════════════════════════════════════════════════
def run_schedule(s_rows, t_rows, d_rows, cfg: sc.Config, days: int = 1, progress=None, start_date=None):
    soldiers, tasks, directives, warns = sc.build_objects(s_rows, t_rows, d_rows)
    res = sc.solve_multi(soldiers, tasks, cfg, directives, days=days, progress=progress)
    m = res['metrics']
    rows = res['rows']
    roster = [(s.sid, s.name) for s in soldiers]
    compare = sc.comparison_table(res['baseline_metrics'], m, len(soldiers))
    stamp = now_il().strftime('%d/%m/%Y %H:%M')
    label = f'שיבוץ {stamp}' if days == 1 else f'שיבוץ ל-{days} ימים {stamp}'
    run_id = db.save_run(USER['id'], label, cfg.day_start, res['engine'], len(tasks), m,
                         res['seconds'], roster, compare.to_dict('records'), rows,
                         extra={'num_days': days, 'absent': res['absent'],
                                'start_date': start_date.isoformat() if start_date else ''})
    db.log_event(USER['id'], 'run',
                 f"{len(soldiers)} חיילים, {len(tasks)} משימות, {days} ימים, כיסוי {m['coverage_pct']:.0f}%")
    ss.runs = None
    return {
        'run_id': run_id, 'label': label, 'rows': rows, 'roster': roster,
        'num_days': days, 'absent': res['absent'], 'start_date': start_date,
        'day_start': cfg.day_start, 'sleep_target': cfg.sleep_target,
        'num_tasks': len(tasks), 'engine': res['engine'], 'seconds': res['seconds'],
        'warnings': warns + res['warnings'],
        'stages': [{k: v for k, v in s.items() if not k.startswith('_')} for s in res['stages']],
        'compare': compare,
        'summary': sc.summary_table(m),
        'violations': sc.violations_table_multi(res['day_metrics'], cfg),
        'shortages': pd.DataFrame(res['shortage_reasons']),
        'hard': m['hard_violations'],
        'm': {k: m[k] for k in ('short_minutes', 'coverage_pct', 'full_rest', 'full_night_rest',
                                'load_gap', 'hours_gap', 'slots_total', 'short_slots', 'soldier_days')},
        'n_rest_viol': len(m['rest_violations']),
    }


def reason_map(shortages) -> dict:
    """(יום, משימה, שעת התחלה) → הסיבות שבגללן המשבצת ריקה"""
    out = {}
    if shortages is None or len(shortages) == 0:
        return out
    for r in pd.DataFrame(shortages).to_dict('records'):
        role = r.get('הסמכה')
        txt = ('' if role in (None, '—', '') else f'{role}: ') + str(r.get('סיבה', ''))
        out.setdefault((int(r.get('יום', 1) or 1), str(r['משימה']), str(r['התחלה'])), []).append(txt)
    return out


def _ltr(t: str) -> str:
    """'08:00–12:00' נשאר בסדר הנכון גם בטבלה מימין לשמאל"""
    return t if t.startswith('\u200f') else '\u2066' + t + '\u2069'


def soldier_table(rows, day_start, labels=None) -> pd.DataFrame:
    """שורה לכל משמרת של כל חייל: מתי, איפה, ועם מי. זה מה שהחייל צריך לדעת."""
    multi = sc.num_days_of(rows) > 1
    labels = labels or day_labels(sc.num_days_of(rows))
    mates = {}
    for r in rows:
        if r['personal_id']:
            mates.setdefault((r['task_no'], r['start_min']), []).append(r['soldier_name'])
    out = []
    for r in _merged(rows):
        others = [n for n in mates.get((r['task_no'], r['start_min']), []) if n != r['soldier_name']]
        out.append({'חייל': r['soldier_name'], **({'יום': labels.get(sc.row_day(r))} if multi else {}),
                    'שעות': _ltr(span(r['start_min'], r['end_min'], day_start)),
                    'משימה': r['task_name'], 'תפקיד': short_role(r['role']),
                    'עם מי': ', '.join(others)})
    return pd.DataFrame(out, columns=['חייל'] + (['יום'] if multi else []) + ['שעות', 'משימה', 'תפקיד', 'עם מי'])


def empty_table(rows, day_start) -> pd.DataFrame:
    """המשבצות הריקות, מתוך השורות עצמן (גם לשיבוץ ישן מההיסטוריה)"""
    multi = sc.num_days_of(rows) > 1
    out = [{**({'יום': sc.row_day(r)} if multi else {}), 'משימה': r['task_name'],
            'שעות': f"{sc.fmt_clock(r['start_min'], day_start)}–{sc.fmt_clock(r['end_min'], day_start)}",
            'הסמכה': r['role'] or '—'} for r in rows if not r['personal_id']]
    return pd.DataFrame(out)


def render_schedule(rows, roster, day_start, key: str, summary=None, shortages=None, absent=None, start_date=None):
    """השבצ"ק: לוח למפקד, תצוגה לכל חייל, והורדה. משמש גם את מסך התוצאה וגם את ההיסטוריה."""
    labels = day_labels(sc.num_days_of(rows), start_date)
    board = make_board(rows, day_start)
    board['reasons'] = reason_map(shortages)
    board['day_labels'] = labels
    sold = soldier_table(rows, day_start, labels)
    sheets = {'שבצ"ק': board, 'לו"ז אישי': soldier_cards(rows, roster, day_start, labels)}
    if st.download_button('📥 הורדת השבצ"ק לאקסל', data=to_excel(sheets), type='primary',
                          file_name=f'shavtzak_{key}.xlsx', key=f'dl_{key}', **FULL):
        db.log_event(USER['id'], 'download', key)

    v_cmd, v_sold = st.tabs(['👔  לוח המפקד', '🪖  לכל חייל'])
    with v_cmd:
        st.html(board_html(board))
        st.caption('X = העמדה לא פעילה בשעה הזו. משימות של יום שלם מופיעות בצד. '
                   'משבצת אדומה = לא נמצא חייל מתאים; בקובץ היא נשארת ריקה, עם הערה שמסבירה למה.')
    with v_sold:
        names = sorted({n for _, n in roster})
        who = st.selectbox('בחרו חייל', names, index=None, placeholder='שם החייל', key=f'who_{key}')
        if who:
            mine = sold[sold['חייל'] == who].drop(columns=['חייל', 'תפקיד'])
            if (mine['עם מי'] == '').all():
                mine = mine.drop(columns=['עם מי'])
            if mine.empty:
                box('info', f'ל{who} אין משמרות בשבצ"ק הזה.')
            else:
                small_table(mine)
        else:
            st.caption('בקובץ האקסל יש לשונית "לו"ז אישי": כרטיס קטן לכל חייל, עם מתי ומה.')


def render_result(v):
    m = v['m']
    total, short = m['slots_total'], m['short_slots']
    filled = total - short
    pct = 100 * filled / total if total else 100
    secs = max(1, round(v['seconds']))
    if v['hard']:
        box('error', '🚨 נמצאה הפרה של אילוץ קשיח — אל תשתמשו בשבצ"ק הזה:<br>' + '<br>'.join(v['hard']))
    if short == 0:
        box('info', f'✅ <b>השבצ"ק מלא.</b> כל {total} המשבצות אוישו תוך {secs} שניות, לפי כל מה שהוגדר בקבצים. '
                    f'אפשר להוריד ולשלוח.')
    else:
        box('warn', f'<b>שובצו {pct:.0f}% מהמשבצות ({filled} מתוך {total}), תוך {secs} שניות.</b><br>'
                    f'{short} משבצות נשארו ריקות, כי לא נמצא להן חייל שעומד בכל התנאים שהוגדרו '
                    f'(הסמכה, פטורים, שעות חסימה וזמינות). הן מסומנות באדום בלוח ובקובץ, '
                    f'והמפקד ממלא אותן לפי שיקול דעתו. כל השאר כבר משובץ.')
        if not v['shortages'].empty:
            with st.expander(f'למה {short} משבצות נשארו ריקות'):
                why = v['shortages'].copy()
                if 'יום' in why.columns:
                    labs = day_labels(v.get('num_days', 1), v.get('start_date'))
                    why['יום'] = why['יום'].map(lambda d: labs.get(int(d), d))
                small_table(why.drop(columns=[c for c in ('סיום',) if c in why.columns])
                               .rename(columns={'התחלה': 'שעה', 'חסרים': 'כמה חסרים'}))
    if v['n_rest_viol']:
        st.caption(f'בנוסף, ב-{v["n_rest_viol"]} מקרים חייל מקבל פחות מנוחה ממה שהוגדר, כדי שכל העמדות יאוישו. '
                   f'הפירוט ב"נתוני מנוחה והוגנות" למטה.')
    if v['warnings']:
        with st.expander(f'הערות על הקבצים ({len(v["warnings"])})'):
            for w in v['warnings']:
                st.markdown(f'- {w}')

    render_schedule(v['rows'], v['roster'], v['day_start'], key=f"run{v['run_id']}",
                    summary=v['summary'], shortages=v['shortages'], absent=v.get('absent'),
                    start_date=v.get('start_date'))

    with st.expander('📊 נתוני מנוחה והוגנות, ולפני ואחרי'):
        n = len(v['roster'])
        days = v.get('num_days', 1)
        multi = days > 1
        rest_of = m.get('soldier_days', n) if multi else n
        st.markdown(f"""
        <div class="metric-row">
          <div class="metric-card"><div class="mc-label">משבצות שאוישו</div>
            <div class="mc-value">{pct:.0f}%</div>
            <div class="mc-sub">{filled} מתוך {total} · {n} חיילים{f' · {days} ימים' if multi else ''}</div></div>
          <div class="metric-card"><div class="mc-label">מנוחה רצופה מלאה</div>
            <div class="mc-value">{m['full_rest']}/{rest_of}</div>
            <div class="mc-sub">{'ימי-חייל · ' if multi else ''}{m['full_night_rest']} מהם בלילה</div></div>
          <div class="metric-card"><div class="mc-label">מנוחה קצרה מהנדרש</div>
            <div class="mc-value">{v['n_rest_viol']}</div>
            <div class="mc-sub">מקרים בין משמרות</div></div>
          <div class="metric-card"><div class="mc-label">פער עומס</div>
            <div class="mc-value">{m['load_gap']:.0f}</div>
            <div class="mc-sub">בין העמוס ביותר לפנוי ביותר · {m['hours_gap']:.0f} שעות</div></div>
        </div>""", unsafe_allow_html=True)
        if not v['violations'].empty:
            st.markdown('**מנוחה קצרה מהנדרש**')
            small_table(v['violations'])
        st.markdown('**חלוקת העומס**')
        st.plotly_chart(load_chart(v['summary']), key=f"load{v['run_id']}", **FULL)
        st.markdown('**לפני ואחרי:** "שיבוץ בסיסי" מחקה שיבוץ ידני (לפי סדר הזמן, בכל פעם מי שעבד הכי פחות).')
        small_table(v['compare'])


def read_uploads(tf, sf):
    """קובץ משימות וקובץ חיילים → (חיילים, משימות, הנחיות). כל קובץ יכול להיות גם קובץ אחד עם כל הלשוניות."""
    found = {'s': None, 't': None, 'd': None}
    for f, slot in ((sf, 's'), (tf, 't')):          # קודם הקובץ שהועלה במקום המתאים לו
        if f is None:
            continue
        s_df, t_df, d_df = sc.read_workbook(f)
        if slot == 's' and s_df is None:
            f.seek(0)
            s_df = pd.read_excel(f)                 # לשונית אחת בלי שם מוכר: זה קובץ החיילים
        if slot == 't' and t_df is None:
            f.seek(0)
            t_df = pd.read_excel(f)
        for k, df in (('s', s_df), ('t', t_df), ('d', d_df)):
            if found[k] is None and df is not None:
                found[k] = df
    return found['s'], found['t'], found['d']


def collect_inputs(uploads, saved_s, saved_t):
    """מחזיר (חיילים, משימות, הנחיות), או None אם חסר משהו (ההודעה כבר הוצגה).
    קובץ שהועלה מחליף את מה שנשמר; מה שלא הועלה נלקח מהפעם הקודמת."""
    s_df, t_df, d_df = uploads
    if s_df is not None or t_df is not None:
        old_s, old_t = rows_to_frames(saved_s, saved_t)
        s_df = s_df if s_df is not None else (old_s if saved_s else None)
        t_df = t_df if t_df is not None else (old_t if saved_t else None)
        if s_df is None or t_df is None:
            st.error('חסר ' + ('קובץ חיילים' if s_df is None else 'קובץ משימות') + '. העלו אותו ונסו שוב.')
            return None
        up_s, up_t = frames_to_rows(s_df, t_df)
        set_roster(up_s, up_t, 'upload', f'{len(up_s)} חיילים, {len(up_t)} משימות')
        s_rows, t_rows = get_roster()
    else:
        s_rows, t_rows = saved_s, saved_t
    if not s_rows or not t_rows:
        st.error('העלו קובץ משימות וקובץ חיילים, או נסו קודם עם נתוני הדוגמה.')
        return None
    if d_df is not None:
        ss.dirs = sc.directives_from_excel(d_df)
    elif s_df is not None:
        ss.dirs = []
    return s_rows, t_rows, list(ss.get('dirs') or [])


# ══════════════════════════════════════════════════════════════════
# מסך ראשי
# ══════════════════════════════════════════════════════════════════
head_l, head_r = st.columns([5, 1])
with head_l:
    st.markdown(f"""
    <div class="app-header">
      <h1>🪖 שבצ"ק — מערכת שיבוץ כוחות חכמה</h1>
      <p>שלום {USER['username']}{' · ' + USER['unit_name'] if USER['unit_name'] else ''}</p>
    </div>""", unsafe_allow_html=True)
with head_r:
    st.write('')
    if st.button('יציאה', **FULL):
        sign_out()

tab_names = ['🚀  שבצ"ק חדש', "📂  היסטוריה", "📖  איך ממלאים"]
if USER['is_admin']:
    tab_names.append("🔐  ניהול")
tabs = st.tabs(tab_names)
tab_run, tab_history, tab_guide = tabs[:3]

def render_templates():
    box('info', 'שני קבצים: <b>משימות</b> ו<b>חיילים</b> (או קובץ אחד עם שתי הלשוניות). '
                'חובה רק שם לכל חייל, ושם ו"כמה אנשים" לכל משימה. כל השאר לא חובה.')
    d_s, d_t = demo_rows()
    s_ex, t_ex = rows_to_frames(d_s[:6], d_t)
    st.markdown('**📋 לשונית משימות**')
    st.dataframe(t_ex, hide_index=True, **FULL)
    st.markdown('**👥 לשונית חיילים**')
    st.dataframe(s_ex, hide_index=True, **FULL)
    blank_s = pd.DataFrame(columns=list(S_COLS.values()))
    blank_t = pd.DataFrame(columns=list(T_COLS.values()))
    e1, e2 = st.columns(2)
    with e1:
        st.download_button('⬇️ תבנית ריקה',
                           data=to_excel({'משימות': blank_t, 'חיילים': blank_s}),
                           file_name='shavtzak_template.xlsx', key='tpl_one', **FULL)
    with e2:
        full_s, full_t = rows_to_frames(d_s, d_t)
        st.download_button('⬇️ קובץ דוגמה מלא (24 חיילים, 6 משימות)',
                           data=to_excel({'משימות': full_t, 'חיילים': full_s}),
                           file_name='shavtzak_example.xlsx', key='ex_one', **FULL)
    st.caption('קבצים בפורמט הישן (קובץ חיילים וקובץ משימות נפרדים, עם מספרים כמזהים) ממשיכים לעבוד.')


# ── שיבוץ ───────────────────────────────────────────────────────
with tab_run:
    saved_s, saved_t = get_roster()
    box('info', 'מעלים <b>קובץ משימות</b> ו<b>קובץ חיילים</b>, ולוחצים "יצירת שבצ"ק". '
                'המערכת משבצת כל מה שאפשר. משבצת שאין לה חייל מתאים נשארת ריקה ומסומנת, והמפקד משלים אותה. '
                'תבניות לקבצים בלשונית "איך ממלאים".')
    ver = ss.get('roster_ver', 0)      # משתנה אחרי כל טעינה, כדי שקובץ שכבר נקלט לא ייקלט שוב
    c1, c2 = st.columns(2)
    with c1:
        tf = st.file_uploader('📋 קובץ משימות', type='xlsx', key=f'tf_{ver}')
    with c2:
        sf = st.file_uploader('👥 קובץ חיילים', type='xlsx', key=f'sf_{ver}')
    def load_demo():
        set_roster(*demo_rows(), 'demo')
        ss.dirs = []
        ss.roster_ver = ss.get('roster_ver', 0) + 1

    if saved_s and saved_t:
        st.caption(f'בלי קבצים חדשים, המערכת משתמשת בנתונים מהפעם הקודמת: {len(saved_t)} משימות, '
                   f'{len(saved_s)} חיילים. אפשר להעלות רק את הקובץ שהשתנה.')
    else:
        st.button('אין לכם קבצים עדיין? נסו עם נתוני דוגמה', on_click=load_demo)

    with st.expander('הגדרות (לא חובה)'):
        g0, g1, g2 = st.columns(3)
        with g2:
            start_date = st.date_input('תאריך התחלה', value=now_il().date(), format='DD/MM/YYYY',
                                       help='כדי שבלוח ובלו"ז האישי יופיע היום והתאריך, ולא רק "יום 1"')
        with g0:
            num_days = st.selectbox(
                'לכמה ימים', list(range(1, sc.MAX_DAYS + 1)), index=0,
                format_func=lambda d: 'יום אחד' if d == 1 else ('יומיים' if d == 2 else ('שבוע' if d == 7 else f'{d} ימים')),
                help='המשימות חוזרות בכל יום, והמערכת שומרת על מנוחה והוגנות לאורך כל הימים.')
        with g1:
            day_start = st.selectbox(
                'שעת התחלה', list(range(0, 24 * 60, 30)), index=12,
                format_func=lambda m: f'{m // 60:02d}:{m % 60:02d}',
                help='השבצ"ק מכסה 24 שעות מהשעה הזו. כדאי לבחור את שעת החילוף הקבועה שלכם.')
        st.button('טעינת נתוני דוגמה (24 חיילים, 6 משימות)', on_click=load_demo)

    if ss.get('dirs'):
        st.caption(f'📌 {len(ss.dirs)} הנחיות מפקד מהקובץ האחרון בתוקף.')
    if st.button('⚙️ יצירת שבצ"ק', type='primary', **FULL):
        done = False
        try:
            inputs = collect_inputs(read_uploads(tf, sf), saved_s, saved_t)
            if inputs is not None:
                ss.roster_ver = ss.get('roster_ver', 0) + 1
                cfg = sc.Config(day_start=day_start, sleep_target=7 * 60, sleep_min=4 * 60, time_limit=20.0)
                bar = st.progress(0.0, text='מתחיל...') if num_days > 1 else None
                step = (lambda d, n: bar.progress((d - 1) / n, text=f'משבץ את יום {d} מתוך {n}...')) if bar else None
                with st.spinner('משבץ...'):
                    ss.view = run_schedule(*inputs, cfg, days=num_days, progress=step, start_date=start_date)
                done = True
        except ValueError as e:
            ss.view = None
            box('error', f'❌ {e}')
        except Exception:
            ss.view = None
            box('error', '🚨 שגיאה טכנית:')
            st.code(traceback.format_exc())
        if done:
            st.rerun()      # ציור נקי של התוצאה, כדי שהלשוניות לא יתאפסו בלחיצה הבאה

    if ss.view:
        st.markdown('---')
        render_result(ss.view)

# ── היסטוריה ────────────────────────────────────────────────────
with tab_history:
    st.markdown('### 📂 השיבוצים שלכם')
    hist = get_runs()
    if hist.empty:
        box('warn', 'עדיין אין שיבוצים שמורים. כל שיבוץ שתיצרו נשמר כאן אוטומטית.')
    else:
        small_table(hist[['label', 'num_soldiers', 'num_tasks']].rename(columns={
            'label': 'שבצ"ק', 'num_soldiers': 'חיילים', 'num_tasks': 'משימות'}))
        options = {f"#{r['id']} · {r['label']}": int(r['id']) for _, r in hist.iterrows()}
        chosen = st.selectbox('הצגת שיבוץ', list(options))
        run, rows = get_run(options[chosen])
        if run:
            render_schedule(rows, run['roster'], run['day_start'], key=f"hist{run['id']}",
                            absent=run.get('extra', {}).get('absent'),
                            start_date=run.get('extra', {}).get('start_date'))
        st.markdown('---')
        if st.button('🗑️ מחיקת כל ההיסטוריה שלי'):
            db.delete_runs(USER['id'])
            ss.runs, ss.run_cache, ss.view = None, None, None
            st.rerun()

# ── מדריך ───────────────────────────────────────────────────────
with tab_guide:
    render_templates()
    st.markdown('---')
    st.markdown("""
### איך המערכת מחליטה

המערכת פועלת לפי סדר עדיפות קבוע. שלב מאוחר לעולם לא בא על חשבון שלב שקדם לו.

1. **כיסוי עמדות — מעל הכול.** קודם כול מאיישים כל תקן שאפשר. תקן נשאר ריק רק כשאין שום
   דרך לאייש אותו בלי להפר אילוץ קשיח. כשאין ברירה, מוותרים קודם על המשימות שהקריטיות שלהן נמוכה.
2. **מנוחה.** מנוחה אחרי כל משמרת לפי מה שהוגדר למשימה, ובלוק מנוחה רצוף לכל חייל, עדיף בלילה (22:00–06:00).
3. **הוגנות.** איזון העומס בין החיילים. העומס משוקלל: שעות × עצימות המשימה, ושעת לילה נחשבת 1.5 שעות.

**אילוצים קשיחים (לא מופרים אף פעם):** הסמכה נדרשת · פטורים, חסימות אישיות ותפקידים חסומים ·
חייל לא נמצא בשתי משימות באותו זמן, אלא אם מותר להן לחפוף · חייל לא תופס שני תקנים באותה משמרת ·
משימה "מאותו צוות" מקבלת חיילים מצוות אחד · הנחיות מפקד.

### מה ממלאים

שני קבצים: **משימות** ו**חיילים**. אפשר גם קובץ אחד עם שתי הלשוניות.
**חובה רק שלושה דברים:** שם לכל חייל, ושם ו"כמה אנשים" לכל משימה. כל שאר העמודות לא חובה, ותא ריק מקבל
ברירת מחדל סבירה. מזהים חיילים ומשימות **לפי השם**, ולכן כדאי שלכל אחד יהיה שם אחר.

### לשונית חיילים

| עמודה | הסבר | דוגמה |
|---|---|---|
| שם מלא | **חובה.** משמש גם כמזהה | נועם לוי |
| הסמכות | תפקידים והסמכות, בפסיק | נהג, חובש |
| צוות | לא חובה. למשימות שבהן משבצים רק אנשים מאותו צוות | צוות א |
| פטורים | שמות משימות או קבוצות שהחייל פטור מהן | מטבח, עמדות |
| שעות חסימה | מתי החייל לא זמין, בכל יום | 08:30-12:00 |
| ימי היעדרות | באילו ימים של השבצ"ק החייל לא נמצא (מספר יום, לא תאריך) | 3-4 |
| מספר אישי | לא חובה | 7001 |

### לשונית משימות

| עמודה | הסבר | דוגמה |
|---|---|---|
| שם המשימה | **חובה.** משמש גם כמזהה | ש"ג |
| כמה אנשים | **חובה.** כמה חיילים בכל משמרת | 2 |
| משך משמרת (שעות) | ריק = משמרת אחת לכל שעות הפעילות (למשל כוננות של יום שלם) | 4 |
| שעות פעילות | ריק = כל היממה | 06:00-20:00 |
| הסמכה נדרשת | הסמכה לכל תקן, בפסיק. `א / ב` = מספיקה אחת מהן | מפקד, נהג סוואנה / נהג טיגריס |
| קבוצה | לא חובה. מקבץ משימות דומות, ומופיע ככותרת בלוח | עמדות |
| יכולה לחפוף עם | `הכל`, או שמות משימות/קבוצות. ריק = לא חופפת עם שום דבר | עמדות |
| מאותו צוות | V = כל המשובצים במשמרת מאותו צוות | V |
| מנוחה אחרי משמרת (שעות) | לא חובה. מנוחה נדרשת אחרי משמרת | 8 |
| עצימות (1-10) | לא חובה. כמה המשימה קשה; משפיע על ההוגנות | 7 |
| קריטיות (1-10) | לא חובה. כשיש חוסר, משימה קריטית מאוישת קודם | 9 |
| תפקידים חסומים | לא חובה. מי לא משובץ למשימה | מפקד |

**חפיפה:** משימה שכתוב בה "יכולה לחפוף עם" היא משימה מסוג כוננות. מי שמשובץ אליה יכול באותו זמן לעשות את
המשימות שכתובות שם, והיא לא נחשבת הפרעה למנוחה. למשל כוננות עם `עמדות`: חייל בכוננות יכול גם לשמור בעמדה,
אבל לא לצאת לסיור.

### איך כותבים שעות

| כותבים | המשמעות |
|---|---|
| `8-20` | מ-08:00 עד 20:00 (12 שעות; שעת הסיום אינה כלולה) |
| `08:30-16:00` | בדיוק מ-08:30 עד 16:00 |
| `22-6` | מ-22:00 עד 06:00 למחרת (חוצה חצות) |
| `8-12, 16-20` | שני חלונות נפרדים |
| `all` או תא ריק | במשימה: כל היממה. בחסימת חייל: תא ריק = אין חסימה |

### שבצ"ק של כמה ימים

בלשונית "שיבוץ" בוחרים את משך השבצ"ק: מיום אחד ועד שבוע. המשימות חוזרות על עצמן בכל יום, והמערכת זוכרת מיום
ליום מי עבד כמה ומתי סיים, כדי לשמור על מנוחה והוגנות לאורך כל התקופה.

בעמודה **ימי היעדרות** כותבים מספר יום בשבצ"ק (היום הראשון הוא 1):

| כותבים | המשמעות |
|---|---|
| `3` | לא נמצא ביום 3 כולו |
| `3-5` | לא נמצא בימים 3 עד 5 |
| `2(8-12)` | ביום 2 בלבד לא זמין מ-08:00 עד 12:00 |
| `1, 4(14-18), 6-7` | אפשר לשלב, עם פסיק בין הפריטים |

### הנחיות מפקד (לא חובה)

לשונית שלישית בשם **הנחיות**, עם העמודות: **חייל · משימה · סוג · שעות**. כותבים את שם החייל ואת שם המשימה.
בעמודה "סוג" כותבים `חובה` (החייל חייב לקבל משמרת במשימה) או `אסור` (החייל לא ישובץ אליה).
העמודה "שעות" מצמצמת את ההנחיה לחלון זמן, למשל `22-2`.
""")

# ── תבניות ──────────────────────────────────────────────────────
# ── ניהול (למנהל המערכת בלבד) ───────────────────────────────────
if USER['is_admin']:
    with tabs[3]:
        st.markdown('### 🔐 נתוני שימוש במערכת')
        st.caption('המסך הזה מוצג רק למנהל המערכת. משתמשים רגילים רואים רק את הנתונים של עצמם.')
        if db.status()['backend'] == 'postgres':
            box('info', '✅ הנתונים נשמרים בבסיס נתונים חיצוני, ונשארים גם כשהאתר מאותחל.')
        else:
            box('warn', '⚠️ הנתונים נשמרים כרגע בקובץ מקומי על השרת. באתר החי הקובץ נמחק בכל אתחול ובכל '
                        'עדכון קוד. כדי שהנתונים יישמרו, הוסיפו ב-Secrets את השורה DATABASE_URL.')
        if ss.get('admin_ov') is None or st.button('🔄 רענון הנתונים'):
            ss.admin_ov = db.admin_overview(days=30)
        ov = ss.admin_ov
        t = ov['totals']
        st.markdown(f"""
        <div class="metric-row">
          <div class="metric-card"><div class="mc-label">משתמשים רשומים</div>
            <div class="mc-value">{t['users']}</div><div class="mc-sub">מאז ההשקה</div></div>
          <div class="metric-card"><div class="mc-label">פעילים בשבוע האחרון</div>
            <div class="mc-value">{t['active_week']}</div><div class="mc-sub">משתמשים שונים</div></div>
          <div class="metric-card"><div class="mc-label">כניסות למערכת</div>
            <div class="mc-value">{t['logins']}</div><div class="mc-sub">סה"כ</div></div>
          <div class="metric-card"><div class="mc-label">שיבוצים שנוצרו</div>
            <div class="mc-value">{t['runs']}</div>
            <div class="mc-sub">כיסוי ממוצע {t['avg_coverage']:.0f}% · {t['avg_seconds']:.0f} שנ׳ לחישוב</div></div>
        </div>""", unsafe_allow_html=True)

        st.markdown('#### פעילות יומית ב-30 הימים האחרונים')
        fig = usage_chart(ov['daily'])
        if fig is None:
            box('warn', 'עדיין אין פעילות של משתמשים.')
        else:
            st.plotly_chart(fig, key='usage', **FULL)
            with st.expander('הנתונים כטבלה'):
                st.dataframe(ov['daily'].rename(columns={'day': 'תאריך', 'event': 'פעולה', 'n': 'כמות',
                                                         'users': 'משתמשים שונים'})
                             [['תאריך', 'פעולה', 'כמות', 'משתמשים שונים']], hide_index=True, **FULL)

        st.markdown('#### משתמשים')
        st.dataframe(ov['users'], hide_index=True, **FULL)
        st.markdown('#### 100 הפעולות האחרונות')
        st.dataframe(ov['recent'], hide_index=True, **FULL)
        st.download_button('📥 הורדת נתוני השימוש (Excel)',
                           data=to_excel({'משתמשים': ov['users'], 'פעילות יומית': ov['daily'],
                                          'פעולות אחרונות': ov['recent']}),
                           file_name='usage_report.xlsx', key='usage_dl')

# עוגיית ההתחברות נכתבת בסוף הדף, כדי שלא תזיז רכיבים אחרים (הזזה מאפסת את הלשונית הפתוחה)
flush_cookie_job()
