# app.py  -- Advanced Expense Tracker (Streamlit)
import streamlit as st
import sqlite3
from sqlite3 import Connection
import pandas as pd
from datetime import datetime, date
import matplotlib.pyplot as plt
import io
import os
from typing import List, Optional

DB_FILENAME = "expenses.db"
PAYMENT_OPTIONS = ["Cash", "UPI", "Card", "Other"]

# ---------------------- Database helpers ----------------------

def get_connection(db_file: str = DB_FILENAME) -> Connection:
    conn = sqlite3.connect(db_file, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    return conn

def init_db(conn: Connection):
    cur = conn.cursor()
    cur.execute('''
        CREATE TABLE IF NOT EXISTS categories (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT UNIQUE NOT NULL,
            monthly_budget REAL DEFAULT NULL
        )
    ''')
    cur.execute('''
        CREATE TABLE IF NOT EXISTS expenses (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            date TEXT NOT NULL,
            amount REAL NOT NULL,
            category_id INTEGER,
            payment_method TEXT,
            note TEXT,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (category_id) REFERENCES categories(id)
        )
    ''')
    cur.execute('SELECT COUNT(*) as c FROM categories')
    if cur.fetchone()['c'] == 0:
        default_cats = ['Food', 'Transport', 'Rent', 'Utilities', 'Entertainment', 'Shopping', 'Other']
        cur.executemany('INSERT INTO categories (name) VALUES (?)', [(c,) for c in default_cats])
    conn.commit()

def add_category(conn: Connection, name: str, monthly_budget: Optional[float]=None) -> bool:
    try:
        cur = conn.cursor()
        cur.execute('INSERT INTO categories (name, monthly_budget) VALUES (?, ?)', (name.strip(), monthly_budget))
        conn.commit()
        return True
    except sqlite3.IntegrityError:
        return False

def update_category_budget(conn: Connection, cat_id: int, budget: Optional[float]):
    cur = conn.cursor()
    cur.execute('UPDATE categories SET monthly_budget=? WHERE id=?', (budget, cat_id))
    conn.commit()

def get_categories(conn: Connection) -> List[sqlite3.Row]:
    cur = conn.cursor()
    cur.execute('SELECT id, name, monthly_budget FROM categories ORDER BY name')
    return cur.fetchall()

def add_expense(conn: Connection, date_str: str, amount: float, category_id: Optional[int], payment_method: str, note: str):
    cur = conn.cursor()
    cur.execute(
        'INSERT INTO expenses (date, amount, category_id, payment_method, note) VALUES (?, ?, ?, ?, ?)',
        (date_str, amount, category_id, payment_method, note)
    )
    conn.commit()

def update_expense(conn: Connection, expense_id: int, date_str: str, amount: float, category_id: Optional[int], payment_method: str, note: str):
    cur = conn.cursor()
    cur.execute(
        'UPDATE expenses SET date=?, amount=?, category_id=?, payment_method=?, note=? WHERE id=?',
        (date_str, amount, category_id, payment_method, note, expense_id)
    )
    conn.commit()

def delete_expense(conn: Connection, expense_id: int):
    cur = conn.cursor()
    cur.execute('DELETE FROM expenses WHERE id=?', (expense_id,))
    conn.commit()

def query_expenses(conn: Connection, start_date: str = None, end_date: str = None, search: str = None, payment_method: str = None) -> pd.DataFrame:
    cur = conn.cursor()
    q = '''
        SELECT e.id, e.date, e.amount, c.name as category, e.payment_method, e.note, e.created_at
        FROM expenses e
        LEFT JOIN categories c ON e.category_id = c.id
    '''
    clauses = []
    params = []
    if start_date and end_date:
        clauses.append('date(e.date) BETWEEN date(?) AND date(?)')
        params.extend([start_date, end_date])
    if search:
        clauses.append('(e.note LIKE ? OR c.name LIKE ?)')
        params.extend([f'%{search}%', f'%{search}%'])
    if payment_method:
        clauses.append('e.payment_method = ?')
        params.append(payment_method)
    if clauses:
        q += ' WHERE ' + ' AND '.join(clauses)
    q += ' ORDER BY date(date) DESC, e.id DESC'
    cur.execute(q, params)
    rows = cur.fetchall()
    if rows:
        df = pd.DataFrame(rows, columns=rows[0].keys())
    else:
        df = pd.DataFrame(columns=['id','date','amount','category','payment_method','note','created_at'])
    return df

def get_monthly_summary(conn: Connection, year: int = None) -> pd.DataFrame:
    cur = conn.cursor()
    if year:
        q = '''
            SELECT strftime('%Y-%m', date) as month, SUM(amount) as total
            FROM expenses
            WHERE strftime('%Y', date)=?
            GROUP BY month
            ORDER BY month
        '''
        cur.execute(q, (str(year),))
    else:
        q = '''
            SELECT strftime('%Y-%m', date) as month, SUM(amount) as total
            FROM expenses
            GROUP BY month
            ORDER BY month
        '''
        cur.execute(q)
    rows = cur.fetchall()
    if rows:
        df = pd.DataFrame(rows, columns=['month','total'])
    else:
        df = pd.DataFrame(columns=['month','total'])
    return df

def get_category_breakdown(conn: Connection, start_date: str=None, end_date: str=None) -> pd.DataFrame:
    cur = conn.cursor()
    q = '''
        SELECT c.name as category, SUM(e.amount) as total
        FROM expenses e
        LEFT JOIN categories c ON e.category_id = c.id
    '''
    params = []
    if start_date and end_date:
        q += ' WHERE date(e.date) BETWEEN date(?) AND date(?)'
        params.extend([start_date, end_date])
    q += ' GROUP BY c.name ORDER BY total DESC'
    cur.execute(q, params)
    rows = cur.fetchall()
    if rows:
        df = pd.DataFrame(rows, columns=['category','total'])
    else:
        df = pd.DataFrame(columns=['category','total'])
    return df

# ---------------------- Utilities ----------------------

def to_sql_date(d: date) -> str:
    return d.isoformat()

def ensure_db():
    conn = get_connection()
    init_db(conn)
    return conn

# Robust date cleaning for imported data
def excel_serial_to_datetime(serial: float) -> Optional[datetime]:
    try:
        if pd.isna(serial):
            return None
        serial = float(serial)
        return datetime(1899, 12, 30) + pd.to_timedelta(serial, unit='D')
    except Exception:
        return None

def clean_dates(series: pd.Series, hint_dt: Optional[datetime]=None) -> pd.Series:
    s = series.astype('object').copy()
    s = s.replace(['#####', 'NaN', 'nan', 'null', '', None], pd.NA)
    parsed = pd.to_datetime(s, errors='coerce', infer_datetime_format=True, dayfirst=False)
    mask_na = parsed.isna()
    if mask_na.any():
        for idx in s[mask_na].index:
            val = s.loc[idx]
            if isinstance(val, (int, float)) or (isinstance(val, str) and str(val).strip().replace('.','',1).isdigit()):
                try:
                    serial = float(val)
                    dt = excel_serial_to_datetime(serial)
                    if dt:
                        parsed.loc[idx] = dt
                except Exception:
                    pass
    mask_na = parsed.isna()
    if mask_na.any():
        parsed2 = pd.to_datetime(s, errors='coerce', dayfirst=True)
        parsed[mask_na] = parsed2[mask_na]
    parsed = parsed.sort_index()
    if parsed.isna().any():
        parsed = parsed.fillna(method='ffill').fillna(method='bfill')
    if parsed.isna().any():
        fallback = hint_dt if hint_dt else datetime.now()
        parsed = parsed.fillna(fallback)
    return parsed.dt.date.astype(str)

# ---------------------- Streamlit UI ----------------------

st.set_page_config(page_title="Expense Tracker", layout="wide")
conn = ensure_db()

st.title("💸 Advanced Expense Tracker")

# Sidebar
with st.sidebar:
    st.header("Controls")
    page = st.radio("Go to", ["Dashboard", "Add Expense", "Manage Categories", "Import/Export", "Budgets & Alerts", "Settings"])
    st.markdown("---")
    st.markdown("Built with SQLite — DB file: **expenses.db**")
    if os.path.exists(DB_FILENAME):
        with open(DB_FILENAME, 'rb') as f:
            db_bytes = f.read()
        st.download_button("Download DB Backup", data=db_bytes, file_name=f"expenses-backup-{datetime.now().strftime('%Y%m%d_%H%M%S')}.db")
    else:
        st.info("DB file not found; it will be created on first save.")

# Dashboard
if page == "Dashboard":
    st.header("Dashboard 📊")
    col1, col2 = st.columns([2,1])

    with col1:
        today = date.today()
        ms = get_monthly_summary(conn)
        years = sorted({int(x[:4]) for x in ms['month'].tolist() if x}, reverse=True) if not ms.empty else []
        year = st.selectbox("Year", options=[None] + years, format_func=lambda x: 'All' if x is None else str(x))

        st.subheader("Filter Expenses")
        c1, c2 = st.columns(2)
        start = c1.date_input("Start date", value=date(today.year, today.month, 1))
        end = c2.date_input("End date", value=today)

        search = st.text_input("Search (notes / category)", value="")
        payment_filter = st.selectbox("Payment Method (filter)", options=["All"] + PAYMENT_OPTIONS, index=0)
        payment_filter = None if payment_filter == "All" else payment_filter

        df = query_expenses(conn, to_sql_date(start), to_sql_date(end), search=search if search else None, payment_method=payment_filter)

        st.subheader("Expenses")
        st.dataframe(df)

        with st.expander("Edit / Delete an expense"):
            st.write("Select an expense to edit or delete")
            if not df.empty:
                selected_id = st.selectbox("Select expense id", options=df['id'].tolist())
                row = df[df['id']==selected_id].iloc[0]
                new_date = st.date_input("Date", value=datetime.fromisoformat(row['date']).date())
                new_amount = st.number_input("Amount", value=float(row['amount']), format="%.2f")

                cats = get_categories(conn)
                cat_map = {r['name']: r['id'] for r in cats}
                selected_cat = row['category'] if row['category'] else 'Other'
                if selected_cat not in cat_map:
                    add_category(conn, selected_cat)
                    cats = get_categories(conn)
                    cat_map = {r['name']: r['id'] for r in cats}
                new_cat = st.selectbox("Category", options=list(cat_map.keys()), index=list(cat_map.keys()).index(selected_cat) if selected_cat in cat_map else 0)

                # Payment selectbox (updated)
                default_payment = row['payment_method'] if row['payment_method'] in PAYMENT_OPTIONS else PAYMENT_OPTIONS[0]
                new_payment = st.selectbox("Payment Method", PAYMENT_OPTIONS, index=PAYMENT_OPTIONS.index(default_payment))

                new_note = st.text_area("Note", value=row['note'] if row['note'] else '')

                if st.button("Save changes"):
                    update_expense(conn, int(selected_id), to_sql_date(new_date), float(new_amount), int(cat_map[new_cat]), new_payment, new_note)
                    st.success("Expense updated")

                if st.button("Delete expense"):
                    delete_expense(conn, int(selected_id))
                    st.success("Expense deleted")

    with col2:
        st.subheader("Summaries")
        total = df['amount'].sum() if not df.empty else 0.0
        st.metric("Total in range", f"{total:.2f}")

        ms = get_monthly_summary(conn, year)
        if not ms.empty:
            ms_plot = ms.set_index('month')
            st.line_chart(ms_plot)

        cb = get_category_breakdown(conn, to_sql_date(start), to_sql_date(end))
        if not cb.empty:
            fig1, ax1 = plt.subplots()
            ax1.pie(cb['total'], labels=cb['category'], autopct='%1.1f%%', startangle=90)
            ax1.axis('equal')
            st.pyplot(fig1)

# Add Expense
elif page == "Add Expense":
    st.header("Add Expense ➕")
    with st.form("add_expense_form"):
        c1, c2 = st.columns(2)
        d = c1.date_input("Date", value=date.today())
        amt = c2.number_input("Amount", min_value=0.0, format="%.2f")

        cats = get_categories(conn)
        cat_names = [r['name'] for r in cats]
        cat_map = {r['name']: r['id'] for r in cats}
        category = st.selectbox("Category", options=cat_names)
        payment = st.selectbox("Payment Method", PAYMENT_OPTIONS, index=0)
        note = st.text_area("Note (optional)")

        submitted = st.form_submit_button("Add Expense")
        if submitted:
            add_expense(conn, to_sql_date(d), float(amt), int(cat_map[category]), payment, note)
            st.success("Expense added")

# Manage Categories
elif page == "Manage Categories":
    st.header("Manage Categories")
    st.write("Add or remove categories used to tag expenses, and set monthly budgets.")
    cats = get_categories(conn)
    df_cats = pd.DataFrame(cats, columns=['id','name','monthly_budget'])
    st.table(df_cats)

    with st.form("add_cat"):
        new_cat = st.text_input("New category name")
        new_budget = st.number_input("Monthly budget (optional)", min_value=0.0, value=0.0)
        submitted = st.form_submit_button("Add Category")
        if submitted and new_cat.strip():
            ok = add_category(conn, new_cat, new_budget if new_budget>0 else None)
            if ok:
                st.success("Category added")
            else:
                st.error("Category already exists")

    with st.expander("Remove a category"):
        rem = st.selectbox("Choose category to remove", options=[r['name'] for r in cats] if cats else [])
        if st.button("Remove"):
            cur = conn.cursor()
            cur.execute('UPDATE expenses SET category_id=NULL WHERE category_id=(SELECT id FROM categories WHERE name=?)', (rem,))
            cur.execute('DELETE FROM categories WHERE name=?', (rem,))
            conn.commit()
            st.success("Category removed (expenses moved to 'None')")

    with st.expander("Update budgets"):
        cats = get_categories(conn)
        for r in cats:
            col1, col2, col3 = st.columns([3,2,1])
            col1.write(r['name'])
            b = col2.number_input(f"Budget for {r['name']}", min_value=0.0, value=float(r['monthly_budget']) if r['monthly_budget'] else 0.0, key=f"bud_{r['id']}")
            if col3.button("Save", key=f"savebud_{r['id']}"):
                update_category_budget(conn, r['id'], b if b>0 else None)
                st.success(f"Budget updated for {r['name']}")

# Import/Export
elif page == "Import/Export":
    st.header("Import / Export")
    st.subheader("Export")
    df_all = query_expenses(conn)
    if not df_all.empty:
        csv = df_all.to_csv(index=False).encode('utf-8')
        st.download_button("Download expenses CSV", data=csv, file_name=f"expenses-{datetime.now().strftime('%Y%m%d')}.csv")
        towrite = io.BytesIO()
        with pd.ExcelWriter(towrite, engine='xlsxwriter') as writer:
            df_all.to_excel(writer, index=False, sheet_name='expenses')
        towrite.seek(0)
        st.download_button("Download expenses XLSX", data=towrite.read(), file_name=f"expenses-{datetime.now().strftime('%Y%m%d')}.xlsx")
    else:
        st.info("No expenses to export")

    st.subheader("Import from CSV / Excel")
    st.markdown("Supported: `.csv`, `.xls`, `.xlsx`. Required columns: `date`, `amount`. Optional: `category`, `payment_method`, `note`.")
    uploaded = st.file_uploader("Upload CSV or Excel", type=['csv', 'xls', 'xlsx'])
    if uploaded is not None:
        try:
            file_name = uploaded.name
            hint_dt = None
            try:
                if hasattr(uploaded, 'last_modified') and uploaded.last_modified:
                    hint_dt = datetime.fromtimestamp(uploaded.last_modified/1000)
            except Exception:
                hint_dt = None

            if file_name.lower().endswith(('.xls', '.xlsx')):
                df_up = pd.read_excel(uploaded)
            else:
                try:
                    df_up = pd.read_csv(uploaded, encoding='utf-8')
                except UnicodeDecodeError:
                    df_up = pd.read_csv(uploaded, encoding='latin1')
            st.write("Preview (first 10 rows):")
            st.dataframe(df_up.head(10))

            cols = list(df_up.columns)
            st.write("Detected columns:", cols)
            date_col = st.selectbox("Date column", options=cols, index=cols.index('date') if 'date' in cols else 0)
            amount_col = st.selectbox("Amount column", options=cols, index=cols.index('amount') if 'amount' in cols else 0)
            category_col = st.selectbox("Category column (optional)", options=['(none)']+cols, index=cols.index('category')+1 if 'category' in cols else 0)
            payment_col = st.selectbox("Payment Method column (optional)", options=['(none)']+cols, index=cols.index('payment_method')+1 if 'payment_method' in cols else 0)
            note_col = st.selectbox("Note column (optional)", options=['(none)']+cols, index=cols.index('note')+1 if 'note' in cols else 0)

            raw_dates = df_up[date_col] if date_col in df_up.columns else pd.Series([pd.NA]*len(df_up))
            cleaned_dates = clean_dates(raw_dates, hint_dt=hint_dt)

            df_preview = df_up.copy().reset_index(drop=True)
            df_preview['__clean_date'] = cleaned_dates.values

            st.write("Preview with parsed dates (column `__clean_date`):")
            st.dataframe(df_preview.head(10))

            if st.button("Import rows (previewed)"):
                cats = {r['name']: r['id'] for r in get_categories(conn)}
                added = 0
                skipped = 0
                for i, row in df_preview.iterrows():
                    try:
                        dt_iso = row['__clean_date']
                        amt = row.get(amount_col, None)
                        if pd.isna(amt):
                            skipped += 1
                            continue
                        amt = float(amt)
                        cat_id = None
                        if category_col != '(none)':
                            cat = row.get(category_col, None)
                            if pd.notna(cat):
                                cat_name = str(cat).strip()
                                if cat_name not in cats:
                                    add_category(conn, cat_name)
                                    cats = {r['name']: r['id'] for r in get_categories(conn)}
                                cat_id = cats.get(cat_name)
                        pm = None
                        if payment_col != '(none)':
                            pm_val = row.get(payment_col, '')
                            if pd.isna(pm_val) or str(pm_val).strip() == '':
                                pm = PAYMENT_OPTIONS[0]
                            else:
                                pm = str(pm_val).strip()
                                if pm not in PAYMENT_OPTIONS:
                                    # normalize some common strings
                                    low = pm.lower()
                                    if 'upi' in low:
                                        pm = 'UPI'
                                    elif 'card' in low or 'visa' in low or 'master' in low:
                                        pm = 'Card'
                                    elif 'cash' in low:
                                        pm = 'Cash'
                                    else:
                                        pm = 'Other'
                        else:
                            pm = PAYMENT_OPTIONS[0]

                        note = row.get(note_col, '') if note_col != '(none)' else ''
                        add_expense(conn, str(dt_iso), float(amt), cat_id, pm, str(note) if pd.notna(note) else '')
                        added += 1
                    except Exception:
                        skipped += 1
                st.success(f"Imported {added} rows, skipped {skipped} rows")
        except Exception as e:
            st.error(f"Failed to read file: {e}")

# Budgets & Alerts
elif page == "Budgets & Alerts":
    st.header("Budgets & Alerts")
    st.write("Set monthly budgets per category and see alerts when you're over budget for the current month.")
    cats = get_categories(conn)
    if not cats:
        st.info("No categories defined.")
    else:
        this_month = datetime.now().strftime("%Y-%m")
        cur = conn.cursor()
        cur.execute('''
            SELECT c.id, c.name, c.monthly_budget, IFNULL(SUM(e.amount),0) as spent
            FROM categories c
            LEFT JOIN expenses e ON e.category_id = c.id AND strftime('%Y-%m', e.date)=?
            GROUP BY c.id, c.name, c.monthly_budget
        ''', (this_month,))
        rows = cur.fetchall()
        df_b = pd.DataFrame(rows, columns=['id','category','budget','spent']) if rows else pd.DataFrame(columns=['id','category','budget','spent'])
        st.table(df_b)
        for _, r in df_b.iterrows():
            if r['budget'] and r['spent'] > r['budget']:
                st.warning(f"Over budget: {r['category']} — spent {r['spent']:.2f} of {r['budget']:.2f}")

# Settings
elif page == "Settings":
    st.header("Settings")
    st.subheader("Database")
    st.write(f"DB file path: `{os.path.abspath(DB_FILENAME)}`")
    if st.button("Reset database (DANGER)"):
        st.warning("This will delete all data permanently")
        if st.checkbox("Confirm reset"):
            try:
                conn.close()
                if os.path.exists(DB_FILENAME):
                    os.remove(DB_FILENAME)
                conn = ensure_db()
                st.success("Database reset and recreated")
            except Exception as e:
                st.error(f"Failed to reset DB: {e}")

    st.subheader("Appearance")
    theme = st.selectbox("Theme (affects charts)", options=['Light','Dark'])

st.markdown("---")
st.caption("Made with ❤️ using Python and Streamlit. Export DB for backups.")
