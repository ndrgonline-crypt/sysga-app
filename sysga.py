# login_streamlit_material_pro.py
# Material-style Streamlit — Lintas Shuttle (Pro)
# Features: login, dashboard, form permintaan, approval, riwayat, notifikasi, export PDF/Excel
# Requirements: streamlit, pandas, plotly, mysql-connector-python, python-dotenv, fpdf, xlsxwriter

import streamlit as st # type: ignore
import pandas as pd
from openpyxl.utils import get_column_letter
import mysql.connector
import plotly.express as px
from datetime import datetime, date
import os
from dotenv import load_dotenv
from fpdf import FPDF
import io
import base64
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
import smtplib  # ← tambahkan ini juga untuk kejelasan

load_dotenv()

# === FUNGSI NOTIFIKASI EMAIL ===
def kirim_notifikasi_email(to_email, subject, message):
    load_dotenv()
    email_pengirim = os.getenv("EMAIL_PENGIRIM")
    app_password = os.getenv("APP_PASSWORD")
    smtp_server = os.getenv("SMTP_SERVER")
    smtp_port = int(os.getenv("SMTP_PORT"))

    try:
        msg = MIMEMultipart()
        msg["From"] = f"Admin PT. Citra Maharlika Lintas Wahana <{email_pengirim}>"
        msg["To"] = to_email
        msg["Subject"] = subject
        msg.add_header("Reply-To", os.getenv("REPLY_TO"))

        # Gunakan HTML agar tampil profesional di Gmail
        html_body = f"""
        <html>
        <body style="font-family: Arial, sans-serif; line-height: 1.6; color: #333;">
            <div style="border: 1px solid #e0e0e0; border-radius: 8px; padding: 20px; max-width: 600px; margin: auto;">
                <h2 style="color: #0d47a1; margin-bottom: 10px;">PT. Citra Maharlika Lintas Wahana</h2>
                <p>{message}</p>
                <br>
                <p style="font-size: 13px; color: #777;">
                    Email ini dikirim otomatis oleh sistem General Affairs.<br>
                    Mohon tidak membalas langsung email ini.
                </p>
                <hr style="border: none; border-top: 1px solid #eee; margin-top: 25px;">
                <p style="font-size: 12px; color: #999;">
                    © 2025 PT. Citra Maharlika Lintas Wahana. All rights reserved.
                </p>
            </div>
        </body>
        </html>
        """

        msg.attach(MIMEText(html_body, "html", "utf-8"))

        server = smtplib.SMTP(smtp_server, smtp_port)
        server.starttls()
        server.login(email_pengirim, app_password)
        server.send_message(msg)
        server.quit()
        print(f"✅ Email profesional terkirim ke {to_email}")
        return True
    except Exception as e:
        print(f"❌ Gagal kirim email ke {to_email}: {e}")
        return False

# -------------------------
# CONFIG & THEME (HIJAU-BIRU)
# -------------------------
st.set_page_config(page_title="Lintas Shuttle — Material Pro", layout="wide", page_icon="🚍")

CSS = """
<style>
/* Topbar */
.topbar {
  display:flex;
  align-items:center;
  justify-content:space-between;
  padding:14px 28px;
  background: linear-gradient(90deg, #2e7d32, #1976D2);
  color:white;
  border-radius:0 0 16px 16px;
  box-shadow:0 4px 12px rgba(0,0,0,0.15);
  margin-bottom:20px;
  transition: all 0.4s ease;
}
.topbar:hover {
  box-shadow:0 6px 20px rgba(0,0,0,0.18);
}
.brand {
  display:flex;
  align-items:center;
  gap:14px;
}
.brand img {
  height:44px;
  border-radius:8px;
  box-shadow:0 2px 10px rgba(0,0,0,0.15);
  transition: transform 0.3s ease;
}
.brand img:hover {
  transform: scale(1.06);
}
.brand h1 {
  margin:0;
  font-size:19px;
  font-weight:700;
  letter-spacing:0.3px;
}
.nav {
  display:flex;
  gap:12px;
  align-items:center;
}
.nav button {
  background:transparent;
  color:rgba(255,255,255,0.92);
  border:none;
  padding:8px 16px;
  border-radius:8px;
  font-weight:600;
  cursor:pointer;
  transition: all 0.3s ease;
}
.nav button:hover {
  background: rgba(255,255,255,0.18);
  transform: translateY(-1px);
}
.nav button.selected {
  background: rgba(255,255,255,0.25);
  color:white;
  box-shadow:0 0 8px rgba(255,255,255,0.2);
}
.metric-card {
  display:flex;
  flex-direction:column;
  gap:6px;
  padding:14px;
  border-radius:12px;
  background:white;
  box-shadow:0 3px 10px rgba(0,0,0,0.07);
  transition: all 0.3s ease;
}
.metric-card:hover {
  transform: translateY(-3px);
  box-shadow:0 6px 18px rgba(0,0,0,0.1);
}
.metric-title {
  font-size:0.9rem;
  color:#374151;
  font-weight:700;
}
.metric-value {
  font-size:1.6rem;
  font-weight:800;
  color:#2e7d32;
}
.card {
  background:white;
  border-radius:14px;
  padding:18px;
  box-shadow:0 6px 20px rgba(16,24,40,0.06);
  margin-bottom:16px;
  transition: all 0.3s ease;
}
.card:hover {
  transform: translateY(-2px);
  box-shadow:0 10px 25px rgba(0,0,0,0.08);
}
.footer {
  position:fixed;
  bottom:10px;
  right:16px;
  color:#94a3b8;
  font-size:0.85rem;
}
@media (max-width:760px){
  .nav{display:none;}
}
</style>
"""

# -------------------------
# DATABASE
# -------------------------
def get_connection():
    return mysql.connector.connect(
        host=os.getenv("DB_HOST", "localhost"),
        user=os.getenv("DB_USER", "root"),
        password=os.getenv("DB_PASSWORD", ""),
        database=os.getenv("DB_NAME", "atk_db"),
        autocommit=False
    )

# -------------------------
# UTIL: logo base64
# -------------------------
def _load_logo_b64(path="Logo Lintas.png"):
    if os.path.exists(path):
        with open(path, "rb") as f:
            return base64.b64encode(f.read()).decode()
    # fallback tiny placeholder
    return ""

def is_admin(user):
    """Cek apakah user adalah admin berdasarkan email."""
    if not user or not isinstance(user, dict):
        return False
    
    # Ambil email dari user, bersihkan whitespace
    user_email = str(user.get("email", "")).strip().lower()
    
    # Ambil email admin dari .env, default ke 'admin@example.com'
    admin_email = str(os.getenv("ADMIN_EMAIL", "admin@example.com")).strip().lower()
    
    # Bandingkan dengan case-insensitive dan tanpa spasi
    return user_email == admin_email

def prepare_export_df(rows):
    """Menyiapkan DataFrame untuk ekspor dengan format konsisten."""
    if not rows:
        return pd.DataFrame()
    
    df = pd.DataFrame(rows)
    
    # Format timestamp → hanya waktu (HH:MM:SS)
    if 'timestamp' in df.columns:
        df['timestamp'] = pd.to_datetime(df['timestamp'], errors='coerce')
        df['timestamp'] = df['timestamp'].dt.strftime('%H:%M:%S').fillna("-")
    
    # Format tanggal_request → hanya tanggal (DD-MM-YYYY)
    if 'tanggal_request' in df.columns:
        df['tanggal_request'] = pd.to_datetime(df['tanggal_request'], errors='coerce')
        df['tanggal_request'] = df['tanggal_request'].dt.strftime('%d-%m-%Y').fillna("-")
    
    # Ganti semua None/NaN dengan "-"
    df = df.astype(object).where(pd.notnull(df), "-")
    
    # Urutkan kolom sesuai kebutuhan ekspor
    desired_order = [
        'timestamp', 'email_user', 'nama_user', 'lokasi_outlet',
        'tanggal_request', 'jenis_barang', 'kategori', 'quantity', 'satuan'
    ]
    cols = [c for c in desired_order if c in df.columns]
    df = df[cols]
    
    return df

# -------------------------
# QUERIES & ACTIONS
# -------------------------
def login_user(email, password):
    conn = get_connection()
    cur = conn.cursor(dictionary=True)
    cur.execute("SELECT * FROM users WHERE email=%s AND password=%s", (email, password))
    user = cur.fetchone()
    conn.close()
    return user

def insert_permintaan(payload: dict):
    conn = get_connection()
    cur = conn.cursor()
    q = """
    INSERT INTO permintaan
    (timestamp, email_user, nama_user, lokasi_outlet, tanggal_request, kategori, jenis_barang, quantity, satuan, status,
     created_at, deskripsi_kerusakan, prioritas, pic_perbaikan, sub_kategori)
    VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
    """
    now = datetime.now()
    cur.execute(q, (
        now,
        payload["email_user"],
        payload["nama_user"],
        payload["lokasi_outlet"],
        payload["tanggal_request"],
        payload["kategori"],
        payload.get("jenis_barang", ""),
        payload.get("quantity", ""),
        payload.get("satuan", ""),
        "Pending",
        now,
        payload.get("deskripsi_kerusakan"),
        payload.get("prioritas"),
        payload.get("pic_perbaikan"),
        payload.get("sub_kategori")
    ))
    conn.commit()
    perm_id = cur.lastrowid

    # 🔔 Buat notifikasi ke admin
    notif_q = """
        INSERT INTO notifikasi (id_pengajuan, penerima_email, pesan, status, created_at)
        VALUES (%s,%s,%s,%s,%s)
    """
    pesan = (
        f"Permintaan baru dari {payload['nama_user']} ({payload['lokasi_outlet']}) - "
        f"{payload.get('jenis_barang', '') or payload.get('deskripsi_kerusakan', '')}"
    )
    admin_email = os.getenv("ADMIN_EMAIL", "admin@example.com")

    try:
        # Simpan notifikasi ke DB
        cur.execute(notif_q, (perm_id, admin_email, pesan, "unread", now))
        conn.commit()

        # ✅ Kirim email ke admin
        subject = f"Permintaan Baru dari {payload['nama_user']}"
        kirim_notifikasi_email(admin_email, subject, pesan)

        print(f"✅ Notifikasi ke admin {admin_email} berhasil dikirim.")

    except Exception as e:
        print(f"⚠️ Gagal kirim email notifikasi ke admin: {e}")

    finally:
        conn.close()

    return perm_id


def set_status(id_perm, new_status, alasan=None, approved_by=None):
    conn = get_connection()
    cur = conn.cursor()
    now = datetime.now()

    try:
        # Update status permintaan
        if new_status == "Rejected" and alasan:
            cur.execute("""
                UPDATE permintaan 
                SET status=%s, alasan_penolakan=%s, approved_by=%s, approved_at=%s 
                WHERE id=%s
            """, (new_status, alasan, approved_by, now, id_perm))
        else:
            cur.execute("""
                UPDATE permintaan 
                SET status=%s, approved_by=%s, approved_at=%s 
                WHERE id=%s
            """, (new_status, approved_by, now, id_perm))
        conn.commit()

        # Ambil email user untuk notifikasi
        cur.execute("SELECT email_user FROM permintaan WHERE id=%s", (id_perm,))
        row = cur.fetchone()
        email_user = row[0] if row else None

        # Buat pesan notifikasi dan email
        subject = f"Status Permintaan ID {id_perm}: {new_status}"
        pesan = f"Permintaan ID {id_perm} telah {new_status}"
        if alasan:
            pesan += f".\n\nAlasan: {alasan}"

        # Simpan notifikasi dan kirim email
        if email_user:
            cur.execute("""
                INSERT INTO notifikasi (penerima_email, pesan, status, created_at)
                VALUES (%s,%s,%s,%s)
            """, (email_user, pesan, "unread", now))
            conn.commit()

            # 🔔 Kirim email notifikasi ke pemohon
            kirim_notifikasi_email(email_user, subject, pesan)

    except Exception as e:
        print(f"⚠️ Terjadi kesalahan saat memperbarui status atau mengirim notifikasi: {e}")

    finally:
        conn.close()


def mark_all_notif_read(email_user):
    conn = get_connection()
    cur = conn.cursor()
    cur.execute("UPDATE notifikasi SET status='read' WHERE penerima_email=%s", (email_user,))
    conn.commit()
    conn.close()

# Fetch admin stats (with ANY_VALUE for monthname -> safe for ONLY_FULL_GROUP_BY)
def get_admin_stats():
    import calendar
    conn = get_connection()
    cursor = conn.cursor(dictionary=True)

    # Total hari ini
    cursor.execute("SELECT COUNT(*) AS total FROM permintaan WHERE DATE(timestamp) = CURDATE()")
    total_today = cursor.fetchone()["total"]

    # Total bulan ini
    cursor.execute("""
        SELECT COUNT(*) AS total 
        FROM permintaan 
        WHERE YEAR(timestamp) = YEAR(CURDATE()) 
          AND MONTH(timestamp) = MONTH(CURDATE())
    """)
    total_month = cursor.fetchone()["total"]

    # Data bulanan (12 bulan terakhir, aman tanpa ANY_VALUE)
    cursor.execute("""
        SELECT 
            YEAR(timestamp) AS year,
            MONTH(timestamp) AS month,
            COUNT(*) AS jumlah
        FROM permintaan
        WHERE timestamp >= DATE_SUB(CURDATE(), INTERVAL 12 MONTH)
        GROUP BY YEAR(timestamp), MONTH(timestamp)
        ORDER BY year, month
    """)
    monthly_raw = cursor.fetchall()
    monthly_data = [
        {
            "year": r["year"],
            "month": r["month"],
            "month_name": calendar.month_name[r["month"]],
            "jumlah": r["jumlah"]
        }
        for r in monthly_raw
    ]

    # Kategori
    cursor.execute("SELECT kategori, COUNT(*) AS jumlah FROM permintaan GROUP BY kategori")
    category_data = cursor.fetchall()

    # Status
    cursor.execute("SELECT status, COUNT(*) AS jumlah FROM permintaan GROUP BY status")
    breakdown = cursor.fetchall()

    conn.close()
    return total_today, total_month, monthly_data, category_data, breakdown

def get_latest(limit=10):
    conn = get_connection()
    cur = conn.cursor(dictionary=True)
    cur.execute("SELECT id, timestamp, email_user, nama_user, lokasi_outlet, kategori, jenis_barang, quantity, status FROM permintaan ORDER BY timestamp DESC LIMIT %s", (limit,))
    rows = cur.fetchall()
    conn.close()
    return rows

def get_user_history(email_user):
    conn = get_connection()
    cur = conn.cursor(dictionary=True)
    cur.execute("SELECT id, timestamp, email_user, nama_user, lokasi_outlet, tanggal_request, kategori, jenis_barang, quantity, status, alasan_penolakan FROM permintaan WHERE email_user=%s ORDER BY timestamp DESC", (email_user,))
    rows = cur.fetchall()
    conn.close()
    return rows

def fetch_notif(email_user):
    conn = get_connection()
    cur = conn.cursor(dictionary=True)
    cur.execute("""
        SELECT 
            n.id AS id_notif,
            n.id_pengajuan,
            n.pesan,
            n.status,
            n.created_at,
            p.nama_user,
            p.lokasi_outlet,
            p.jenis_barang,
            p.kategori,
            p.timestamp AS waktu_permintaan  # Tambahkan ini untuk referensi
        FROM notifikasi n
        LEFT JOIN permintaan p ON n.id_pengajuan = p.id
        WHERE n.penerima_email = %s
        ORDER BY p.timestamp DESC  # <-- INI YANG HARUS DIUBAH!
    """, (email_user,))
    rows = cur.fetchall()
    conn.close()
    return rows

# -------------------------
# EXPORT UTIL
# -------------------------
def export_pdf_from_df(df: pd.DataFrame, title="LAPORAN PERMINTAAN"):
    from fpdf import FPDF
    from datetime import datetime

    kolom_dipilih = [
        'timestamp', 'email_user', 'nama_user', 'lokasi_outlet',
        'tanggal_request', 'jenis_barang', 'kategori', 'quantity', 'satuan'
    ]
    
    df_clean = df[[c for c in kolom_dipilih if c in df.columns]].copy()
    df_clean = df_clean.fillna("-").astype(str)

    pdf = FPDF(orientation='P', unit='mm', format='A4')
    pdf.set_auto_page_break(auto=False)  # nonaktif auto-break biar kita kontrol manual
    pdf.add_page()

    # === Header Perusahaan ===
    pdf.set_font("Arial", 'B', 16)
    pdf.cell(0, 10, "PT. CITRA MAHARLIKA LINTAS WAHANA", ln=1, align="C")
    pdf.set_font("Arial", size=10)
    pdf.cell(0, 6, "Sistem Manajemen Permintaan Internal", ln=1, align="C")
    pdf.ln(8)

    # === Judul Laporan ===
    pdf.set_font("Arial", 'B', 14)
    pdf.cell(0, 8, title, ln=1, align="C")
    pdf.set_font("Arial", size=9)
    pdf.cell(0, 6, f"Tanggal Cetak: {datetime.now().strftime('%d %B %Y %H:%M:%S')}", ln=1, align="C")
    pdf.ln(10)

    # === Header tabel ===
    headers = ["Waktu", "Email", "Nama", "Outlet", "Tgl Req", "Jenis Barang", "Kategori", "Qty", "Satuan"]
    lebar = [17, 32, 20, 22, 20, 45, 18, 10, 15]
    total_lebar = sum(lebar)
    halaman_lebar = 210
    margin_kiri = max((halaman_lebar - total_lebar) / 2, 10)

    pdf.set_x(margin_kiri)
    pdf.set_font("Arial", 'B', 8.5)
    for h, w in zip(headers, lebar):
        pdf.cell(w, 7, h, border=1, align='C')
    pdf.ln()

    # === Data ===
    pdf.set_font("Arial", size=8)
    tinggi_baris = 6
    for _, row in df_clean.iterrows():
        # kalau posisi Y terlalu dekat ke bawah, jangan lanjut
        if pdf.get_y() > 270:  # 297 mm tinggi A4 - sisakan 27mm untuk footer
            break
        pdf.set_x(margin_kiri)
        x_awal = pdf.get_x()
        y_awal = pdf.get_y()
        x_pos = x_awal

        for i, (nilai, w) in enumerate(zip(row, lebar)):
            teks = str(nilai)
            if len(teks) > 20 and w < 30:
                pdf.multi_cell(w, tinggi_baris, teks, border=1, align='C')
            else:
                pdf.cell(w, tinggi_baris, teks, border=1, align='C')
            x_pos += w
            pdf.set_xy(x_pos, y_awal)
        pdf.ln()

    # === Footer (dijamin di halaman yang sama) ===
    posisi_footer = pdf.get_y() + 10
    if posisi_footer > 280:  # kalau udah terlalu bawah, tarik ke atas dikit
        posisi_footer = 280
    pdf.set_y(posisi_footer)
    pdf.set_font("Arial", 'I', 8)
    pdf.cell(0, 5, "Dokumen ini dihasilkan melalui Sistem Permintaan Lintas Shuttle - PT. CITRA MAHARLIKA LINTAS WAHANA", align="C")

    return pdf.output(dest='S').encode('latin1')

  # Penting untuk Streamlit  # JANGAN TAMBAH .encode('...') 

def export_excel_bytes(df: pd.DataFrame):
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine='xlsxwriter') as writer:
        df.to_excel(writer, index=False, sheet_name='Laporan')
        workbook = writer.book
        worksheet = writer.sheets['Laporan']

        # Format header
        header_format = workbook.add_format({
            'bold': True,
            'bg_color': '#D9E1F2',
            'border': 1,
            'align': 'center',
            'valign': 'vcenter'
        })

        for col_num, value in enumerate(df.columns.values):
            worksheet.write(0, col_num, value, header_format)
            # Auto width sesuai isi kolom
            column_len = df[value].astype(str).map(len).max()
            worksheet.set_column(col_num, col_num, max(12, column_len + 2))

        # Tambah border ringan untuk semua sel
        cell_format = workbook.add_format({'border': 1})
        worksheet.conditional_format(
            1, 0, len(df), len(df.columns) - 1,
            {'type': 'no_blanks', 'format': cell_format}
        )

    return out.getvalue()

# -------------------------
# UI: NAV & PAGES
# -------------------------
if "page" not in st.session_state: st.session_state.page = "Login"
if "user" not in st.session_state: st.session_state.user = None

def go(page):
    st.session_state.page = page
    st.session_state.token = st.session_state.get("token", 0) + 1

def render_topbar():
    st.markdown(CSS, unsafe_allow_html=True)
    user = st.session_state.get("user")

    logo_b64 = _load_logo_b64()

    # --- Logo + Teks (versi teks di atas logo) ---
    st.markdown(f"""
    <div style="
        background: linear-gradient(90deg, #2e7d32, #1976D2);
        padding: 18px 28px 10px 28px;
        border-radius: 0 0 18px 18px;
        box-shadow: 0 4px 12px rgba(0,0,0,0.15);
        display: flex;
        align-items: center;
        justify-content: space-between;">
        <div style="display:flex;align-items:center;gap:14px;">
            <div style="text-align: center; margin-right: 14px;">
                <div style="font-size:16px; font-weight:700; color:white; margin-bottom: 6px; white-space: nowrap;">
                    SISTEM PERMINTAAN LINTAS SHUTTLE
                </div>
                <img src="data:image/png;base64,{logo_b64}" 
                     style="height:46px; border-radius:10px; box-shadow:0 2px 8px rgba(0,0,0,0.1);"/>
            </div>
            <div style="display:flex;flex-direction:column;justify-content:center;">
                <div style="font-size:14px;font-weight:600;color:white;">Lintas Shuttle</div>
                <div style="font-size:11px;color:rgba(255,255,255,0.9);margin-top:2px;">Sistem General Affair</div>
            </div>
        </div>
        <div style="color:white;font-weight:600;">👋 {user.get('email', '-')}</div>
    </div>
    """, unsafe_allow_html=True)

    # --- Tentukan menu berdasarkan role ---
    if is_admin(user):
        menu_names = ["Dashboard", "Approval", "Notifikasi", "Logout"]
    else:
        menu_names = ["Dashboard", "Form", "Riwayat", "Notifikasi", "Logout"]

    # --- CSS Navigasi ---
    st.markdown("""
    <style>
    .nav-row { display: flex; justify-content: flex-start; gap: 10px; margin: 12px 0 20px 8px; flex-wrap: wrap; }
    .nav-btn { background: rgba(25,118,210,0.05); color: #1976D2; border: 1px solid #E0E0E0; border-radius: 8px; padding: 6px 18px; font-weight: 600; transition: all 0.25s ease; white-space: nowrap; }
    .nav-btn:hover { background: rgba(25,118,210,0.15); transform: translateY(-1px); }
    .nav-btn-active { background: rgba(46,125,50,0.15); color: #2e7d32; border: 1px solid #A5D6A7; font-weight: 700; }
    </style>
    """, unsafe_allow_html=True)

    # --- Tombol Navigasi ---
    cols = st.columns(len(menu_names))
    for i, name in enumerate(menu_names):
        with cols[i]:
            is_active = (st.session_state.page == name)
            label = f"✅ {name}" if is_active else name
            if st.button(label, key=f"menu_{name}", use_container_width=True):
                st.session_state.page = name
                st.rerun()

# --------- PAGES ----------
def page_login():
    logo_b64 = _load_logo_b64("Logo Lintas.png")
    st.markdown(CSS, unsafe_allow_html=True)
    st.markdown('<div class="card" style="max-width:520px; margin: auto; padding: 24px;">', unsafe_allow_html=True)

    # Tampilkan logo (opsional, tapi bagus untuk tampilan)
    if logo_b64:
        st.markdown(f"""
        <div style="text-align: center; margin-bottom: 20px;">
            <img src="data:image/png;base64,{logo_b64}" 
                 alt="Logo Lintas Shuttle"
                 style="height: 100px; border-radius: 12px; box-shadow: 0 4px 12px rgba(0,0,0,0.1);">
        </div>
        """, unsafe_allow_html=True)

    st.markdown("<h3 style='text-align: center;'>Login Sistem Permintaan — Lintas Shuttle</h3>", unsafe_allow_html=True)
    
    with st.form("login"):
        email = st.text_input("Email", placeholder="user@domain.com")
        password = st.text_input("Password", type="password")
        submitted = st.form_submit_button("Masuk")
    
    if submitted:
        user = login_user(email, password)
        if user:
            st.session_state.user = user
            st.session_state.page = "Dashboard"  # 🔑 INI YANG KURANG!
            st.success("Login berhasil ✅")
            st.rerun()
        else:
            st.error("Email atau password salah.")
    
    st.markdown("</div>", unsafe_allow_html=True)

def page_dashboard():
    render_topbar()
    total_today, total_month, monthly, categories, status = get_admin_stats()
    # metrics
    c1, c2, c3 = st.columns(3)
    c1.markdown(f'<div class="card metric-card"><div class="metric-title">Permintaan Hari Ini</div><div class="metric-value">{total_today}</div></div>', unsafe_allow_html=True)
    c2.markdown(f'<div class="card metric-card"><div class="metric-title">Permintaan Bulan Ini</div><div class="metric-value">{total_month}</div></div>', unsafe_allow_html=True)
    top_cat = "-"
    if categories:
        dfc = pd.DataFrame(categories)
        if not dfc.empty:
            top_cat = dfc.loc[dfc['jumlah'].idxmax()]['kategori']
    c3.markdown(f'<div class="card metric-card"><div class="metric-title">Kategori Terbanyak</div><div class="metric-value">{top_cat}</div></div>', unsafe_allow_html=True)

    st.write("")
    r1, r2 = st.columns([2,1])
    if monthly:
        dfm = pd.DataFrame(monthly)
        dfm["label"] = dfm["month_name"] + " " + dfm["year"].astype(str)
        fig = px.line(dfm, x="label", y="jumlah", markers=True, title="Permintaan per Bulan (12 bulan terakhir)")
        fig.update_layout(margin=dict(t=40,b=20))
        r1.plotly_chart(fig, use_container_width=True)
    else:
        r1.info("Belum ada data bulanan.")

    if status:
        dfs = pd.DataFrame(status)
        fig2 = px.pie(dfs, names="status", values="jumlah", title="Distribusi Status Permintaan")
        r2.plotly_chart(fig2, use_container_width=True)
    else:
        r2.info("Belum ada status.")

    st.subheader("Permintaan Terbaru")
    latest = get_latest(19)
    if latest:
        dfl = pd.DataFrame(latest)
        st.dataframe(dfl, use_container_width=True)
    else:
        st.info("Belum ada permintaan.")

def get_lokasi_outlet():
    """Ambil daftar lokasi outlet unik dari tabel permintaan."""
    conn = get_connection()
    cur = conn.cursor()
    cur.execute("SELECT DISTINCT lokasi_outlet FROM permintaan WHERE lokasi_outlet IS NOT NULL AND lokasi_outlet <> '' ORDER BY lokasi_outlet ASC")
    lokasi = [row[0] for row in cur.fetchall()]
    conn.close()
    return lokasi

def page_form():
    render_topbar()
    st.markdown('<div class="card form-card">', unsafe_allow_html=True)
    st.subheader("📝 Form Permintaan Baru")

    user = st.session_state.user

    # Inisialisasi state form
    if "kategori_terpilih" not in st.session_state:
        st.session_state.kategori_terpilih = "ATK"
    if "submitting" not in st.session_state:
        st.session_state.submitting = False

    kategori = st.selectbox(
        "Pilih Kategori Permintaan",
        ["ATK", "RTK", "Perbaikan"],
        index=["ATK", "RTK", "Perbaikan"].index(st.session_state.kategori_terpilih),
        key="select_kategori",
        on_change=lambda: st.session_state.update({"kategori_terpilih": st.session_state.select_kategori})
    )
    kategori = st.session_state.kategori_terpilih

    # Input umum
    nama_user = st.text_input("Nama User", value=user.get("nama_user") or user.get("email") or "")
    lokasi = st.text_input(
        "Lokasi Outlet",
        placeholder="Contoh: KO Jakarta Pusat, Outlet Surabaya, Gudang Cikarang",
        key="lokasi_outlet_input"
    ).strip()

    # Inisialisasi variabel
    jenis = ""
    qty = 1
    satuan = ""
    sub_kategori = ""
    deskripsi = ""
    pic = "Tidak relevan"
    prioritas = "Medium"

    # Form spesifik per kategori
    if kategori == "ATK":
        st.markdown("#### 🖊️ Detail Permintaan ATK")
        jenis = st.text_input("Jenis Barang", key="jenis_atk")
        qty = st.number_input("Quantity", min_value=1, value=1, key="qty_atk")
        satuan = st.text_input("Satuan", placeholder="contoh: buah, pcs, rim, dll", key="satuan_atk")

    elif kategori == "RTK":
        st.markdown("#### 🛠️ Detail Permintaan RTK")
        jenis = st.text_input("Jenis Barang", key="jenis_rtk")
        sub_kategori = st.selectbox(
            "Sub Kategori RTK",
            ["Dapur", "Kamar Mandi", "Listrik", "AC", "Furniture", "Kebersihan", "Inventaris", "Lainnya"],
            key="sub_rtk"
        )
        qty = st.number_input("Quantity", min_value=1, value=1, key="qty_rtk")

    elif kategori == "Perbaikan":
        st.markdown("#### 🔧 Detail Permintaan Perbaikan")
        deskripsi = st.text_area(
            "Deskripsi Kerusakan",
            height=120,
            help="Jelaskan kerusakan secara detail: lokasi, gejala, dampak, dll.",
            key="desk_perbaikan"
        )
        pic = st.selectbox(
            "PIC yang Bertugas",
            ["Ahmad (Listrik)", "Budi (AC)", "Citra (inventaris)", "Dedi (Furniture)", "Yasa (Kebersihan)", "Lainnya"],
            key="pic_perbaikan"
        )
        keterangan_opsional = st.text_area("Keterangan (opsional)", height=60, key="ket_perbaikan")
        prioritas = st.selectbox("Prioritas", ["Low", "Medium", "High"], key="prioritas_perbaikan")
        if keterangan_opsional.strip():
            deskripsi = f"{deskripsi}\n\n[Keterangan Tambahan]: {keterangan_opsional}"

    tanggal_request = st.date_input("Tanggal Request", value=date.today(), key="tgl_req")

    # --- Tombol Submit dengan Feedback Visual ---
    submit_disabled = st.session_state.submitting
    if st.button("📤 Kirim Permintaan", type="primary", use_container_width=True, disabled=submit_disabled):
        valid = True
        if not lokasi:
            st.error("Lokasi Outlet wajib diisi.")
            valid = False
        if kategori == "ATK":
            if not jenis.strip() or not satuan.strip():
                st.error("Jenis Barang dan Satuan wajib diisi untuk ATK.")
                valid = False
        elif kategori == "RTK":
            if not jenis.strip() or not sub_kategori:
                st.error("Jenis Barang dan Sub Kategori wajib diisi untuk RTK.")
                valid = False
        elif kategori == "Perbaikan":
            if not deskripsi.strip():
                st.error("Deskripsi Kerusakan wajib diisi untuk Perbaikan.")
                valid = False

        if valid:
            st.session_state.submitting = True
            st.rerun()

    # --- Proses Submit dengan Feedback Halus ---
    if st.session_state.submitting:
        with st.spinner("📤 Mengirim permintaan..."):
            payload = {
                "email_user": user["email"],
                "nama_user": nama_user,
                "lokasi_outlet": lokasi,
                "tanggal_request": tanggal_request,
                "kategori": kategori,
                "jenis_barang": jenis,
                "sub_kategori": sub_kategori,
                "quantity": qty,
                "satuan": satuan,
                "deskripsi_kerusakan": deskripsi,
                "prioritas": prioritas,
                "pic_perbaikan": pic
            }
            try:
                pid = insert_permintaan(payload)
                st.success(f"✅ Permintaan berhasil dikirim! ID: **{pid}**")
                st.balloons()  # 🎉 — Opsional, bisa dihapus jika terlalu "ramai"
                st.session_state.kategori_terpilih = "ATK"
                st.session_state.submitting = False
                st.rerun()
            except Exception as e:
                st.error(f"❌ Gagal menyimpan permintaan: {str(e)}")
                st.session_state.submitting = False
                st.rerun()

    st.markdown('</div>', unsafe_allow_html=True)


def page_approval():
    render_topbar()
    st.subheader("📋 Approval Permintaan")

    # === Inisialisasi state untuk reject ===
    if "reject_id" not in st.session_state:
        st.session_state.reject_id = None
    if "reject_reason" not in st.session_state:
        st.session_state.reject_reason = ""

    # === Ambil semua data permintaan ===
    conn = get_connection()
    cur = conn.cursor(dictionary=True)
    cur.execute("SELECT * FROM permintaan ORDER BY timestamp DESC")
    rows = cur.fetchall()
    conn.close()

    if not rows:
        st.info("Belum ada permintaan.")
        return

    # === Siapkan DataFrame dan format waktu/tanggal ===
    df_all = pd.DataFrame(rows)
    df_all['timestamp'] = pd.to_datetime(df_all['timestamp'], errors='coerce').dt.strftime('%H:%M:%S').fillna("-")
    df_all['tanggal_request'] = pd.to_datetime(df_all['tanggal_request'], errors='coerce').dt.strftime('%d-%m-%Y').fillna("-")
    if 'approved_at' in df_all.columns:
        df_all['approved_at'] = pd.to_datetime(df_all['approved_at'], errors='coerce').dt.strftime('%H:%M:%S').fillna("-")

    # === ✅ 1. PROSES APPROVAL (HANYA PENDING) — DIPERBAIKI POSISI ===
    pending_rows = [r for r in rows if r['status'] == 'Pending']
    if pending_rows:
        st.markdown("### ✅ Proses Approval Saat Ini *(Menunggu Tindakan)*")
        for r in pending_rows[:20]:  # Batasi agar tidak terlalu panjang
            tgl_request = "-"
            if r.get('tanggal_request'):
                try:
                    tgl_request = pd.to_datetime(r['tanggal_request']).strftime('%d-%m-%Y')
                except:
                    tgl_request = str(r['tanggal_request'])
            waktu_input = "-"
            if r.get('timestamp'):
                try:
                    waktu_input = pd.to_datetime(r['timestamp']).strftime('%H:%M:%S')
                except:
                    waktu_input = str(r['timestamp'])

            with st.expander(f"🔹 ID {r['id']} — {r['nama_user']} | {r['kategori']}"):
                st.write(f"**Outlet:** {r['lokasi_outlet']}")
                st.write(f"**Tgl Request:** {tgl_request} | **Waktu Input:** {waktu_input}")
                if r['kategori'] == "ATK":
                    st.write(f"**Detail:** {r['jenis_barang']} ({r['quantity']} {r.get('satuan', '')})")
                elif r['kategori'] == "RTK":
                    st.write(f"**Detail:** {r['jenis_barang']} [{r['sub_kategori']}] — Qty: {r['quantity']}")
                elif r['kategori'] == "Perbaikan":
                    st.write(f"**Deskripsi:** {r.get('deskripsi_kerusakan', '-')} | Prioritas: {r.get('prioritas', '-')} | PIC: {r.get('pic_perbaikan', '-')}")

                col1, col2 = st.columns(2)
                if col1.button(f"✅ Approve", key=f"ap_{r['id']}", use_container_width=True):
                    try:
                        set_status(r['id'], "Approved", approved_by=st.session_state.user.get("email"))
                        st.success("✅ Disetujui!")
                        st.rerun()
                    except Exception as e:
                        st.error(f"❌ Gagal approve: {str(e)}")
                if col2.button(f"❌ Reject", key=f"rj_{r['id']}", use_container_width=True):
                    st.session_state.reject_id = r['id']
                    st.session_state.reject_reason = ""
                    st.rerun()
        st.markdown("---")
    else:
        st.info("✅ Tidak ada permintaan yang menunggu approval.")

    # === ✅ 2. RIWAYAT PERMINTAAN (SEMUA STATUS) — DIPERBAIKI POSISI ===
    st.markdown("### 📋 Riwayat Permintaan (Semua Status)")

    # Pisahkan berdasarkan kategori — tetap tampil lengkap
    df_atk = df_all[df_all['kategori'] == 'ATK']
    df_rtk = df_all[df_all['kategori'] == 'RTK']
    df_perbaikan = df_all[df_all['kategori'] == 'Perbaikan']

    cols_atk = ['id', 'timestamp', 'nama_user', 'lokasi_outlet', 'tanggal_request',
                'status', 'approved_by', 'approved_at', 'jenis_barang', 'quantity', 'satuan', 'alasan_penolakan']
    cols_rtk = ['id', 'timestamp', 'nama_user', 'lokasi_outlet', 'tanggal_request',
                'status', 'approved_by', 'approved_at', 'jenis_barang', 'sub_kategori', 'quantity', 'prioritas', 'alasan_penolakan']
    cols_perbaikan = ['id', 'timestamp', 'nama_user', 'lokasi_outlet', 'tanggal_request',
                      'status', 'approved_by', 'approved_at', 'deskripsi_kerusakan', 'prioritas', 'alasan_penolakan', 'pic_perbaikan']

    if not df_atk.empty:
        st.markdown("#### 🖊️ ATK")
        st.dataframe(df_atk[cols_atk], use_container_width=True)
    if not df_rtk.empty:
        st.markdown("#### 🛠️ RTK")
        st.dataframe(df_rtk[cols_rtk], use_container_width=True)
    if not df_perbaikan.empty:
        st.markdown("#### 🔧 Perbaikan")
        st.dataframe(df_perbaikan[cols_perbaikan], use_container_width=True)

    # === ✅ FORM REJECT (DIRENDER DI ATAS — SUDAH DIPERBAIKI SEBELUMNYA) ===
    if st.session_state.reject_id is not None:
        st.markdown("### 🚫 Konfirmasi Penolakan")
        target_perm = next((r for r in rows if r['id'] == st.session_state.reject_id), None)
        if target_perm:
            tgl_request = "-"
            if target_perm.get('tanggal_request'):
                try:
                    tgl_request = pd.to_datetime(target_perm['tanggal_request']).strftime('%d-%m-%Y')
                except:
                    tgl_request = str(target_perm['tanggal_request'])
            st.markdown(f"**User:** `{target_perm['nama_user']}` | **Outlet:** `{target_perm['lokasi_outlet']}`")
            st.markdown(f"**Tanggal Request:** `{tgl_request}` | **Kategori:** `{target_perm['kategori']}`")
            if target_perm['kategori'] == "Perbaikan":
                st.markdown(f"**Deskripsi Kerusakan:**\n> {target_perm.get('deskripsi_kerusakan', '-')}")
            else:
                st.markdown(f"**Detail Permintaan:** `{target_perm['jenis_barang']}`")

            alasan = st.text_area(
                "📝 Alasan Penolakan (wajib diisi)",
                value=st.session_state.reject_reason,
                key="reject_reason_input",
                height=100,
                placeholder="Contoh: Stok habis, tidak sesuai kebutuhan operasional, dll."
            )
            st.session_state.reject_reason = alasan

            col_a, col_b = st.columns([1, 1])
            with col_a:
                if st.button("📤 Kirim Penolakan", type="primary", use_container_width=True):
                    if not st.session_state.reject_reason.strip():
                        st.warning("⚠️ Alasan penolakan tidak boleh kosong.")
                    else:
                        try:
                            set_status(
                                st.session_state.reject_id,
                                "Rejected",
                                alasan=st.session_state.reject_reason.strip(),
                                approved_by=st.session_state.user.get("email")
                            )
                            st.success("✅ Permintaan berhasil ditolak.")
                            st.session_state.reject_id = None
                            st.session_state.reject_reason = ""
                            st.rerun()
                        except Exception as e:
                            st.error(f"❌ Gagal menolak: {str(e)}")
            with col_b:
                if st.button("↩️ Batal", use_container_width=True):
                    st.session_state.reject_id = None
                    st.session_state.reject_reason = ""
                    st.rerun()
        else:
            st.error("❌ Data permintaan tidak ditemukan.")
            st.session_state.reject_id = None
            st.rerun()
        st.markdown("---")

    # === ✅ 3. FILTER & EXPORT — DIPERBAIKI POSISI (PALING BAWAH) ===
    if is_admin(st.session_state.user):
        with st.expander("⚙️ Filter & Export Laporan (Admin)"):
            col_a, col_b, col_c, col_d, col_e = st.columns(5)
            with col_a:
                kategori_filter = st.selectbox(
                    "Kategori",
                    options=["Semua", "ATK", "RTK", "Perbaikan"],
                    key="export_kategori"
                )
            with col_b:
                status_filter = st.selectbox(
                    "Status",
                    options=["Semua", "Pending", "Approved", "Rejected"],
                    key="export_status"
                )
            with col_c:
                nama_filter = st.text_input("Nama (KO)", key="export_nama")
            with col_d:
                lokasi_filter = st.text_input("Lokasi Outlet", key="export_lokasi")
            with col_e:
                tanggal_dari = st.date_input("Dari Tanggal", value=None, key="export_dari")
                tanggal_sampai = st.date_input("Sampai Tanggal", value=None, key="export_sampai")

            if st.button("🔍 Tampilkan Data untuk Export", key="btn_export", type="primary"):
                conn = get_connection()
                cur = conn.cursor(dictionary=True)
                base_query = """
                    SELECT timestamp, email_user, nama_user, lokasi_outlet, 
                           tanggal_request, kategori, jenis_barang, quantity, satuan,
                           sub_kategori, deskripsi_kerusakan, prioritas, pic_perbaikan,
                           status, approved_by, approved_at, alasan_penolakan, id
                    FROM permintaan
                """
                conditions = []
                params = []
                if kategori_filter != "Semua":
                    conditions.append("kategori = %s")
                    params.append(kategori_filter)
                if status_filter != "Semua":
                    conditions.append("status = %s")
                    params.append(status_filter)
                if nama_filter.strip():
                    conditions.append("nama_user LIKE %s")
                    params.append(f"%{nama_filter.strip()}%")
                if lokasi_filter.strip():
                    conditions.append("lokasi_outlet LIKE %s")
                    params.append(f"%{lokasi_filter.strip()}%")
                if tanggal_dari:
                    conditions.append("tanggal_request >= %s")
                    params.append(tanggal_dari)
                if tanggal_sampai:
                    conditions.append("tanggal_request <= %s")
                    params.append(tanggal_sampai)

                query = base_query + (" WHERE " + " AND ".join(conditions) if conditions else "")
                query += " ORDER BY timestamp DESC"
                try:
                    cur.execute(query, params)
                    export_rows = cur.fetchall()
                    conn.close()
                    if export_rows:
                        df_export = prepare_export_df(export_rows)
                        df_export['id'] = [r['id'] for r in export_rows]

                        if 'timestamp' in df_export.columns:
                            df_export['timestamp'] = pd.to_datetime(df_export['timestamp'], errors='coerce').dt.strftime('%H:%M:%S').fillna("-")
                        if 'tanggal_request' in df_export.columns:
                            df_export['tanggal_request'] = pd.to_datetime(df_export['tanggal_request'], errors='coerce').dt.strftime('%d-%m-%Y').fillna("-")
                        if 'approved_at' in df_export.columns:
                            df_export['approved_at'] = pd.to_datetime(df_export['approved_at'], errors='coerce').dt.strftime('%H:%M:%S').fillna("-")

                        st.dataframe(df_export, use_container_width=True)

                        pdf_bytes = export_pdf_from_df(df_export, title="LAPORAN PERMINTAAN")
                        excel_bytes = export_excel_bytes(df_export)

                        col1, col2 = st.columns(2)
                        with col1:
                            st.download_button(
                                label="📄 Unduh PDF (Resmi)",
                                data=pdf_bytes,
                                file_name=f"Laporan_Permintaan_{datetime.now().strftime('%Y%m%d')}.pdf",
                                mime="application/pdf"
                            )
                        with col2:
                            st.download_button(
                                label="📊 Unduh Excel",
                                data=excel_bytes,
                                file_name=f"Laporan_Permintaan_{datetime.now().strftime('%Y%m%d')}.xlsx",
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                            )
                    else:
                        st.info("Tidak ada data sesuai filter.")
                except Exception as e:
                    st.error(f"❌ Gagal export: {str(e)}")
import io
import pandas as pd
from datetime import datetime

def page_riwayat():
    render_topbar()
    st.subheader("📜 Riwayat Permintaan Saya")

    user = st.session_state.user
    rows = get_user_history(user["email"])

    if not rows:
        st.info("Belum ada riwayat.")
        return

    df = pd.DataFrame(rows)

    # --- Tambahkan kolom Email & Nama User jika belum ada ---
    if "email_user" not in df.columns:
        df["email_user"] = user["email"]
    if "nama_user" not in df.columns:
        df["nama_user"] = user.get("nama_user", "(Tidak diketahui)")

    # --- Format kolom timestamp → hanya waktu (HH:MM:SS) ---
    if "timestamp" in df.columns:
        df["timestamp"] = pd.to_datetime(df["timestamp"], errors="coerce").dt.strftime("%H:%M:%S")

    # --- Format tanggal_request → DD-MM-YYYY ---
    if "tanggal_request" in df.columns:
        df["tanggal_request"] = pd.to_datetime(df["tanggal_request"], errors="coerce").dt.strftime("%d-%m-%Y")

    # --- Pilih kolom yang akan ditampilkan (tanpa 'id') ---
    # Urutkan agar kolom penting muncul di depan
    display_cols = [
        'timestamp', 'email_user', 'nama_user',
        'lokasi_outlet', 'tanggal_request', 'kategori',
        'jenis_barang', 'quantity', 'satuan', 'status'
    ]
    # Tambahkan 'alasan_penolakan' jika ada
    if 'alasan_penolakan' in df.columns:
        display_cols.append('alasan_penolakan')

    # Pastikan semua kolom yang dipilih ada di DataFrame
    available_cols = [col for col in display_cols if col in df.columns]
    df_display = df[available_cols].copy()

    # --- Tampilkan tabel ---
    st.dataframe(df_display, use_container_width=True)

    # --- Export ke Excel (tetap sertakan ID untuk referensi internal) ---
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Riwayat Permintaan")
        ws = writer.sheets["Riwayat Permintaan"]
        # Auto width untuk tiap kolom
        for i, col in enumerate(df.columns, 1):
            max_length = max(
                df[col].astype(str).map(len).max(),
                len(col)
            ) + 2
            ws.column_dimensions[get_column_letter(i)].width = max_length

    excel_data = output.getvalue()
    st.download_button(
        label="📊 Unduh Excel Riwayat",
        data=excel_data,
        file_name="riwayat_user.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

def page_notifikasi():
    render_topbar()
    st.subheader("🔔 Notifikasi")

    user = st.session_state.user
    notifs = fetch_notif(user["email"])

    if not notifs:
        st.info("Belum ada notifikasi.")
        return

    # Tombol "Tandai Semua Dibaca"
    col_mark, _ = st.columns([2, 6])
    with col_mark:
        if st.button("✅ Tandai Semua Dibaca", key="mark_all_read"):
            mark_all_notif_read(user["email"])
            st.success("Semua notifikasi telah ditandai sebagai dibaca.")
            st.rerun()

    st.markdown("<br>", unsafe_allow_html=True)

    for n in notifs:
        # Gunakan waktu_permintaan, bukan created_at
        waktu = pd.to_datetime(n['waktu_permintaan']).strftime('%Y-%m-%d %H:%M:%S') if n['waktu_permintaan'] else "-"

        # Tentukan status baca
        is_unread = n.get('status', '') == 'unread'
        status_label = "(Unread)" if is_unread else "(Read)"

        # Ambil pesan utama
        pesan_utama = n['pesan']

        # Jika ada alasan penolakan, pisahkan
        alasan_penolakan = ""
        if "ditolak" in pesan_utama.lower() or n.get('status') == 'Rejected':
            # Cek apakah ada alasan di dalam pesan atau dari database
            conn = get_connection()
            cur = conn.cursor()
            cur.execute("SELECT alasan_penolakan FROM permintaan WHERE id = %s", (n['id_pengajuan'],))
            res = cur.fetchone()
            if res and res[0]:
                alasan_penolakan = f"\nAlasan: {res[0]}"
            conn.close()

        # Buat teks notifikasi
        notif_text = f"{waktu}: {pesan_utama} {status_label}"
        if alasan_penolakan:
            notif_text += f"\n{alasan_penolakan}"

        # Gaya untuk notifikasi belum dibaca
        if is_unread:
            st.markdown(f"""
            <div style="
                background-color: #FFF8E1;
                border-left: 4px solid #FFC107;
                padding: 12px;
                margin-bottom: 8px;
                border-radius: 8px;
                font-weight: 600;
            ">
                {notif_text}
            </div>
            """, unsafe_allow_html=True)
        else:
            st.markdown(f"- {notif_text}", unsafe_allow_html=True)

# -------------------------
# ROUTER / MAIN
# -------------------------
def main():
    if st.session_state.user is None:
        page_login()
    else:
        user = st.session_state.user
        page = st.session_state.page

        # Redirect jika akses halaman ilegal
        if is_admin(user):
            if page in ["Form", "Riwayat"]:
                st.session_state.page = "Dashboard"
                st.rerun()
        else:
            if page in ["Approval"]:
                st.session_state.page = "Dashboard"
                st.rerun()

        # Render halaman
        if page == "Dashboard":
            page_dashboard()
        elif page == "Form":
            page_form()
        elif page == "Approval":
            page_approval()
        elif page == "Riwayat":
            page_riwayat()
        elif page == "Notifikasi":
            page_notifikasi()
        elif page == "Logout":
            st.session_state.clear()
            st.rerun()
        else:
            page_dashboard()

# Initialize default page if missing
if "page" not in st.session_state:
    st.session_state.page = "Login"
if "user" not in st.session_state:
    st.session_state.user = None

# Run
if __name__ == "__main__":
    main()

# Footer
st.markdown('<div class="footer">✨ Sistem Permintaan Kebutuhan — Lintas Shuttle</div>', unsafe_allow_html=True)