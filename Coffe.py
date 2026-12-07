# -*- coding: utf-8 -*-
"""
BREWDESK PRO - Gọi món QR + Quản lý quán (Streamlit)
- Khách: quét QR bàn -> chọn món -> gửi đơn -> thanh toán QR ngân hàng
- Chủ quán: dashboard, đơn real-time, thực đơn, khuyến mãi, hóa đơn có QR ngân hàng, sao lưu dữ liệu
Yêu cầu: xem requirements.txt (streamlit, pandas, openpyxl, pillow, qrcode[pil])
"""
import base64
import html as _html
import io
import json
import os
import sqlite3
import unicodedata
from datetime import datetime, timedelta, timezone

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

try:
    import qrcode
    HAS_QR = True
except Exception:
    HAS_QR = False
try:
    from PIL import Image
    HAS_PIL = True
except Exception:
    HAS_PIL = False

# ================= CẤU HÌNH =================
st.set_page_config(page_title="BrewDesk - Gọi Món & Quản Lý Quán", page_icon="☕",
                   layout="wide", initial_sidebar_state="collapsed")

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_FILE = os.environ.get("CAFE_DB_PATH", os.path.join(BASE_DIR, "cafe_data.db"))
VN_TZ = timezone(timedelta(hours=7))
DT_FMT = "%d/%m/%Y %H:%M:%S"
STATUSES = ["Mới", "Đang pha chế", "Hoàn thành", "Hủy"]
STATUS_ICON = {"Mới": "🔴", "Đang pha chế": "🟡", "Hoàn thành": "🟢", "Hủy": "⚫"}


def get_admin_pass():
    """Đặt mật khẩu trong Streamlit Cloud: Settings > Secrets:  ADMIN_PASS = "matkhau" """
    try:
        return str(st.secrets["ADMIN_PASS"])
    except Exception:
        return os.environ.get("ADMIN_PASS", "123456")


BANKS = {
    "MB Bank": "970422", "Vietcombank": "970436", "VietinBank": "970415", "BIDV": "970418",
    "Agribank": "970405", "Techcombank": "970407", "ACB": "970416", "VPBank": "970432",
    "TPBank": "970423", "Sacombank": "970403", "HDBank": "970437", "VIB": "970441",
    "SHB": "970443", "OCB": "970448", "MSB": "970426", "SeABank": "970440",
    "Eximbank": "970431", "LPBank": "970449", "Nam A Bank": "970428", "Bac A Bank": "970409",
}

DEFAULT_SETTINGS = {
    "shop_name": "BrewDesk Coffee", "shop_address": "", "shop_phone": "",
    "bank_name": "MB Bank", "account_no": "", "account_name": "",
    "qr_mode": "upload", "qr_image": "", "app_url": "", "local_url": "",
    "invoice_footer": "Cảm ơn quý khách! Hẹn gặp lại ☕",
}


# ================= TIỆN ÍCH =================
def now_vn():
    return datetime.now(VN_TZ)


def vnd(x):
    try:
        return f"{float(x):,.0f}".replace(",", ".") + " đ"
    except Exception:
        return "0 đ"


def esc(x):
    return _html.escape(str(x if x is not None else ""))


def strip_accents(s):
    s = unicodedata.normalize("NFD", str(s)).replace("đ", "d").replace("Đ", "D")
    return "".join(c for c in s if unicodedata.category(c) != "Mn")


_wmode = {}


def W(fn, *args, **kwargs):
    """Tương thích mọi phiên bản Streamlit (width='stretch' <-> use_container_width)."""
    name = getattr(fn, "__name__", str(fn))
    mode = _wmode.get(name)
    if mode in (None, "new"):
        try:
            r = fn(*args, width="stretch", **kwargs)
            _wmode[name] = "new"
            return r
        except Exception:
            if mode == "new":
                raise
            _wmode[name] = "old"
    return fn(*args, use_container_width=True, **kwargs)



def is_cloud():
    return os.path.exists("/mount/src") or bool(os.environ.get("STREAMLIT_SHARING_MODE")) or os.path.exists("/home/adminuser")


def get_local_ip():
    import socket
    try:
        sk = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        sk.connect(("8.8.8.8", 80))  # không gửi gói tin, chỉ để hệ điều hành chọn card mạng
        ip = sk.getsockname()[0]
        sk.close()
        return ip
    except Exception:
        try:
            return socket.gethostbyname(socket.gethostname())
        except Exception:
            return "127.0.0.1"


def server_port():
    try:
        return int(st.get_option("server.port") or 8501)
    except Exception:
        return 8501

# ================= GIAO DIỆN =================
st.markdown("""
<style>
.stApp { background:#f7f5f2; }
footer, #MainMenu { visibility:hidden; }
.block-container { padding-top:1rem; padding-bottom:6rem; max-width:1200px; }
.brand-banner { background:linear-gradient(135deg,#2c1810 0%,#5c3317 65%,#8c5228 100%); color:#fff;
  padding:16px 20px; border-radius:16px; margin-bottom:12px; box-shadow:0 6px 18px rgba(44,24,16,.14);
  display:flex; align-items:center; justify-content:space-between; flex-wrap:wrap; gap:8px; }
.brand-banner h1 { margin:0; font-size:1.35rem; font-weight:700; color:#fff; padding:0; }
.brand-banner p { margin:3px 0 0 0; font-size:.88rem; color:#f3e5d8; }
.table-badge { background:rgba(255,255,255,.16); border:1px solid rgba(255,255,255,.28);
  padding:6px 14px; border-radius:999px; font-weight:600; font-size:.88rem; }
div[data-testid="stVerticalBlockBorderWrapper"] { border-radius:14px !important; background:#fff !important;
  border:1px solid #e8e1d9 !important; box-shadow:0 2px 10px rgba(30,20,10,.04) !important; }
.prod-img { width:100%; height:150px; object-fit:cover; border-radius:10px; display:block; background:#f3ece4; }
.prod-ph { width:100%; height:150px; border-radius:10px; background:#f3ece4; display:flex;
  align-items:center; justify-content:center; font-size:2.4rem; }
.item-cat { display:inline-block; background:#f3ece4; color:#5c3317; font-size:.72rem; font-weight:600;
  padding:2px 8px; border-radius:999px; margin:6px 0 2px 0; }
.item-name { font-weight:600; line-height:1.25; margin:2px 0; color:#1f2937; }
.item-price { color:#b91c1c; font-weight:700; font-size:1rem; margin:2px 0 6px 0; }
.stButton > button, .stDownloadButton > button { border-radius:10px !important; font-weight:600 !important; min-height:44px !important; }
.cart-bar { position:fixed; left:0; right:0; bottom:0; z-index:999; background:#2c1810; color:#fff;
  padding:12px 76px 12px 16px; display:flex; justify-content:space-between; align-items:center;
  box-shadow:0 -4px 12px rgba(0,0,0,.2); font-size:.95rem; }
.cart-bar b { color:#ffd9a8; }
.pay-card { text-align:center; padding:8px; }
.pay-card img { max-width:260px; width:100%; border-radius:10px; border:1px solid #e8e1d9; }
.pay-info { font-size:.92rem; line-height:1.55; margin-top:6px; }
.status-pill { display:inline-block; padding:3px 10px; border-radius:999px; font-weight:600; font-size:.82rem; background:#f3ece4; }

div[data-testid="stMetric"] { background:#fff; border:1px solid #e8e1d9; border-radius:12px; padding:10px 14px; }
@media (min-width: 769px) {
  div[data-testid="stColumn"]:has(.side-mark), div[data-testid="column"]:has(.side-mark) {
      position:sticky; top:3.5rem; align-self:flex-start; max-height:calc(100vh - 4.5rem); overflow-y:auto; }
}
/* ===== MOBILE ===== */
@media (max-width: 640px) {
  .block-container { padding-left:.7rem; padding-right:.7rem; }
  .brand-banner h1 { font-size:1.12rem; }
  .prod-img, .prod-ph { height:105px; }
  /* Lưới sản phẩm: 2 cột trên điện thoại */
  div[data-testid="stHorizontalBlock"]:has(.prod-grid-mark):not(:has(.side-mark)) { flex-wrap:wrap !important; gap:.5rem !important; }
  div[data-testid="stHorizontalBlock"]:has(.prod-grid-mark):not(:has(.side-mark)) > div[data-testid="stColumn"],
  div[data-testid="stHorizontalBlock"]:has(.prod-grid-mark):not(:has(.side-mark)) > div[data-testid="column"] {
      flex:1 1 calc(50% - .5rem) !important; min-width:calc(50% - .5rem) !important; width:calc(50% - .5rem) !important; }
  /* Dòng giỏ hàng: giữ trên 1 hàng */
  div[data-testid="stHorizontalBlock"]:has(.cart-row-mark):not(:has(.side-mark)) { flex-wrap:nowrap !important; gap:.3rem !important; align-items:center; }
  div[data-testid="stHorizontalBlock"]:has(.cart-row-mark):not(:has(.side-mark)) > div[data-testid="stColumn"],
  div[data-testid="stHorizontalBlock"]:has(.cart-row-mark):not(:has(.side-mark)) > div[data-testid="column"] { min-width:0 !important; }
  .stButton > button { padding-left:.4rem; padding-right:.4rem; }
}

/* ===== GIAO DIỆN V3 ===== */
header[data-testid="stHeader"] { background:transparent; }
.sec-title { font-size:1.08rem; font-weight:700; color:#2c1810; margin:2px 0 8px; }
.brand-banner h1 a, .sec-title a { display:none; }
.cart-bar { display:none; }
.prod-wrap { position:relative; }
.prod-img, .prod-ph { height:auto !important; aspect-ratio:4/3; }
.qty-badge { position:absolute; top:8px; right:8px; background:#b91c1c; color:#fff; font-weight:700;
  font-size:.8rem; min-width:26px; text-align:center; padding:2px 8px; border-radius:999px; box-shadow:0 2px 6px rgba(0,0,0,.25); }
.item-name { min-height:2.5em; display:-webkit-box; -webkit-line-clamp:2; -webkit-box-orient:vertical; overflow:hidden; }
.stTabs [data-baseweb="tab-list"] { gap:4px; }
.stTabs [data-baseweb="tab"] { font-weight:600; padding:8px 14px; }
div[data-testid="stExpander"] { border-radius:12px; background:#fff; border:1px solid #e8e1d9; }
@media (max-width: 640px) { .cart-bar { display:flex; } .qty-badge { top:6px; right:6px; } }
</style>
""", unsafe_allow_html=True)


# ================= DATABASE =================
def get_connection():
    conn = sqlite3.connect(DB_FILE, check_same_thread=False, timeout=15)
    conn.row_factory = sqlite3.Row
    return conn


def run(sql, params=()):
    conn = get_connection()
    try:
        cur = conn.execute(sql, params)
        conn.commit()
        return cur.lastrowid
    finally:
        conn.close()


def read_df(sql, params=()):
    conn = get_connection()
    try:
        return pd.read_sql_query(sql, conn, params=params)
    finally:
        conn.close()


def _add_col(conn, table, col, ddl):
    cols = [r[1] for r in conn.execute(f"PRAGMA table_info({table})").fetchall()]
    if col not in cols:
        conn.execute(f"ALTER TABLE {table} ADD COLUMN {col} {ddl}")


def init_db():
    conn = get_connection()
    c = conn.cursor()
    c.execute('''CREATE TABLE IF NOT EXISTS menu (
        id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL, category TEXT,
        price REAL NOT NULL, image_path TEXT, is_available INTEGER DEFAULT 1)''')
    c.execute('''CREATE TABLE IF NOT EXISTS promos (
        code TEXT PRIMARY KEY, discount_percent REAL NOT NULL, description TEXT)''')
    c.execute('''CREATE TABLE IF NOT EXISTS orders (
        id INTEGER PRIMARY KEY AUTOINCREMENT, table_num TEXT NOT NULL, items_json TEXT NOT NULL,
        subtotal REAL NOT NULL, discount REAL DEFAULT 0, total REAL NOT NULL,
        payment_method TEXT, note TEXT, status TEXT DEFAULT 'Mới', created_at TEXT)''')
    c.execute('''CREATE TABLE IF NOT EXISTS settings (key TEXT PRIMARY KEY, value TEXT)''')
    _add_col(conn, "orders", "paid", "INTEGER DEFAULT 0")
    _add_col(conn, "orders", "pay_content", "TEXT")
    if c.execute("SELECT COUNT(*) FROM menu").fetchone()[0] == 0:
        sample = [
            ("Cà phê Sữa Đá", "Cà phê", 29000, "https://images.unsplash.com/photo-1559525839-b184a4d698c7?w=500", 1),
            ("Trà Đào Cam Sả", "Trà trái cây", 45000, "https://images.unsplash.com/photo-1556679343-c7306c1976bc?w=500", 1),
            ("Matcha Latte", "Đá xay & Latte", 49000, "https://images.unsplash.com/photo-1515823662972-da6a2e4d3002?w=500", 1),
            ("Bạc Xỉu", "Cà phê", 32000, "https://images.unsplash.com/photo-1461023058943-07fcbe16d735?w=500", 1),
            ("Nước Ép Cam Tươi", "Nước ép", 40000, "https://images.unsplash.com/photo-1613478223719-2ab802602423?w=500", 1),
        ]
        c.executemany("INSERT INTO menu (name, category, price, image_path, is_available) VALUES (?,?,?,?,?)", sample)
    if c.execute("SELECT COUNT(*) FROM promos").fetchone()[0] == 0:
        c.execute("INSERT INTO promos VALUES ('GIAM10', 10, 'Giảm 10%')")
        c.execute("INSERT INTO promos VALUES ('KHAI_TRUONG', 20, 'Giảm 20%')")
    conn.commit()
    conn.close()


init_db()


def get_settings():
    s = dict(DEFAULT_SETTINGS)
    try:
        for r in get_connection().execute("SELECT key, value FROM settings").fetchall():
            s[r["key"]] = r["value"]
    except Exception:
        pass
    return s


def save_settings(d):
    conn = get_connection()
    for k, v in d.items():
        conn.execute("INSERT OR REPLACE INTO settings (key, value) VALUES (?, ?)", (k, v))
    conn.commit()
    conn.close()


# ================= ẢNH =================
def process_image(data: bytes, max_side=640, fmt="JPEG"):
    """Thu nhỏ ảnh và trả về data-URI (lưu thẳng vào DB -> không mất khi Streamlit Cloud khởi động lại)."""
    if not HAS_PIL:
        mime = "image/png"
        return f"data:{mime};base64," + base64.b64encode(data).decode()
    img = Image.open(io.BytesIO(data))
    img.thumbnail((max_side, max_side))
    buf = io.BytesIO()
    if fmt == "JPEG":
        img = img.convert("RGB")
        img.save(buf, "JPEG", quality=82, optimize=True)
        mime = "image/jpeg"
    else:
        img = img.convert("RGBA") if img.mode in ("P", "LA") else img
        img.save(buf, "PNG", optimize=True)
        mime = "image/png"
    return f"data:{mime};base64," + base64.b64encode(buf.getvalue()).decode()


@st.cache_data(show_spinner=False)
def legacy_file_to_uri(path):
    try:
        with open(path, "rb") as f:
            return process_image(f.read())
    except Exception:
        return ""


def img_tag(src, qty=0):
    src = str(src or "").strip()
    if src and not src.startswith(("http", "data:")) and os.path.exists(src):
        src = legacy_file_to_uri(src)
    badge = f'<span class="qty-badge">×{qty}</span>' if qty else ""
    if src:
        return f'<div class="prod-wrap"><img class="prod-img" loading="lazy" src="{esc(src)}" alt="">{badge}</div>'
    return f'<div class="prod-wrap"><div class="prod-ph">☕</div>{badge}</div>'


# ================= VIETQR / THANH TOÁN =================
def _crc16(data: bytes):
    crc = 0xFFFF
    for b in data:
        crc ^= b << 8
        for _ in range(8):
            crc = ((crc << 1) ^ 0x1021) & 0xFFFF if crc & 0x8000 else (crc << 1) & 0xFFFF
    return crc


def _tlv(tag, val):
    return f"{tag}{len(val):02d}{val}"


def vietqr_payload(bank_bin, account_no, amount=None, info=""):
    merchant = _tlv("00", "A000000727") + _tlv("01", _tlv("00", bank_bin) + _tlv("01", account_no)) + _tlv("02", "QRIBFTTA")
    p = _tlv("00", "01") + _tlv("01", "12" if amount else "11") + _tlv("38", merchant) + _tlv("53", "704")
    if amount:
        p += _tlv("54", str(int(amount)))
    p += _tlv("58", "VN")
    if info:
        p += _tlv("62", _tlv("08", info[:25]))
    p += "6304"
    return p + f"{_crc16(p.encode()):04X}"


def make_qr_uri(text, box=8):
    if not HAS_QR:
        return ""
    qr = qrcode.QRCode(error_correction=qrcode.constants.ERROR_CORRECT_M, box_size=box, border=2)
    qr.add_data(text)
    qr.make(fit=True)
    buf = io.BytesIO()
    qr.make_image(fill_color="black", back_color="white").save(buf, "PNG")
    return "data:image/png;base64," + base64.b64encode(buf.getvalue()).decode()


def payment_qr_uri(s, amount, content):
    """Trả về (data_uri, loại). Ưu tiên theo cài đặt: ảnh QR tải lên / VietQR tự tạo."""
    can_dynamic = HAS_QR and s.get("account_no") and s.get("bank_name") in BANKS
    if s.get("qr_mode") == "upload" and s.get("qr_image"):
        return s["qr_image"], "upload"
    if can_dynamic:
        payload = vietqr_payload(BANKS[s["bank_name"]], s["account_no"].strip(), amount, strip_accents(content))
        return make_qr_uri(payload), "dynamic"
    if s.get("qr_image"):
        return s["qr_image"], "upload"
    return "", ""


def pay_content_for(order_id, table):
    t = strip_accents(table).replace("Ban ", "B").replace("Mang ve (Take-away)", "MV").replace(" ", "")
    return f"DH{order_id} {t}"[:25]


def payment_panel_html(s, amount, content):
    uri, kind = payment_qr_uri(s, amount, content)
    info = []
    if s.get("bank_name") and s.get("account_no"):
        info.append(f"🏦 <b>{esc(s['bank_name'])}</b>")
        info.append(f"STK: <b>{esc(s['account_no'])}</b>")
    if s.get("account_name"):
        info.append(f"Chủ TK: <b>{esc(s['account_name'].upper())}</b>")
    info.append(f"Số tiền: <b style='color:#b91c1c'>{vnd(amount)}</b>")
    info.append(f"Nội dung CK: <b>{esc(content)}</b>")
    img = f'<img src="{esc(uri)}" alt="QR">' if uri else "<div>⚠️ Quán chưa cài đặt mã QR ngân hàng.</div>"
    note = "" if kind == "dynamic" else ("<div style='font-size:.8rem;color:#6b7280'>Quét mã rồi nhập đúng số tiền & nội dung bên dưới.</div>" if uri else "")
    return f'<div class="pay-card">{img}<div class="pay-info">{"<br>".join(info)}</div>{note}</div>'


# ================= HÓA ĐƠN =================
def invoice_html(o, s):
    items = json.loads(o["items_json"])
    rows = "".join(
        f"<tr><td>{esc(it['name'])}<br><small>{vnd(it['price'])} × {it['qty']}</small></td>"
        f"<td class='r'>{vnd(it['price'] * it['qty'])}</td></tr>" for it in items)
    paid = bool(o.get("paid", 0))
    content = o.get("pay_content") or pay_content_for(o["id"], o["table_num"])
    qr_block = ""
    if (o.get("payment_method") == "Chuyển khoản QR" or s.get("account_no") or s.get("qr_image")) and not paid:
        qr_block = ("<div class='qr'><div class='t'>QUÉT MÃ ĐỂ THANH TOÁN</div>"
                    + payment_panel_html(s, o["total"], content) + "</div>")
    disc = f"<tr><td>Giảm giá</td><td class='r'>-{vnd(o['discount'])}</td></tr>" if float(o.get("discount") or 0) > 0 else ""
    note = f"<p><i>Ghi chú: {esc(o['note'])}</i></p>" if o.get("note") else ""
    return f"""<!DOCTYPE html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<style>
body{{font-family:Arial,Helvetica,sans-serif;background:#eee;margin:0;padding:10px;color:#111}}
.bill{{width:300px;max-width:100%;margin:0 auto;background:#fff;padding:14px 14px 18px;font-size:13px;box-shadow:0 2px 8px rgba(0,0,0,.15)}}
h2{{text-align:center;margin:0 0 2px;font-size:18px}} .c{{text-align:center}} .r{{text-align:right;white-space:nowrap;vertical-align:top}}
table{{width:100%;border-collapse:collapse}} td{{padding:4px 0;vertical-align:top}}
hr{{border:0;border-top:1px dashed #888;margin:8px 0}} small{{color:#555}}
.tot td{{font-weight:bold;font-size:15px;border-top:1px solid #000;padding-top:6px}}
.badge{{display:inline-block;border:2px solid {'#15803d' if paid else '#b91c1c'};color:{'#15803d' if paid else '#b91c1c'};padding:2px 10px;font-weight:bold;border-radius:6px;margin-top:6px}}
.pay-card{{text-align:center}} .pay-card img{{width:200px;max-width:100%}} .pay-info{{font-size:12px;line-height:1.5}}
.qr .t{{text-align:center;font-weight:bold;margin-bottom:4px}}
button{{display:block;margin:12px auto 0;padding:10px 22px;font-size:15px;border:0;border-radius:8px;background:#2c1810;color:#fff}}
@media print{{body{{background:#fff;padding:0}} .bill{{box-shadow:none;width:100%}} button{{display:none}}}}
</style></head><body><div class="bill">
<h2>{esc(s.get('shop_name'))}</h2>
<div class="c">{esc(s.get('shop_address'))}<br>{('ĐT: ' + esc(s['shop_phone'])) if s.get('shop_phone') else ''}</div><hr>
<div class="c"><b>HÓA ĐƠN #{o['id']}</b></div>
<div>Bàn: <b>{esc(o['table_num'])}</b><br>Thời gian: {esc(o['created_at'])}<br>Thanh toán: {esc(o.get('payment_method'))}</div><hr>
<table>{rows}</table><hr>
<table><tr><td>Tạm tính</td><td class="r">{vnd(o['subtotal'])}</td></tr>{disc}
<tr class="tot"><td>TỔNG CỘNG</td><td class="r">{vnd(o['total'])}</td></tr></table>
<div class="c"><span class="badge">{'ĐÃ THANH TOÁN' if paid else 'CHƯA THANH TOÁN'}</span></div>{note}
<hr>{qr_block}<hr><div class="c"><i>{esc(s.get('invoice_footer'))}</i></div>
</div><button onclick="window.print()">🖨️ In hóa đơn</button></body></html>"""


def show_invoice(order_row, s, key):
    o = dict(order_row)
    doc = invoice_html(o, s)
    components.html(doc, height=760, scrolling=True)
    W(st.download_button, "⬇️ Tải hóa đơn (HTML)", data=doc.encode("utf-8"),
      file_name=f"HoaDon_{o['id']}.html", mime="text/html", key=f"dl_inv_{key}")


# ================= EXCEL =================
def df_to_bytes(df, sheet="Data"):
    """Trả về (bytes, đuôi file, mime). Tự động dùng openpyxl / xlsxwriter, cuối cùng mới về CSV."""
    mime_x = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    for engine in ("openpyxl", "xlsxwriter"):
        try:
            out = io.BytesIO()
            with pd.ExcelWriter(out, engine=engine) as w:
                df.to_excel(w, index=False, sheet_name=sheet)
            return out.getvalue(), "xlsx", mime_x
        except Exception:
            continue
    return df.to_csv(index=False).encode("utf-8-sig"), "csv", "text/csv"


def download_table(label, df, basename, key, sheet="Data"):
    data, ext, mime = df_to_bytes(df, sheet)
    W(st.download_button, label if ext == "xlsx" else label.replace("Excel", "CSV"), data=data,
      file_name=f"{basename}.{ext}", mime=mime, key=key)


def normalize_excel_df(df):
    m = {}
    for col in df.columns:
        low = str(col).strip().lower()
        if low in ["ten_mon", "tên món", "name", "ten mon"]:
            m[col] = "Ten_Mon"
        elif low in ["danh_muc", "danh mục", "category", "danh muc"]:
            m[col] = "Danh_Muc"
        elif low in ["gia_tien", "giá tiền", "price", "gia tien", "giá"]:
            m[col] = "Gia_Tien"
        elif low in ["link_hinh_anh", "hình ảnh", "image", "hinh anh"]:
            m[col] = "Link_Hinh_Anh"
    return df.rename(columns=m)


# ================= ÂM THANH =================
def play_notification_sound():
    components.html("""<script>
    try{var ctx=new (window.AudioContext||window.webkitAudioContext)();
    function beep(f,d,t){setTimeout(function(){var o=ctx.createOscillator(),g=ctx.createGain();o.type="sine";o.frequency.value=f;
    o.connect(g);g.connect(ctx.destination);o.start();g.gain.exponentialRampToValueAtTime(0.00001,ctx.currentTime+d);o.stop(ctx.currentTime+d);},t);}
    beep(880,.3,0);beep(1108.73,.4,250);beep(1318.51,.6,500);}catch(e){}
    </script>""", height=0)


# ================= SESSION =================
qp = st.query_params
defaults = {"cart": {}, "is_admin": False, "last_order_count": None, "my_orders": [],
            "just_ordered": None, "view": "admin" if qp.get("admin") in ("1", "true") else "customer"}
for k, v in defaults.items():
    if k not in st.session_state:
        st.session_state[k] = v
SET = get_settings()


# ================= CALLBACKS GIỎ HÀNG =================
def cart_add(item_id, name, price):
    c = st.session_state.cart
    if item_id in c:
        c[item_id]["qty"] += 1
    else:
        c[item_id] = {"name": name, "price": float(price), "qty": 1}
    st.toast(f"Đã thêm {name}", icon="✅")


def cart_inc(item_id):
    st.session_state.cart[item_id]["qty"] += 1


def cart_dec(item_id):
    c = st.session_state.cart
    if item_id in c:
        c[item_id]["qty"] -= 1
        if c[item_id]["qty"] <= 0:
            del c[item_id]


def cart_del(item_id):
    st.session_state.cart.pop(item_id, None)


def goto(view):
    st.session_state.view = view


# ================= CARD ĐƠN HÀNG (KHÁCH) =================
def customer_order_card(order, s, prefix, show_pay_default=False):
    o = dict(order)
    icon = STATUS_ICON.get(o["status"], "⚪")
    paid = bool(o.get("paid"))
    with st.container(border=True):
        st.markdown(f"**Đơn #{o['id']}** · {esc(o['table_num'])} · {vnd(o['total'])}")
        st.markdown(f"<span class='status-pill'>{icon} {esc(o['status'])}</span> "
                    f"<span class='status-pill'>{'✅ Đã thanh toán' if paid else '⏳ Chưa thanh toán'}</span>",
                    unsafe_allow_html=True)
        st.caption(o["created_at"])
        if o["status"] != "Hủy" and not paid and o.get("payment_method") == "Chuyển khoản QR":
            if show_pay_default or st.toggle("💳 Hiện mã QR thanh toán", key=f"{prefix}_pay_{o['id']}"):
                content = o.get("pay_content") or pay_content_for(o["id"], o["table_num"])
                st.markdown(payment_panel_html(s, o["total"], content), unsafe_allow_html=True)
        if st.toggle("🧾 Xem hóa đơn", key=f"{prefix}_inv_{o['id']}"):
            show_invoice(o, s, f"{prefix}_{o['id']}")


# ==============================================================================
# KHÁCH GỌI MÓN
# ==============================================================================
def customer_view():
    tables = [f"Bàn {i:02d}" for i in range(1, 21)] + ["Mang về (Take-away)"]
    if "table_sel" not in st.session_state:
        t0 = qp.get("ban", "Bàn 01")
        st.session_state.table_sel = t0 if t0 in tables else tables[0]

    st.markdown(f"""<div class="brand-banner"><div><h1>☕ {esc(SET['shop_name'])}</h1>
        <p>Chọn đồ uống & gửi đơn trực tiếp tới quầy</p></div>
        <div class="table-badge">📍 {esc(st.session_state.table_sel)}</div></div>""", unsafe_allow_html=True)
    table = st.session_state.table_sel

    cart = st.session_state.cart
    n_items = sum(i["qty"] for i in cart.values())
    sub_all = sum(i["qty"] * i["price"] for i in cart.values())
    if n_items:
        st.markdown(f"<div class='cart-bar'><span>🛒 <b>{n_items}</b> món</span><span><a href='#gio-hang' style='color:#ffd9a8;text-decoration:none'>Tạm tính <b>{vnd(sub_all)}</b> · Xem giỏ ›</a></span></div>",
                    unsafe_allow_html=True)

    col_menu, col_side = st.columns([2.4, 1], gap="large")
    with col_side:
        with st.container(border=True):
            st.markdown("<span class='side-mark'></span>", unsafe_allow_html=True)
            st.subheader("🛒 Đơn của bạn", anchor="gio-hang")
            tab_cart, tab_my = st.tabs(["Giỏ hàng", "Đơn của tôi"])

    # ---------- THỰC ĐƠN ----------
    with col_menu:
        st.markdown("<div class='sec-title'>📋 Thực đơn</div>", unsafe_allow_html=True)
        tb1, tb2 = st.columns([1, 1.5])
        tb1.selectbox("📍 Số bàn", tables, key="table_sel")
        menu_df = read_df("SELECT * FROM menu WHERE is_available = 1 ORDER BY category, name")
        cats = ["Tất cả"] + [c for c in menu_df["category"].dropna().unique()]
        if hasattr(st, "pills"):
            sel = st.pills("Danh mục", cats, default="Tất cả", label_visibility="collapsed", key="cat_pills")
            selected_cat = sel or "Tất cả"
        else:
            selected_cat = st.selectbox("Danh mục", cats, label_visibility="collapsed")
        q = tb2.text_input("🔍 Tìm món", placeholder="Ví dụ: cà phê, trà đào...")
        fdf = menu_df if selected_cat == "Tất cả" else menu_df[menu_df["category"] == selected_cat]
        if q.strip():
            fdf = fdf[fdf["name"].str.contains(q.strip(), case=False, na=False, regex=False)]
        if fdf.empty:
            st.info("Không tìm thấy món phù hợp.")
        rows = list(fdf.to_dict("records"))
        PER = 3
        for start in range(0, len(rows), PER):
            cols = st.columns(PER)
            for col, row in zip(cols, rows[start:start + PER]):
                with col:
                    with st.container(border=True):
                        iid = str(row["id"])
                        qty = cart.get(iid, {}).get("qty", 0)
                        st.markdown(
                            f"<span class='prod-grid-mark'></span>{img_tag(row['image_path'], qty)}"
                            f"<div class='item-cat'>{esc(row['category'] or 'Đồ uống')}</div>"
                            f"<div class='item-name'>{esc(row['name'])}</div>"
                            f"<div class='item-price'>{vnd(row['price'])}</div>", unsafe_allow_html=True)
                        W(st.button, f"➕ Thêm ({qty})" if qty else "➕ Thêm", key=f"add_{iid}",
                          on_click=cart_add, args=(iid, row["name"], row["price"]))

    # ---------- GIỎ HÀNG ----------
    with tab_cart:
        jo = st.session_state.just_ordered
        if jo:
            res = read_df("SELECT * FROM orders WHERE id = ?", (int(jo),))
            if not res.empty:
                o = res.iloc[0]
                st.success(f"✅ Đã gửi đơn **#{o['id']}** cho **{o['table_num']}**! Quầy đang tiếp nhận.")
                customer_order_card(o, SET, "done", show_pay_default=True)
                W(st.button, "🆕 Đặt thêm món", key="btn_new_order",
                  on_click=lambda: st.session_state.update(just_ordered=None))
        if not jo:
            if not cart:
                st.info("Giỏ hàng trống. Chọn món bên thực đơn và bấm **➕ Thêm**.")
            else:
                subtotal = 0
                for iid, it in list(cart.items()):
                    line = it["price"] * it["qty"]
                    subtotal += line
                    with st.container():
                        c1, c2, c3, c4 = st.columns([5, 1.3, 1, 1.3])
                        c1.markdown(f"<span class='cart-row-mark'></span>**{esc(it['name'])}**<br>"
                                    f"<span style='color:#6b7280;font-size:.82rem'>{vnd(it['price'])} · <b>{vnd(line)}</b></span>",
                                    unsafe_allow_html=True)
                        c2.button("➖", key=f"dec_{iid}", on_click=cart_dec, args=(iid,))
                        c3.markdown(f"<div style='text-align:center;font-weight:700;padding-top:8px'>{it['qty']}</div>", unsafe_allow_html=True)
                        c4.button("➕", key=f"inc_{iid}", on_click=cart_inc, args=(iid,))
                st.divider()
                promo = st.text_input("🎟️ Mã khuyến mãi", placeholder="VD: GIAM10").strip().upper()
                discount, pct = 0.0, 0
                if promo:
                    pr = read_df("SELECT * FROM promos WHERE code = ?", (promo,))
                    if not pr.empty:
                        pct = float(pr.iloc[0]["discount_percent"])
                        discount = round(subtotal * pct / 100.0)
                        st.success(f"Áp dụng **{promo}** (-{pct:.0f}%): -{vnd(discount)}")
                    else:
                        st.warning("Mã không hợp lệ.")
                total = max(0.0, subtotal - discount)
                m1, m2 = st.columns(2)
                m1.metric("Tạm tính", vnd(subtotal))
                m2.metric("Giảm giá", "-" + vnd(discount))
                st.markdown(f"### 💰 Tổng: :red[{vnd(total)}]")
                note = st.text_input("📝 Ghi chú cho quầy", placeholder="Ít đá, ít ngọt...")
                pay = st.radio("💳 Thanh toán", ["Tiền mặt", "Chuyển khoản QR"], horizontal=True)
                if pay == "Chuyển khoản QR":
                    st.caption("Mã QR thanh toán (kèm số tiền & nội dung) sẽ hiện ngay sau khi gửi đơn.")
                if W(st.button, "🚀 GỬI ĐƠN GỌI MÓN", type="primary", key="btn_submit"):
                    ids = [int(k) for k in cart]
                    ph = ",".join("?" * len(ids))
                    cur = read_df(f"SELECT id, name, price FROM menu WHERE is_available = 1 AND id IN ({ph})", tuple(ids))
                    price_map = {str(r.id): (r.name, float(r.price)) for r in cur.itertuples()}
                    final_items = [{"name": price_map[k][0], "price": price_map[k][1], "qty": v["qty"]}
                                   for k, v in cart.items() if k in price_map]
                    if len(final_items) != len(cart):
                        st.warning("Một số món vừa hết hàng và đã bị loại khỏi đơn. Vui lòng kiểm tra lại giỏ.")
                    if final_items:
                        sub = sum(i["price"] * i["qty"] for i in final_items)
                        disc = round(sub * pct / 100.0) if pct else 0
                        tot = max(0.0, sub - disc)
                        oid = run("""INSERT INTO orders (table_num, items_json, subtotal, discount, total, payment_method,
                                     note, status, created_at, paid) VALUES (?,?,?,?,?,?,?, 'Mới', ?, 0)""",
                                  (table, json.dumps(final_items, ensure_ascii=False), sub, disc, tot, pay, note,
                                   now_vn().strftime(DT_FMT)))
                        run("UPDATE orders SET pay_content = ? WHERE id = ?", (pay_content_for(oid, table), oid))
                        st.session_state.cart = {}
                        st.session_state.my_orders.append(oid)
                        st.session_state.just_ordered = oid
                        st.rerun()

    # ---------- ĐƠN CỦA TÔI ----------
    with tab_my:
        @st.fragment(run_every="6s")
        def my_orders_view():
            ids = st.session_state.my_orders[-6:][::-1]
            if ids:
                ph = ",".join("?" * len(ids))
                df = read_df(f"SELECT * FROM orders WHERE id IN ({ph}) ORDER BY id DESC", tuple(ids))
                for _, o in df.iterrows():
                    customer_order_card(o, SET, "my")
            else:
                st.info("Bạn chưa đặt đơn nào trong phiên này.")
            with st.expander("🔍 Tra cứu theo mã đơn"):
                tid = st.number_input("Mã đơn", min_value=1, step=1, key="track_id")
                if st.button("Xem trạng thái", key="btn_track"):
                    res = read_df("SELECT * FROM orders WHERE id = ?", (int(tid),))
                    if res.empty:
                        st.warning("Không tìm thấy mã đơn này.")
                    else:
                        o = res.iloc[0]
                        st.info(f"**Đơn #{o['id']}** | {o['table_num']} | {STATUS_ICON.get(o['status'], '')} **{o['status']}**")
        my_orders_view()

    st.write("")
    st.button("🔐 Dành cho nhân viên", key="to_admin", on_click=goto, args=("admin",))


# ==============================================================================
# ADMIN
# ==============================================================================
def set_status(oid, key):
    run("UPDATE orders SET status = ? WHERE id = ?", (st.session_state[key], oid))


def set_paid(oid, key):
    run("UPDATE orders SET paid = ? WHERE id = ?", (1 if st.session_state[key] else 0, oid))


def admin_login():
    _, mid, _ = st.columns([1, 1.6, 1])
    with mid:
        st.markdown("""<div class="brand-banner"><div><h1>🔐 Đăng nhập quản lý</h1>
            <p>Đơn hàng, thực đơn, doanh thu & cài đặt</p></div></div>""", unsafe_allow_html=True)
        with st.container(border=True):
            pwd = st.text_input("Mật khẩu quản trị", type="password", placeholder="Nhập mật khẩu...")
            if W(st.button, "Đăng nhập", type="primary", key="btn_login"):
                if pwd == get_admin_pass():
                    st.session_state.is_admin = True
                    st.rerun()
                else:
                    st.error("Mật khẩu không đúng.")
        st.button("← Về trang gọi món", key="back_cust1", on_click=goto, args=("customer",))


def tab_dashboard():
    orders = read_df("SELECT * FROM orders WHERE status != 'Hủy'")
    if orders.empty:
        st.info("Chưa có dữ liệu đơn hàng.")
        return
    orders["dt"] = pd.to_datetime(orders["created_at"], format=DT_FMT, errors="coerce")
    today = now_vn().date()
    d_today = orders[orders["dt"].dt.date == today]
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("💰 Doanh thu hôm nay", vnd(d_today["total"].sum()))
    m2.metric("🧾 Đơn hôm nay", len(d_today))
    m3.metric("📈 Tổng doanh thu", vnd(orders["total"].sum()))
    m4.metric("🔴 Đơn mới", int((orders["status"] == "Mới").sum()))
    m5, m6, m7 = st.columns(3)
    m5.metric("💵 Giá trị TB / đơn", vnd(orders["total"].mean()))
    m6.metric("⏳ Chưa thanh toán", vnd(orders.loc[orders["paid"] == 0, "total"].sum()))
    m7.metric("✅ Đã thu", vnd(orders.loc[orders["paid"] == 1, "total"].sum()))
    st.divider()
    c1, c2 = st.columns(2)
    with c1:
        st.subheader("📅 Doanh thu 7 ngày")
        rng = [today - timedelta(days=i) for i in range(6, -1, -1)]
        by_day = orders.groupby(orders["dt"].dt.date)["total"].sum().reindex(rng, fill_value=0)
        by_day.index = [d.strftime("%d/%m") for d in rng]
        st.bar_chart(by_day, color="#5c3317")
    with c2:
        st.subheader("🏆 Top 5 món bán chạy")
        allit = []
        for js in orders["items_json"]:
            allit.extend(json.loads(js))
        di = pd.DataFrame(allit)
        if not di.empty:
            st.bar_chart(di.groupby("name")["qty"].sum().nlargest(5), color="#b91c1c")
    c3, c4 = st.columns(2)
    with c3:
        st.subheader("⏰ Đơn theo giờ")
        h = orders["dt"].dt.hour.value_counts().reindex(range(24), fill_value=0).sort_index()
        st.bar_chart(h, color="#8c5228")
    with c4:
        st.subheader("💳 Theo hình thức thanh toán")
        st.bar_chart(orders.groupby("payment_method")["total"].sum(), color="#2c1810")
    st.divider()
    out = orders.drop(columns=["dt", "items_json"], errors="ignore")
    download_table("📊 Xuất báo cáo đơn hàng (Excel)", out, "BaoCao_DonHang", "dl_orders", "Orders")


def tab_orders():
    f1, f2, f3 = st.columns([2, 1.3, 1])
    stat_f = f1.multiselect("Trạng thái", STATUSES, default=["Mới", "Đang pha chế"], key="f_status")
    day_f = f2.selectbox("Thời gian", ["Hôm nay", "Tất cả"], key="f_day")
    id_f = f3.text_input("Mã đơn", key="f_id")

    @st.fragment(run_every="5s")
    def live(stat_f, day_f, id_f):
        df = read_df("SELECT * FROM orders ORDER BY id DESC")
        cnt = len(df)
        if st.session_state.last_order_count is not None and cnt > st.session_state.last_order_count:
            play_notification_sound()
            st.toast("🔔 CÓ ĐƠN HÀNG MỚI!", icon="🚨")
        st.session_state.last_order_count = cnt
        k1, k2, k3 = st.columns(3)
        k1.metric("Đơn mới", int((df["status"] == "Mới").sum()))
        k2.metric("Đang pha chế", int((df["status"] == "Đang pha chế").sum()))
        k3.metric("Hoàn thành", int((df["status"] == "Hoàn thành").sum()))
        v = df
        if stat_f:
            v = v[v["status"].isin(stat_f)]
        if day_f == "Hôm nay":
            v = v[v["created_at"].str.startswith(now_vn().strftime("%d/%m/%Y"))]
        if id_f.strip().isdigit():
            v = v[v["id"] == int(id_f.strip())]
        if v.empty:
            st.info("Không có đơn phù hợp bộ lọc.")
            return
        for _, o in v.head(40).iterrows():
            oid = int(o["id"])
            with st.expander(f"{STATUS_ICON.get(o['status'], '⚪')} #{oid} · {o['table_num']} · {vnd(o['total'])} · "
                             f"{'✅' if o['paid'] else '⏳'} · {o['created_at']}", expanded=(o["status"] == "Mới")):
                a, b = st.columns([2, 1.2])
                with a:
                    for it in json.loads(o["items_json"]):
                        st.write(f"• **{it['name']}** × {it['qty']} — *{vnd(it['price'] * it['qty'])}*")
                    if o["note"]:
                        st.warning(f"📝 {o['note']}")
                with b:
                    st.write(f"**Thanh toán:** {o['payment_method']}")
                    st.markdown(f"**Tổng:** :red[{vnd(o['total'])}]")
                    kst, kpd = f"st_{oid}", f"pd_{oid}"
                    st.selectbox("Trạng thái", STATUSES, index=STATUSES.index(o["status"]) if o["status"] in STATUSES else 0,
                                 key=kst, on_change=set_status, args=(oid, kst))
                    st.toggle("Đã thanh toán", value=bool(o["paid"]), key=kpd, on_change=set_paid, args=(oid, kpd))
                if st.toggle("🧾 Xem / in hóa đơn", key=f"ai_{oid}"):
                    show_invoice(o, SET, f"a{oid}")
    live(stat_f, day_f, id_f)


def tab_menu():
    ca, cb = st.columns(2, gap="large")
    with ca:
        with st.container(border=True):
            st.subheader("➕ Thêm món mới")
            with st.form("add_item", clear_on_submit=True):
                n = st.text_input("Tên đồ uống *")
                cats = ["Cà phê", "Trà trái cây", "Trà sữa", "Đá xay & Latte", "Nước ép", "Khác"]
                exist = read_df("SELECT DISTINCT category FROM menu")["category"].dropna().tolist()
                cat = st.selectbox("Danh mục", sorted(set(cats + exist)))
                price = st.number_input("Giá bán (VNĐ) *", min_value=0, step=1000, value=30000)
                f = st.file_uploader("Tải ảnh lên", type=["jpg", "jpeg", "png", "webp"])
                url = st.text_input("Hoặc nhập link ảnh (URL)")
                if W(st.form_submit_button, "Lưu món mới", type="primary"):
                    if n.strip():
                        img = process_image(f.getvalue()) if f else url.strip()
                        run("INSERT INTO menu (name, category, price, image_path) VALUES (?,?,?,?)", (n.strip(), cat, price, img))
                        st.success(f"Đã thêm **{n}**.")
                    else:
                        st.error("Vui lòng nhập tên món.")
    with cb:
        with st.container(border=True):
            st.subheader("📥 Import / Export Excel")
            sample = pd.DataFrame({"Ten_Mon": ["Trà Vải Nhài", "Cà Phê Muối"], "Danh_Muc": ["Trà trái cây", "Cà phê"],
                                   "Gia_Tien": [42000, 35000], "Link_Hinh_Anh": ["", ""]})
            download_table("📄 Tải file Excel mẫu", sample, "Mau_Import_Menu", "dl_sample", "Menu")
            mode = st.radio("Cách import", ["Thêm vào thực đơn", "Thay thế toàn bộ"], horizontal=True)
            xf = st.file_uploader("Chọn file Excel (.xlsx)", type=["xlsx"], key="xl_up")
            if xf and W(st.button, "🚀 Import", type="primary", key="btn_imp"):
                try:
                    d = normalize_excel_df(pd.read_excel(xf))
                    if "Ten_Mon" not in d or "Gia_Tien" not in d:
                        st.error("File thiếu cột Ten_Mon hoặc Gia_Tien.")
                    else:
                        if mode == "Thay thế toàn bộ":
                            run("DELETE FROM menu")
                        cnt = 0
                        for _, r in d.iterrows():
                            if pd.notna(r.get("Ten_Mon")) and pd.notna(r.get("Gia_Tien")):
                                cat = r.get("Danh_Muc")
                                cat = str(cat).strip() if pd.notna(cat) else "Khác"
                                img = r.get("Link_Hinh_Anh")
                                img = str(img).strip() if pd.notna(img) else ""
                                run("INSERT INTO menu (name, category, price, image_path) VALUES (?,?,?,?)",
                                    (str(r["Ten_Mon"]).strip(), cat, float(r["Gia_Tien"]), img))
                                cnt += 1
                        st.success(f"Đã import **{cnt}** món.")
                except Exception as e:
                    st.error(f"Lỗi đọc file: {e}")
            cur = read_df("SELECT name AS Ten_Mon, category AS Danh_Muc, price AS Gia_Tien FROM menu")
            download_table("📤 Xuất thực đơn hiện tại (Excel)", cur, "ThucDon", "dl_menu", "Menu")

    st.divider()
    st.subheader("📋 Chỉnh sửa thực đơn")
    m = read_df("SELECT id, name, category, price, is_available FROM menu ORDER BY id DESC")
    m["is_available"] = m["is_available"].fillna(1).astype(int).astype(bool)
    m["Xóa"] = False
    edited = W(st.data_editor, m, hide_index=True, key="menu_editor", disabled=["id"], column_config={
        "id": st.column_config.NumberColumn("ID"), "name": st.column_config.TextColumn("Tên món"),
        "category": st.column_config.TextColumn("Danh mục"),
        "price": st.column_config.NumberColumn("Giá (đ)", step=1000, format="%d"),
        "is_available": st.column_config.CheckboxColumn("Đang bán"), "Xóa": st.column_config.CheckboxColumn("Xóa?")})
    if W(st.button, "💾 Lưu thay đổi thực đơn", type="primary", key="btn_save_menu"):
        conn = get_connection()
        for _, r in edited.iterrows():
            if r["Xóa"]:
                conn.execute("DELETE FROM menu WHERE id = ?", (int(r["id"]),))
            else:
                conn.execute("UPDATE menu SET name=?, category=?, price=?, is_available=? WHERE id=?",
                             (str(r["name"]).strip(), r["category"], float(r["price"]), 1 if r["is_available"] else 0, int(r["id"])))
        conn.commit()
        conn.close()
        st.success("Đã lưu.")
        st.rerun()
    with st.expander("🖼️ Đổi ảnh cho món"):
        if not m.empty:
            opts = {f"#{r.id} {r.name}": int(r.id) for r in m.itertuples()}
            pick = st.selectbox("Chọn món", list(opts))
            nf = st.file_uploader("Ảnh mới", type=["jpg", "jpeg", "png", "webp"], key="img_change")
            if nf and W(st.button, "Cập nhật ảnh", key="btn_img"):
                run("UPDATE menu SET image_path = ? WHERE id = ?", (process_image(nf.getvalue()), opts[pick]))
                st.success("Đã cập nhật ảnh.")


def tab_promo():
    with st.container(border=True):
        st.subheader("🎟️ Tạo / sửa mã khuyến mãi")
        c1, c2, c3 = st.columns(3)
        code = c1.text_input("Mã", key="p_code").strip().upper()
        pct = c2.number_input("Giảm (%)", min_value=1, max_value=100, value=10, key="p_pct")
        desc = c3.text_input("Mô tả", key="p_desc")
        if W(st.button, "Lưu mã", type="primary", key="btn_promo"):
            if code:
                run("INSERT OR REPLACE INTO promos VALUES (?,?,?)", (code, pct, desc))
                st.success(f"Đã lưu mã **{code}**.")
    p = read_df("SELECT * FROM promos")
    W(st.dataframe, p, hide_index=True)
    if not p.empty:
        d1, d2 = st.columns([2, 1])
        dc = d1.selectbox("Xóa mã", p["code"].tolist(), key="del_code")
        if d2.button("🗑️ Xóa mã", key="btn_delp"):
            run("DELETE FROM promos WHERE code = ?", (dc,))
            st.rerun()


def tab_settings():
    st.subheader("🏪 Thông tin quán (hiện trên hóa đơn)")
    with st.form("shop_form"):
        a, b = st.columns(2)
        name = a.text_input("Tên quán", SET["shop_name"])
        phone = b.text_input("Số điện thoại", SET["shop_phone"])
        addr = st.text_input("Địa chỉ", SET["shop_address"])
        foot = st.text_input("Lời cảm ơn cuối hóa đơn", SET["invoice_footer"])
        if W(st.form_submit_button, "💾 Lưu thông tin quán", type="primary"):
            save_settings({"shop_name": name, "shop_phone": phone, "shop_address": addr, "invoice_footer": foot})
            st.success("Đã lưu.")
            st.rerun()

    st.divider()
    st.subheader("🏦 Tài khoản ngân hàng & mã QR thanh toán")
    with st.container(border=True):
        a, b = st.columns(2)
        bank_names = list(BANKS)
        bank = a.selectbox("Ngân hàng", bank_names, index=bank_names.index(SET["bank_name"]) if SET["bank_name"] in BANKS else 0, key="s_bank")
        acc = b.text_input("Số tài khoản", SET["account_no"], key="s_acc")
        accn = st.text_input("Tên chủ tài khoản (không dấu)", SET["account_name"], key="s_accn")
        mode_lbl = {"upload": "🖼️ Dùng ảnh QR tôi tải lên", "dynamic": "⚡ Tự tạo VietQR theo từng hóa đơn (có sẵn số tiền & nội dung)"}
        mode = st.radio("Kiểu mã QR trên hóa đơn", list(mode_lbl), format_func=lambda k: mode_lbl[k],
                        index=0 if SET["qr_mode"] == "upload" else 1, key="s_mode")
        qf = st.file_uploader("Tải ảnh mã QR ngân hàng (PNG/JPG)", type=["png", "jpg", "jpeg", "webp"], key="s_qrfile")
        if SET["qr_image"] and not qf:
            st.markdown(f"<div class='pay-card'><img src='{esc(SET['qr_image'])}' style='max-width:180px'><div class='pay-info'>QR đang dùng</div></div>",
                        unsafe_allow_html=True)
        if mode == "dynamic" and not HAS_QR:
            st.error("Thiếu thư viện qrcode. Thêm `qrcode[pil]` vào requirements.txt.")
        if W(st.button, "💾 Lưu cài đặt ngân hàng", type="primary", key="btn_bank"):
            d = {"bank_name": bank, "account_no": acc.strip(), "account_name": accn.strip(), "qr_mode": mode}
            if qf:
                d["qr_image"] = process_image(qf.getvalue(), max_side=900, fmt="PNG")
            save_settings(d)
            st.success("Đã lưu.")
            st.rerun()
        if SET["qr_image"] and st.button("🗑️ Xóa ảnh QR đã tải", key="btn_delqr"):
            save_settings({"qr_image": ""})
            st.rerun()
        st.markdown("**Xem trước phần thanh toán trên hóa đơn**")
        st.markdown(payment_panel_html(SET, 50000, "DH0 B01"), unsafe_allow_html=True)

    st.divider()
    st.subheader("🌐 Địa chỉ truy cập & QR bàn")
    with st.container(border=True):
        on_cloud = is_cloud()
        auto_local = "" if on_cloud else f"http://{get_local_ip()}:{server_port()}"
        c1, c2 = st.columns(2)
        online = c1.text_input("🌍 Link online (mọi mạng, 4G/5G)", SET["app_url"],
                               placeholder="https://cafetrongphuoc.streamlit.app", key="s_url")
        local = c2.text_input("🏠 Link nội bộ IP:port (cùng Wi-Fi quán)", SET["local_url"] or auto_local,
                              placeholder="http://192.168.1.10:8501", key="s_local")
        if on_cloud:
            st.caption("Bạn đang mở bản online. Hãy mở bản chạy trên máy quán để IP:port được tự nhận, hoặc nhập tay link nội bộ.")
        else:
            st.caption(f"Máy này đang có địa chỉ nội bộ: **{auto_local}**. Điện thoại cùng Wi-Fi mở địa chỉ này.")
        if st.button("💾 Lưu link", key="btn_url"):
            save_settings({"app_url": online.strip().rstrip("/"), "local_url": local.strip().rstrip("/")})
            st.rerun()
        links = {}
        if SET["app_url"]:
            links["🌍 Online"] = SET["app_url"]
        if SET["local_url"]:
            links["🏠 Nội bộ (IP:port)"] = SET["local_url"]
        if links and HAS_QR:
            kind = st.radio("Tạo QR theo link", list(links), horizontal=True, key="qr_kind")
            tb = st.selectbox("Chọn bàn", [f"Bàn {i:02d}" for i in range(1, 21)] + ["Mang về (Take-away)"], key="qr_tb")
            link = f"{links[kind]}/?ban={tb.replace(' ', '%20')}"
            uri = make_qr_uri(link, box=10)
            st.markdown(f"<div class='pay-card'><img src='{uri}'><div class='pay-info'><b>{esc(tb)}</b><br><small>{esc(link)}</small></div></div>",
                        unsafe_allow_html=True)
            W(st.download_button, "⬇️ Tải QR bàn (PNG)", data=base64.b64decode(uri.split(",")[1]),
              file_name=f"QR_{strip_accents(tb).replace(' ', '_')}.png", mime="image/png", key="dl_tbqr")
        elif not links:
            st.caption("Nhập ít nhất một link rồi bấm Lưu để tạo QR cho từng bàn.")

    st.divider()
    st.subheader("💾 Sao lưu & khôi phục dữ liệu")
    st.warning("Streamlit Cloud **xóa file dữ liệu khi ứng dụng khởi động lại**. Hãy tải bản sao lưu thường xuyên (mỗi cuối ngày).")
    try:
        with open(DB_FILE, "rb") as f:
            W(st.download_button, "⬇️ Tải bản sao lưu (.db)", data=f.read(),
              file_name=f"cafe_backup_{now_vn().strftime('%Y%m%d_%H%M')}.db", mime="application/octet-stream", key="dl_db")
    except Exception as e:
        st.error(f"Không đọc được DB: {e}")
    rf = st.file_uploader("Khôi phục từ file .db", type=["db"], key="restore")
    if rf and W(st.button, "♻️ Khôi phục (ghi đè dữ liệu hiện tại)", key="btn_restore"):
        data = rf.getvalue()
        tmp = DB_FILE + ".tmp"
        with open(tmp, "wb") as f:
            f.write(data)
        try:
            c = sqlite3.connect(tmp)
            names = {r[0] for r in c.execute("SELECT name FROM sqlite_master WHERE type='table'")}
            c.close()
            if {"menu", "orders"} <= names:
                os.replace(tmp, DB_FILE)
                init_db()
                st.success("Đã khôi phục dữ liệu.")
                st.rerun()
            else:
                os.remove(tmp)
                st.error("File không phải bản sao lưu hợp lệ.")
        except Exception as e:
            st.error(f"Lỗi: {e}")


def admin_view():
    if not st.session_state.is_admin:
        admin_login()
        return
    st.markdown(f"""<div class="brand-banner"><div><h1>🛎️ {esc(SET['shop_name'])} · Quản lý</h1>
        <p>Theo dõi đơn real-time & vận hành · {now_vn().strftime('%d/%m/%Y')}</p></div></div>""", unsafe_allow_html=True)
    _sp, h2, h3 = st.columns([5, 1.4, 1.2])
    h2.button("← Trang khách", key="back_cust2", on_click=goto, args=("customer",))
    if h3.button("Đăng xuất", key="logout"):
        st.session_state.is_admin = False
        st.session_state.view = "customer"
        st.rerun()
    t1, t2, t3, t4, t5 = st.tabs(["📊 Dashboard", "🔔 Đơn hàng", "🍹 Thực đơn", "🎟️ Khuyến mãi", "⚙️ Cài đặt"])
    with t1:
        tab_dashboard()
    with t2:
        tab_orders()
    with t3:
        tab_menu()
    with t4:
        tab_promo()
    with t5:
        tab_settings()


# ================= CHẠY =================
try:
    if st.session_state.view == "admin":
        admin_view()
    else:
        customer_view()
except Exception as _e:
    st.error("⚠️ Ứng dụng gặp lỗi. Chi tiết bên dưới (hãy chụp gửi người hỗ trợ).")
    st.exception(_e)
