# -*- coding: utf-8 -*-
"""
BREWDESK PRO - Gọi món QR + Quản lý quán (Streamlit)
- Khách: quét QR bàn -> chọn món -> gửi đơn -> thanh toán QR ngân hàng
- Chủ quán: dashboard, đơn real-time, thực đơn, khuyến mãi, hóa đơn có QR ngân hàng, sao lưu dữ liệu
Yêu cầu: xem requirements.txt (streamlit, pandas, openpyxl, pillow, qrcode[pil])

Cập nhật V9 PRO:
- Bill cộng dồn theo từng bàn: đặt thêm món thì cộng vào bill bàn đó; khách xem được bill gộp + QR cả bàn
- Ô chọn Số bàn hiển thị 🟢 Trống / 🔴 Chưa thanh toán (kèm số tiền); quầy có dải trạng thái bàn + tab 🪑 Bill bàn (thu tiền cả bàn 1 chạm)
- Bấm vào ô số bàn (🟢/🔴) ở quầy để mở ngay bill gộp của bàn đó; Thu tiền cả bàn 1 lần từ Pha chế / Chi tiết / Bill bàn
- Gửi đơn xong tự quay về tab Thực đơn (có thanh xác nhận + nút xem đơn)
- Pha chế: nút ✅ Đã pha xong tất cả (có bước xác nhận)
- Thực đơn: quản lý Danh mục — thêm từng cái, import file (.xlsx/.csv/.txt), đổi tên, xóa danh mục trống
- Chữ trong nút / ô / thanh chọn tự xuống dòng, không bị cắt
- Gộp "Chi tiết · In bill" và "Bill bàn" thành một tab: bill tính cho cả bàn, có Giảm %, Giảm thẳng, Mã khuyến mãi, Cập nhật hóa đơn, Thu cả bàn
- Giỏ hàng: có nút 🚀 GỬI ĐƠN nổi ở cuối màn hình (không cần cuộn xuống)
- Chi tiết · In bill: thanh lọc Tất cả / Chưa thanh toán / Đã thanh toán
- Màn hình pha chế chỉ hiện đơn đang chờ; đơn Hoàn thành tự chuyển sang tab 🕘 Lịch sử đơn (bên cạnh Chi tiết · In bill)
- Bấm 💵 Đã thu (hoặc bật "Đã thanh toán") sẽ có tiếng báo + đọc "Bàn X đã thu tiền"; chọn tiếng riêng trong Cài đặt

Cập nhật V8 PRO:
- Tìm đơn theo số bàn: gõ 02 -> Bàn 02, gõ #15 -> đơn số 15
- Đọc đơn bằng giọng nói tiếng Việt: đọc số bàn + từng món, hàng đợi đơn trước đọc trước
- Ảnh món lưu trong thư mục images/ với tên theo tên món (VD: images/Bạc xỉu.jpg)
- Xuất / nhập Excel có ảnh nằm trong ô (ảnh chèn trong ô, Place in Cell, WPS DISPIMG hoặc link)
- Tự đổi màu chữ theo nền: nền đậm -> chữ trắng (chế độ Sáng / Tối / Theo điện thoại)

Cập nhật V7 PRO:
- Giao diện mobile-first mới: thanh điều hướng dính, lưới món 2 cột, thanh giỏ hàng nổi, chọn màu chủ đạo
- Âm thanh: tải file âm thanh riêng (MP3/WAV/OGG/M4A), thư viện âm thanh, âm lượng, số lần lặp,
  tiếng riêng cho đơn mới và cho khách gọi nhân viên
- Khách: gọi nhân viên / xin thanh toán, thanh tiến trình đơn, tự hủy đơn khi quầy chưa pha, nhãn "Bán chạy", mô tả món
- Quầy: màn hình pha chế (KDS) bấm 1 chạm, cảnh báo đơn chờ lâu, tạm ngưng nhận đơn, lọc theo bàn
- Báo cáo: chọn khoảng thời gian, so sánh kỳ trước, doanh thu theo danh mục, báo cáo chốt ca xuất Excel
- Bảo mật: mật khẩu được băm (SHA-256), khóa tạm 60s khi nhập sai 5 lần

Cập nhật trước:
- Giao diện rõ ràng, tương phản cao, không bị cắt chữ
- Ô tìm món: danh sách gợi ý kèm ảnh + giá khi gõ gần đúng tên
- Thực đơn bố cục lưới hàng/cột rõ ràng
- Cài đặt: đổi mật khẩu admin, đổi tiếng báo đơn, đổi màu/ảnh nền, đặt số bàn mặc định
- Hóa đơn: luôn có mã QR ngân hàng ở bên dưới để khách quét chuyển khoản
- Đơn hàng: chỉnh giảm giá trực tiếp (giá khuyến mãi) + mã khuyến mãi cho từng bàn trước khi in
"""
import base64
import hashlib
import html as _html
import io
import json
import os
import re
import sqlite3
import urllib.request
import zipfile
import posixpath
import xml.etree.ElementTree as ET
import time
import unicodedata
from datetime import datetime, timedelta, timezone

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

try:
    import altair as alt
    HAS_ALT = True
except Exception:
    HAS_ALT = False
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


# ================= GHI NHỚ ĐĂNG NHẬP AN TOÀN =================
REMEMBER_FILE = os.path.join(BASE_DIR, ".brewdesk_remember.dat")

def _dpapi_crypt(raw: bytes, protect=True):
    """Mã hóa/giải mã bằng Windows DPAPI; chỉ tài khoản Windows hiện tại giải mã được."""
    if os.name != "nt":
        return None
    import ctypes
    from ctypes import wintypes

    class DATA_BLOB(ctypes.Structure):
        _fields_ = [("cbData", wintypes.DWORD),
                    ("pbData", ctypes.POINTER(ctypes.c_byte))]

    buf = ctypes.create_string_buffer(raw)
    in_blob = DATA_BLOB(len(raw), ctypes.cast(buf, ctypes.POINTER(ctypes.c_byte)))
    out_blob = DATA_BLOB()
    crypt32 = ctypes.WinDLL("Crypt32", use_last_error=True)
    kernel32 = ctypes.WinDLL("Kernel32", use_last_error=True)
    if protect:
        ok = crypt32.CryptProtectData(ctypes.byref(in_blob), None, None, None, None, 0,
                                      ctypes.byref(out_blob))
    else:
        ok = crypt32.CryptUnprotectData(ctypes.byref(in_blob), None, None, None, None, 0,
                                        ctypes.byref(out_blob))
    if not ok:
        raise OSError(ctypes.get_last_error(), "Windows DPAPI không thể xử lý thông tin đăng nhập")
    try:
        return ctypes.string_at(out_blob.pbData, out_blob.cbData)
    finally:
        kernel32.LocalFree(out_blob.pbData)


def load_remembered_login():
    if os.name != "nt" or not os.path.isfile(REMEMBER_FILE):
        return {"username": "", "password": ""}
    try:
        with open(REMEMBER_FILE, "rb") as f:
            encrypted = f.read()
        raw = _dpapi_crypt(encrypted, protect=False)
        data = json.loads(raw.decode("utf-8"))
        return {"username": str(data.get("username", "")),
                "password": str(data.get("password", ""))}
    except Exception:
        try:
            os.remove(REMEMBER_FILE)
        except Exception:
            pass
        return {"username": "", "password": ""}


def save_remembered_login(username, password):
    if os.name != "nt":
        return False
    raw = json.dumps({"username": str(username), "password": str(password)},
                     ensure_ascii=False).encode("utf-8")
    encrypted = _dpapi_crypt(raw, protect=True)
    if not encrypted:
        return False
    with open(REMEMBER_FILE, "wb") as f:
        f.write(encrypted)
    return True


def clear_remembered_login():
    try:
        if os.path.isfile(REMEMBER_FILE):
            os.remove(REMEMBER_FILE)
    except Exception:
        pass

DB_FILE = os.environ.get("CAFE_DB_PATH", os.path.join(BASE_DIR, "cafe_data.db"))
IMG_DIR = os.environ.get("CAFE_IMG_DIR", os.path.join(BASE_DIR, "images"))
VN_TZ = timezone(timedelta(hours=7))
DT_FMT = "%d/%m/%Y %H:%M:%S"
STATUSES = ["Mới", "Đang pha chế", "Hoàn thành", "Hủy"]
STATUS_ICON = {"Mới": "🔴", "Đang pha chế": "🟡", "Hoàn thành": "🟢", "Hủy": "⚫"}


def get_admin_pass():
    """Mật khẩu ưu tiên đã lưu trong Cài đặt > Đổi mật khẩu; sau đó tới Secrets/Env; cuối cùng mặc định."""
    try:
        custom = get_settings().get("admin_pass")
        if custom:
            return str(custom)
    except Exception:
        pass
    try:
        return str(st.secrets["ADMIN_PASS"])
    except Exception:
        return os.environ.get("ADMIN_PASS", "123456")


def hash_pass(p):
    return hashlib.sha256(("brewdesk::" + str(p)).encode("utf-8")).hexdigest()


def check_admin_pass(pwd):
    try:
        h = get_settings().get("admin_pass_hash")
    except Exception:
        h = ""
    if h:
        return hash_pass(pwd) == h
    return str(pwd) == get_admin_pass()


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
    # ---- Cài đặt mở rộng ----
    "table_count": 20,          # số bàn mặc định
    "sound_type": "chime",      # tiếng báo đơn mới
    "bg_mode": "default",       # kiểu nền
    "bg_image": "",             # ảnh nền (data-URI)
    "admin_pass": "",           # mật khẩu admin lưu trong DB (cũ, dạng thường)
    "admin_pass_hash": "",      # mật khẩu admin đã băm
    "call_sound_type": "bell",  # tiếng khi khách gọi nhân viên
    "sound_volume": 80,         # âm lượng 0-100
    "sound_repeat": 1,          # số lần lặp
    "theme": "coffee",          # màu chủ đạo
    "accepting_orders": "1",    # đang nhận đơn online
    "kds_warn_min": 10,         # cảnh báo đơn chờ lâu (phút)
    # ---- V8 ----
    "voice_on": "1",            # đọc đơn bằng giọng nói
    "voice_rate": 1.0,          # tốc độ đọc
    "voice_repeat": 1,          # đọc mỗi đơn mấy lần
    "voice_note": "1",          # đọc cả ghi chú
    "voice_calls": "1",         # đọc khi khách gọi nhân viên
    "paid_sound_type": "cash",  # tiếng báo khi nhân viên bấm Đã thu tiền
    "voice_paid": "1",          # đọc "Bàn X đã thu tiền"
    "voice_prefix": "Có đơn mới",
    "ui_mode": "auto",          # auto / light / dark
    "bg_custom": "#2c1810",     # màu nền tự chọn
}

CALL_KINDS = {"staff": "🙋 Gọi nhân viên", "bill": "💵 Xin thanh toán"}

THEMES = {
    "coffee": ("☕ Nâu cà phê", "#2c1810", "#5c3317", "#8c5228"),
    "forest": ("🌿 Xanh rêu", "#13322a", "#1f5c46", "#3b8a6b"),
    "night": ("🖤 Đen sang trọng", "#111111", "#2b2b2b", "#57534e"),
    "terra": ("🧡 Cam đất", "#5a2410", "#9a3f16", "#c2662d"),
    "ocean": ("🌊 Xanh biển", "#0f2a44", "#1d4e7a", "#3a78ad"),
}

# Âm thanh thông báo khi khách gửi đơn (JS WebAudio)
SOUND_PRESETS = {
    "chime": ("🎶 Chuông ba nốt (mặc định)",
              "beep(880,.25,0);beep(1108.73,.35,230);beep(1318.51,.55,480);"),
    "bell": ("🔔 Chuông cửa hai tiếng",
             "beep(659.25,.45,0);beep(587.33,.55,350);"),
    "beep": ("📟 Bíp nhanh hai tiếng",
             "beep(987.77,.15,0);beep(987.77,.2,220);"),
    "cash": ("🧾 Tiếng thu ngân lanh lảnh",
             "beep(783.99,.12,0);beep(987.77,.12,130);beep(1318.51,.3,260);"),
    "off": ("🔕 Tắt thông báo âm thanh", ""),
}

# Các mẫu màu nền ứng dụng
BG_PRESETS = [
    ("default", "🤎 Nâu kem (mặc định)", "#f7f4f0"),
    ("white", "⚪ Trắng sạch", "#ffffff"),
    ("beige", "🟡 Be ấm", "#f4ecdc"),
    ("mint", "🌿 Xanh lá nhạt", "#eef6f0"),
    ("sky", "🌤️ Xanh trời nhạt", "#eaf2f8"),
    ("custom", "🎨 Màu tự chọn", ""),
    ("image", "🖼️ Dùng ảnh nền tự tải lên", ""),
]
BG_LABELS = {k: lab for k, lab, _ in BG_PRESETS}
BG_COLORS = {k: col for k, _, col in BG_PRESETS}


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


def norm(s):
    """Bỏ dấu + viết thường để tìm món gần đúng."""
    return strip_accents(s).lower()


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


# ================= GIAO DIỆN (V7 PRO · MOBILE-FIRST) =================
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Be+Vietnam+Pro:wght@400;500;600;700;800&display=swap');
:root { --brand:#2c1810; --brand-2:#5c3317; --brand-3:#8c5228; --price:#b91c1c; --bg:#f7f4f0;
  --card:#ffffff; --line:#e7e0d6; --muted:#6b7280; --text:#1f2937; --soft:#f3ece4; --radius:16px; color-scheme:light;
  --strong:#111827; --heading:var(--brand); --input-bg:#ffffff; --input-line:#cfc4b6; --nav-bg:rgba(247,244,240,.94); --btn2-bg:#ffffff; }
html, body, .stApp, .stApp button, .stApp input, .stApp textarea {
  font-family:'Be Vietnam Pro', -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Arial, sans-serif; }
.stApp { background:var(--bg); color:var(--text); }
footer, #MainMenu, [data-testid="stDecoration"] { visibility:hidden; }
header[data-testid="stHeader"] { background:transparent; }
.block-container { padding-top:.9rem; padding-bottom:7.5rem; max-width:1180px; }
.stMarkdown p, .stMarkdown li { font-size:1rem; line-height:1.55; color:var(--text); }
h1, h2, h3, h4 { color:var(--heading) !important; letter-spacing:-.015em; }
h2 { font-size:1.35rem !important; } h3 { font-size:1.15rem !important; }
h1 a, h2 a, h3 a, .sec-title a { display:none !important; }
[data-testid="stWidgetLabel"] p, label p { color:var(--strong) !important; font-weight:600 !important; font-size:.93rem !important; }
[data-testid="stCaptionContainer"], [data-testid="stCaptionContainer"] p { color:var(--muted) !important; font-size:.84rem !important; }
.stMarkdown, [data-testid="stExpander"] summary { overflow-wrap:anywhere; }

/* ---------- Banner ---------- */
.brand-banner { background:linear-gradient(135deg,var(--brand) 0%,var(--brand-2) 62%,var(--brand-3) 100%); color:#fff;
  padding:18px 20px; border-radius:22px; margin-bottom:12px; box-shadow:0 14px 34px -16px rgba(30,15,5,.55);
  display:flex; align-items:center; justify-content:space-between; gap:10px; flex-wrap:wrap; position:relative; overflow:hidden; }
.brand-banner::after { content:""; position:absolute; right:-50px; top:-60px; width:190px; height:190px; border-radius:50%;
  background:rgba(255,255,255,.08); pointer-events:none; }
.brand-banner h1 { margin:0; padding:0; font-size:1.42rem !important; font-weight:800; color:#fff !important; line-height:1.2; }
.brand-banner p { margin:4px 0 0; color:rgba(255,255,255,.85) !important; font-size:.9rem !important; }
.table-badge { background:rgba(255,255,255,.16); border:1px solid rgba(255,255,255,.32); padding:7px 14px; border-radius:999px;
  font-weight:700; font-size:.9rem; color:#fff !important; z-index:1; white-space:nowrap; }
.chips { display:flex; gap:6px; flex-wrap:wrap; margin-top:9px; }
.chip { display:inline-flex; align-items:center; gap:4px; background:rgba(255,255,255,.15); color:#fff !important;
  border-radius:999px; padding:3px 10px; font-size:.76rem; font-weight:600; }
.chip.off { background:#fee2e2; color:#991b1b !important; }

/* ---------- Thẻ / khung ---------- */
div[data-testid="stVerticalBlockBorderWrapper"] { border-radius:var(--radius) !important; background:var(--card) !important;
  border:1px solid var(--line) !important; box-shadow:0 1px 2px rgba(30,20,10,.04), 0 8px 20px -14px rgba(30,20,10,.18) !important; }
div[data-testid="stExpander"] { border-radius:14px; background:var(--card); border:1px solid var(--line); }
div[data-testid="stExpander"] details { border:0 !important; }
div[data-testid="stMetric"] { background:var(--card); border:1px solid var(--line); border-radius:14px; padding:10px 14px; }
[data-testid="stMetricLabel"] p { font-size:.85rem !important; font-weight:600 !important; color:var(--muted) !important;
  white-space:normal !important; overflow-wrap:anywhere !important; }
[data-testid="stMetricValue"], [data-testid="stMetricValue"] * { font-size:1.25rem !important; font-weight:800 !important; color:var(--heading) !important;
  white-space:normal !important; overflow:visible !important; text-overflow:clip !important; overflow-wrap:anywhere !important; line-height:1.25 !important; }
.sec-title { font-size:1.08rem; font-weight:800; color:var(--heading); margin:4px 0 8px; }
.chart-title { font-size:1rem; font-weight:700; color:var(--heading); margin:0 0 6px; }

/* ---------- Nút ---------- */
.stButton > button, .stDownloadButton > button, .stFormSubmitButton > button { border-radius:12px !important; font-weight:700 !important;
  min-height:44px !important; width:100% !important; transition:transform .08s ease, background .15s ease, box-shadow .15s ease; }
[data-testid="stElementContainer"]:has(> .stButton), [data-testid="stElementContainer"]:has(> .stDownloadButton),
[data-testid="stElementContainer"]:has(> .stFormSubmitButton), [data-testid="stElementContainer"]:has(> [data-testid="stButtonGroup"]),
.stButton, .stDownloadButton, .stFormSubmitButton { width:100% !important; }
.stButton > button:active, .stDownloadButton > button:active { transform:scale(.97); }
/* ---------- Chữ luôn hiện đủ, tự xuống dòng ---------- */
.stButton > button, .stDownloadButton > button, .stFormSubmitButton > button { height:auto !important; min-height:42px; white-space:normal !important; padding-top:.45rem !important; padding-bottom:.45rem !important; }
.stButton > button p, .stDownloadButton > button p, .stFormSubmitButton > button p { white-space:normal !important; overflow:visible !important; text-overflow:clip !important; line-height:1.2 !important; overflow-wrap:anywhere; }
[data-testid="stButtonGroup"] button { height:auto !important; padding:.4rem .55rem !important; }
[data-testid="stButtonGroup"] button p { white-space:normal !important; overflow:visible !important; text-overflow:clip !important; line-height:1.2 !important; text-align:center; }
[data-testid="stMetricLabel"], [data-testid="stMetricLabel"] *, [data-testid="stMetricValue"], [data-testid="stMetricValue"] * { white-space:normal !important; overflow:visible !important; text-overflow:clip !important; overflow-wrap:anywhere; }
.stSelectbox [data-baseweb="select"] > div { height:auto !important; min-height:42px; }
.stSelectbox [data-baseweb="select"] div { white-space:normal !important; text-overflow:clip !important; }
[data-baseweb="popover"] li[role="option"] { height:auto !important; min-height:40px; white-space:normal !important; }
[data-baseweb="popover"] li[role="option"] * { white-space:normal !important; text-overflow:clip !important; }
[data-testid="stExpander"] summary { height:auto !important; }
[data-testid="stExpander"] summary p { white-space:normal !important; overflow:visible !important; text-overflow:clip !important; line-height:1.25; }
.stTextInput label p, .stSelectbox label p, .stNumberInput label p, .stRadio label p, .stTextArea label p, .stToggle label p { white-space:normal !important; }
.stButton > button[kind="primary"], .stDownloadButton > button[kind="primary"], .stFormSubmitButton > button[kind="primary"] {
  background:var(--brand) !important; color:#fff !important; border:1px solid var(--brand) !important;
  box-shadow:0 6px 14px -8px rgba(30,15,5,.6) !important; }
.stButton > button[kind="primary"] p, .stFormSubmitButton > button[kind="primary"] p, .stDownloadButton > button[kind="primary"] p { color:#fff !important; }
.stButton > button[kind="primary"]:hover, .stFormSubmitButton > button[kind="primary"]:hover { background:var(--brand-2) !important; border-color:var(--brand-2) !important; }
.stButton > button:not([kind="primary"]), .stDownloadButton > button:not([kind="primary"]) {
  background:var(--btn2-bg) !important; color:var(--heading) !important; border:1px solid var(--input-line) !important; }
.stButton > button:not([kind="primary"]):hover { background:var(--soft) !important; }

/* ---------- Ô nhập ---------- */
input, textarea, [data-baseweb="select"] div { font-size:16px !important; color:var(--strong) !important; }
input, textarea, [data-baseweb="select"] > div { border-radius:12px !important; }
[data-baseweb="input"], [data-baseweb="select"] > div, [data-baseweb="textarea"] { border-radius:12px !important; border-color:var(--input-line) !important; background:var(--input-bg) !important; }

[data-baseweb="tag"] { background:var(--brand) !important; }
/* ---------- Tabs & thanh chọn ---------- */
.stTabs [data-baseweb="tab-list"] { gap:4px; overflow-x:auto; scrollbar-width:none; }
.stTabs [data-baseweb="tab"] { padding:8px 14px; }
button[role="tab"] p { font-size:.98rem !important; font-weight:700 !important; color:var(--text) !important; }
button[role="tab"][aria-selected="true"] p { color:var(--heading) !important; }
.stTabs [data-baseweb="tab-highlight"] { background:var(--brand) !important; height:3px; border-radius:3px; }
[data-testid="stButtonGroup"] { width:100%; }
[data-testid="stButtonGroup"] > div { width:100%; display:flex; }
[data-testid="stButtonGroup"] button { flex:1 1 0; min-height:42px; font-weight:700; min-width:0; }
[data-testid="stButtonGroup"] button p { white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }
[data-testid="stButtonGroup"] button[kind*="Active"], [data-testid="stButtonGroup"] button[aria-checked="true"] {
  background:var(--brand) !important; color:#fff !important; border-color:var(--heading) !important; }
[data-testid="stButtonGroup"] button[kind*="Active"] p, [data-testid="stButtonGroup"] button[aria-checked="true"] p { color:#fff !important; }

/* Thanh điều hướng khách: dính trên đầu */
.st-key-cnavbox { position:sticky; top:2.9rem; z-index:60; background:var(--nav-bg); backdrop-filter:blur(10px);
  -webkit-backdrop-filter:blur(10px); padding:6px; border-radius:16px; border:1px solid var(--line); }
/* Pills danh mục: cuộn ngang trên mobile */
.st-key-catbox [data-testid="stButtonGroup"] > div { flex-wrap:nowrap !important; overflow-x:auto; scrollbar-width:none; padding-bottom:2px; }
.st-key-catbox [data-testid="stButtonGroup"] button { flex:0 0 auto; white-space:nowrap; border-radius:999px !important; min-height:38px; }
.st-key-tblboard [data-testid="stButtonGroup"] > div { flex-wrap:wrap !important; gap:6px !important; }
.st-key-tblboard [data-testid="stButtonGroup"] button { flex:0 0 auto !important; min-width:78px; min-height:38px; padding:0 12px !important; border-radius:999px !important; }
.st-key-tblboard [data-testid="stButtonGroup"] button p { overflow:visible !important; text-overflow:clip !important; font-size:.92rem; }

/* Hàng không xuống dòng trên mobile (container key bắt đầu bằng row_) */
[class*="st-key-row_"] [data-testid="stHorizontalBlock"] { flex-wrap:nowrap !important; gap:.45rem !important; align-items:center; }
[class*="st-key-row_"] [data-testid="stColumn"], [class*="st-key-row_"] [data-testid="column"] { min-width:0 !important; }

/* ---------- Thẻ món ---------- */
.prod-wrap { position:relative; }
.prod-img { width:100% !important; aspect-ratio:4/3; height:auto !important; object-fit:cover !important; max-width:none !important; border-radius:12px; display:block; background:var(--soft); }
.prod-ph { width:100%; aspect-ratio:4/3; border-radius:12px; background:var(--soft); display:flex; align-items:center; justify-content:center; font-size:2.4rem; }
.qty-badge { position:absolute; top:8px; right:8px; background:var(--price); color:#fff !important; font-weight:800; font-size:.8rem;
  min-width:28px; text-align:center; padding:2px 8px; border-radius:999px; box-shadow:0 2px 8px rgba(0,0,0,.25); }
.best-badge { position:absolute; top:8px; left:8px; background:#f97316; color:#fff !important; font-weight:700; font-size:.7rem;
  padding:3px 8px; border-radius:999px; box-shadow:0 2px 8px rgba(0,0,0,.2); }
.item-cat { display:inline-block; background:var(--soft); color:var(--brand-2) !important; font-size:.72rem; font-weight:700;
  padding:2px 9px; border-radius:999px; margin:8px 0 2px; }
.item-name { font-weight:700; color:var(--strong) !important; font-size:1rem; line-height:1.25; margin:2px 0; min-height:2.5em;
  display:-webkit-box; -webkit-line-clamp:2; -webkit-box-orient:vertical; overflow:hidden; }
.item-desc { color:var(--muted); font-size:.8rem; line-height:1.3; display:-webkit-box; -webkit-line-clamp:2; -webkit-box-orient:vertical; overflow:hidden; }
.item-price { color:var(--price) !important; font-weight:800; font-size:1.06rem; margin:4px 0 6px; white-space:nowrap; }
.qty-num { text-align:center; font-weight:800; font-size:1.1rem; color:var(--heading); line-height:44px; }
[class*="st-key-row_"] [data-testid="stColumn"] .stMarkdown p { margin:0; }

/* ---------- Thanh giỏ hàng nổi ---------- */
.st-key-cartbar { position:fixed !important; left:12px; right:12px; bottom:14px; z-index:999; max-width:620px; margin:0 auto; width:auto !important;
  background:var(--brand); border-radius:20px; padding:10px 10px 10px 16px; box-shadow:0 18px 40px -12px rgba(0,0,0,.55); }
.st-key-cartbar [data-testid="stHorizontalBlock"] { flex-wrap:nowrap !important; align-items:center; gap:.5rem !important; }
.st-key-cartbar [data-testid="stColumn"], .st-key-cartbar [data-testid="column"] { min-width:0 !important; }
.cb-text { color:#fff !important; line-height:1.25; font-size:.92rem; }
.cb-text b { color:#ffd9a8 !important; font-size:1.06rem; }
.st-key-cartbar .stButton > button { background:#ffd9a8 !important; color:#2c1810 !important; border:0 !important; }
.st-key-cartbar .stButton > button p { color:#2c1810 !important; }

/* ---------- Giỏ / tổng tiền ---------- */
.sum-card { background:var(--card); border:1px solid var(--line); border-radius:14px; padding:10px 14px; margin:4px 0; }
.sum-label { font-size:.82rem; font-weight:600; color:var(--muted); }
.sum-value { font-size:1.25rem; font-weight:800; color:var(--heading); overflow-wrap:anywhere; line-height:1.3; }
.sum-value.red { color:var(--price); }
.grand-total { display:flex; justify-content:space-between; align-items:center; background:var(--soft); border-radius:14px;
  padding:12px 16px; margin:8px 0; font-weight:800; color:var(--heading); font-size:1.05rem; }
.grand-total b { color:var(--price); font-size:1.35rem; }
.cart-name { font-weight:700; color:var(--strong); line-height:1.25; }
.cart-sub { color:var(--muted); font-size:.82rem; }

/* ---------- Trạng thái đơn ---------- */
.status-pill { display:inline-block; padding:3px 10px; border-radius:999px; font-weight:700; font-size:.82rem; background:var(--soft); color:var(--heading) !important; margin:2px 4px 2px 0; }
.steps { display:flex; gap:6px; margin:8px 0 4px; }
.step-w { flex:1; text-align:center; }
.step { height:6px; border-radius:99px; background:var(--line); margin-bottom:4px; }
.step.on { background:#16a34a; }
.step-w span { font-size:.72rem; font-weight:600; color:var(--muted); }
.step-w.on span { color:#15803d; }

/* ---------- Gọi nhân viên / bếp ---------- */
.call-alert { background:#fff7ed; border:1px solid #fdba74; border-left:6px solid #ea580c; border-radius:14px; padding:10px 14px;
  font-weight:700; color:#7c2d12; animation:pulse 1.6s ease-in-out infinite; }
@keyframes pulse { 0%,100% { box-shadow:0 0 0 0 rgba(234,88,12,.35); } 50% { box-shadow:0 0 0 6px rgba(234,88,12,0); } }
.kds-head { display:flex; justify-content:space-between; align-items:center; gap:6px; font-weight:800; font-size:1.05rem; color:var(--heading); }
.kds-age { font-size:.78rem; padding:2px 9px; border-radius:999px; background:var(--soft); color:var(--brand-2); white-space:nowrap; }
.kds-age.late { background:#fee2e2; color:#b91c1c; }
.kds-sub { color:var(--muted); font-size:.8rem; margin:2px 0 6px; }
.kds-item { font-size:1rem; padding:4px 0; border-bottom:1px dashed var(--line); color:var(--strong); }
.kds-item b { color:var(--price); font-size:1.1rem; margin-right:4px; }
.kds-note { background:#fef9c3; color:#713f12; border-radius:10px; padding:6px 10px; font-size:.86rem; margin:6px 0; font-weight:600; }

/* ---------- Trống ---------- */
.empty { text-align:center; padding:26px 12px; color:var(--muted); }
.empty .ic { font-size:2.6rem; margin-bottom:4px; }
.empty .t { font-weight:800; color:var(--heading); font-size:1.02rem; }
.empty .s { font-size:.88rem; margin-top:2px; }

/* ---------- Thanh toán ---------- */
.pay-card { text-align:center; padding:8px; }
.pay-card img { max-width:250px; width:100%; border-radius:12px; border:1px solid var(--line); }
.pay-info { font-size:.92rem; line-height:1.55; margin-top:6px; color:var(--text); overflow-wrap:anywhere; }
.bank-row { display:flex; align-items:center; gap:6px; margin:4px 0; flex-wrap:wrap; }
.bank-lab { color:var(--muted); font-size:.84rem; font-weight:600; min-width:84px; text-align:left; }
.acc-input { flex:1; min-width:120px; border:1px solid var(--input-line); border-radius:10px; padding:6px 9px; font-weight:700; color:var(--strong); background:var(--input-bg); font-size:.9rem; }
.cp-btn { font-size:.76rem; border:1px solid #d8cfc4; background:var(--soft); color:var(--heading); border-radius:10px; padding:6px 10px; cursor:pointer; font-weight:700; }

/* ---------- Gợi ý tìm món ---------- */
.search-panel-title { font-weight:800; color:var(--heading); margin:2px 0 6px; }
.sr-thumb { width:56px; height:56px; object-fit:cover; border-radius:12px; background:var(--soft); display:block; }
.sr-thumb-ph { width:56px; height:56px; border-radius:12px; background:var(--soft); display:flex; align-items:center; justify-content:center; font-size:1.5rem; }
.sr-name { font-weight:700; color:var(--strong); font-size:.94rem; line-height:1.25; }
.sr-cat { font-size:.74rem; color:var(--brand-2); font-weight:600; }
.sr-price { color:var(--price); font-weight:800; font-size:.92rem; white-space:nowrap; }

/* ---------- V8: tương phản chữ cho mọi nền ---------- */
.stApp [data-testid="stMarkdownContainer"], [data-testid="stExpander"] summary, [data-testid="stExpander"] summary p,
.stRadio label p, [data-testid="stCheckbox"] label p, .stApp [data-testid="stText"] { color:var(--text) !important; }
input::placeholder, textarea::placeholder { color:var(--muted) !important; opacity:1 !important; }
[data-baseweb="popover"] [role="listbox"], [data-baseweb="popover"] ul, [data-baseweb="menu"] { background:var(--card) !important; }
[role="option"], [role="option"] * { color:var(--text) !important; }
[role="option"][aria-selected="true"], [role="option"]:hover { background:var(--soft) !important; }
[data-testid="stToast"] { background:var(--card) !important; color:var(--text) !important; border:1px solid var(--line); }
[data-testid="stToast"] * { color:var(--text) !important; }
.find-hint { font-size:.84rem; color:var(--muted); margin:-4px 0 6px; }
.find-hit { display:inline-block; background:var(--brand); color:#fff !important; border-radius:999px; padding:3px 12px; font-weight:700; font-size:.85rem; margin:0 0 8px; }
.st-key-row_findbox [data-baseweb="input"] { border-width:2px !important; border-color:var(--brand-3) !important; }
.voice-pill { display:inline-flex; gap:6px; align-items:center; background:var(--soft); color:var(--heading) !important; border-radius:999px; padding:4px 12px; font-size:.82rem; font-weight:700; }

/* ---------- Desktop ---------- */
@media (min-width: 900px) { .st-key-cartbar { left:auto; right:24px; bottom:24px; width:420px; } }

/* ---------- Mobile ---------- */
@media (max-width: 640px) {
  .block-container { padding-top:.5rem; padding-left:.65rem; padding-right:.65rem; }
  .brand-banner { padding:14px 16px; border-radius:18px; }
  .brand-banner h1 { font-size:1.18rem !important; }
  .brand-banner p { font-size:.82rem !important; }
  .st-key-cnavbox { top:2.6rem; }
  /* Lưới món: 2 cột */
  div[data-testid="stHorizontalBlock"]:has(.prod-grid-mark) { flex-wrap:wrap !important; gap:8px !important; }
  div[data-testid="stHorizontalBlock"]:has(.prod-grid-mark) > div[data-testid="stColumn"],
  div[data-testid="stHorizontalBlock"]:has(.prod-grid-mark) > div[data-testid="column"] {
      flex:1 1 calc(50% - 8px) !important; min-width:calc(50% - 8px) !important; width:calc(50% - 8px) !important; }
  div[data-testid="stHorizontalBlock"]:has(.prod-grid-mark) div[data-testid="stVerticalBlockBorderWrapper"] { padding:0 !important; }
  .item-name { font-size:.9rem; } .item-price { font-size:.98rem; } .item-desc { display:none; }
  /* Chỉ số: 2 cột */
  div[data-testid="stHorizontalBlock"]:has([data-testid="stMetric"]) { flex-wrap:wrap !important; gap:.5rem !important; }
  div[data-testid="stHorizontalBlock"]:has([data-testid="stMetric"]) > div[data-testid="stColumn"],
  div[data-testid="stHorizontalBlock"]:has([data-testid="stMetric"]) > div[data-testid="column"] {
      flex:1 1 calc(50% - .5rem) !important; min-width:calc(50% - .5rem) !important; width:calc(50% - .5rem) !important; }
  [data-testid="stMetricValue"], [data-testid="stMetricValue"] * { font-size:1.05rem !important; }
  [data-testid="stMetricLabel"] p { font-size:.76rem !important; }
  div[data-testid="stMetric"] { padding:8px 10px; }
  .stButton > button, .stDownloadButton > button { min-height:46px !important; }
  [class*="st-key-row_q_"] .stButton > button { min-height:38px !important; padding:0 !important; }
  button[role="tab"] { padding:8px 10px !important; }
  .pay-card img { max-width:230px; }
  .sum-value { font-size:1.05rem; }
}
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
    _add_col(conn, "orders", "promo_code", "TEXT")
    _add_col(conn, "orders", "manual_pct", "REAL DEFAULT 0")
    _add_col(conn, "orders", "manual_amt", "REAL DEFAULT 0")
    _add_col(conn, "menu", "description", "TEXT")
    c.execute('''CREATE TABLE IF NOT EXISTS sounds (
        id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL, data_uri TEXT NOT NULL, created_at TEXT)''')
    c.execute('''CREATE TABLE IF NOT EXISTS table_adj (
        table_num TEXT PRIMARY KEY, manual_pct REAL DEFAULT 0, manual_amt REAL DEFAULT 0, promo_code TEXT DEFAULT '')''')
    c.execute('''CREATE TABLE IF NOT EXISTS categories (
        id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL UNIQUE)''')
    c.execute('''CREATE TABLE IF NOT EXISTS calls (
        id INTEGER PRIMARY KEY AUTOINCREMENT, table_num TEXT NOT NULL, kind TEXT NOT NULL,
        created_at TEXT, done INTEGER DEFAULT 0)''')
    c.execute('''CREATE TABLE IF NOT EXISTS users (
        id INTEGER PRIMARY KEY AUTOINCREMENT, username TEXT NOT NULL UNIQUE,
        display_name TEXT NOT NULL, password_hash TEXT NOT NULL,
        role TEXT NOT NULL DEFAULT 'employee', active INTEGER DEFAULT 1,
        created_at TEXT, updated_at TEXT)''')
    c.execute('''CREATE TABLE IF NOT EXISTS notifications (
        id INTEGER PRIMARY KEY AUTOINCREMENT, kind TEXT NOT NULL, title TEXT NOT NULL,
        message TEXT NOT NULL, table_num TEXT, created_at TEXT NOT NULL)''')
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


def ensure_user_schema():
    """Tự nâng cấp bảng users cũ, không làm mất các tài khoản hiện có."""
    conn = get_connection()
    try:
        conn.execute("""CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT NOT NULL DEFAULT '',
            display_name TEXT NOT NULL DEFAULT '',
            password_hash TEXT NOT NULL DEFAULT '',
            role TEXT NOT NULL DEFAULT 'employee',
            active INTEGER DEFAULT 1,
            created_at TEXT DEFAULT '',
            updated_at TEXT DEFAULT ''
        )""")
        required = {
            "id": "INTEGER",
            "username": "TEXT DEFAULT ''",
            "display_name": "TEXT DEFAULT ''",
            "password_hash": "TEXT DEFAULT ''",
            "role": "TEXT DEFAULT 'employee'",
            "active": "INTEGER DEFAULT 1",
            "created_at": "TEXT DEFAULT ''",
            "updated_at": "TEXT DEFAULT ''",
        }
        columns = {row[1] for row in conn.execute("PRAGMA table_info(users)").fetchall()}
        for name, definition in required.items():
            if name not in columns:
                conn.execute(f"ALTER TABLE users ADD COLUMN {name} {definition}")

        # Cấp ID ổn định cho các bản ghi được thêm cột id từ database cũ.
        conn.execute("UPDATE users SET id=rowid WHERE id IS NULL OR id=0")
        conn.execute("""
            UPDATE users SET
                username=CASE WHEN username IS NULL OR TRIM(username)=''
                              THEN 'user_' || rowid ELSE TRIM(username) END,
                display_name=CASE WHEN display_name IS NULL OR TRIM(display_name)=''
                                  THEN COALESCE(NULLIF(TRIM(username),''),'Nhân viên')
                                  ELSE TRIM(display_name) END,
                password_hash=COALESCE(password_hash,''),
                role=CASE WHEN LOWER(COALESCE(role,'')) IN
                    ('admin','administrator','quản trị viên')
                    THEN 'admin' ELSE 'employee' END,
                active=COALESCE(active,1),
                created_at=COALESCE(created_at,''),
                updated_at=COALESCE(updated_at,'')
        """)

        # Tạo username duy nhất nếu database cũ có dữ liệu trùng.
        duplicates = conn.execute("""
            SELECT username FROM users GROUP BY username HAVING COUNT(*) > 1
        """).fetchall()
        for (username,) in duplicates:
            rows = conn.execute(
                "SELECT rowid FROM users WHERE username=? ORDER BY rowid", (username,)
            ).fetchall()
            for (rowid_value,) in rows[1:]:
                conn.execute(
                    "UPDATE users SET username=? WHERE rowid=?",
                    (f"{username}_{rowid_value}", rowid_value)
                )

        conn.execute("CREATE UNIQUE INDEX IF NOT EXISTS ux_users_username ON users(username)")
        conn.execute("CREATE INDEX IF NOT EXISTS ix_users_active_role ON users(active,role)")
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()

ensure_user_schema()


def user_hash(password):
    return hashlib.sha256(("brewdesk-user::" + str(password)).encode("utf-8")).hexdigest()


def ensure_legacy_admin():
    """Giữ tương thích tài khoản quản trị cũ khi nâng cấp database."""
    row = read_df("SELECT id FROM users WHERE username = 'admin'")
    if row.empty:
        run("INSERT INTO users (username, display_name, password_hash, role, active, created_at, updated_at) VALUES (?,?,?,?,1,?,?)",
            ("admin", "Quản trị viên", user_hash(get_admin_pass()), "admin", now_vn().strftime(DT_FMT), now_vn().strftime(DT_FMT)))


def authenticate_user(username, password):
    username = str(username or "").strip()
    row = read_df("SELECT * FROM users WHERE username = ? AND active = 1", (username,))
    if not row.empty and row.iloc[0]["password_hash"] == user_hash(password):
        return {"username": username, "display_name": str(row.iloc[0]["display_name"]),
                "role": str(row.iloc[0]["role"])}
    # Fallback cho mật khẩu admin cũ trong Settings/Secrets/Env.
    if username.lower() == "admin" and check_admin_pass(password):
        return {"username": "admin", "display_name": "Quản trị viên", "role": "admin"}
    return None


def notify_all_users(kind, title, message, table_num=None):
    run("INSERT INTO notifications (kind,title,message,table_num,created_at) VALUES (?,?,?,?,?)",
        (str(kind), str(title), str(message), str(table_num or ""), now_vn().strftime(DT_FMT)))
    # Giữ lịch sử thông báo gọn, tránh database tăng không giới hạn.
    run("DELETE FROM notifications WHERE id NOT IN (SELECT id FROM notifications ORDER BY id DESC LIMIT 500)")


def render_global_notifications():
    """Thông báo đồng bộ qua SQLite; mỗi phiên Streamlit nhận mỗi sự kiện một lần."""
    try:
        if not st.session_state.get("notification_bootstrapped", False):
            latest = read_df("SELECT COALESCE(MAX(id),0) AS max_id FROM notifications")
            st.session_state.last_global_notification_id = int(latest.iloc[0]["max_id"]) if not latest.empty else 0
            st.session_state.notification_bootstrapped = True
    except Exception:
        pass
    try:
        @st.fragment(run_every="3s")
        def _poll_notifications():
            last_id = int(st.session_state.get("last_global_notification_id", 0) or 0)
            df = read_df("SELECT * FROM notifications WHERE id > ? ORDER BY id ASC LIMIT 30", (last_id,))
            if not df.empty:
                for _, n in df.iterrows():
                    nid = int(n["id"])
                    st.session_state.last_global_notification_id = max(
                        nid, int(st.session_state.get("last_global_notification_id", 0) or 0))
                    st.toast(str(n["message"]), icon="💵" if n["kind"] == "paid" else "🔔")
                    if n["kind"] == "paid":
                        voice_enqueue([{"id": f"global-paid-{nid}", "text": str(n["message"])}],
                                      delay=0, repeat=1, force=True)
        _poll_notifications()
    except Exception:
        # Tương thích các phiên bản Streamlit chưa có fragment polling.
        try:
            latest = read_df("SELECT * FROM notifications ORDER BY id DESC LIMIT 1")
            if not latest.empty:
                n = latest.iloc[0]
                nid = int(n["id"])
                if nid > int(st.session_state.get("last_global_notification_id", 0) or 0):
                    st.session_state.last_global_notification_id = nid
                    st.toast(str(n["message"]), icon="💵" if n["kind"] == "paid" else "🔔")
                    if n["kind"] == "paid":
                        voice_enqueue([{"id": f"global-paid-{nid}", "text": str(n["message"])}],
                                      delay=0, repeat=1, force=True)
        except Exception:
            pass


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
        conn.execute("INSERT OR REPLACE INTO settings (key, value) VALUES (?, ?)", (k, str(v)))
    conn.commit()
    conn.close()


def user_hash(password):
    return hashlib.sha256(("brewdesk-user::" + str(password)).encode("utf-8")).hexdigest()


def ensure_legacy_admin():
    if read_df("SELECT id FROM users WHERE username='admin'").empty:
        now = now_vn().strftime(DT_FMT)
        run("INSERT INTO users (username,display_name,password_hash,role,active,created_at,updated_at) VALUES (?,?,?,?,1,?,?)",
            ("admin", "Quản trị viên", user_hash(get_admin_pass()), "admin", now, now))


def authenticate_user(username, password):
    username = str(username or "").strip()
    df = read_df("SELECT * FROM users WHERE username=? AND active=1", (username,))
    if not df.empty and str(df.iloc[0]["password_hash"]) == user_hash(password):
        r = df.iloc[0]
        return {"username": username, "display_name": str(r["display_name"]), "role": str(r["role"])}
    if username.lower() == "admin" and check_admin_pass(password):
        return {"username":"admin","display_name":"Quản trị viên","role":"admin"}
    return None


def notify_all_users(kind, title, message, table_num=None):
    run("INSERT INTO notifications (kind,title,message,table_num,created_at) VALUES (?,?,?,?,?)",
        (kind, title, message, str(table_num or ""), now_vn().strftime(DT_FMT)))


def render_global_notifications():
    try:
        @st.fragment(run_every="3s")
        def poll():
            last = int(st.session_state.get("last_global_notification_id", 0) or 0)
            df = read_df("SELECT * FROM notifications WHERE id>? ORDER BY id LIMIT 30", (last,))
            for _, r in df.iterrows():
                nid = int(r["id"])
                st.session_state.last_global_notification_id = nid
                st.toast(str(r["message"]), icon="💵" if r["kind"] == "paid" else "🔔")
                if r["kind"] == "paid":
                    voice_enqueue([{"id":f"notify-paid-{nid}","text":str(r["message"])}],
                                  delay=0, repeat=1, force=True)
        poll()
    except Exception:
        last = int(st.session_state.get("last_global_notification_id", 0) or 0)
        df = read_df("SELECT * FROM notifications WHERE id>? ORDER BY id LIMIT 10", (last,))
        for _, r in df.iterrows():
            st.session_state.last_global_notification_id = int(r["id"])
            st.toast(str(r["message"]), icon="💵" if r["kind"] == "paid" else "🔔")
            if r["kind"] == "paid":
                voice_enqueue([{"id":f"notify-paid-{int(r['id'])}","text":str(r["message"])}],
                              delay=0, repeat=1, force=True)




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


_BAD_FN = '\\/:*?"<>|'


def safe_img_name(name):
    """Tên file ảnh = tên món (giữ dấu tiếng Việt, bỏ ký tự Windows không cho phép)."""
    t = unicodedata.normalize("NFC", str(name or "")).strip()
    t = "".join("-" if (ch in _BAD_FN or ord(ch) < 32) else ch for ch in t).strip(" .")
    return (t or "mon")[:120]


def item_img_path(name):
    return os.path.join(IMG_DIR, safe_img_name(name) + ".jpg")


def item_img_rel(name):
    return "images/" + safe_img_name(name) + ".jpg"


@st.cache_data(show_spinner=False, ttl=15)
def _img_index():
    """Danh mục ảnh trong thư mục images (so khớp không phân biệt hoa/thường, có dấu/không dấu)."""
    idx = {}
    try:
        for f in os.listdir(IMG_DIR):
            stem, ext = os.path.splitext(f)
            if ext.lower() in (".jpg", ".jpeg", ".png", ".webp"):
                idx.setdefault(norm(unicodedata.normalize("NFC", stem)).strip(), os.path.join(IMG_DIR, f))
    except Exception:
        pass
    return idx


def find_item_img(name):
    """Tìm ảnh của món: images/<Tên món>.jpg (ưu tiên đúng tên, sau đó gần đúng)."""
    if not name:
        return ""
    p = item_img_path(name)
    if os.path.isfile(p):
        return p
    return _img_index().get(norm(safe_img_name(name)).strip(), "")


def _resolve_local(path):
    p = str(path or "").strip()
    if not p or p.startswith(("http", "data:")):
        return ""
    for cand in (p, os.path.join(BASE_DIR, p)):
        if os.path.isfile(cand):
            return cand
    return ""


@st.cache_data(show_spinner=False, max_entries=400)
def _file_uri(path, mtime):
    try:
        with open(path, "rb") as f:
            return process_image(f.read())
    except Exception:
        return ""


def legacy_file_to_uri(path):
    try:
        return _file_uri(path, os.path.getmtime(path))
    except Exception:
        return ""


def item_src(name=None, image_path=None):
    """Nguồn ảnh hiển thị: images/<Tên món>.jpg -> link/data-URI trong DB -> đường dẫn cũ."""
    p = find_item_img(name) if name else ""
    if p:
        return legacy_file_to_uri(p)
    src = str(image_path or "").strip()
    if src.lower() in ("nan", "none"):
        return ""
    if src.startswith(("http", "data:")):
        return src
    loc = _resolve_local(src)
    return legacy_file_to_uri(loc) if loc else ""


def image_bytes_from_src(src):
    """Lấy bytes ảnh từ data-URI / link / file cục bộ (dùng khi lưu vào thư mục images, xuất Excel)."""
    src = str(src or "").strip()
    try:
        if src.startswith("data:"):
            return base64.b64decode(src.split(",", 1)[1])
        if src.startswith("http"):
            return fetch_image_bytes(src)
        loc = _resolve_local(src)
        if loc:
            with open(loc, "rb") as f:
                return f.read()
    except Exception:
        pass
    return b""


def fetch_image_bytes(url, max_bytes=8 * 1024 * 1024):
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 BrewDesk"})
    with urllib.request.urlopen(req, timeout=10) as r:
        data = r.read(max_bytes + 1)
    if len(data) > max_bytes:
        raise ValueError("Ảnh quá lớn")
    return data


def to_jpeg_bytes(data, max_side=900, quality=86):
    if not HAS_PIL:
        return data
    img = Image.open(io.BytesIO(data))
    try:
        from PIL import ImageOps
        img = ImageOps.exif_transpose(img)
    except Exception:
        pass
    img.thumbnail((max_side, max_side))
    if img.mode in ("RGBA", "LA", "P"):
        img = img.convert("RGBA")
        bg = Image.new("RGB", img.size, (255, 255, 255))
        bg.paste(img, mask=img.split()[-1])
        img = bg
    else:
        img = img.convert("RGB")
    buf = io.BytesIO()
    img.save(buf, "JPEG", quality=quality, optimize=True)
    return buf.getvalue()


def save_item_image(name, data):
    """Lưu ảnh món thành images/<Tên món>.jpg, trả về đường dẫn tương đối để ghi vào DB."""
    os.makedirs(IMG_DIR, exist_ok=True)
    jpg = to_jpeg_bytes(data)
    path = item_img_path(name)
    with open(path, "wb") as f:
        f.write(jpg)
    _img_index.clear()
    return item_img_rel(name)


def rename_item_image(old, new):
    """Đổi tên món -> đổi tên file ảnh theo."""
    if not old or not new or safe_img_name(old) == safe_img_name(new):
        return None
    src = find_item_img(old)
    dst = item_img_path(new)
    if src and not os.path.exists(dst):
        try:
            os.makedirs(IMG_DIR, exist_ok=True)
            if src.lower().endswith((".jpg", ".jpeg")):
                os.replace(src, dst)
            else:
                with open(src, "rb") as f:
                    save_item_image(new, f.read())
                os.remove(src)
            _img_index.clear()
            return item_img_rel(new)
        except Exception:
            return None
    return None


def img_tag(src, qty=0, best=False, name=None):
    src = item_src(name, src)
    badge = f'<span class="qty-badge">×{qty}</span>' if qty else ""
    if best:
        badge += '<span class="best-badge">🔥 Bán chạy</span>'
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


def _copy_field(label, value, money=False):
    """Dòng thông tin ngân hàng kèm ô readonly + nút copy (bấm là copy để dán)."""
    if value in (None, ""):
        return ""
    color = "color:#b91c1c;font-weight:700" if money else "font-weight:700;color:#111827"
    return (f"<div class='bank-row'><span class='bank-lab'>{label}</span>"
            f"<input class='acc-input' readonly value=\"{esc(value)}\" style='{color}'>"
            f"<button type='button' class='cp-btn' "
            f"onclick='const i=this.previousElementSibling;i.focus();i.select();"
            f"try{{navigator.clipboard.writeText(i.value)}}catch(e){{document.execCommand(\"copy\")}};"
            f"this.textContent=\"✅ Đã copy\";setTimeout(()=>this.textContent=\"📋 Copy\",1500)'>📋 Copy</button></div>")


def payment_panel_html(s, amount, content, copy=False):
    uri, kind = payment_qr_uri(s, amount, content)
    if copy:
        rows = [
            _copy_field("Ngân hàng", s.get("bank_name", "")),
            _copy_field("Số tài khoản", s.get("account_no", "")),
            _copy_field("Chủ tài khoản", s.get("account_name", "").upper()),
            _copy_field("Số tiền", vnd(amount), money=True),
            _copy_field("Nội dung CK", content),
        ]
        info_html = "<div class='pay-info'>" + "".join(r for r in rows if r) + "</div>"
    else:
        info = []
        if s.get("bank_name") and s.get("account_no"):
            info.append(f"🏦 <b>{esc(s['bank_name'])}</b> · STK: <b>{esc(s['account_no'])}</b>")
        if s.get("account_name"):
            info.append(f"Chủ TK: <b>{esc(s['account_name'].upper())}</b>")
        info.append(f"Số tiền: <b style='color:#b91c1c'>{vnd(amount)}</b>")
        info.append(f"Nội dung CK: <b>{esc(content)}</b>")
        info_html = f"<div class='pay-info'>{'<br>'.join(info)}</div>"
    img = f'<img src="{esc(uri)}" alt="QR">' if uri else "<div>⚠️ Quán chưa cài đặt mã QR ngân hàng.</div>"
    note = "" if kind == "dynamic" else ("<div style='font-size:.8rem;color:#6b7280'>Quét mã rồi nhập đúng số tiền & nội dung bên dưới.</div>" if uri else "")
    return f'<div class="pay-card">{img}{info_html}{note}</div>'


# ================= HÓA ĐƠN =================
def invoice_html(o, s):
    items = json.loads(o["items_json"])
    rows = "".join(
        f"<tr><td>{esc(it['name'])}<br><small>{vnd(it['price'])} × {it['qty']}</small></td>"
        f"<td class='r'>{vnd(it['price'] * it['qty'])}</td></tr>" for it in items)
    paid = bool(o.get("paid", 0))
    content = o.get("pay_content") or pay_content_for(o["id"], o["table_num"])

    # Các dòng giảm giá: giảm % khuyến mãi + giảm thẳng (số tiền) + mã khuyến mãi
    subtotal = float(o["subtotal"] or 0)
    disc_rows = ""
    mp = float(o.get("manual_pct") or 0)
    ma = float(o.get("manual_amt") or 0)
    pct_amt = round(subtotal * mp / 100.0) if mp > 0 else 0.0
    if mp > 0:
        disc_rows += (f"<tr><td>Giảm giá khuyến mãi ({mp:.0f}%)</td>"
                      f"<td class='r'>−{vnd(pct_amt)}</td></tr>")
    if ma > 0:
        disc_rows += ("<tr><td>Giảm trực tiếp (số tiền)</td>"
                      f"<td class='r'>−{vnd(ma)}</td></tr>")
    pc = (o.get("promo_code") or "").strip()
    if pc:
        pr = read_df("SELECT discount_percent FROM promos WHERE code = ?", (pc,))
        if not pr.empty:
            cpct = float(pr.iloc[0]["discount_percent"])
            code_amt = round(max(0.0, subtotal - pct_amt - ma) * cpct / 100.0)
            disc_rows += (f"<tr><td>Mã khuyến mãi {esc(pc)} (−{cpct:.0f}%)</td>"
                          f"<td class='r'>−{vnd(code_amt)}</td></tr>")

    agg = float(o.get("agg_discount") or 0)  # bill gộp theo bàn: tổng giảm giá của các đơn
    if agg > 0:
        disc_rows += f"<tr><td>Giảm giá (các đơn)</td><td class='r'>−{vnd(agg)}</td></tr>"
    inv_title = o.get("title") or f"HÓA ĐƠN #{o['id']}"
    orders_line = f"<br>Gồm đơn: {esc(o['orders_note'])}" if o.get("orders_note") else ""

    # QR ngân hàng luôn hiển thị ở dưới hóa đơn khi chưa thanh toán
    uri, kind = payment_qr_uri(s, o["total"], content)
    qr_block = ""
    if uri and not paid:
        qr_block = ("<div class='qr'><div class='t'>💳 QUÉT MÃ NGÂN HÀNG CHUYỂN KHOẢN</div>"
                     + payment_panel_html(s, o["total"], content) + "</div>")
    note = f"<p><i>Ghi chú: {esc(o['note'])}</i></p>" if o.get("note") else ""
    return f"""<!DOCTYPE html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<style>
body{{font-family:Arial,Helvetica,sans-serif;background:#eee;margin:0;padding:10px;color:#111}}
.bill{{width:320px;max-width:100%;margin:0 auto;background:#fff;padding:14px 14px 18px;font-size:13px;box-shadow:0 2px 8px rgba(0,0,0,.15)}}
h2{{text-align:center;margin:0 0 2px;font-size:18px}} .c{{text-align:center}} .r{{text-align:right;white-space:nowrap;vertical-align:top}}
table{{width:100%;border-collapse:collapse}} td{{padding:4px 0;vertical-align:top}}
hr{{border:0;border-top:1px dashed #888;margin:8px 0}} small{{color:#555}}
.tot td{{font-weight:bold;font-size:15px;border-top:1px solid #000;padding-top:6px}}
.badge{{display:inline-block;border:2px solid {'#15803d' if paid else '#b91c1c'};color:{'#15803d' if paid else '#b91c1c'};padding:2px 10px;font-weight:bold;border-radius:6px;margin-top:6px}}
.pay-card{{text-align:center}} .pay-card img{{width:200px;max-width:100%}} .pay-info{{font-size:12px;line-height:1.5}}
.qr{{margin-top:8px}} .qr .t{{text-align:center;font-weight:bold;margin-bottom:4px;font-size:13px}}
button{{display:block;margin:12px auto 0;padding:10px 22px;font-size:15px;border:0;border-radius:8px;background:#2c1810;color:#fff}}
@media print{{body{{background:#fff;padding:0}} .bill{{box-shadow:none;width:100%}} button{{display:none}} .qr{{break-inside:avoid}}}}
</style></head><body><div class="bill">
<h2>{esc(s.get('shop_name'))}</h2>
<div class="c">{esc(s.get('shop_address'))}<br>{('ĐT: ' + esc(s['shop_phone'])) if s.get('shop_phone') else ''}</div><hr>
<div class="c"><b>{esc(inv_title)}</b></div>
<div>Bàn: <b>{esc(o['table_num'])}</b><br>Thời gian: {esc(o['created_at'])}<br>Thanh toán: {esc(o.get('payment_method'))}{orders_line}</div><hr>
<table>{rows}</table><hr>
<table><tr><td>Tạm tính</td><td class="r">{vnd(o['subtotal'])}</td></tr>{disc_rows}
<tr class="tot"><td>TỔNG CỘNG</td><td class="r">{vnd(o['total'])}</td></tr></table>
<div class="c"><span class="badge">{'ĐÃ THANH TOÁN' if paid else 'CHƯA THANH TOÁN'}</span></div>{note}
<div class="c"><i>{esc(s.get('invoice_footer'))}</i></div>
<hr>{qr_block}
</div><button onclick="window.print()">🖨️ In hóa đơn</button></body></html>"""


def show_invoice(order_row, s, key):
    o = dict(order_row)
    doc = invoice_html(o, s)
    components.html(doc, height=820, scrolling=True)
    W(st.download_button, "⬇️ Tải hóa đơn (HTML)", data=doc.encode("utf-8"),
      file_name=f"HoaDon_{o.get('file_tag') or o['id']}.html", mime="text/html", key=f"dl_inv_{key}")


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


_COL_ALIASES = {
    "Ten_Mon": ["ten_mon", "tên món", "ten mon", "name", "tên", "mon"],
    "Danh_Muc": ["danh_muc", "danh mục", "danh muc", "category", "loại", "loai"],
    "Gia_Tien": ["gia_tien", "giá tiền", "gia tien", "price", "giá", "gia", "giá bán", "gia ban"],
    "Link_Hinh_Anh": ["link_hinh_anh", "link hình ảnh", "link hinh anh", "link", "url", "image_url", "link ảnh", "link anh"],
    "Hinh_Anh": ["hinh_anh", "hình ảnh", "hinh anh", "ảnh", "anh", "image", "picture", "photo", "hình", "hinh"],
    "Mo_Ta": ["mo_ta", "mô tả", "mo ta", "description", "ghi chú", "ghi chu"],
    "Dang_Ban": ["dang_ban", "đang bán", "dang ban", "available", "is_available"],
}


def _canon_col(col):
    low = str(col).strip().lower()
    for k, al in _COL_ALIASES.items():
        if low == k.lower() or low in al or norm(low) in [norm(x) for x in al]:
            return k
    return str(col).strip()


def normalize_excel_df(df):
    return df.rename(columns={c: _canon_col(c) for c in df.columns})


XL_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
XL_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"


def _first_sheet_path(z):
    try:
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        sh = wb.find(f"{{{XL_NS}}}sheets")[0]
        rid = sh.get(f"{{{XL_REL}}}id")
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        for r in rels:
            if r.get("Id") == rid:
                t = r.get("Target").lstrip("/")
                return t if t.startswith("xl/") else posixpath.normpath(posixpath.join("xl", t))
    except Exception:
        pass
    return "xl/worksheets/sheet1.xml"


class _Zip:
    """Đọc file trong .xlsx, chấp nhận tên có hoặc không có dấu '/' đầu (file do xlsxwriter / WPS tạo)."""
    def __init__(self, data):
        self.z = zipfile.ZipFile(io.BytesIO(data))
        self.map = {n.lstrip("/"): n for n in self.z.namelist()}

    def namelist(self):
        return list(self.map)

    def read(self, name):
        return self.z.read(self.map[name.lstrip("/")])


def _rels_map(z, rels_path):
    try:
        return {r.get("Id"): r.get("Target") for r in ET.fromstring(z.read(rels_path))}
    except Exception:
        return {}


def _row_of(ref):
    m = re.match(r"[A-Z]+(\d+)", str(ref or ""))
    return int(m.group(1)) if m else None


def _incell_images(z, names, sheet_xml):
    """Ảnh 'Đặt trong ô' (Place in Cell) của Excel 365 và ảnh DISPIMG của WPS -> {số dòng Excel: bytes}."""
    out = {}
    # --- Excel 365: richData ---
    if "xl/richData/rdrichvalue.xml" in names:
        try:
            rel_t = _rels_map(z, "xl/richData/_rels/richValueRel.xml.rels")
            rel_list = [rel_t.get(el.get(f"{{{XL_REL}}}id")) for el in ET.fromstring(z.read("xl/richData/richValueRel.xml"))]
            keys = []
            if "xl/richData/rdrichvaluestructure.xml" in names:
                keys = [[k.get("n") for k in st_] for st_ in ET.fromstring(z.read("xl/richData/rdrichvaluestructure.xml"))]
            rv_rel = []
            for v in ET.fromstring(z.read("xl/richData/rdrichvalue.xml")):
                vals = [x.text for x in v]
                pos = 0
                try:
                    pos = keys[int(v.get("s", 0))].index("_rvRel:LocalImageIdentifier")
                except Exception:
                    pass
                try:
                    rv_rel.append(int(vals[pos]))
                except Exception:
                    rv_rel.append(None)
            vm_to_rv = {}
            if "xl/metadata.xml" in names:
                mx = ET.fromstring(z.read("xl/metadata.xml"))
                fut = []
                for fm in mx.iter(f"{{{XL_NS}}}futureMetadata"):
                    if fm.get("name") == "XLRICHVALUE":
                        for bk in fm.findall(f"{{{XL_NS}}}bk"):
                            rvb = [e for e in bk.iter() if e.tag.endswith("}rvb")]
                            fut.append(int(rvb[0].get("i")) if rvb else None)
                vmeta = mx.find(f"{{{XL_NS}}}valueMetadata")
                if vmeta is not None:
                    for i, bk in enumerate(vmeta.findall(f"{{{XL_NS}}}bk"), start=1):
                        rc = bk.find(f"{{{XL_NS}}}rc")
                        v = int(rc.get("v")) if rc is not None else i - 1
                        vm_to_rv[i] = fut[v] if v < len(fut) else v
            for c in ET.fromstring(z.read(sheet_xml)).iter(f"{{{XL_NS}}}c"):
                vm = c.get("vm")
                if not vm:
                    continue
                rvi = vm_to_rv.get(int(vm), int(vm) - 1)
                rel = rv_rel[rvi] if rvi is not None and rvi < len(rv_rel) else None
                tgt = rel_list[rel] if rel is not None and rel < len(rel_list) else None
                if not tgt:
                    continue
                path = posixpath.normpath(posixpath.join("xl/richData", tgt)) if not tgt.startswith("/") else tgt.lstrip("/")
                row = _row_of(c.get("r"))
                if path in names and row:
                    out.setdefault(row, z.read(path))
        except Exception:
            pass
    # --- WPS Office: =DISPIMG("ID_...",1) ---
    if "xl/cellimages.xml" in names:
        try:
            rel_t = _rels_map(z, "xl/_rels/cellimages.xml.rels")
            id_map = {}
            for pic in ET.fromstring(z.read("xl/cellimages.xml")).iter():
                if not pic.tag.endswith("}pic"):
                    continue
                nm, emb = None, None
                for e in pic.iter():
                    if e.tag.endswith("}cNvPr"):
                        nm = e.get("name")
                    if e.tag.endswith("}blip"):
                        emb = e.get(f"{{{XL_REL}}}embed")
                if nm and emb and rel_t.get(emb):
                    id_map[nm] = posixpath.normpath(posixpath.join("xl", rel_t[emb]))
            for c in ET.fromstring(z.read(sheet_xml)).iter(f"{{{XL_NS}}}c"):
                f = c.find(f"{{{XL_NS}}}f")
                txt = (f.text if f is not None else "") or ""
                if "DISPIMG" not in txt:
                    v = c.find(f"{{{XL_NS}}}v")
                    txt = (v.text if v is not None else "") or ""
                m = re.search(r'DISPIMG\(\s*"([^"]+)"', txt)
                row = _row_of(c.get("r"))
                if m and row and id_map.get(m.group(1)) in names:
                    out.setdefault(row, z.read(id_map[m.group(1)]))
        except Exception:
            pass
    return out


def read_menu_excel(data: bytes):
    """Đọc file Excel thực đơn kèm ảnh. Trả về DataFrame (cột chuẩn hóa) + cột _img (bytes ảnh nếu có)."""
    from openpyxl import load_workbook
    wb = load_workbook(io.BytesIO(data), data_only=False)
    ws = wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return pd.DataFrame()
    header = [str(h).strip() if h is not None else f"Cot_{i + 1}" for i, h in enumerate(rows[0])]
    recs = []
    for r_i, r in enumerate(rows[1:], start=2):
        if r is None or all(v is None or str(v).strip() == "" for v in r):
            continue
        d = {header[i]: r[i] for i in range(min(len(header), len(r)))}
        d["_row"] = r_i
        recs.append(d)
    df = normalize_excel_df(pd.DataFrame(recs))
    imgs = {}
    # 1) Ảnh nổi neo trong ô (openpyxl đọc được)
    for im in getattr(ws, "_images", []):
        try:
            anc = im.anchor
            fr = getattr(anc, "_from", None)
            if fr is None:
                continue
            row = fr.row + 1
            to = getattr(anc, "to", None)
            if to is not None and to.row > fr.row and fr.rowOff and fr.rowOff > 600000:
                row += 1  # ảnh nằm phần lớn ở dòng dưới
            imgs.setdefault(row, im._data())
        except Exception:
            continue
    # 2) Ảnh đặt trong ô (Excel 365) / WPS DISPIMG
    try:
        z = _Zip(data)
        names = set(z.namelist())
        for row, b in _incell_images(z, names, _first_sheet_path(z)).items():
            imgs.setdefault(row, b)
    except Exception:
        pass
    if not df.empty:
        df["_img"] = df["_row"].map(lambda r: imgs.get(int(r)))
    return df


def menu_excel_bytes(menu, place_in_cell=False, with_images=True):
    """Xuất thực đơn ra Excel, ảnh món nằm gọn trong ô cột 'Hinh_Anh'.
    place_in_cell=True: dùng 'Đặt trong ô' của Excel 365 (cần xlsxwriter >= 3.1.6)."""
    cols = ["Ten_Mon", "Danh_Muc", "Gia_Tien", "Hinh_Anh", "Link_Hinh_Anh", "Mo_Ta", "Dang_Ban"]
    widths = [28, 18, 13, 18, 34, 36, 10]
    rows = []
    for r in menu.to_dict("records"):
        name = str(r.get("name") or "")
        ip = str(r.get("image_path") or "").strip()
        local = find_item_img(name)
        link = ip if ip.startswith("http") else (item_img_rel(name) if local else (ip if ip and not ip.startswith("data:") else ""))
        raw = b""
        if with_images:
            if local:
                with open(local, "rb") as f:
                    raw = f.read()
            elif ip.startswith("data:") or _resolve_local(ip):
                raw = image_bytes_from_src(ip)
        thumb = b""
        if raw and HAS_PIL:
            try:
                thumb = to_jpeg_bytes(raw, max_side=260, quality=82)
            except Exception:
                thumb = b""
        rows.append({"vals": [name, r.get("category") or "", float(r.get("price") or 0), "", link,
                              str(r.get("description") or "") if str(r.get("description") or "").lower() not in ("nan", "none") else "",
                              "Có" if int(r.get("is_available") if pd.notna(r.get("is_available")) else 1) else "Không"],
                     "img": thumb})
    BOX_W, BOX_H = 132, 104  # px của ô ảnh (cột 18 ký tự, dòng 78pt)
    if place_in_cell:
        import xlsxwriter
        out = io.BytesIO()
        wbk = xlsxwriter.Workbook(out, {"in_memory": True})
        ws = wbk.add_worksheet("Menu")
        hf = wbk.add_format({"bold": True, "font_color": "#FFFFFF", "bg_color": "#2C1810", "valign": "vcenter", "border": 1})
        cf = wbk.add_format({"valign": "vcenter", "text_wrap": True, "border": 1})
        pf = wbk.add_format({"valign": "vcenter", "num_format": "#,##0", "border": 1})
        for i, (c, w) in enumerate(zip(cols, widths)):
            ws.write(0, i, c, hf)
            ws.set_column(i, i, w)
        ws.freeze_panes(1, 0)
        for ri, row in enumerate(rows, start=1):
            ws.set_row(ri, 78)
            for ci, v in enumerate(row["vals"]):
                ws.write(ri, ci, v, pf if ci == 2 else cf)
            if row["img"]:
                ws.embed_image(ri, 3, "anh.jpg", {"image_data": io.BytesIO(row["img"])})
        wbk.close()
        return out.getvalue()
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
    wb = Workbook()
    ws = wb.active
    ws.title = "Menu"
    thin = Side(style="thin", color="D9CFC3")
    bd = Border(left=thin, right=thin, top=thin, bottom=thin)
    for i, (c, w) in enumerate(zip(cols, widths), start=1):
        cell = ws.cell(row=1, column=i, value=c)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="2C1810")
        cell.alignment = Alignment(vertical="center")
        ws.column_dimensions[cell.column_letter].width = w
    ws.freeze_panes = "A2"
    pics = []
    for ri, row in enumerate(rows, start=2):
        ws.row_dimensions[ri].height = 78
        for ci, v in enumerate(row["vals"], start=1):
            cell = ws.cell(row=ri, column=ci, value=v)
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            cell.border = bd
            if ci == 3:
                cell.number_format = "#,##0"
        if row["img"]:
            pics.append((ri, row["img"]))
    if pics:
        from openpyxl.drawing.image import Image as XLImage
        from openpyxl.drawing.spreadsheet_drawing import TwoCellAnchor, AnchorMarker
        EMU = 9525
        for ri, data in pics:
            try:
                pim = Image.open(io.BytesIO(data))
                w, h = pim.size
                k = min((BOX_W - 8) / w, (BOX_H - 8) / h)
                w2, h2 = max(1, int(w * k)), max(1, int(h * k))
                xi = XLImage(io.BytesIO(data))
                xi.width, xi.height = w2, h2
                ox, oy = (BOX_W - w2) // 2, (BOX_H - h2) // 2
                anc = TwoCellAnchor(editAs="twoCell")
                anc._from = AnchorMarker(col=3, colOff=ox * EMU, row=ri - 1, rowOff=oy * EMU)
                anc.to = AnchorMarker(col=3, colOff=(ox + w2) * EMU, row=ri - 1, rowOff=(oy + h2) * EMU)
                xi.anchor = anc
                ws.add_image(xi)
            except Exception:
                continue
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def has_place_in_cell():
    try:
        import xlsxwriter
        return hasattr(xlsxwriter.worksheet.Worksheet, "embed_image")
    except Exception:
        return False


# ================= ÂM THANH =================
SOUND_MAX_BYTES = 2 * 1024 * 1024
SOUND_MIME = {"mp3": "audio/mpeg", "wav": "audio/wav", "ogg": "audio/ogg", "m4a": "audio/mp4", "aac": "audio/aac"}


def list_custom_sounds():
    try:
        return read_df("SELECT id, name, created_at FROM sounds ORDER BY id DESC")
    except Exception:
        return pd.DataFrame(columns=["id", "name", "created_at"])


@st.cache_data(show_spinner=False, max_entries=20)
def get_sound_uri(sid):
    try:
        r = read_df("SELECT data_uri FROM sounds WHERE id = ?", (int(sid),))
        return "" if r.empty else str(r.iloc[0]["data_uri"])
    except Exception:
        return ""


def sound_options():
    opts = list(SOUND_PRESETS)
    for r in list_custom_sounds().itertuples():
        opts.insert(len(opts) - 1, f"custom:{r.id}")  # đặt trước mục "Tắt"
    return opts


def sound_label(k):
    if str(k).startswith("custom:"):
        df = list_custom_sounds()
        try:
            row = df[df["id"] == int(str(k).split(":", 1)[1])]
            return f"🎵 {row.iloc[0]['name']} (tải lên)" if not row.empty else "🎵 Âm thanh đã xóa"
        except Exception:
            return "🎵 Âm thanh tải lên"
    return SOUND_PRESETS.get(k, ("❓ " + str(k), ""))[0]


def play_notification_sound(kind=None, setting_key="sound_type", volume=None, repeat=None):
    """Phát tiếng báo: preset (WebAudio) hoặc file âm thanh tự tải lên (HTML5 Audio)."""
    kind = str(kind or SET.get(setting_key, "chime"))
    vol = max(0.0, min(1.0, float(SET.get("sound_volume", 80) if volume is None else volume) / 100.0))
    rep = max(1, min(5, int(float(SET.get("sound_repeat", 1) if repeat is None else repeat))))
    nonce = datetime.now().timestamp()
    if kind.startswith("custom:"):
        uri = get_sound_uri(kind.split(":", 1)[1])
        if not uri:
            kind = "chime"
        else:
            components.html(f"""<script>/*{nonce}*/(function(){{try{{
            var a=new Audio({json.dumps(uri)}),n={rep},i=0;a.volume={vol};
            a.addEventListener('ended',function(){{i++;if(i<n){{a.currentTime=0;a.play().catch(function(){{}});}}}});
            a.play().catch(function(e){{console.log('autoplay blocked',e);}});}}catch(e){{}}}})();</script>""", height=0)
            return
    body = SOUND_PRESETS.get(kind, SOUND_PRESETS["chime"])[1]
    if not body or vol <= 0:
        return
    components.html(f"""<script>/*{nonce}*/
    try{{var ctx=new (window.AudioContext||window.webkitAudioContext)();var V={vol * 0.6:.3f};
    function beep(f,d,t){{setTimeout(function(){{var o=ctx.createOscillator(),g=ctx.createGain();
    o.type="sine";o.frequency.value=f;o.connect(g);g.connect(ctx.destination);g.gain.setValueAtTime(V,ctx.currentTime);
    o.start();g.gain.exponentialRampToValueAtTime(0.0001,ctx.currentTime+d);o.stop(ctx.currentTime+d);}},t);}}
    for(var r=0;r<{rep};r++){{(function(r){{setTimeout(function(){{ {body} }},r*1400);}})(r);}}
    }}catch(e){{}}
    </script>""", height=0)


# ================= ĐỌC ĐƠN BẰNG GIỌNG NÓI =================
# Bộ đọc chạy trong trang chính (không phải iframe) nên hàng đợi không mất khi Streamlit vẽ lại:
# đơn vào trước đọc trước, đọc xong hết đơn cũ mới tới đơn mới.
VOICE_ENGINE_JS = r"""
(function(W){
  if (W.__bdV) return;
  var ss = W.speechSynthesis;
  var V = W.__bdV = {q: [], busy: false, done: {}, cfg: {rate: 1, volume: 1, delay: 0}};
  function pick(){
    var vs = (ss && ss.getVoices()) || [];
    var vi = vs.filter(function(v){ return /^vi/i.test(v.lang) || /vietnam|tiếng việt|tieng viet/i.test(v.name); });
    var pref = ["HoaiMy", "Natural", "Google", "Linh", "An"];
    for (var p = 0; p < pref.length; p++) {
      for (var i = 0; i < vi.length; i++) { if (vi[i].name.indexOf(pref[p]) >= 0) return vi[i]; }
    }
    return vi[0] || null;
  }
  V.pick = pick;
  V.next = function(){
    if (V.busy || !ss) return;
    var t = V.q.shift();
    if (!t) return;
    V.busy = true;
    var u = new W.SpeechSynthesisUtterance(t);
    u.lang = "vi-VN"; u.rate = V.cfg.rate || 1; u.volume = V.cfg.volume; u.pitch = 1;
    var v = pick(); if (v) u.voice = v;
    var fin = false;
    function done(){ if (fin) return; fin = true; W.clearTimeout(V.timer); V.cur = null; V.busy = false; W.setTimeout(V.next, 650); }
    u.onend = done; u.onerror = done; V.cur = u;   // giữ tham chiếu để Chrome không thu hồi
    V.timer = W.setTimeout(function(){ try { ss.cancel(); } catch (e) {} done(); }, 8000 + t.length * 190 / (V.cfg.rate || 1));
    try { if (ss.paused) ss.resume(); ss.speak(u); } catch (e) { done(); }
  };
  V.add = function(items, cfg){
    for (var k in cfg) V.cfg[k] = cfg[k];
    var idle = !V.busy && V.q.length === 0;
    items.forEach(function(it){
      if (it.id) { if (V.done[it.id]) return; V.done[it.id] = 1; }
      for (var r = 0; r < (it.repeat || 1); r++) V.q.push(it.text);
    });
    if (idle) W.setTimeout(V.next, V.cfg.delay || 0); else V.next();
  };
  V.stop = function(){ V.q = []; try { ss.cancel(); } catch (e) {} V.busy = false; };
  if (ss && ss.onvoiceschanged !== undefined) ss.onvoiceschanged = function(){};
})(window);
"""


def voice_on():
    return str(SET.get("voice_on", "1")) != "0"


def table_spoken(tn):
    t = str(tn or "")
    if "mang" in norm(t):
        return "Khách mang về"
    m = re.search(r"(\d+)", t)
    return f"Bàn {int(m.group(1))}" if m else t


def order_speech(o, prefix=None):
    """Câu đọc cho 1 đơn: 'Có đơn mới. Bàn 2. 2 Bạc xỉu, 1 Trà đào cam sả. Ghi chú: ít đá.'"""
    try:
        items = json.loads(o["items_json"]) if isinstance(o.get("items_json"), str) else (o.get("items_json") or [])
    except Exception:
        items = []
    parts = [f"{int(it.get('qty', 1))} {str(it.get('name', '')).strip()}" for it in items]
    pre = str(SET.get("voice_prefix") or "Có đơn mới").strip() if prefix is None else prefix
    txt = (f"{pre}. " if pre else "") + f"{table_spoken(o.get('table_num'))}. " + ", ".join(parts) + "."
    note = str(o.get("note") or "").strip()
    if note and note.lower() not in ("nan", "none") and str(SET.get("voice_note", "1")) != "0":
        txt += f" Ghi chú: {note}."
    return txt


def voice_enqueue(items, rate=None, repeat=None, delay=None, force=False):
    """items: [{'id': 'o12', 'text': '...'}]. id dùng để không đọc trùng 1 đơn 2 lần."""
    if not items or (not force and not voice_on()):
        return
    rep_n = max(1, min(3, int(float(SET.get("voice_repeat", 1) if repeat is None else repeat))))
    cfg = {"rate": float(SET.get("voice_rate", 1.0) if rate is None else rate),
           "volume": max(0.1, min(1.0, float(SET.get("sound_volume", 80) or 80) / 100.0)),
           "delay": int(1600 if delay is None else delay)}
    for it in items:
        it.setdefault("repeat", rep_n)
    nonce = datetime.now().timestamp()
    components.html(f"""<script>/*{nonce}*/(function(){{
      var W; try {{ W = window.parent; void W.document.body; }} catch (e) {{ W = window; }}
      if (!W.__bdV) {{ var sc = W.document.createElement('script'); sc.textContent = {json.dumps(VOICE_ENGINE_JS)};
        W.document.head.appendChild(sc); }}
      if (W.__bdV) W.__bdV.add({json.dumps(items, ensure_ascii=False)}, {json.dumps(cfg)});
    }})();</script>""", height=0)


def voice_stop():
    components.html(f"""<script>/*{datetime.now().timestamp()}*/try{{var W=window.parent;if(W.__bdV)W.__bdV.stop();
    else if(W.speechSynthesis)W.speechSynthesis.cancel();}}catch(e){{}}</script>""", height=0)


def voice_check_widget():
    """Hiện máy đang dùng có giọng tiếng Việt hay không."""
    components.html("""<div id="vc" style="font-family:'Be Vietnam Pro',Arial,sans-serif;font-size:13px;padding:8px 12px;
    border-radius:12px;background:#f3ece4;color:#2c1810;font-weight:600">Đang kiểm tra giọng đọc…</div>
    <script>
    function chk(){var el=document.getElementById('vc');var ss=window.speechSynthesis;
      if(!ss){el.textContent='⚠️ Trình duyệt này không hỗ trợ đọc giọng nói. Hãy dùng Chrome, Edge hoặc Safari.';el.style.background='#fee2e2';el.style.color='#991b1b';return;}
      var vs=ss.getVoices()||[];var vi=vs.filter(function(v){return /^vi/i.test(v.lang);});
      if(vi.length){el.textContent='✅ Máy này có giọng tiếng Việt: '+vi.map(function(v){return v.name;}).slice(0,3).join(', ');
        el.style.background='#dcfce7';el.style.color='#14532d';}
      else if(vs.length){el.innerHTML='⚠️ Chưa có giọng tiếng Việt trên máy này (sẽ đọc bằng giọng mặc định, nghe sai dấu). '+
        'Android: Cài đặt → Chuyển văn bản thành giọng nói → cài tiếng Việt. Windows: Cài đặt → Thời gian & ngôn ngữ → Giọng nói → thêm Tiếng Việt. '+
        'Hoặc mở app bằng Microsoft Edge (có sẵn giọng HoaiMy).';el.style.background='#fef9c3';el.style.color='#713f12';}}
    chk(); if(window.speechSynthesis){speechSynthesis.onvoiceschanged=chk; setTimeout(chk,1200);}
    </script>""", height=96)


# ================= NỀN & MÀU CHỦ ĐẠO =================
DARK_VARS = (":root{--bg:#14110f;--card:#1e1916;--line:#3b322c;--muted:#cfc3b8;--text:#f3eee8;--strong:#ffffff;"
             "--soft:#2b241f;--heading:#f6d7b0;--input-bg:#26201c;--input-line:#5a4c42;--price:#ff9a8f;"
             "--nav-bg:rgba(20,17,15,.92);--btn2-bg:#26201c;color-scheme:dark;}"
             ".stApp{background:var(--bg) !important;color:var(--text);}"
             ".stButton > button[kind=\"primary\"], .stDownloadButton > button[kind=\"primary\"], .stFormSubmitButton > button[kind=\"primary\"]"
             "{background:var(--brand-3) !important;border-color:var(--brand-3) !important;}"
             "[data-testid=\"stButtonGroup\"] button[kind*=\"Active\"], [data-testid=\"stButtonGroup\"] button[aria-checked=\"true\"]"
             "{background:var(--brand-3) !important;border-color:var(--brand-3) !important;}"
             ".st-key-cartbar{border:1px solid rgba(255,255,255,.14);}"
             ".stTabs [data-baseweb=\"tab-highlight\"]{background:var(--heading) !important;}"
             "div[data-testid=\"stVerticalBlockBorderWrapper\"]{box-shadow:none !important;}"
             ".item-cat, .sr-cat, .kds-age{color:var(--heading) !important;}"
             ".kds-age.late{color:#b91c1c !important;} .find-hit{background:var(--brand-3) !important;}"
             ".best-badge{color:#fff !important;} .cp-btn{border-color:var(--input-line) !important;}")


def hex_luminance(hexc):
    """Độ sáng tương đối 0 (đen) -> 1 (trắng) theo chuẩn WCAG."""
    try:
        h = str(hexc).strip().lstrip("#")
        if len(h) == 3:
            h = "".join(ch * 2 for ch in h)
        rgb = [int(h[i:i + 2], 16) / 255.0 for i in (0, 2, 4)]
        lin = [c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4 for c in rgb]
        return 0.2126 * lin[0] + 0.7152 * lin[1] + 0.0722 * lin[2]
    except Exception:
        return 1.0


def text_on(hexc):
    """Nền đậm -> chữ trắng, nền sáng -> chữ đen."""
    return "#ffffff" if hex_luminance(hexc) < 0.36 else "#111827"


def apply_background():
    th = THEMES.get(str(SET.get("theme", "coffee")), THEMES["coffee"])
    css = f":root{{--brand:{th[1]};--brand-2:{th[2]};--brand-3:{th[3]};}}"
    mode = str(SET.get("bg_mode", "default"))
    ui = str(SET.get("ui_mode", "auto"))
    custom = str(SET.get("bg_custom") or "#2c1810")
    custom_dark = mode == "custom" and text_on(custom) == "#ffffff"
    if mode == "image" and SET.get("bg_image"):
        light_bg = (".stApp{background:linear-gradient(rgba(255,255,255,.88),rgba(250,247,242,.94)),"
                    f"url('{SET['bg_image']}') center/cover fixed !important;}}")
        dark_bg = (".stApp{background:linear-gradient(rgba(16,13,11,.86),rgba(16,13,11,.93)),"
                   f"url('{SET['bg_image']}') center/cover fixed !important;}}")
    else:
        col = custom if mode == "custom" else BG_COLORS.get(mode, BG_COLORS["default"])
        light_bg = f":root{{--bg:{col};}} .stApp{{background:var(--bg) !important;}}"
        dark_bg = f":root{{--bg:{col};}}" if custom_dark else ""
    if ui == "dark" or custom_dark:
        css += DARK_VARS + dark_bg
        if custom_dark:  # nền tự chọn màu đậm: giữ màu nền, thẻ hơi sáng hơn nền
            css += (f":root{{--bg:{custom};--card:rgba(255,255,255,.07);--soft:rgba(255,255,255,.1);"
                    f"--nav-bg:{custom}ee;}} .stApp{{background:var(--bg) !important;}}")
    elif ui == "auto":
        css += light_bg + "@media (prefers-color-scheme: dark){" + DARK_VARS + dark_bg + "}"
    else:
        css += light_bg
    st.markdown(f"<style>{css}</style>", unsafe_allow_html=True)


# ================= SESSION =================
qp = st.query_params
defaults = {"cart": {}, "is_admin": False, "current_user": None, "logout_confirm": False, "last_global_notification_id": 0, "last_order_id": None, "last_call_id": None, "my_orders": [],
            "just_ordered": None, "voice_replay": None, "login_fails": 0, "login_lock_until": 0.0, "last_call": {},
            "view": "customer" if qp.get("ban") else "admin"}
for k, v in defaults.items():
    if k not in st.session_state:
        st.session_state[k] = v
ensure_legacy_admin()
SET = get_settings()
st.markdown("""
<style>
.block-container{max-width:1500px;padding-top:1rem;padding-bottom:3rem}
div[data-testid="stVerticalBlockBorderWrapper"]{border-radius:16px!important;border-color:rgba(120,90,65,.22)!important}
.stButton>button,.stDownloadButton>button,.stFormSubmitButton>button{min-height:42px;border-radius:11px!important;font-weight:650!important;white-space:normal!important;line-height:1.25!important}
.stTextInput input,.stNumberInput input,.stSelectbox [data-baseweb="select"]>div,.stTextArea textarea{border-radius:10px!important;min-height:42px}
.stTabs [data-baseweb="tab"]{min-height:44px;font-weight:650}
@media(max-width:768px){.block-container{padding-left:.75rem;padding-right:.75rem;padding-top:.5rem}.stTabs [data-baseweb="tab"]{padding:8px 9px;font-size:12px}[data-testid="stHorizontalBlock"]{gap:.5rem}}
</style>
""",unsafe_allow_html=True)
TABLE_COUNT = max(1, int(float(SET.get("table_count") or 20)))
ACCEPTING = str(SET.get("accepting_orders", "1")) != "0"
apply_background()


def all_tables():
    return [f"Bàn {i:02d}" for i in range(1, TABLE_COUNT + 1)] + ["Mang về (Take-away)"]


# ================= TIỆN ÍCH GIAO DIỆN =================
def kbox(key, border=False):
    """Container có key (để CSS nhắm chính xác). Tự lùi về container thường nếu Streamlit cũ."""
    try:
        return st.container(key=key, border=border)
    except TypeError:
        return st.container(border=border)


def seg(label, options, key, default=None, fmt=None):
    """Thanh chọn dạng nút (segmented). Luôn trả về một giá trị hợp lệ."""
    if key not in st.session_state and default is not None:
        st.session_state[key] = default
    fmt = fmt or (lambda x: x)
    if hasattr(st, "segmented_control"):
        v = st.segmented_control(label, options, key=key, format_func=fmt, label_visibility="collapsed")
    else:
        v = st.radio(label, options, key=key, format_func=fmt, horizontal=True, label_visibility="collapsed")
    if v is None or v not in options:
        v = st.session_state.get(key + "__last", default if default in options else options[0])
    st.session_state[key + "__last"] = v
    return v


def empty_state(icon, title, sub=""):
    st.markdown(f"<div class='empty'><div class='ic'>{icon}</div><div class='t'>{esc(title)}</div>"
                f"<div class='s'>{esc(sub)}</div></div>", unsafe_allow_html=True)


def parse_dt(s):
    try:
        return datetime.strptime(str(s), DT_FMT).replace(tzinfo=VN_TZ)
    except Exception:
        return None


def minutes_ago(s):
    d = parse_dt(s)
    return max(0, int((now_vn() - d).total_seconds() // 60)) if d else 0


@st.cache_data(ttl=300, show_spinner=False)
def best_sellers(n=3):
    try:
        df = read_df("SELECT items_json FROM orders WHERE status != 'Hủy' ORDER BY id DESC LIMIT 600")
        cnt = {}
        for js in df["items_json"]:
            for it in json.loads(js):
                cnt[it["name"]] = cnt.get(it["name"], 0) + int(it.get("qty", 1))
        return set(k for k, _ in sorted(cnt.items(), key=lambda x: -x[1])[:n])
    except Exception:
        return set()


def explode_items(df):
    rows = []
    for _, o in df.iterrows():
        try:
            for it in json.loads(o["items_json"]):
                rows.append({"Món": it["name"], "SL": int(it["qty"]), "Doanh thu": float(it["price"]) * int(it["qty"]),
                             "order_id": int(o["id"])})
        except Exception:
            continue
    return pd.DataFrame(rows, columns=["Món", "SL", "Doanh thu", "order_id"])


# ================= GỌI NHÂN VIÊN =================
def request_call(table, kind):
    last = st.session_state.last_call
    key = f"{table}|{kind}"
    nowt = time.time()
    if nowt - last.get(key, 0) < 60:
        st.toast("Đã báo rồi, nhân viên đang tới bàn bạn 🙏", icon="⏳")
        return
    run("INSERT INTO calls (table_num, kind, created_at, done) VALUES (?,?,?,0)", (table, kind, now_vn().strftime(DT_FMT)))
    last[key] = nowt
    st.toast(f"Đã gửi: {CALL_KINDS.get(kind, kind)}", icon="✅")


def call_done(cid):
    run("UPDATE calls SET done = 1 WHERE id = ?", (int(cid),))


# ================= CALLBACKS GIỎ HÀNG =================
def cart_add(item_id, name, price):
    st.session_state.just_ordered = None
    c = st.session_state.cart
    if item_id in c:
        c[item_id]["qty"] += 1
    else:
        c[item_id] = {"name": name, "price": float(price), "qty": 1}
    st.toast(f"Đã thêm {name}", icon="✅")


def cart_inc(item_id):
    if item_id in st.session_state.cart:
        st.session_state.cart[item_id]["qty"] += 1


def cart_dec(item_id):
    c = st.session_state.cart
    if item_id in c:
        c[item_id]["qty"] -= 1
        if c[item_id]["qty"] <= 0:
            del c[item_id]


def cart_del(item_id):
    st.session_state.cart.pop(item_id, None)


def cart_clear():
    st.session_state.cart = {}


def goto(view):
    st.session_state.view = view


def set_nav(v):
    st.session_state.cnav = v


def new_order_again():
    st.session_state.just_ordered = None
    st.session_state.cnav = "menu"


def customer_cancel(oid):
    if oid in st.session_state.my_orders:
        run("UPDATE orders SET status = 'Hủy' WHERE id = ? AND status = 'Mới'", (int(oid),))
        st.toast(f"Đã hủy đơn #{oid}", icon="🗑️")


# ================= THẺ MÓN (LƯỚI) =================
def render_menu_cards(rows, cart, per=4):
    if not rows:
        empty_state("🔍", "Không tìm thấy món phù hợp", "Thử từ khóa ngắn hơn, VD: 'cà phê', 'trà', 'cam'.")
        return
    best = best_sellers()
    for start in range(0, len(rows), per):
        cols = st.columns(per)
        for col, row in zip(cols, rows[start:start + per]):
            with col:
                with st.container(border=True):
                    iid = str(row["id"])
                    qty = cart.get(iid, {}).get("qty", 0)
                    desc = str(row.get("description") or "").strip()
                    if desc.lower() in ("nan", "none"):
                        desc = ""
                    st.markdown(
                        f"<span class='prod-grid-mark'></span><div class='menu-card'>"
                        f"{img_tag(row['image_path'], qty, best=row['name'] in best, name=row['name'])}"
                        f"<div class='item-cat'>{esc(row['category'] or 'Đồ uống')}</div>"
                        f"<div class='item-name'>{esc(row['name'])}</div>"
                        + (f"<div class='item-desc'>{esc(desc)}</div>" if desc else "") +
                        f"<div class='item-price'>{vnd(row['price'])}</div></div>",
                        unsafe_allow_html=True)
                    if qty:
                        with kbox(f"row_q_{iid}"):
                            a, b, c = st.columns(3)
                            a.button("➖", key=f"gdec_{iid}", on_click=cart_dec, args=(iid,))
                            b.markdown(f"<div class='qty-num'>{qty}</div>", unsafe_allow_html=True)
                            c.button("➕", key=f"add_{iid}", on_click=cart_add, args=(iid, row["name"], row["price"]),
                                     type="primary")
                    else:
                        W(st.button, "➕ Thêm", key=f"add_{iid}", on_click=cart_add, args=(iid, row["name"], row["price"]))


# ================= CARD ĐƠN HÀNG (KHÁCH) =================
def status_steps_html(status):
    if status == "Hủy":
        return "<div class='kds-note' style='background:#f3f4f6;color:#374151'>⚫ Đơn đã hủy</div>"
    steps = [("Mới", "Đã nhận"), ("Đang pha chế", "Đang pha"), ("Hoàn thành", "Sẵn sàng")]
    keys = [k for k, _ in steps]
    idx = keys.index(status) if status in keys else 0
    parts = "".join(f"<div class='step-w {'on' if i <= idx else ''}'><div class='step {'on' if i <= idx else ''}'></div>"
                    f"<span>{lab}</span></div>" for i, (_, lab) in enumerate(steps))
    return f"<div class='steps'>{parts}</div>"


# ================= BILL CỘNG DỒN THEO BÀN =================
def is_takeaway(t):
    return "mang" in norm(str(t or ""))


def get_table_adj():
    d = read_df("SELECT * FROM table_adj")
    return {str(r["table_num"]): r for r in d.to_dict("records")}


def adj_calc(sub, pct, cash, code):
    """Giảm % + giảm thẳng + mã khuyến mãi (cùng công thức với hóa đơn từng đơn)."""
    sub, pct, cash = float(sub or 0), float(pct or 0), float(cash or 0)
    pct_amt = round(sub * pct / 100.0)
    code = str(code or "").strip().upper()
    code_pct, code_amt, code_ok = 0.0, 0, True
    if code:
        pr = read_df("SELECT discount_percent FROM promos WHERE code = ?", (code,))
        if pr.empty:
            code_ok = False
        else:
            code_pct = float(pr.iloc[0]["discount_percent"])
            code_amt = round(max(0.0, sub - pct_amt - cash) * code_pct / 100.0)
    return {"sub": sub, "pct": pct, "pct_amt": pct_amt, "cash": cash, "code": code, "code_pct": code_pct,
            "code_amt": code_amt, "code_ok": code_ok, "disc": pct_amt + cash + code_amt,
            "total": max(0.0, sub - pct_amt - cash - code_amt), "adjusted": True}


def bill_calc(df, adj=None):
    """Tổng bill của 1 bàn. Có điều chỉnh của quầy -> tính lại từ tạm tính; chưa có -> cộng tổng các đơn."""
    if adj:
        return adj_calc(df["subtotal"].sum(), adj.get("manual_pct"), adj.get("manual_amt"), adj.get("promo_code"))
    return {"sub": float(df["subtotal"].sum()), "pct": 0, "pct_amt": 0, "cash": 0, "code": "", "code_pct": 0,
            "code_amt": 0, "code_ok": True, "disc": float(df["discount"].sum()), "total": float(df["total"].sum()),
            "adjusted": False}


def table_bills(df=None):
    """{bàn: {'n': số đơn, 'total': tiền (đã tính điều chỉnh), 'ids': [...]}} — đơn chưa thanh toán, không tính đơn hủy.
    'Mang về' không cộng dồn (mỗi khách một đơn riêng)."""
    if df is None:
        df = read_df("SELECT id, table_num, subtotal, discount, total, paid, status FROM orders "
                     "WHERE paid = 0 AND status != 'Hủy'")
    out = {}
    if df is not None and not df.empty:
        u = df[(df["paid"] == 0) & (df["status"] != "Hủy")]
        for _, r in u.iterrows():
            t = str(r["table_num"])
            if is_takeaway(t):
                continue
            b = out.setdefault(t, {"n": 0, "total": 0.0, "sub": 0.0, "ids": []})
            b["n"] += 1
            b["total"] += float(r["total"] or 0)
            b["sub"] += float(r["subtotal"] or 0)
            b["ids"].append(int(r["id"]))
    adj = get_table_adj()
    for t, a in adj.items():
        if t in out:
            out[t]["total"] = adj_calc(out[t]["sub"], a.get("manual_pct"), a.get("manual_amt"), a.get("promo_code"))["total"]
        else:  # bàn đã hết bill (đã thu / hủy hết) -> bỏ điều chỉnh cũ
            run("DELETE FROM table_adj WHERE table_num = ?", (t,))
    return out


def table_label(t, bills):
    if is_takeaway(t):
        return t
    b = bills.get(t)
    return f"{t} · 🔴 Chưa thanh toán {vnd(b['total'])}" if b else f"{t} · 🟢 Trống"


def table_counts(tables, bills):
    real = [t for t in tables if not is_takeaway(t)]
    busy = sum(1 for t in real if t in bills)
    return len(real) - busy, busy


def table_board_html(bills):
    chips = []
    for t in all_tables():
        if is_takeaway(t):
            continue
        n = table_no(t)
        b = bills.get(t)
        if b:
            chips.append(f"<span style='display:inline-block;margin:2px;padding:3px 9px;border-radius:999px;background:#fee2e2;"
                         f"color:#991b1b;font-weight:700;font-size:.78rem'>🔴 {n:02d} · {vnd(b['total'])}</span>")
        else:
            chips.append(f"<span style='display:inline-block;margin:2px;padding:3px 9px;border-radius:999px;background:#dcfce7;"
                         f"color:#14532d;font-weight:700;font-size:.78rem'>🟢 {n:02d}</span>")
    free, busy = table_counts(all_tables(), bills)
    return (f"<div style='margin:.2rem 0 .5rem'><div style='font-weight:700;font-size:.85rem;margin-bottom:2px'>"
            f"🪑 Bàn: 🟢 {free} trống · 🔴 {busy} chưa thanh toán</div>{''.join(chips)}</div>")


def _board_pick():
    v = st.session_state.get("board_pick")
    st.session_state.bill_table = v if v else None
    if v:
        st.session_state.ord_mode = "detail"   # nhảy sang tab Bill bàn · In bill
        st.session_state.ord_payf = "unpaid"
    st.session_state.need_full_rerun = True    # cần vẽ lại cả trang để đổi tab


def _clear_bill_table():
    st.session_state.bill_table = None
    st.session_state.pop("board_pick", None)


def board_picker(bills):
    """Dải ô số bàn: bấm vào số bàn để mở bill gộp của bàn đó."""
    free, busy = table_counts(all_tables(), bills)
    st.markdown(f"<div style='font-weight:700;font-size:.85rem;margin:.2rem 0'>🪑 Bàn: 🟢 {free} trống · "
                f"🔴 {busy} chưa thanh toán <span style='font-weight:500;opacity:.75'>— bấm số bàn để tính bill</span></div>",
                unsafe_allow_html=True)
    opts = [t for t in all_tables() if not is_takeaway(t)]

    def fmt(t):
        if t is None:
            return "— Chọn bàn —"
        n, b = table_no(t), bills.get(t)
        return f"🔴 Bàn {n:02d} · {vnd(b['total'])}" if b else f"🟢 Bàn {n:02d}"

    with kbox("tblboard"):
        if hasattr(st, "pills"):
            st.pills("Chọn bàn", opts, selection_mode="single", format_func=fmt, key="board_pick",
                     label_visibility="collapsed", on_change=_board_pick)
        else:
            st.selectbox("Chọn bàn", [None] + opts, format_func=fmt, key="board_pick", on_change=_board_pick)


def table_pay_content(table):
    n = table_no(table)
    return f"BAN{n:02d}" if n >= 0 else "BAN"


def unpaid_orders_of(table):
    return read_df("SELECT * FROM orders WHERE table_num = ? AND paid = 0 AND status != 'Hủy' ORDER BY id", (table,))


def merge_bill(df):
    items = {}
    for js in df["items_json"]:
        try:
            its = json.loads(js)
        except Exception:
            its = []
        for it in its:
            k = (it["name"], float(it["price"]))
            items[k] = items.get(k, 0) + int(it["qty"])
    return [{"name": n, "price": pr, "qty": q} for (n, pr), q in items.items()]


def table_invoice_row(table, df, adj=None):
    methods = []
    for m in df["payment_method"].dropna():
        if m not in methods:
            methods.append(m)
    ids = [int(i) for i in df["id"]]
    calc = bill_calc(df, adj)
    row = {"id": max(ids), "title": f"BILL GỘP · {table.upper()}", "table_num": table,
           "created_at": str(df.iloc[0]["created_at"]), "payment_method": " / ".join(methods) or "—",
           "items_json": json.dumps(merge_bill(df), ensure_ascii=False),
           "subtotal": calc["sub"], "total": calc["total"], "discount": calc["disc"],
           "agg_discount": 0, "manual_pct": 0, "manual_amt": 0, "promo_code": "", "note": "", "paid": 0,
           "pay_content": table_pay_content(table), "orders_note": ", ".join(f"#{i}" for i in ids),
           "file_tag": f"Ban{table_no(table):02d}"}
    if calc["adjusted"]:
        row.update(manual_pct=calc["pct"], manual_amt=calc["cash"], promo_code=calc["code"])
    else:
        row["agg_discount"] = calc["disc"]
    return row


def collect_table(table, override=None):
    """Thu tiền cả bàn: áp giá đã điều chỉnh (nếu có) vào các đơn, đánh dấu đã thu + báo âm thanh."""
    df = unpaid_orders_of(table)
    if df.empty:
        return
    paid_order_ids = [int(x) for x in df["id"].tolist()]
    adj = override or get_table_adj().get(table)
    if adj and not df.empty:
        calc = adj_calc(df["subtotal"].sum(), adj.get("manual_pct"), adj.get("manual_amt"), adj.get("promo_code"))
        total_all, sub_all, remain = calc["total"], calc["sub"], calc["total"]
        rows = df.to_dict("records")
        for i, r in enumerate(rows):  # chia tổng tiền sau giảm cho từng đơn theo tỷ lệ để báo cáo doanh thu đúng
            if i == len(rows) - 1:
                t_i = remain
            else:
                t_i = round(total_all * float(r["subtotal"] or 0) / sub_all) if sub_all > 0 else 0
                remain -= t_i
            t_i = max(0.0, float(t_i))
            d_i = max(0.0, float(r["subtotal"] or 0) - t_i)
            run("UPDATE orders SET discount = ?, total = ?, manual_pct = 0, manual_amt = ?, promo_code = '' WHERE id = ?",
                (d_i, t_i, d_i, int(r["id"])))
    run("UPDATE orders SET paid = 1 WHERE table_num = ? AND paid = 0 AND status != 'Hủy'", (table,))
    placeholders = ",".join(["?"] * len(paid_order_ids))
    paid_sum = read_df(f"SELECT COALESCE(SUM(total),0) AS amount FROM orders WHERE id IN ({placeholders}) AND paid=1 AND status!='Hủy'", tuple(paid_order_ids))
    paid_total = float(paid_sum.iloc[0]["amount"]) if not paid_sum.empty else 0.0
    notify_all_users("paid", "Đã thu tiền", f"{table} đã thu tiền. Tổng thanh toán {vnd(paid_total)}.", table)
    run("DELETE FROM table_adj WHERE table_num = ?", (table,))
    tn = table_no(table)
    for k in (f"tb_mp_{tn}", f"tb_ma_{tn}", f"tb_pc_{tn}"):
        st.session_state.pop(k, None)
    st.session_state.paid_alert = {"id": f"t{tn}", "table": table}


def save_table_adj(table, pct, cash, code):
    run("INSERT OR REPLACE INTO table_adj (table_num, manual_pct, manual_amt, promo_code) VALUES (?,?,?,?)",
        (table, float(pct or 0), float(cash or 0), str(code or "").strip().upper()))


def table_bill_card(table, prefix, admin=False):
    """Bill cộng dồn của 1 bàn: gộp món của tất cả đơn chưa thanh toán (quầy có thể giảm giá cho cả bàn)."""
    if not table or is_takeaway(table):
        return
    df = unpaid_orders_of(table)
    if df.empty:
        if admin:
            st.success(f"✅ {table} không còn bill chưa thanh toán.")
        return
    merged = merge_bill(df)
    saved_adj = get_table_adj().get(table)
    calc = bill_calc(df, saved_adj)
    tn = table_no(table)
    with st.container(border=True):
        st.markdown(f"**🧾 Bill {esc(table)}** · {len(df)} đơn cộng dồn")
        st.markdown("".join(
            f"• <b>{esc(i['name'])}</b> × {i['qty']} — <span style='color:var(--price);font-weight:700'>"
            f"{vnd(i['price'] * i['qty'])}</span><br>" for i in merged), unsafe_allow_html=True)
        if not admin:
            if calc["disc"] > 0:
                st.caption(f"Đã giảm tổng cộng: −{vnd(calc['disc'])}")
            st.markdown(f"<div class='grand-total'><span>💰 Tổng bill bàn</span><b>{vnd(calc['total'])}</b></div>",
                        unsafe_allow_html=True)
            st.caption("Đặt thêm món sẽ được cộng dồn vào bill này. Gọi nhân viên để thanh toán tiền mặt, "
                       "hoặc quét QR bên dưới để chuyển khoản cả bàn.")
            if st.toggle("💳 Quét QR thanh toán cả bàn", key=f"{prefix}_tbqr_{tn}"):
                st.markdown(payment_panel_html(SET, calc["total"], table_pay_content(table), copy=True), unsafe_allow_html=True)
            if st.toggle("🧾 Xem bill cả bàn", key=f"{prefix}_tbinv_{tn}"):
                show_invoice(table_invoice_row(table, df, saved_adj), SET, f"{prefix}_tb_{tn}")
            return

        # ---------- Quầy: điều chỉnh giá cho cả bàn ----------
        st.caption(" · ".join(f"#{int(r['id'])} {STATUS_ICON.get(r['status'], '')}{r['status']} {vnd(r['total'])}"
                              for _, r in df.iterrows()))
        sub = calc["sub"]
        codes = {str(c).strip().upper() for c in df["promo_code"].fillna("") if str(c).strip()}
        d_pct = int(float(saved_adj["manual_pct"] or 0)) if saved_adj else 0
        d_amt = int(float(saved_adj["manual_amt"] or 0)) if saved_adj else 0
        d_code = (str(saved_adj["promo_code"] or "") if saved_adj else (next(iter(codes)) if len(codes) == 1 else ""))
        mp_k, ma_k, pc_k = f"tb_mp_{tn}", f"tb_ma_{tn}", f"tb_pc_{tn}"
        if mp_k not in st.session_state:
            st.session_state[mp_k] = d_pct
        if ma_k not in st.session_state:
            st.session_state[ma_k] = d_amt
        if pc_k not in st.session_state:
            st.session_state[pc_k] = d_code
        st.markdown("**🎛️ Điều chỉnh giá trước khi in (áp dụng cho cả bàn)**")
        cma, cmb = st.columns(2)
        manual_pct = cma.number_input("Giảm (%)", min_value=0, max_value=100, step=1, key=mp_k)
        cash_amt = cmb.number_input("Giảm thẳng (đ)", min_value=0, step=1000, key=ma_k)
        code_in = st.text_input("Mã khuyến mãi", key=pc_k, placeholder="VD: GIAM10")
        pv = adj_calc(sub, manual_pct, cash_amt, code_in)
        if code_in.strip() and not pv["code_ok"]:
            st.warning("Mã khuyến mãi không tồn tại.")
        changed = (int(manual_pct), int(cash_amt), code_in.strip().upper()) != (d_pct, d_amt, d_code.strip().upper())
        eff_adj = ({"manual_pct": manual_pct, "manual_amt": cash_amt, "promo_code": code_in.strip().upper()}
                   if (changed or saved_adj) else None)
        shown_total = pv["total"] if eff_adj else calc["total"]
        if eff_adj:
            st.markdown(f"Tạm tính: **{vnd(sub)}**  \n"
                        f"Giảm ({manual_pct:.0f}%): **−{vnd(pv['pct_amt'])}**  \n"
                        f"Giảm thẳng: **−{vnd(cash_amt)}**  \n"
                        f"Mã {pv['code'] or '—'} (−{pv['code_pct']:.0f}%): **−{vnd(pv['code_amt'])}**")
        else:
            st.markdown(f"Tạm tính: **{vnd(sub)}**  \n"
                        + (f"Giảm theo mã khách đã nhập: **−{vnd(calc['disc'])}**" if calc["disc"] > 0 else "Chưa giảm giá"))
        st.markdown(f"<div class='grand-total'><span>Tổng</span><b>{vnd(shown_total)}</b></div>", unsafe_allow_html=True)
        if W(st.button, "💾 Cập nhật hóa đơn", key=f"tb_upd_{tn}"):
            save_table_adj(table, manual_pct, cash_amt, code_in)
            st.toast("✅ Đã cập nhật giá hóa đơn cho cả bàn", icon="💾")
            st.rerun(scope="fragment")
        W(st.button, f"💵 Thu cả bàn · {vnd(shown_total)} ({len(df)} đơn)", key=f"tb_collect_{tn}", type="primary",
          on_click=collect_table, args=(table, eff_adj if changed else None))
        if st.toggle("🧾 Xem / in bill gộp", key=f"{prefix}_tbinv_{tn}"):
            show_invoice(table_invoice_row(table, df, eff_adj), SET, f"{prefix}_tb_{tn}")


def render_bill_tab(df, pay_f, idq, day_f, today_s):
    """Tab gộp 'Chi tiết · In bill' + 'Bill bàn': mỗi bàn một bill cộng dồn; mang về tính riêng từng đơn."""
    shown = False
    sel = st.session_state.get("bill_table")
    if pay_f in ("unpaid", "all"):
        u = df[(df["paid"] == 0) & (df["status"] != "Hủy")] if not df.empty else df
        label = ""
        if idq and not u.empty:
            u, label = filter_orders_query(u, idq)
        dine = u[~u["table_num"].map(is_takeaway)] if not u.empty else u
        take = u[u["table_num"].map(is_takeaway)] if not u.empty else u
        bills = table_bills(df)
        tables = sorted(dine["table_num"].unique(), key=table_no) if not dine.empty else []
        if sel:
            h1, h2 = st.columns([3, 1.2])
            h1.markdown(f"<div class='sec-title'>📍 Đang xem {esc(sel)}</div>", unsafe_allow_html=True)
            h2.button("✖ Bỏ chọn", key="btn_clear_bt", on_click=_clear_bill_table)
            table_bill_card(sel, "sel", admin=True)
            st.divider()
            shown = True
            tables = [t for t in tables if t != sel]
        if tables or not take.empty:
            tot = sum(bills.get(t, {}).get("total", 0) for t in tables) + (float(take["total"].sum()) if not take.empty else 0)
            head = f"🔎 {esc(label)} · " if label else ""
            st.markdown(f"<span class='find-hit'>{head}⏳ {len(tables)} bàn"
                        f"{' + ' + str(len(take)) + ' đơn mang về' if not take.empty else ''} chưa thanh toán · "
                        f"tổng {vnd(tot)}</span>", unsafe_allow_html=True)
            shown = True
        for t in tables:
            b = bills.get(t, {"n": 0, "total": 0})
            with st.expander(f"🔴 {t} · {b['n']} đơn · {vnd(b['total'])}", expanded=len(tables) <= 3):
                table_bill_card(t, "adm", admin=True)
        if not take.empty:
            st.markdown("**🥡 Mang về — tính riêng từng đơn**")
            for _, o in take.sort_values("id").head(40).iterrows():
                render_order_detail(o)
    if pay_f in ("paid", "all"):
        p = df[(df["paid"] == 1) & (df["status"] != "Hủy")] if not df.empty else df
        if day_f == "Hôm nay" and not p.empty:
            p = p[p["created_at"].astype(str).str.startswith(today_s)]
        if idq and not p.empty:
            p, _lb = filter_orders_query(p, idq)
        if not p.empty:
            st.markdown("**✅ Đã thanh toán**")
            for _, o in p.head(40).iterrows():
                render_order_detail(o)
            shown = True
    if not shown:
        if pay_f == "paid":
            empty_state("✅", "Chưa có đơn đã thanh toán", "Đơn đã thu tiền sẽ hiện ở đây (theo bộ lọc thời gian).")
        elif idq:
            empty_state("🔎", f"Không có bill nào của '{idq}'", "Thử bộ lọc 'Tất cả' hoặc đổi Thời gian trong Bộ lọc khác.")
        else:
            empty_state("✅", "Không còn bill chưa thanh toán", "Đơn mới sẽ tự hiện, có chuông báo và giọng đọc.")


def customer_order_card(order, s, prefix, show_pay_default=False):
    o = dict(order)
    paid = bool(o.get("paid"))
    with st.container(border=True):
        st.markdown(f"**Đơn #{o['id']}** · {esc(o['table_num'])} · <span style='color:var(--price);font-weight:800'>{vnd(o['total'])}</span>",
                    unsafe_allow_html=True)
        st.markdown(status_steps_html(o["status"]) +
                    f"<span class='status-pill'>{'✅ Đã thanh toán' if paid else '⏳ Chưa thanh toán'}</span>"
                    f"<span class='status-pill'>🕒 {esc(str(o['created_at'])[-8:-3])}</span>",
                    unsafe_allow_html=True)
        try:
            items = json.loads(o["items_json"])
            st.caption(" · ".join(f"{it['name']} ×{it['qty']}" for it in items))
        except Exception:
            pass
        if o["status"] != "Hủy" and not paid and o.get("payment_method") == "Chuyển khoản QR":
            if show_pay_default or st.toggle("💳 Hiện mã QR thanh toán", key=f"{prefix}_pay_{o['id']}"):
                content = o.get("pay_content") or pay_content_for(o["id"], o["table_num"])
                st.markdown(payment_panel_html(s, o["total"], content, copy=True), unsafe_allow_html=True)
        if st.toggle("🧾 Xem hóa đơn", key=f"{prefix}_inv_{o['id']}"):
            show_invoice(o, s, f"{prefix}_{o['id']}")
        if prefix == "my" and o["status"] == "Mới" and int(o["id"]) in st.session_state.my_orders:
            st.button("✖ Hủy đơn (khi quầy chưa pha)", key=f"{prefix}_cancel_{o['id']}",
                      on_click=customer_cancel, args=(int(o["id"]),))


# ==============================================================================
# KHÁCH GỌI MÓN
# ==============================================================================
def customer_menu_view(table, tables, cart):
    tb1, tb2 = st.container(), st.container()
    bills = table_bills()
    tb1.selectbox("📍 Số bàn", tables, index=tables.index(table) if table in tables else 0, key="table_pick",
                  format_func=lambda t: table_label(t, bills),
                  on_change=lambda: st.session_state.update(table_sel=st.session_state.table_pick))
    _free, _busy = table_counts(tables, bills)
    tb1.caption(f"🟢 {_free} bàn trống · 🔴 {_busy} chưa thanh toán")
    menu_df = read_df("SELECT * FROM menu WHERE is_available = 1 ORDER BY category, name")
    q = tb2.text_input("🔍 Tìm món", placeholder="Gõ gần đúng: cà phê, cam, matcha...", key="menu_q")

    qraw = (q or "").strip()
    if qraw:
        tokens = norm(qraw).split()

        def _hit(r):
            s = norm(r["name"]) + " " + norm(r.get("category") or "") + " " + norm(r.get("description") or "")
            return all(t in s for t in tokens)

        qdf = menu_df[menu_df.apply(_hit, axis=1)] if not menu_df.empty else menu_df
        rows = list(qdf.to_dict("records"))
        with st.container(border=True):
            st.markdown(f"<div class='search-panel-title'>🔎 {len(rows)} món phù hợp — chạm ➕ để thêm</div>",
                        unsafe_allow_html=True)
            if not rows:
                empty_state("🔍", "Không tìm thấy món phù hợp", "Thử từ khóa ngắn hơn, VD: 'cà phê', 'trà', 'cam'.")
            for row in rows:
                iid = str(row["id"])
                qty = cart.get(iid, {}).get("qty", 0)
                with kbox(f"row_sr_{iid}"):
                    c_img, c_info, c_btn = st.columns([1, 3.6, 1.3])
                    src = item_src(row.get("name"), row.get("image_path"))
                    thumb = (f"<img class='sr-thumb' src='{esc(src)}' alt=''>" if src
                             else "<div class='sr-thumb-ph'>☕</div>")
                    c_img.markdown(thumb, unsafe_allow_html=True)
                    c_info.markdown(f"<div class='sr-name'>{esc(row['name'])}</div>"
                                    f"<div class='sr-cat'>{esc(row['category'] or 'Đồ uống')}</div>"
                                    f"<div class='sr-price'>{vnd(row['price'])}</div>", unsafe_allow_html=True)
                    c_btn.button("➕" if not qty else f"×{qty}", key=f"add_{iid}",
                                 on_click=cart_add, args=(iid, row["name"], row["price"]))
        return

    if menu_df.empty:
        empty_state("🍹", "Thực đơn đang được cập nhật", "Vui lòng gọi nhân viên để được hỗ trợ.")
        return
    _have = {str(c) for c in menu_df["category"].dropna().unique()}
    cats = ["Tất cả"] + [c for c in get_categories() if c in _have]
    with kbox("catbox"):
        if hasattr(st, "pills"):
            sel = st.pills("Danh mục", cats, default="Tất cả", label_visibility="collapsed", key="cat_pills")
            selected_cat = sel or "Tất cả"
        else:
            selected_cat = st.selectbox("Danh mục", cats, label_visibility="collapsed")
    fdf = menu_df if selected_cat == "Tất cả" else menu_df[menu_df["category"] == selected_cat]
    render_menu_cards(list(fdf.to_dict("records")), cart)


def submit_order(table, cart, pct, promo, note, pay):
    """Tạo đơn từ giỏ hàng (dùng chung cho nút Gửi đơn ở cuối giỏ và thanh gửi đơn nổi)."""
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
                     note, status, created_at, paid, promo_code) VALUES (?,?,?,?,?,?,?, 'Mới', ?, 0, ?)""",
                  (table, json.dumps(final_items, ensure_ascii=False), sub, disc, tot, pay, note,
                   now_vn().strftime(DT_FMT), promo if promo else ""))
        run("UPDATE orders SET pay_content = ? WHERE id = ?", (pay_content_for(oid, table), oid))
        st.session_state.cart = {}
        st.session_state.my_orders.append(oid)
        st.session_state.just_ordered = oid
        st.session_state.goto_menu = True   # quay về tab Thực đơn (đổi tab ở lần vẽ lại kế tiếp)
        best_sellers.clear()
        st.toast(f"✅ Đã gửi đơn #{oid} cho {table}", icon="🚀")
        st.rerun()


def customer_cart_view(table, cart):
    jo = st.session_state.just_ordered
    # Số bàn luôn hiện rõ ở đầu giỏ hàng
    st.markdown(
        f"<div style='display:flex;align-items:center;flex-wrap:wrap;gap:.2rem .7rem;margin:.1rem 0 .7rem'>"
        f"<span style='background:var(--brand-3);color:#fff;font-weight:800;font-size:1.3rem;padding:.35rem 1.1rem;"
        f"border-radius:999px'>🪑 {esc(table)}</span>"
        f"<span style='opacity:.75;font-size:.85rem'>Đơn sẽ gửi cho bàn này · muốn đổi bàn hãy chọn ở tab Thực đơn</span></div>",
        unsafe_allow_html=True)

    # Vừa gửi đơn xong: báo thành công + bill cộng dồn của bàn (giỏ mới vẫn hiện bên dưới để đặt thêm)
    if jo and not cart:
        res = read_df("SELECT * FROM orders WHERE id = ?", (int(jo),))
        if not res.empty:
            o = res.iloc[0]
            st.success(f"✅ Đã gửi đơn **#{o['id']}** cho **{o['table_num']}**! Quầy đang tiếp nhận.")
            customer_order_card(o, SET, "done", show_pay_default=True)
            table_bill_card(str(o["table_num"]), "done")

    _bd = table_bills().get(table)
    if _bd:
        st.info(f"🧾 {table} đang có bill chưa thanh toán **{vnd(_bd['total'])}** ({_bd['n']} đơn). "
                f"Đơn mới sẽ được cộng dồn vào bill của bàn này.")

    subtotal = 0
    with st.container(border=True):
        h1, h2 = st.columns([3, 1.2])
        h1.markdown(f"<div class='sec-title'>🛒 Giỏ hàng · {esc(table)}</div>", unsafe_allow_html=True)
        if cart:
            h2.button("🗑️ Xóa hết", key="btn_clear_cart", on_click=cart_clear)
        else:
            st.caption("Giỏ hàng đang trống — bấm ➕ Đặt thêm món để chọn món.")
        for iid, it in list(cart.items()):
            line = it["price"] * it["qty"]
            subtotal += line
            with kbox(f"row_cart_{iid}"):
                c1, c2, c3, c4 = st.columns([4, 1.1, .8, 1.1])
                c1.markdown(f"<div class='cart-name'>{esc(it['name'])}</div>"
                            f"<div class='cart-sub'>{vnd(it['price'])} · <b>{vnd(line)}</b></div>", unsafe_allow_html=True)
                c2.button("➖", key=f"dec_{iid}", on_click=cart_dec, args=(iid,))
                c3.markdown(f"<div class='qty-num'>{it['qty']}</div>", unsafe_allow_html=True)
                c4.button("➕", key=f"inc_{iid}", on_click=cart_inc, args=(iid,))

    with st.container(border=True):
        promo = st.text_input("🎟️ Mã khuyến mãi", placeholder="VD: GIAM10", key="cart_promo").strip().upper()
        discount, pct = 0.0, 0
        if promo:
            pr = read_df("SELECT * FROM promos WHERE code = ?", (promo,))
            if not pr.empty:
                pct = float(pr.iloc[0]["discount_percent"])
                discount = round(subtotal * pct / 100.0)
                st.success(f"Áp dụng **{promo}** (-{pct:.0f}%): −{vnd(discount)}")
            else:
                st.warning("Mã không hợp lệ.")
        total = max(0.0, subtotal - discount)
        sc1, sc2 = st.columns(2)
        sc1.markdown(f"<div class='sum-card'><div class='sum-label'>Tạm tính</div>"
                     f"<div class='sum-value'>{vnd(subtotal)}</div></div>", unsafe_allow_html=True)
        sc2.markdown(f"<div class='sum-card'><div class='sum-label'>Giảm giá</div>"
                     f"<div class='sum-value red'>{'−' + vnd(discount) if discount > 0 else '0 đ'}</div></div>",
                     unsafe_allow_html=True)
        st.markdown(f"<div class='grand-total'><span>💰 Tổng thanh toán</span><b>{vnd(total)}</b></div>",
                    unsafe_allow_html=True)
        note = st.text_area("📝 Ghi chú cho quầy", placeholder="Ít đá, ít ngọt, không ống hút...", key="cart_note", height=80)
        pay = st.radio("💳 Hình thức thanh toán", ["Tiền mặt", "Chuyển khoản QR"], horizontal=True, key="cart_pay")
        if pay == "Chuyển khoản QR":
            st.caption("Mã QR chính thức (gắn số đơn, đúng số tiền) sẽ hiện ngay sau khi bạn gửi đơn.")
        if not ACCEPTING:
            st.error("⏸️ Quán đang tạm ngưng nhận đơn online. Vui lòng gọi nhân viên để gọi món trực tiếp.")
        can_send = bool(cart) and ACCEPTING
        with kbox("row_cartact"):
            a1, a2 = st.columns([1, 1.5])
            W(a1.button, "➕ Đặt thêm món", key="btn_more", on_click=new_order_again)
            if W(a2.button, f"🚀 GỬI ĐƠN · {vnd(total)}", type="primary", key="btn_submit", disabled=not can_send):
                submit_order(table, cart, pct, promo, note, pay)

    # Thanh nổi luôn nhìn thấy: số bàn + tổng tiền + Đặt thêm món + Gửi đơn
    n_cart = sum(i["qty"] for i in cart.values())
    with kbox("cartbar"):
        b1, b2, b3 = st.columns([1.15, 1, 1.35])
        b1.markdown(f"<div class='cb-text'>🪑 {esc(table)}<br><b>{n_cart} món · {vnd(total)}</b></div>", unsafe_allow_html=True)
        W(b2.button, "➕ Thêm món", key="btn_more_bar", on_click=new_order_again)
        if W(b3.button, "🚀 Gửi đơn", key="btn_submit_bar", type="primary", disabled=not can_send):
            submit_order(table, cart, pct, promo, note, pay)


def customer_orders_view():
    @st.fragment(run_every="6s")
    def my_orders_view():
        table_bill_card(st.session_state.get("table_sel"), "my")
        ids = st.session_state.my_orders[-6:][::-1]
        if ids:
            ph = ",".join("?" * len(ids))
            df = read_df(f"SELECT * FROM orders WHERE id IN ({ph}) ORDER BY id DESC", tuple(ids))
            for _, o in df.iterrows():
                customer_order_card(o, SET, "my")
            st.caption("🔄 Trạng thái tự cập nhật mỗi vài giây.")
        else:
            empty_state("📋", "Bạn chưa đặt đơn nào", "Đơn bạn gửi sẽ hiện ở đây kèm trạng thái pha chế.")
    my_orders_view()
    with st.expander("🔍 Tra cứu theo mã đơn"):
        tid = st.number_input("Mã đơn", min_value=1, step=1, key="track_id")
        if st.button("Xem trạng thái", key="btn_track"):
            res = read_df("SELECT * FROM orders WHERE id = ?", (int(tid),))
            if res.empty:
                st.warning("Không tìm thấy mã đơn này.")
            else:
                o = res.iloc[0]
                st.info(f"**Đơn #{o['id']}** | {o['table_num']} | {STATUS_ICON.get(o['status'], '')} **{o['status']}**")


def customer_view():
    render_global_notifications()
    tables = all_tables()
    if "table_sel" not in st.session_state or st.session_state.table_sel not in tables:
        t0 = qp.get("ban", tables[0])
        st.session_state.table_sel = t0 if t0 in tables else tables[0]
    if "cnav" not in st.session_state:
        st.session_state.cnav = "menu"
    if st.session_state.pop("goto_menu", False):
        st.session_state.cnav = "menu"
    table = st.session_state.table_sel
    cart = st.session_state.cart
    n_items = sum(i["qty"] for i in cart.values())
    sub_all = sum(i["qty"] * i["price"] for i in cart.values())

    status_chip = ("<span class='chip'>🟢 Đang nhận đơn</span>" if ACCEPTING
                   else "<span class='chip off'>⏸️ Tạm ngưng nhận đơn</span>")
    addr_chip = f"<span class='chip'>📍 {esc(SET['shop_address'])}</span>" if SET.get("shop_address") else ""
    head_left, head_table, head_staff = st.columns([5.0, 1.25, 1.8])
    with head_left:
        st.markdown(f"""<div class="brand-banner"><div><h1>☕ {esc(SET['shop_name'])}</h1>
            <p>Chọn món & gửi đơn thẳng tới quầy · không cần chờ</p>
            <div class="chips">{status_chip}{addr_chip}</div></div></div>""", unsafe_allow_html=True)
    with head_table:
        st.markdown(f"<div class='table-badge' style='margin-top:12px'>🪑 {esc(table)}</div>", unsafe_allow_html=True)
    with head_staff:
        st.button("🔐 Dành cho nhân viên", key="to_admin_top", on_click=goto, args=("admin",), use_container_width=True)

    with kbox("row_calls"):
        cc1, cc2 = st.columns(2)
        cc1.button(CALL_KINDS["staff"], key="call_staff", on_click=request_call, args=(table, "staff"))
        cc2.button(CALL_KINDS["bill"], key="call_bill", on_click=request_call, args=(table, "bill"))

    labels = {"menu": "🍹 Thực đơn", "cart": f"🛒 Giỏ ({n_items})" if n_items else "🛒 Giỏ hàng",
              "orders": "🧾 Đã đặt"}
    with kbox("cnavbox"):
        view = seg("Điều hướng", ["menu", "cart", "orders"], key="cnav", default="menu", fmt=labels.get)

    _jo = st.session_state.just_ordered
    if view == "menu" and _jo and not cart:
        _r = read_df("SELECT id, table_num, total FROM orders WHERE id = ?", (int(_jo),))
        if not _r.empty:
            with kbox("row_sentbar"):
                sb1, sb2 = st.columns([3, 1.4])
                sb1.success(f"✅ Đã gửi đơn **#{int(_r.iloc[0]['id'])}** cho **{_r.iloc[0]['table_num']}** · "
                            f"{vnd(_r.iloc[0]['total'])}. Quầy đang tiếp nhận.")
                sb2.button("🧾 Xem đơn", key="btn_view_sent", on_click=set_nav, args=("orders",))
    if view == "cart":
        customer_cart_view(table, cart)
    elif view == "orders":
        customer_orders_view()
    else:
        customer_menu_view(table, tables, cart)

    if n_items and view != "cart":
        with kbox("cartbar"):
            b1, b2 = st.columns([1.5, 1])
            b1.markdown(f"<div class='cb-text'>🛒 {n_items} món<br><b>{vnd(sub_all)}</b></div>", unsafe_allow_html=True)
            b2.button("Xem giỏ ›", key="cb_go", on_click=set_nav, args=("cart",))



# ==============================================================================
# ADMIN
# ==============================================================================
def set_status(oid, key):
    run("UPDATE orders SET status = ? WHERE id = ?", (st.session_state[key], oid))


def set_paid(oid, key):
    val = 1 if st.session_state[key] else 0
    run("UPDATE orders SET paid = ? WHERE id = ?", (val, oid))
    if val:
        _flag_paid(oid)


def quick_status(oid, status):
    run("UPDATE orders SET status = ? WHERE id = ?", (status, int(oid)))
    st.session_state.pop(f"st_{oid}", None)
    if status == "Hoàn thành":
        st.toast(f"✅ Đơn #{int(oid)} đã xong → chuyển sang 🕘 Lịch sử đơn", icon="🕘")


def _flag_paid(oid):
    """Ghi nhận 'vừa thu tiền' để màn hình đơn hàng phát tiếng báo (callback không phát được âm thanh trực tiếp)."""
    r = read_df("SELECT table_num FROM orders WHERE id = ?", (int(oid),))
    if not r.empty:
        st.session_state.paid_alert = {"id": int(oid), "table": str(r.iloc[0]["table_num"])}


def quick_paid(oid, val):
    run("UPDATE orders SET paid = ? WHERE id = ?", (int(val), int(oid)))
    st.session_state.pop(f"pd_{oid}", None)
    if int(val):
        _flag_paid(oid)


def toggle_accepting():
    save_settings({"accepting_orders": "1" if st.session_state.get("acc_toggle") else "0"})


def admin_login():
    remembered = load_remembered_login()
    _, mid, _ = st.columns([1, 1.6, 1])
    with mid:
        st.markdown("""<div class="brand-banner"><div><h1>🔐 Đăng nhập BrewDesk Coffee</h1>
            <p>Vui lòng đăng nhập để sử dụng hệ thống</p></div></div>""", unsafe_allow_html=True)
        with st.container(border=True):
            lock_left = int(st.session_state.login_lock_until - time.time())
            with st.form("login_form"):
                username = st.text_input("Tên đăng nhập", value=remembered["username"],
                                         placeholder="Nhập user", autocomplete="username")
                pwd = st.text_input("Mật khẩu", value=remembered["password"], type="password",
                                    placeholder="Nhập mật khẩu", autocomplete="current-password")
                remember = st.checkbox("Ghi nhớ user và pass trên máy này",
                                        value=bool(remembered["username"] and remembered["password"]))
                ok = W(st.form_submit_button, "Đăng nhập", type="primary", use_container_width=True)
            st.caption("Thông tin đăng nhập được mã hóa bằng Windows DPAPI và chỉ giải mã được bằng tài khoản Windows hiện tại.")
            if os.name != "nt":
                st.caption("Chức năng ghi nhớ mật khẩu an toàn hiện hỗ trợ Windows; trên hệ điều hành khác, hãy dùng trình quản lý mật khẩu của trình duyệt.")
            if lock_left > 0:
                st.error(f"🔒 Thử lại sau {lock_left} giây.")
            elif ok:
                user = authenticate_user(username, pwd)
                if user:
                    if remember:
                        try:
                            if not save_remembered_login(username.strip(), pwd):
                                st.warning("Không thể lưu mật khẩu trên hệ điều hành này.")
                        except Exception as e:
                            st.warning(f"Đăng nhập thành công nhưng không lưu được thông tin: {e}")
                    else:
                        clear_remembered_login()
                    st.session_state.current_user = user
                    st.session_state.is_admin = user["role"] == "admin"
                    st.session_state.login_fails = 0
                    st.session_state.logout_confirm = False
                    st.rerun()
                else:
                    st.session_state.login_fails += 1
                    left = 5 - st.session_state.login_fails
                    if left <= 0:
                        st.session_state.login_lock_until = time.time() + 60
                        st.session_state.login_fails = 0
                        st.error("🔒 Sai 5 lần. Tạm khóa đăng nhập 60 giây.")
                    else:
                        st.error(f"Sai tài khoản hoặc mật khẩu. Còn {left} lần thử.")
        st.button("← Về trang gọi món", key="back_cust1", on_click=goto, args=("customer",))


def bar_chart(df, x, y, color="#5c3317", horizontal=False, money=False, labels=True, height=270):
    """Biểu đồ cột rõ ràng: chữ lớn, nhãn giá trị trên mỗi cột, tooltip, tự co theo màn hình."""
    if df is None or df.empty or float(df[y].sum()) == 0:
        st.caption("Chưa có dữ liệu để vẽ biểu đồ.")
        return
    d = df.copy()
    d["Nhãn"] = d[y].apply(lambda v: (f"{v/1000:,.0f}k" if v >= 1000 else f"{v:,.0f}") if money else f"{v:,.0f}")
    d["Giá trị"] = d[y].apply(lambda v: vnd(v) if money else f"{v:,.0f}")
    if not HAS_ALT:
        st.bar_chart(d.set_index(x)[y], color=color)
        return
    try:
        _bar_chart_alt(d, x, y, color, horizontal, labels, height)
    except Exception:
        st.bar_chart(d.set_index(x)[y], color=color)


def _bar_chart_alt(d, x, y, color, horizontal, labels, height):
    tip = [alt.Tooltip(f"{x}:N", title="Mục"), alt.Tooltip("Giá trị:N", title="Giá trị")]
    axis_x_kw = dict(labelFontSize=12, labelColor="#1f2937", titleFontSize=12, grid=False, domain=False, ticks=False)
    if horizontal:
        base = alt.Chart(d).encode(y=alt.Y(f"{x}:N", sort="-x", title=None,
                                            axis=alt.Axis(labelFontSize=13, labelColor="#111827", labelLimit=170, ticks=False, domain=False)),
                                   x=alt.X(f"{y}:Q", title=None, axis=alt.Axis(labelFontSize=11, labelColor="#4b5563", format="~s", gridColor="#e5e7eb")))
        bars = base.mark_bar(color=color, cornerRadiusEnd=5, size=22).encode(tooltip=tip)
        txt = base.mark_text(align="left", dx=5, fontSize=13, fontWeight="bold", color="#111827").encode(text="Nhãn:N")
    else:
        base = alt.Chart(d).encode(x=alt.X(f"{x}:N", sort=None, title=None, axis=alt.Axis(labelAngle=0, **axis_x_kw)),
                                   y=alt.Y(f"{y}:Q", title=None, axis=alt.Axis(labelFontSize=11, labelColor="#4b5563", format="~s", gridColor="#e5e7eb")))
        bars = base.mark_bar(color=color, cornerRadiusTopLeft=5, cornerRadiusTopRight=5).encode(tooltip=tip)
        txt = base.mark_text(align="center", baseline="bottom", dy=-4, fontSize=12, fontWeight="bold", color="#111827").encode(text="Nhãn:N")
    ch = (bars + txt) if labels else bars
    ch = ch.properties(height=height).configure_view(strokeWidth=0).configure(background="#ffffff")
    W(st.altair_chart, ch)


def chart_card(title):
    box = st.container(border=True)
    box.markdown(f"<div class='chart-title'>{title}</div>", unsafe_allow_html=True)
    return box


def _pct_delta(a, b):
    if not b:
        return None
    return f"{(a - b) / b * 100:+.0f}%"


def tab_dashboard():
    orders = read_df("SELECT * FROM orders WHERE status != 'Hủy'")
    if orders.empty:
        empty_state("📊", "Chưa có dữ liệu đơn hàng", "Khi khách bắt đầu gọi món, báo cáo sẽ hiện ở đây.")
        return
    orders["dt"] = pd.to_datetime(orders["created_at"], format=DT_FMT, errors="coerce")
    orders["d"] = orders["dt"].dt.date
    today = now_vn().date()
    pers = ["Hôm nay", "7 ngày", "30 ngày", "Tháng này", "Tùy chọn"]
    per = seg("Khoảng thời gian", pers, key="dash_per", default="Hôm nay")
    if per == "Tùy chọn":
        dr = st.date_input("Chọn khoảng ngày", value=(today - timedelta(days=6), today), max_value=today,
                           key="dash_range", format="DD/MM/YYYY")
        if isinstance(dr, (list, tuple)):
            start, end = (dr[0], dr[1]) if len(dr) == 2 else ((dr[0], dr[0]) if dr else (today, today))
        else:
            start = end = dr
    elif per == "7 ngày":
        start, end = today - timedelta(days=6), today
    elif per == "30 ngày":
        start, end = today - timedelta(days=29), today
    elif per == "Tháng này":
        start, end = today.replace(day=1), today
    else:
        start = end = today
    span = (end - start).days + 1
    pstart, pend = start - timedelta(days=span), start - timedelta(days=1)
    cur = orders[(orders["d"] >= start) & (orders["d"] <= end)]
    prev = orders[(orders["d"] >= pstart) & (orders["d"] <= pend)]
    st.caption(f"📅 {start:%d/%m/%Y} → {end:%d/%m/%Y} · so sánh với {pstart:%d/%m} → {pend:%d/%m}")

    it_cur, it_prev = explode_items(cur), explode_items(prev)
    rev, prev_rev = float(cur["total"].sum()), float(prev["total"].sum())
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("💰 Doanh thu", vnd(rev), _pct_delta(rev, prev_rev))
    m2.metric("🧾 Số đơn", len(cur), _pct_delta(len(cur), len(prev)))
    m3.metric("💵 TB / đơn", vnd(cur["total"].mean() if len(cur) else 0))
    m4.metric("🥤 Số ly bán", int(it_cur["SL"].sum()), _pct_delta(it_cur["SL"].sum(), it_prev["SL"].sum()))
    m5, m6, m7 = st.columns(3)
    m5.metric("✅ Đã thu", vnd(cur.loc[cur["paid"] == 1, "total"].sum()))
    m6.metric("⏳ Chưa thu", vnd(cur.loc[cur["paid"] == 0, "total"].sum()))
    m7.metric("🔴 Đơn đang chờ", int(orders["status"].isin(["Mới", "Đang pha chế"]).sum()))

    c1, c2 = st.columns(2)
    with c1:
        if span == 1:
            with chart_card("⏰ Doanh thu theo giờ (nghìn đồng)"):
                hh = cur.groupby(cur["dt"].dt.hour)["total"].sum().reindex(range(6, 24), fill_value=0)
                bar_chart(pd.DataFrame({"Giờ": [f"{i}h" for i in hh.index], "Doanh thu": hh.values}),
                          "Giờ", "Doanh thu", "#5c3317", money=True, labels=False)
        else:
            with chart_card("📅 Doanh thu theo ngày (nghìn đồng)"):
                rng = [start + timedelta(days=i) for i in range(span)]
                by_day = cur.groupby("d")["total"].sum().reindex(rng, fill_value=0)
                bar_chart(pd.DataFrame({"Ngày": [d.strftime("%d/%m") for d in rng], "Doanh thu": by_day.values}),
                          "Ngày", "Doanh thu", "#5c3317", money=True, labels=span <= 10)
    with c2, chart_card("🏆 Top 5 món bán chạy (số ly)"):
        if not it_cur.empty:
            top = it_cur.groupby("Món")["SL"].sum().nlargest(5).reset_index().rename(columns={"SL": "Số ly"})
            bar_chart(top, "Món", "Số ly", "#b91c1c", horizontal=True, height=max(180, 46 * len(top)))
        else:
            st.caption("Chưa có dữ liệu.")
    c3, c4 = st.columns(2)
    with c3, chart_card("🗂️ Doanh thu theo danh mục (nghìn đồng)"):
        if not it_cur.empty:
            cmap = {r.name: (r.category or "Khác") for r in read_df("SELECT name, category FROM menu").itertuples()}
            ic = it_cur.assign(**{"Danh mục": it_cur["Món"].map(lambda n: cmap.get(n, "Khác"))})
            bc = ic.groupby("Danh mục")["Doanh thu"].sum().reset_index()
            bar_chart(bc, "Danh mục", "Doanh thu", "#8c5228", horizontal=True, money=True, height=max(160, 50 * len(bc)))
        else:
            st.caption("Chưa có dữ liệu.")
    with c4, chart_card("💳 Doanh thu theo hình thức thanh toán (nghìn đồng)"):
        pm = cur.groupby("payment_method")["total"].sum().reset_index().rename(columns={"payment_method": "Hình thức", "total": "Doanh thu"})
        bar_chart(pm, "Hình thức", "Doanh thu", "#2c1810", horizontal=True, money=True, height=max(160, 60 * len(pm)))

    with st.expander("🧾 Báo cáo chốt ca / tổng kết kỳ", expanded=False):
        if cur.empty:
            st.caption("Không có đơn trong khoảng thời gian này.")
        else:
            g = cur.groupby("payment_method").agg(**{"Số đơn": ("id", "count"), "Doanh thu": ("total", "sum")}).reset_index()
            paid_s = cur[cur["paid"] == 1].groupby("payment_method")["total"].sum()
            g["Đã thu"] = g["payment_method"].map(paid_s).fillna(0)
            g["Chưa thu"] = g["Doanh thu"] - g["Đã thu"]
            g = g.rename(columns={"payment_method": "Hình thức"})
            show = g.copy()
            for col in ["Doanh thu", "Đã thu", "Chưa thu"]:
                show[col] = show[col].apply(vnd)
            st.markdown("**Theo hình thức thanh toán**")
            W(st.dataframe, show, hide_index=True)
            items_tbl = (it_cur.groupby("Món").agg(**{"Số ly": ("SL", "sum"), "Doanh thu": ("Doanh thu", "sum")})
                         .sort_values("Số ly", ascending=False).reset_index())
            st.markdown("**Món đã bán**")
            show_i = items_tbl.copy()
            show_i["Doanh thu"] = show_i["Doanh thu"].apply(vnd)
            W(st.dataframe, show_i, hide_index=True)
            st.markdown(f"<div class='grand-total'><span>Tổng kỳ ({len(cur)} đơn)</span><b>{vnd(rev)}</b></div>",
                        unsafe_allow_html=True)
            d1, d2 = st.columns(2)
            with d1:
                download_table("📥 Tải báo cáo món (Excel)", items_tbl, f"ChotCa_Mon_{start:%Y%m%d}_{end:%Y%m%d}", "dl_items", "Mon")
            with d2:
                out = cur.drop(columns=["dt", "d", "items_json"], errors="ignore")
                download_table("📊 Tải danh sách đơn (Excel)", out, f"DonHang_{start:%Y%m%d}_{end:%Y%m%d}", "dl_orders", "Orders")


# ================= ĐƠN HÀNG =================
def render_calls_panel():
    mx = int(read_df("SELECT COALESCE(MAX(id), 0) AS m FROM calls").iloc[0]["m"])
    pend = read_df("SELECT * FROM calls WHERE done = 0 ORDER BY id")
    last = st.session_state.last_call_id
    if last is not None and mx > last and not pend.empty:
        play_notification_sound(setting_key="call_sound_type")
        st.toast("🙋 Có bàn đang gọi nhân viên!", icon="🔔")
        if str(SET.get("voice_calls", "1")) != "0":
            new_calls = pend[pend["id"] > last].sort_values("id")
            voice_enqueue([{"id": f"c{int(c['id'])}",
                            "text": f"{table_spoken(c['table_num'])} " + ("xin thanh toán." if c["kind"] == "bill" else "gọi nhân viên.")}
                           for _, c in new_calls.iterrows()])
    st.session_state.last_call_id = mx
    for _, c in pend.iterrows():
        with kbox(f"row_call_{int(c['id'])}"):
            a, b = st.columns([4, 1.3])
            a.markdown(f"<div class='call-alert'>{esc(CALL_KINDS.get(c['kind'], c['kind']))} · {esc(c['table_num'])}"
                       f" · {esc(str(c['created_at'])[-8:-3])}</div>", unsafe_allow_html=True)
            b.button("✔ Xong", key=f"calldone_{int(c['id'])}", on_click=call_done, args=(int(c["id"]),), type="primary")


def _set_replay(oid):
    st.session_state.voice_replay = int(oid)


def table_no(tn):
    m = re.search(r"(\d+)", str(tn or ""))
    return int(m.group(1)) if m else -1


def filter_orders_query(v, q):
    """'02' / '2' / 'bàn 2' / 'b2' -> đúng Bàn 02 · '#15' -> đơn số 15 · 'mang' -> Mang về."""
    q = str(q or "").strip()
    if not q or v.empty:
        return v, ""
    m = re.fullmatch(r"#\s*(\d+)", q)
    if m:
        return v[v["id"] == int(m.group(1))], f"Đơn #{int(m.group(1))}"
    m = re.fullmatch(r"(?:ban|b)?\s*0*(\d+)", norm(q))
    if m:
        n = int(m.group(1))
        return v[v["table_num"].map(table_no) == n], f"Bàn {n:02d}"
    return v[v["table_num"].astype(str).map(norm).str.contains(norm(q), regex=False)], q


def render_kds(v):
    warn = int(float(SET.get("kds_warn_min", 10) or 10))
    rows = list(v.to_dict("records"))
    bills = table_bills()
    per = 3
    for start in range(0, len(rows), per):
        cols = st.columns(per)
        for col, o in zip(cols, rows[start:start + per]):
            oid = int(o["id"])
            age = minutes_ago(o["created_at"])
            active = o["status"] in ("Mới", "Đang pha chế")
            late = age >= warn and active
            paid = bool(o["paid"])
            try:
                items = json.loads(o["items_json"])
            except Exception:
                items = []
            items_html = "".join(f"<div class='kds-item'><b>{int(it['qty'])}×</b>{esc(it['name'])}</div>" for it in items)
            note = f"<div class='kds-note'>📝 {esc(o['note'])}</div>" if o.get("note") else ""
            tb = bills.get(str(o["table_num"]))
            bill_txt = (f" · 🧾 Bill bàn: {tb['n']} đơn · <b style='color:var(--price)'>{vnd(tb['total'])}</b>"
                        if tb and tb["n"] > 1 else "")
            with col, st.container(border=True):
                st.markdown(
                    f"<div class='kds-head'><span>#{oid} · {esc(o['table_num'])}</span>"
                    f"<span class='kds-age {'late' if late else ''}'>"
                    f"{'⏱ ' + str(age) + ' phút' if active else '🕒 ' + str(o['created_at'])[-8:-3]}</span></div>"
                    f"<div class='kds-sub'>{STATUS_ICON.get(o['status'], '⚪')} {esc(o['status'])} · "
                    f"{'✅ Đã thu' if paid else '⏳ Chưa thu'} · {esc(o.get('payment_method') or '—')} · "
                    f"<b style='color:var(--price)'>{vnd(o['total'])}</b>{bill_txt}</div>{items_html}{note}",
                    unsafe_allow_html=True)
                with kbox(f"row_kds_{oid}"):
                    b1, b2, b3 = st.columns([2, 2, 1])
                    b3.button("🔊", key=f"kv_{oid}", help="Đọc lại đơn này", on_click=_set_replay, args=(oid,))
                    if o["status"] == "Mới":
                        b1.button("▶ Pha chế", key=f"kq_{oid}", on_click=quick_status, args=(oid, "Đang pha chế"), type="primary")
                    elif o["status"] == "Đang pha chế":
                        b1.button("✅ Xong", key=f"kq_{oid}", on_click=quick_status, args=(oid, "Hoàn thành"), type="primary")
                    else:
                        b1.button("↩ Mở lại", key=f"kq_{oid}", on_click=quick_status, args=(oid, "Đang pha chế"))
                    if paid:
                        b2.button("↩ Chưa thu", key=f"kp_{oid}", on_click=quick_paid, args=(oid, 0))
                    elif tb:  # bàn có nhiều đơn: dồn lại, thu tiền cả bàn một lần
                        b2.button("💵 Thu cả bàn" if tb["n"] > 1 else "💵 Đã thu", key=f"kp_{oid}",
                                  on_click=collect_table, args=(str(o["table_num"]),),
                                  help=f"Thu {vnd(tb['total'])} cho toàn bộ {tb['n']} đơn chưa thanh toán của bàn")
                    else:
                        b2.button("💵 Đã thu", key=f"kp_{oid}", on_click=quick_paid, args=(oid, 1))


def render_order_detail(o):
    oid = int(o["id"])
    with st.expander(f"{STATUS_ICON.get(o['status'], '⚪')} #{oid} · {o['table_num']} · {vnd(o['total'])} · "
                     f"{'✅' if o['paid'] else '⏳'} · {o['created_at']}", expanded=(o["status"] == "Mới")):
        a, b = st.columns([2, 1.2])
        with a:
            st.markdown("**📦 Món đã gọi**")
            for it in json.loads(o["items_json"]):
                st.markdown(f"• **{esc(it['name'])}** × {it['qty']} — "
                            f"<span style='color:var(--price);font-weight:700'>{vnd(it['price'] * it['qty'])}</span>",
                            unsafe_allow_html=True)
            if o["note"]:
                st.warning(f"📝 {o['note']}")
        with b:
            st.markdown(f"**Thanh toán:** {esc(o['payment_method'] or '—')}")
            sub = float(o["subtotal"] or 0)
            mp_key, ma_key, pc_key = f"mp_{oid}", f"ma_{oid}", f"pc_{oid}"
            if mp_key not in st.session_state:
                st.session_state[mp_key] = int(float(o.get("manual_pct") or 0))
            if ma_key not in st.session_state:
                st.session_state[ma_key] = int(float(o.get("manual_amt") or 0))
            if pc_key not in st.session_state:
                st.session_state[pc_key] = o.get("promo_code") or ""
            st.markdown("**🎛️ Điều chỉnh giá trước khi in**")
            cma, cmb = st.columns(2)
            manual_pct = cma.number_input("Giảm (%)", min_value=0, max_value=100, step=1, key=mp_key)
            cash_amt = cmb.number_input("Giảm thẳng (đ)", min_value=0, step=1000, key=ma_key)
            code_in = st.text_input("Mã khuyến mãi", key=pc_key, placeholder="VD: GIAM10")
            pct_amt = round(sub * manual_pct / 100.0)
            code_pct, code_amt = 0, 0
            code_clean = code_in.strip().upper()
            if code_clean:
                pr = read_df("SELECT discount_percent FROM promos WHERE code = ?", (code_clean,))
                if not pr.empty:
                    code_pct = float(pr.iloc[0]["discount_percent"])
                    code_amt = round(max(0.0, sub - pct_amt - cash_amt) * code_pct / 100.0)
                else:
                    st.warning("Mã khuyến mãi không tồn tại.")
            new_total = max(0.0, sub - pct_amt - cash_amt - code_amt)
            st.markdown(
                f"Tạm tính: **{vnd(sub)}**  \n"
                f"Giảm ({manual_pct:.0f}%): **−{vnd(pct_amt)}**  \n"
                f"Giảm thẳng: **−{vnd(cash_amt)}**  \n"
                f"Mã {code_clean or '—'} (−{code_pct:.0f}%): **−{vnd(code_amt)}**")
            st.markdown(f"<div class='grand-total'><span>Tổng</span><b>{vnd(new_total)}</b></div>", unsafe_allow_html=True)
            if W(st.button, "💾 Cập nhật hóa đơn", key=f"upd_{oid}"):
                run("UPDATE orders SET discount = ?, total = ?, manual_pct = ?, manual_amt = ?, promo_code = ? WHERE id = ?",
                    (pct_amt + cash_amt + code_amt, new_total, manual_pct, cash_amt, code_clean, oid))
                st.success("✅ Đã cập nhật giá hóa đơn.")
            kst, kpd = f"st_{oid}", f"pd_{oid}"
            st.selectbox("Trạng thái", STATUSES,
                         index=STATUSES.index(o["status"]) if o["status"] in STATUSES else 0,
                         key=kst, on_change=set_status, args=(oid, kst))
            st.toggle("Đã thanh toán", value=bool(o["paid"]), key=kpd, on_change=set_paid, args=(oid, kpd))
            _tb = table_bills().get(str(o["table_num"]))
            if _tb and not o["paid"]:
                st.button(f"💵 Thu cả bàn · {vnd(_tb['total'])} ({_tb['n']} đơn)", key=f"dtl_collect_{oid}",
                          type="primary", on_click=collect_table, args=(str(o["table_num"]),))
        if st.toggle("🧾 Xem / in hóa đơn", key=f"ai_{oid}"):
            latest = read_df("SELECT * FROM orders WHERE id = ?", (oid,))
            show_invoice(latest.iloc[0], SET, f"a{oid}")


def finish_all(ids):
    ids = [int(i) for i in ids]
    if ids:
        ph = ",".join("?" * len(ids))
        run(f"UPDATE orders SET status = 'Hoàn thành' WHERE id IN ({ph}) AND status IN ('Mới', 'Đang pha chế')", tuple(ids))
        st.toast(f"✅ Đã pha xong {len(ids)} đơn → chuyển sang 🕘 Lịch sử đơn", icon="🕘")
    st.session_state.confirm_all_done = False


def kds_all_done_bar(v):
    ids = [int(i) for i in v["id"]]
    if not ids:
        return
    with kbox("row_alldone"):
        if st.session_state.get("confirm_all_done"):
            st.warning(f"Xác nhận đã pha xong **{len(ids)} đơn** đang hiển thị? Các đơn sẽ chuyển sang Lịch sử đơn.")
            c1, c2 = st.columns([1.7, 1])
            c1.button(f"✅ Xác nhận xong {len(ids)} đơn", key="btn_all_done_yes", type="primary",
                      on_click=finish_all, args=(ids,))
            c2.button("Hủy", key="btn_all_done_no", on_click=lambda: st.session_state.update(confirm_all_done=False))
        else:
            st.button(f"✅ Đã pha xong tất cả ({len(ids)} đơn)", key="btn_all_done", type="primary",
                      on_click=lambda: st.session_state.update(confirm_all_done=True))


def tab_orders():
    mode = seg("Chế độ", ["kds", "detail", "history"], key="ord_mode", default="kds",
               fmt={"kds": "👨‍🍳 Pha chế", "detail": "🧾 Bill bàn · In bill", "history": "🕘 Lịch sử đơn"}.get)
    with kbox("row_findbox"):
        fa, fb = st.columns([2.4, 1.3])
        id_f = fa.text_input("🔎 Tìm theo số bàn", key="f_id", placeholder="Gõ 02 → Bàn 02 · #15 → đơn số 15")
        with fb:
            st.markdown("<div style='height:1.75rem'></div>", unsafe_allow_html=True)
            vb = st.button("🔊 Giọng đọc" if voice_on() else "🔇 Đã tắt", key="btn_voice_wake",
                           help="Chạm 1 lần đầu ca để trình duyệt cho phép đọc đơn")
    if vb:
        if voice_on():
            voice_enqueue([{"text": "Đã bật đọc đơn bằng giọng nói."}], delay=0, repeat=1, force=True)
            st.toast("🔊 Đã kích hoạt giọng đọc trên máy này", icon="✅")
        else:
            st.toast("Giọng đọc đang tắt. Bật trong ⚙️ Cài đặt → Âm thanh.", icon="🔇")
    pay_f = "all"
    if mode == "detail":  # thanh lọc thanh toán cho tab Chi tiết · In bill
        with kbox("row_payf"):
            pay_f = seg("Lọc thanh toán", ["unpaid", "all", "paid"], key="ord_payf", default="unpaid",
                        fmt={"unpaid": "⏳ Chưa thanh toán", "all": "📋 Tất cả", "paid": "✅ Đã thanh toán"}.get)
    flt = st.expander("⚙️ Bộ lọc khác (thời gian)", expanded=False)
    stat_f = None
    day_f = flt.selectbox("Thời gian (cho đơn đã thanh toán / lịch sử)", ["Hôm nay", "Tất cả"], key="f_day")

    @st.fragment(run_every="5s")
    def live(mode, stat_f, day_f, id_f, pay_f):
        if st.session_state.pop("need_full_rerun", False):
            st.rerun()
        df = read_df("SELECT * FROM orders ORDER BY id DESC")
        max_id = int(df["id"].max()) if not df.empty else 0
        prev = st.session_state.last_order_id
        if prev is not None and max_id > prev:
            play_notification_sound()
            st.toast("🔔 CÓ ĐƠN HÀNG MỚI!", icon="🚨")
            fresh = df[df["id"] > prev].sort_values("id")  # đơn vào trước đọc trước
            voice_enqueue([{"id": f"o{int(o['id'])}", "text": order_speech(o)} for o in fresh.to_dict("records")])
        st.session_state.last_order_id = max_id
        pa = st.session_state.pop("paid_alert", None)
        if pa:  # nhân viên vừa bấm Đã thu tiền → báo âm thanh + đọc số bàn
            play_notification_sound(setting_key="paid_sound_type")
            st.toast(f"💵 {pa['table']} đã thu tiền", icon="✅")
            if str(SET.get("voice_paid", "1")) != "0":
                voice_enqueue([{"id": f"p{pa['id']}_{int(time.time())}",
                                "text": f"{table_spoken(pa['table'])} đã thu tiền."}], delay=0, repeat=1)
        rp = st.session_state.get("voice_replay")
        if rp:
            st.session_state.voice_replay = None
            hit = df[df["id"] == int(rp)]
            if not hit.empty:
                voice_enqueue([{"text": order_speech(hit.iloc[0].to_dict(), prefix=f"Đơn số {int(rp)}")}],
                              delay=0, repeat=1, force=True)
        render_calls_panel()
        board_picker(table_bills(df))
        today_s = now_vn().strftime("%d/%m/%Y")
        dtoday = df[df["created_at"].astype(str).str.startswith(today_s)] if not df.empty else df
        k1, k2, k3, k4 = st.columns(4)
        k1.metric("🔴 Đơn mới", int((df["status"] == "Mới").sum()) if not df.empty else 0)
        k2.metric("🟡 Đang pha", int((df["status"] == "Đang pha chế").sum()) if not df.empty else 0)
        k3.metric("🟢 Xong hôm nay", int((dtoday["status"] == "Hoàn thành").sum()) if not dtoday.empty else 0)
        unpaid = dtoday[(dtoday["paid"] == 0) & (dtoday["status"] != "Hủy")]["total"].sum() if not dtoday.empty else 0
        k4.metric("⏳ Chưa thu hôm nay", vnd(unpaid))
        idq = id_f.strip()
        if mode == "detail":  # tab gộp: Bill bàn · In bill (cộng dồn theo bàn, giảm giá cả bàn)
            render_bill_tab(df, pay_f, idq, day_f, today_s)
            st.caption(f"🔄 Tự cập nhật mỗi 5 giây · {now_vn().strftime('%H:%M:%S')}")
            return
        v = df
        if day_f == "Hôm nay":
            v = v[v["created_at"].astype(str).str.startswith(today_s)]
        if mode == "kds":  # màn hình pha chế chỉ hiện đơn đang chờ; xong hết thì sang Lịch sử đơn
            v = v[v["status"].isin(["Mới", "Đang pha chế"])]
        elif mode == "history":
            v = v[v["status"].isin(["Hoàn thành", "Hủy"])]
        elif pay_f == "unpaid":
            v = v[(v["paid"] == 0) & (v["status"] != "Hủy")]
        elif pay_f == "paid":
            v = v[v["paid"] == 1]
        elif not idq and stat_f:
            v = v[v["status"].isin(stat_f)]
        if mode == "detail" and pay_f == "unpaid":
            st.markdown(f"<span class='find-hit'>⏳ {len(v)} đơn chưa thanh toán · tổng "
                        f"{vnd(v['total'].sum()) if not v.empty else vnd(0)}</span>", unsafe_allow_html=True)
        if idq:
            v, label = filter_orders_query(v, idq)
            n_unpaid = vnd(v[(v["paid"] == 0) & (v["status"] != "Hủy")]["total"].sum()) if not v.empty else vnd(0)
            st.markdown(f"<span class='find-hit'>🔎 {esc(label)} · {len(v)} đơn · chưa thu {n_unpaid}</span>",
                        unsafe_allow_html=True)
        if v.empty:
            if idq:
                empty_state("🔎", f"Không có đơn nào của '{idq}'",
                            "Thử chọn Thời gian: Tất cả trong Bộ lọc khác, hoặc xem tab Lịch sử đơn / Chi tiết.")
            elif mode == "history":
                empty_state("🕘", "Chưa có đơn trong lịch sử", "Đơn đã Hoàn thành hoặc Hủy sẽ tự chuyển về đây.")
            elif mode == "detail" and pay_f == "unpaid":
                empty_state("✅", "Không còn đơn nào chưa thanh toán", "Tất cả đơn đã được thu tiền.")
            else:
                empty_state("☕", "Không có đơn phù hợp", "Đơn mới sẽ tự hiện, có chuông báo và giọng đọc.")
            return
        if mode == "kds":
            vk = v.sort_values("id").head(30)
            kds_all_done_bar(vk)
            render_kds(vk)
        elif mode == "history":
            render_kds(v.sort_values("id", ascending=False).head(30))
        else:
            for _, o in v.head(40).iterrows():
                render_order_detail(o)
        st.caption(f"🔄 Tự cập nhật mỗi 5 giây · {now_vn().strftime('%H:%M:%S')}")
    live(mode, stat_f, day_f, id_f, pay_f)


# ================= DANH MỤC MÓN =================
def _seed_categories():
    """Đưa các danh mục đang có trên món vào bảng danh mục (giữ thứ tự xuất hiện)."""
    have = {norm(x) for x in read_df("SELECT name FROM categories")["name"]}
    m = read_df("SELECT category, MIN(id) AS mid FROM menu WHERE category IS NOT NULL AND TRIM(category) != '' "
                "GROUP BY category ORDER BY mid")
    for c in m["category"]:
        if norm(c) not in have:
            run("INSERT OR IGNORE INTO categories (name) VALUES (?)", (str(c).strip(),))
            have.add(norm(c))


def get_categories():
    rows = [str(x) for x in read_df("SELECT name FROM categories ORDER BY id")["name"]]
    have = {norm(x) for x in rows}
    extra = []
    for c in read_df("SELECT DISTINCT category FROM menu")["category"].dropna().tolist():
        c = str(c).strip()
        if c and norm(c) not in have:
            extra.append(c)
            have.add(norm(c))
    return rows + sorted(extra) or ["Khác"]


def add_category(name):
    name = re.sub(r"\s+", " ", str(name or "")).strip()
    if not name or name.lower() == "nan":
        return False
    _seed_categories()
    if norm(name) in {norm(c) for c in get_categories()}:
        return False
    run("INSERT INTO categories (name) VALUES (?)", (name,))
    return True


def rename_category(old, new):
    new = re.sub(r"\s+", " ", str(new or "")).strip()
    if not new:
        return "Tên mới không được để trống."
    if norm(new) != norm(old) and norm(new) in {norm(c) for c in get_categories()}:
        return f"Đã có danh mục '{new}'."
    _seed_categories()
    run("UPDATE menu SET category = ? WHERE category = ?", (new, old))
    run("UPDATE categories SET name = ? WHERE name = ?", (new, old))
    best_sellers.clear()
    return ""


def parse_category_file(fname, data):
    """Đọc danh sách danh mục từ .xlsx / .csv / .txt (cột Danh_Muc hoặc cột đầu tiên, hoặc mỗi dòng một tên)."""
    ext = os.path.splitext(fname)[1].lower()
    heads = {norm(x) for x in ("Danh_Muc", "danh mục", "danh muc", "category", "categories", "ten danh muc", "loại", "loai")}
    if ext == ".xlsx":
        df = pd.read_excel(io.BytesIO(data), header=None, dtype=str)
    else:
        text = data.decode("utf-8-sig", errors="ignore")
        try:
            df = pd.read_csv(io.StringIO(text), header=None, dtype=str, sep=None, engine="python")
        except Exception:
            df = pd.DataFrame([ln.strip() for ln in text.splitlines()])
    if df.empty:
        return []
    col, header = 0, False
    for j, x in enumerate(df.iloc[0].tolist()):
        if norm(str(x)).strip().replace("_", " ") in {h.replace("_", " ") for h in heads}:
            col, header = j, True
            break
    vals = df.iloc[1:, col] if header else df.iloc[:, col]
    out, seen = [], set()
    for v in vals.tolist():
        v = re.sub(r"\s+", " ", str(v)).strip()
        if v and v.lower() != "nan" and norm(v) not in seen:
            out.append(v)
            seen.add(norm(v))
    return out


def tab_categories():
    _seed_categories()
    msg = st.session_state.pop("cat_msg", None)
    cats = get_categories()
    counts = read_df("SELECT category, COUNT(*) AS n FROM menu GROUP BY category")
    cnt = {str(c): int(n) for c, n in zip(counts["category"], counts["n"])}
    with st.container(border=True):
        st.subheader("🗂️ Danh mục món")
        if msg:
            st.success(msg)
        left, right = st.columns(2, gap="large")
        with left:
            st.markdown("**➕ Thêm từng danh mục**")
            with st.form("add_cat", clear_on_submit=True):
                nm = st.text_input("Tên danh mục", placeholder="VD: Sinh tố, Bánh ngọt, Topping...")
                if W(st.form_submit_button, "Thêm danh mục", type="primary"):
                    if add_category(nm):
                        st.session_state.cat_msg = f"Đã thêm danh mục **{nm.strip()}**."
                        st.rerun()
                    else:
                        st.error("Tên trống hoặc danh mục này đã có.")
            W(st.dataframe, pd.DataFrame({"Danh mục": cats, "Số món": [cnt.get(c, 0) for c in cats]}), hide_index=True)
            with st.expander("✏️ Đổi tên / 🗑️ Xóa danh mục"):
                pick = st.selectbox("Chọn danh mục", cats, key="cat_pick")
                new_nm = st.text_input("Tên mới", value=pick, key=f"cat_new_{norm(pick)}")
                n_items = cnt.get(pick, 0)
                e1, e2 = st.columns(2)
                if e1.button("💾 Đổi tên", key="btn_cat_ren"):
                    err = rename_category(pick, new_nm)
                    if err:
                        st.error(err)
                    else:
                        st.session_state.cat_msg = f"Đã đổi '{pick}' → '{new_nm.strip()}'."
                        st.session_state.pop("cat_pick", None)
                        st.rerun()
                if e2.button("🗑️ Xóa", key="btn_cat_del", disabled=n_items > 0):
                    run("DELETE FROM categories WHERE name = ?", (pick,))
                    st.session_state.cat_msg = f"Đã xóa danh mục '{pick}'."
                    st.session_state.pop("cat_pick", None)
                    st.rerun()
                if n_items > 0:
                    st.caption(f"'{pick}' đang có {n_items} món nên chưa xóa được — hãy chuyển món sang danh mục khác trước.")
        with right:
            st.markdown("**📥 Import danh mục từ file**")
            download_table("📄 Tải file mẫu", pd.DataFrame({"Danh_Muc": ["Sinh tố", "Bánh ngọt", "Topping"]}),
                           "Mau_Danh_Muc", "dl_cat_sample", "DanhMuc")
            st.caption("File Excel (.xlsx), CSV hoặc TXT. Excel/CSV: cột **Danh_Muc** (hoặc cột đầu tiên). "
                       "TXT: mỗi dòng một danh mục. Danh mục trùng sẽ được bỏ qua.")
            cf = st.file_uploader("Chọn file danh mục", type=["xlsx", "csv", "txt"], key="cat_up")
            if cf:
                try:
                    names = parse_category_file(cf.name, cf.getvalue())
                except Exception as e:
                    names = []
                    st.error(f"Không đọc được file: {e}")
                if names:
                    st.caption(f"Đọc được **{len(names)}** danh mục: " + ", ".join(names[:12]) + ("…" if len(names) > 12 else ""))
                    if W(st.button, "🚀 Import danh mục", type="primary", key="btn_cat_imp"):
                        added = [x for x in names if add_category(x)]
                        st.session_state.cat_msg = (f"Đã thêm **{len(added)}** danh mục mới"
                                                    f" · bỏ qua {len(names) - len(added)} danh mục đã có.")
                        st.rerun()


def tab_menu():
    tab_categories()
    st.divider()
    ca, cb = st.columns(2, gap="large")
    with ca:
        with st.container(border=True):
            st.subheader("➕ Thêm món mới")
            with st.form("add_item", clear_on_submit=True):
                n = st.text_input("Tên đồ uống *")
                cat = st.selectbox("Danh mục", get_categories())
                price = st.number_input("Giá bán (VNĐ) *", min_value=0, step=1000, value=30000)
                f = st.file_uploader("Tải ảnh lên", type=["jpg", "jpeg", "png", "webp"])
                url = st.text_input("Hoặc nhập link ảnh (URL)")
                desc_new = st.text_input("Mô tả ngắn (tùy chọn)", placeholder="VD: Cà phê phin đậm vị, sữa đặc")
                st.caption("📁 Ảnh được lưu tự động thành images/<Tên món>.jpg (VD: images/Bạc xỉu.jpg). "
                           "Nếu thư mục images đã có ảnh đúng tên món thì không cần tải lên.")
                if W(st.form_submit_button, "Lưu món mới", type="primary"):
                    if n.strip():
                        img, warn = "", ""
                        try:
                            if f:
                                img = save_item_image(n.strip(), f.getvalue())
                            elif url.strip():
                                try:
                                    img = save_item_image(n.strip(), fetch_image_bytes(url.strip()))
                                except Exception:
                                    img, warn = url.strip(), "Không tải được ảnh từ link, tạm dùng link trực tiếp."
                            elif find_item_img(n.strip()):
                                img = item_img_rel(n.strip())
                        except Exception as e:
                            warn = f"Không lưu được ảnh: {e}"
                        run("INSERT INTO menu (name, category, price, image_path, description) VALUES (?,?,?,?,?)",
                            (n.strip(), cat, price, img, desc_new.strip()))
                        st.success(f"Đã thêm **{n}**" + (f" · ảnh: `{img}`" if img.startswith("images/") else "") + ".")
                        if warn:
                            st.warning(warn)
                    else:
                        st.error("Vui lòng nhập tên món.")
    with cb:
        with st.container(border=True):
            st.subheader("📥 Import / Export Excel (có ảnh)")
            sample = pd.DataFrame({"Ten_Mon": ["Trà Vải Nhài", "Cà Phê Muối"], "Danh_Muc": ["Trà trái cây", "Cà phê"],
                                   "Gia_Tien": [42000, 35000], "Hinh_Anh": ["", ""], "Link_Hinh_Anh": ["", ""],
                                   "Mo_Ta": ["Trà nhài thơm, vải tươi", "Cà phê sữa, kem muối béo"]})
            download_table("📄 Tải file Excel mẫu", sample, "Mau_Import_Menu", "dl_sample", "Menu")
            st.caption("Ảnh món: chèn ảnh vào ô cột **Hinh_Anh** (Insert → Picture → Place in Cell, hoặc ảnh nổi đặt trong ô, "
                       "hoặc ảnh WPS), hoặc dán link vào **Link_Hinh_Anh**. Ảnh sẽ được lưu thành images/<Tên món>.jpg.")
            mode = st.radio("Cách import", ["Thêm vào thực đơn", "Cập nhật theo tên món", "Thay thế toàn bộ"], horizontal=True)
            xf = st.file_uploader("Chọn file Excel (.xlsx)", type=["xlsx"], key="xl_up")
            if xf and W(st.button, "🚀 Import", type="primary", key="btn_imp"):
                try:
                    with st.spinner("Đang đọc file và lưu ảnh..."):
                        d = read_menu_excel(xf.getvalue())
                    if d.empty or "Ten_Mon" not in d or "Gia_Tien" not in d:
                        st.error("File thiếu cột Ten_Mon hoặc Gia_Tien.")
                    else:
                        if mode == "Thay thế toàn bộ":
                            run("DELETE FROM menu")
                        cnt, n_img, fails = 0, 0, []
                        exist = read_df("SELECT id, name FROM menu")
                        by_name = {norm(x).strip(): int(i) for i, x in zip(exist["id"], exist["name"])}
                        for _, r in d.iterrows():
                            name = r.get("Ten_Mon")
                            if name is None or pd.isna(name) or not str(name).strip():
                                continue
                            name = str(name).strip()
                            try:
                                price = float(str(r.get("Gia_Tien")).replace(".", "").replace(",", "").replace("đ", "").strip()) \
                                    if isinstance(r.get("Gia_Tien"), str) else float(r.get("Gia_Tien"))
                            except Exception:
                                fails.append(f"{name}: giá không hợp lệ")
                                continue
                            cat = r.get("Danh_Muc")
                            cat = str(cat).strip() if cat is not None and pd.notna(cat) and str(cat).strip() else "Khác"
                            add_category(cat)
                            mt = r.get("Mo_Ta")
                            mt = str(mt).strip() if mt is not None and pd.notna(mt) else ""
                            avail = r.get("Dang_Ban")
                            avail = 0 if avail is not None and pd.notna(avail) and norm(str(avail)).strip() in ("khong", "0", "no", "false", "het") else 1
                            link = r.get("Link_Hinh_Anh")
                            link = str(link).strip() if link is not None and pd.notna(link) else ""
                            if link.startswith("="):
                                link = ""
                            raw = r.get("_img") if "_img" in d else None
                            img = ""
                            try:
                                if isinstance(raw, (bytes, bytearray)) and raw:
                                    img = save_item_image(name, bytes(raw))
                                elif link.startswith("http"):
                                    try:
                                        img = save_item_image(name, fetch_image_bytes(link))
                                    except Exception:
                                        img = link
                                        fails.append(f"{name}: không tải được ảnh từ link (giữ link)")
                                elif link and _resolve_local(link):
                                    with open(_resolve_local(link), "rb") as fh:
                                        img = save_item_image(name, fh.read())
                                elif find_item_img(name):
                                    img = item_img_rel(name)
                            except Exception as e:
                                fails.append(f"{name}: lỗi ảnh ({e})")
                            if img.startswith("images/"):
                                n_img += 1
                            key = norm(name).strip()
                            if mode == "Cập nhật theo tên món" and key in by_name:
                                if img:
                                    run("UPDATE menu SET category=?, price=?, description=?, is_available=?, image_path=? WHERE id=?",
                                        (cat, price, mt, avail, img, by_name[key]))
                                else:
                                    run("UPDATE menu SET category=?, price=?, description=?, is_available=? WHERE id=?",
                                        (cat, price, mt, avail, by_name[key]))
                            else:
                                run("INSERT INTO menu (name, category, price, image_path, description, is_available) VALUES (?,?,?,?,?,?)",
                                    (name, cat, price, img, mt, avail))
                            cnt += 1
                        best_sellers.clear()
                        st.success(f"Đã import **{cnt}** món · lưu **{n_img}** ảnh vào thư mục images.")
                        if fails:
                            st.warning("Một số dòng cần xem lại:\n\n" + "\n".join(f"- {x}" for x in fails[:15]))
                except Exception as e:
                    st.error(f"Lỗi đọc file: {e}")
            st.markdown("**📤 Xuất thực đơn**")
            pic_opts = ["float"] + (["cell"] if has_place_in_cell() else [])
            pic_mode = st.radio("Kiểu ảnh trong file", pic_opts, horizontal=True, key="xl_pic_mode",
                                format_func={"float": "🖼️ Ảnh nằm gọn trong ô (mọi Excel, WPS, Google Sheets)",
                                             "cell": "📌 Đặt trong ô – Place in Cell (Excel 365)"}.get)
            if st.button("📦 Tạo file Excel có ảnh", key="btn_mk_xl"):
                with st.spinner("Đang chèn ảnh vào file..."):
                    cur = read_df("SELECT id, name, category, price, image_path, description, is_available FROM menu ORDER BY category, name")
                    try:
                        st.session_state.menu_xl = menu_excel_bytes(cur, place_in_cell=(pic_mode == "cell"))
                    except Exception as e:
                        st.session_state.menu_xl = None
                        st.error(f"Không tạo được file có ảnh ({e}). Hãy cài: pip install openpyxl pillow xlsxwriter")
            if st.session_state.get("menu_xl"):
                W(st.download_button, "⬇️ Tải ThucDon.xlsx", data=st.session_state.menu_xl,
                  file_name=f"ThucDon_{now_vn().strftime('%Y%m%d')}.xlsx", type="primary",
                  mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="dl_menu")

    st.divider()
    st.subheader("📋 Chỉnh sửa thực đơn")
    m = read_df("SELECT id, name, category, price, description, is_available FROM menu ORDER BY id DESC")
    m["description"] = m["description"].fillna("")
    m["is_available"] = m["is_available"].fillna(1).astype(int).astype(bool)
    m["Xóa"] = False
    edited = W(st.data_editor, m, hide_index=True, key="menu_editor", disabled=["id"], column_config={
        "id": st.column_config.NumberColumn("ID"), "name": st.column_config.TextColumn("Tên món"),
        "category": st.column_config.SelectboxColumn("Danh mục", options=get_categories()),
        "description": st.column_config.TextColumn("Mô tả"),
        "price": st.column_config.NumberColumn("Giá (đ)", step=1000, format="%d"),
        "is_available": st.column_config.CheckboxColumn("Đang bán"), "Xóa": st.column_config.CheckboxColumn("Xóa?")})
    if W(st.button, "💾 Lưu thay đổi thực đơn", type="primary", key="btn_save_menu"):
        old_names = dict(zip(m["id"].astype(int), m["name"].astype(str)))
        conn = get_connection()
        for _, r in edited.iterrows():
            if r["Xóa"]:
                conn.execute("DELETE FROM menu WHERE id = ?", (int(r["id"]),))
            else:
                new_rel = rename_item_image(old_names.get(int(r["id"])), str(r["name"]).strip())
                if new_rel:
                    conn.execute("UPDATE menu SET image_path=? WHERE id=?", (new_rel, int(r["id"])))
                conn.execute("UPDATE menu SET name=?, category=?, price=?, description=?, is_available=? WHERE id=?",
                             (str(r["name"]).strip(), r["category"], float(r["price"]), str(r["description"] or "").strip(),
                              1 if r["is_available"] else 0, int(r["id"])))
        conn.commit()
        conn.close()
        best_sellers.clear()
        st.success("Đã lưu.")
        st.rerun()
    with st.expander("🖼️ Đổi ảnh cho món · thư mục images"):
        st.caption(f"📁 Thư mục ảnh: `{IMG_DIR}` · tên file = tên món + .jpg")
        if not m.empty:
            opts = {f"#{r.id} {r.name}": (int(r.id), str(r.name)) for r in m.itertuples()}
            pick = st.selectbox("Chọn món", list(opts))
            pid, pname = opts[pick]
            cur_src = item_src(pname, read_df("SELECT image_path FROM menu WHERE id = ?", (pid,)).iloc[0]["image_path"])
            if cur_src:
                st.markdown(f"<img src='{esc(cur_src)}' style='width:120px;border-radius:12px'>", unsafe_allow_html=True)
            st.caption(f"Sẽ lưu thành: images/{safe_img_name(pname)}.jpg")
            nf = st.file_uploader("Ảnh mới", type=["jpg", "jpeg", "png", "webp"], key="img_change")
            if nf and W(st.button, "Cập nhật ảnh", key="btn_img"):
                run("UPDATE menu SET image_path = ? WHERE id = ?", (save_item_image(pname, nf.getvalue()), pid))
                _file_uri.clear()
                st.success(f"Đã lưu images/{safe_img_name(pname)}.jpg")
        st.divider()
        st.markdown("**📁 Chuyển ảnh cũ vào thư mục images**")
        st.caption("Ảnh cũ lưu trong dữ liệu hoặc link ngoài sẽ được tải về và lưu thành images/<Tên món>.jpg.")
        if st.button("🔄 Chuyển toàn bộ ảnh", key="btn_img_migrate"):
            allm = read_df("SELECT id, name, image_path FROM menu")
            ok, skip, bad = 0, 0, []
            with st.spinner("Đang lưu ảnh..."):
                for r in allm.itertuples():
                    if find_item_img(r.name):
                        run("UPDATE menu SET image_path = ? WHERE id = ?", (item_img_rel(r.name), int(r.id)))
                        skip += 1
                        continue
                    data = image_bytes_from_src(r.image_path)
                    if not data:
                        if str(r.image_path or "").strip():
                            bad.append(str(r.name))
                        continue
                    try:
                        run("UPDATE menu SET image_path = ? WHERE id = ?", (save_item_image(r.name, data), int(r.id)))
                        ok += 1
                    except Exception:
                        bad.append(str(r.name))
            st.success(f"Đã lưu {ok} ảnh mới · {skip} món đã có ảnh trong thư mục.")
            if bad:
                st.warning("Không lấy được ảnh của: " + ", ".join(bad[:20]))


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
    # ---------- Thông tin quán ----------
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

    # ---------- Số bàn mặc định ----------
    st.divider()
    st.subheader("🪑 Số bàn phục vụ")
    with st.container(border=True):
        tc = st.number_input("Số bàn mặc định trong quán", min_value=1, max_value=80, step=1,
                             value=TABLE_COUNT, key="s_tables")
        st.caption(f"Ứng dụng sẽ tạo danh sách Bàn 01 → Bàn {int(tc):02d}, kèm tùy chọn 'Mang về (Take-away)'.")
        if W(st.button, "💾 Lưu số bàn", type="primary", key="btn_tables_save"):
            save_settings({"table_count": int(tc)})
            st.success("Đã lưu số bàn.")
            st.rerun()

    # ---------- Đổi mật khẩu admin ----------
    st.divider()
    st.subheader("🔐 Đổi mật khẩu quản trị")
    with st.container(border=True):
        with st.form("admin_pwd_form"):
            cur_p = st.text_input("Mật khẩu hiện tại", type="password")
            new_p = st.text_input("Mật khẩu mới (tối thiểu 6 ký tự)", type="password")
            rep_p = st.text_input("Nhập lại mật khẩu mới", type="password")
            if W(st.form_submit_button, "💾 Đổi mật khẩu", type="primary"):
                if not check_admin_pass(cur_p):
                    st.error("Mật khẩu hiện tại không đúng.")
                elif len(new_p) < 6:
                    st.error("Mật khẩu mới cần ít nhất 6 ký tự.")
                elif new_p != rep_p:
                    st.error("Nhập lại mật khẩu mới không khớp.")
                else:
                    save_settings({"admin_pass_hash": hash_pass(new_p), "admin_pass": ""})
                    st.success("✅ Đã đổi mật khẩu quản trị.")
                    st.rerun()
        st.caption("Mật khẩu mặc định ban đầu: 123456 (khi chưa đặt Secret ADMIN_PASS).")

    # ---------- Âm thanh thông báo ----------
    st.divider()
    st.subheader("🔔 Âm thanh thông báo")
    with st.container(border=True):
        opts = sound_options()
        cur_kind = str(SET.get("sound_type", "chime"))
        cur_call = str(SET.get("call_sound_type", "bell"))
        cur_paid = str(SET.get("paid_sound_type", "cash"))
        s1, s2 = st.columns(2)
        kind = s1.selectbox("Khi khách gửi đơn mới", opts, format_func=sound_label,
                            index=opts.index(cur_kind) if cur_kind in opts else 0, key="s_sound")
        kind_call = s2.selectbox("Khi khách gọi nhân viên / xin thanh toán", opts, format_func=sound_label,
                                 index=opts.index(cur_call) if cur_call in opts else 0, key="s_sound_call")
        kind_paid = st.selectbox("Khi nhân viên bấm 'Đã thu tiền'", opts, format_func=sound_label,
                                 index=opts.index(cur_paid) if cur_paid in opts else 0, key="s_sound_paid")
        v1, v2 = st.columns(2)
        vol = v1.slider("Âm lượng", 0, 100, int(float(SET.get("sound_volume", 80) or 80)), step=5, key="s_vol")
        rep = v2.slider("Số lần lặp mỗi lần báo", 1, 5, int(float(SET.get("sound_repeat", 1) or 1)), key="s_rep")
        with kbox("row_sndbtn"):
            sp1, sp2, sp4, sp3 = st.columns(4)
            if sp1.button("🔊 Đơn mới", key="btn_snd_preview"):
                play_notification_sound(kind, volume=vol, repeat=rep)
            if sp2.button("🔊 Gọi NV", key="btn_snd_preview2"):
                play_notification_sound(kind_call, volume=vol, repeat=rep)
            if sp4.button("🔊 Đã thu", key="btn_snd_preview3"):
                play_notification_sound(kind_paid, volume=vol, repeat=rep)
            if sp3.button("💾 Lưu", type="primary", key="btn_snd_save"):
                save_settings({"sound_type": kind, "call_sound_type": kind_call, "paid_sound_type": kind_paid,
                               "sound_volume": int(vol), "sound_repeat": int(rep)})
                st.success("Đã lưu âm thanh thông báo.")
                st.rerun()
        st.caption("💡 Trình duyệt chỉ cho phát tiếng sau khi bạn chạm vào trang ít nhất 1 lần. Đầu ca, hãy mở tab "
                   "Đơn hàng và bấm 'Thử' một lần để kích hoạt chuông. Nên để máy quầy không tắt màn hình.")

    st.markdown("**🗣️ Đọc đơn bằng giọng nói**")
    with st.container(border=True):
        von = st.toggle("Đọc số bàn và từng món khi có đơn mới", value=voice_on(), key="s_voice_on")
        g1, g2 = st.columns(2)
        vrate = g1.slider("Tốc độ đọc", 0.6, 1.5, float(SET.get("voice_rate", 1.0) or 1.0), step=0.1, key="s_vrate")
        vrep = g2.slider("Đọc mỗi đơn mấy lần", 1, 3, int(float(SET.get("voice_repeat", 1) or 1)), key="s_vrep")
        vpre = st.text_input("Câu mở đầu", str(SET.get("voice_prefix") or "Có đơn mới"), key="s_vpre",
                             placeholder="VD: Có đơn mới / Ting ting")
        g3, g4 = st.columns(2)
        vnote = g3.toggle("Đọc cả ghi chú của khách", value=str(SET.get("voice_note", "1")) != "0", key="s_vnote")
        vcall = g4.toggle("Đọc khi khách gọi nhân viên / xin thanh toán", value=str(SET.get("voice_calls", "1")) != "0", key="s_vcall")
        vpaid = st.toggle("Đọc 'Bàn X đã thu tiền' khi nhân viên bấm Đã thu", value=str(SET.get("voice_paid", "1")) != "0",
                          key="s_vpaid")
        sample_o = {"table_num": "Bàn 02", "note": "Ít đá" if vnote else "",
                    "items_json": json.dumps([{"name": "Bạc xỉu", "qty": 2}, {"name": "Trà đào cam sả", "qty": 1}])}
        _old = (SET.get("voice_prefix"), SET.get("voice_note"))
        SET["voice_prefix"], SET["voice_note"] = vpre, "1" if vnote else "0"
        sample_txt = order_speech(sample_o)
        SET["voice_prefix"], SET["voice_note"] = _old
        st.markdown(f"<span class='voice-pill'>🔈 Mẫu: “{esc(sample_txt)}”</span>", unsafe_allow_html=True)
        with kbox("row_voicebtn"):
            q1, q2, q3 = st.columns(3)
            if q1.button("▶ Nghe thử", key="btn_voice_try"):
                voice_enqueue([{"text": sample_txt}], rate=vrate, repeat=1, delay=0, force=True)
            if q2.button("⏹ Dừng đọc", key="btn_voice_stop"):
                voice_stop()
            if q3.button("💾 Lưu", type="primary", key="btn_voice_save"):
                save_settings({"voice_on": "1" if von else "0", "voice_rate": round(float(vrate), 2), "voice_repeat": int(vrep),
                               "voice_prefix": vpre.strip(), "voice_note": "1" if vnote else "0",
                               "voice_calls": "1" if vcall else "0", "voice_paid": "1" if vpaid else "0"})
                st.success("Đã lưu giọng đọc.")
                st.rerun()
        voice_check_widget()
        st.caption("Thứ tự đọc: đơn vào trước đọc trước, đọc hết đơn đang chờ rồi mới tới đơn mới. "
                   "Máy quầy cần mở tab Đơn hàng, chạm nút 🔊 Bật giọng đọc một lần đầu ca và không tắt màn hình.")

    st.markdown("**📤 Tải âm thanh của bạn lên**")
    with st.container(border=True):
        up = st.file_uploader("Chọn file âm thanh (MP3, WAV, OGG, M4A, AAC · tối đa 2 MB)",
                              type=list(SOUND_MIME), key="snd_up")
        nm = st.text_input("Tên hiển thị", placeholder="VD: Chuông quán, Giọng 'Có đơn mới'...", key="snd_name")
        use_now = st.checkbox("Dùng ngay làm tiếng báo đơn mới", value=True, key="snd_use_now")
        if up is not None:
            st.audio(up.getvalue(), format=SOUND_MIME.get(up.name.rsplit(".", 1)[-1].lower(), "audio/mpeg"))
        if W(st.button, "➕ Thêm vào thư viện âm thanh", type="primary", key="btn_snd_upload"):
            if up is None:
                st.error("Hãy chọn một file âm thanh trước.")
            else:
                data = up.getvalue()
                ext = up.name.rsplit(".", 1)[-1].lower()
                if len(data) > SOUND_MAX_BYTES:
                    st.error(f"File quá lớn ({len(data) / 1024 / 1024:.1f} MB). Hãy cắt ngắn còn dưới 2 MB (chỉ cần 1–5 giây).")
                elif ext not in SOUND_MIME:
                    st.error("Định dạng không hỗ trợ.")
                else:
                    uri = f"data:{SOUND_MIME[ext]};base64," + base64.b64encode(data).decode()
                    name = (nm or "").strip() or os.path.splitext(up.name)[0]
                    sid = run("INSERT INTO sounds (name, data_uri, created_at) VALUES (?,?,?)",
                              (name[:60], uri, now_vn().strftime(DT_FMT)))
                    if use_now:
                        save_settings({"sound_type": f"custom:{sid}"})
                    st.success(f"✅ Đã thêm '{name}' vào thư viện" + (" và đặt làm tiếng báo đơn mới." if use_now else "."))
                    st.rerun()
        lib = list_custom_sounds()
        if lib.empty:
            st.caption("Thư viện chưa có âm thanh nào. Âm thanh tải lên sẽ hiện trong danh sách chọn ở trên.")
        else:
            st.markdown("**🎵 Thư viện âm thanh**")
            for r in lib.itertuples():
                with st.container(border=True):
                    in_use = []
                    if SET.get("sound_type") == f"custom:{r.id}":
                        in_use.append("đơn mới")
                    if SET.get("call_sound_type") == f"custom:{r.id}":
                        in_use.append("gọi NV")
                    if SET.get("paid_sound_type") == f"custom:{r.id}":
                        in_use.append("đã thu tiền")
                    st.markdown(f"**{esc(r.name)}** · <span style='color:var(--muted);font-size:.82rem'>{esc(r.created_at)}"
                                f"{' · đang dùng cho ' + ', '.join(in_use) if in_use else ''}</span>", unsafe_allow_html=True)
                    uri = get_sound_uri(r.id)
                    if uri:
                        try:
                            st.audio(base64.b64decode(uri.split(",", 1)[1]), format=uri[5:uri.index(";")])
                        except Exception:
                            pass
                    if st.button("🗑️ Xóa", key=f"snd_del_{r.id}"):
                        run("DELETE FROM sounds WHERE id = ?", (int(r.id),))
                        reset = {}
                        if SET.get("sound_type") == f"custom:{r.id}":
                            reset["sound_type"] = "chime"
                        if SET.get("call_sound_type") == f"custom:{r.id}":
                            reset["call_sound_type"] = "bell"
                        if SET.get("paid_sound_type") == f"custom:{r.id}":
                            reset["paid_sound_type"] = "cash"
                        if reset:
                            save_settings(reset)
                        get_sound_uri.clear()
                        st.rerun()

    # ---------- Vận hành ----------
    st.divider()
    st.subheader("⏱️ Vận hành")
    with st.container(border=True):
        o1, o2 = st.columns(2)
        warn = o1.number_input("Cảnh báo đơn chờ lâu sau (phút)", min_value=1, max_value=120,
                               value=int(float(SET.get("kds_warn_min", 10) or 10)), key="s_warn")
        acc = o2.toggle("Đang nhận đơn online", value=ACCEPTING, key="s_accepting")
        if W(st.button, "💾 Lưu vận hành", type="primary", key="btn_ops_save"):
            save_settings({"kds_warn_min": int(warn), "accepting_orders": "1" if acc else "0"})
            st.success("Đã lưu.")
            st.rerun()

    # ---------- Nền ứng dụng ----------
    st.divider()
    st.subheader("🎨 Giao diện: màu chủ đạo & nền")
    with st.container(border=True):
        th_keys = list(THEMES)
        cur_th = str(SET.get("theme", "coffee"))
        th = st.radio("Màu chủ đạo", th_keys, format_func=lambda k: THEMES[k][0],
                      index=th_keys.index(cur_th) if cur_th in THEMES else 0, key="s_theme", horizontal=True)
        st.markdown("".join(f"<span style='display:inline-block;width:34px;height:20px;border-radius:6px;margin-right:4px;"
                            f"background:{c}'></span>" for c in THEMES[th][1:]), unsafe_allow_html=True)
        ui_keys = ["auto", "light", "dark"]
        cur_ui = str(SET.get("ui_mode", "auto"))
        ui = st.radio("Chế độ sáng / tối", ui_keys, horizontal=True, key="s_uimode",
                      index=ui_keys.index(cur_ui) if cur_ui in ui_keys else 0,
                      format_func={"auto": "📱 Theo điện thoại", "light": "☀️ Luôn sáng", "dark": "🌙 Luôn tối"}.get)
        st.caption("Nền đậm sẽ tự dùng chữ trắng, nền sáng dùng chữ đậm để luôn dễ đọc trên điện thoại.")
        mode_keys = [k for k, _, _ in BG_PRESETS]
        cur_mode = SET.get("bg_mode", "default")
        mode = st.radio("Chọn kiểu nền", mode_keys, format_func=lambda k: BG_LABELS[k],
                        index=mode_keys.index(cur_mode) if cur_mode in BG_LABELS else 0,
                        key="s_bgmode", horizontal=True)
        bgc = SET.get("bg_custom") or "#2c1810"
        if mode == "custom":
            bgc = st.color_picker("Màu nền tự chọn", str(bgc), key="s_bgcustom")
            fg = text_on(bgc)
            st.markdown(f"<div style='background:{bgc};color:{fg};padding:12px 14px;border-radius:12px;font-weight:700'>"
                        f"Xem trước: chữ {'trắng' if fg == '#ffffff' else 'đậm'} trên nền này</div>", unsafe_allow_html=True)
        bgf = st.file_uploader("Tải ảnh nền lên (chỉ dùng khi chọn 🖼️ ảnh nền)",
                               type=["png", "jpg", "jpeg", "webp"], key="s_bgfile")
        cbg1, cbg2 = st.columns(2)
        if cbg1.button("💾 Lưu nền", type="primary", key="btn_bg_save"):
            d = {"bg_mode": mode, "theme": th, "ui_mode": ui, "bg_custom": bgc}
            if bgf:
                d["bg_image"] = process_image(bgf.getvalue(), max_side=1600, fmt="JPEG")
            save_settings(d)
            st.success("Đã lưu giao diện.")
            st.rerun()
        if SET.get("bg_image") and cbg2.button("🗑️ Xóa ảnh nền", key="btn_bg_del"):
            save_settings({"bg_image": ""})
            st.rerun()

    # ---------- Ngân hàng & QR ----------
    st.divider()
    st.subheader("🏦 Tài khoản ngân hàng & mã QR thanh toán")
    with st.container(border=True):
        a, b = st.columns(2)
        bank_names = list(BANKS)
        bank = a.selectbox("Ngân hàng", bank_names,
                           index=bank_names.index(SET["bank_name"]) if SET["bank_name"] in BANKS else 0, key="s_bank")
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

    # ---------- Link truy cập & QR bàn ----------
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
        tables_qr = all_tables()
        if links and HAS_QR:
            kind = st.radio("Tạo QR theo link", list(links), horizontal=True, key="qr_kind")
            tb = st.selectbox("Chọn bàn", tables_qr, key="qr_tb")
            link = f"{links[kind]}/?ban={tb.replace(' ', '%20')}"
            uri = make_qr_uri(link, box=10)
            st.markdown(f"<div class='pay-card'><img src='{uri}'><div class='pay-info'><b>{esc(tb)}</b><br><small>{esc(link)}</small></div></div>",
                        unsafe_allow_html=True)
            W(st.download_button, "⬇️ Tải QR bàn (PNG)", data=base64.b64decode(uri.split(",")[1]),
              file_name=f"QR_{strip_accents(tb).replace(' ', '_')}.png", mime="image/png", key="dl_tbqr")
        elif not links:
            st.caption("Nhập ít nhất một link rồi bấm Lưu để tạo QR cho từng bàn.")

    # ---------- Sao lưu ----------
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


def tab_users():
    st.subheader("👥 Quản lý tài khoản")
    with st.container(border=True):
        st.markdown("**Tạo tài khoản nhân viên / quản trị viên**")
        with st.form("create_staff_user", clear_on_submit=True):
            c1,c2=st.columns(2)
            username=c1.text_input("Tên đăng nhập", placeholder="nv.ca1")
            display=c2.text_input("Tên hiển thị")
            c3,c4=st.columns(2)
            password=c3.text_input("Mật khẩu (tối thiểu 6 ký tự)", type="password")
            role=c4.selectbox("Vai trò", ["Nhân viên","Quản trị viên"])
            submit=st.form_submit_button("➕ Tạo tài khoản", type="primary", use_container_width=True)
        if submit:
            if not username.strip() or not display.strip() or len(password)<6:
                st.error("Nhập đầy đủ thông tin; mật khẩu tối thiểu 6 ký tự.")
            elif not re.fullmatch(r"[A-Za-z0-9_.-]{3,40}",username.strip()):
                st.error("Tên đăng nhập phải 3–40 ký tự, không dấu; dùng chữ, số, . _ -")
            else:
                now=now_vn().strftime(DT_FMT)
                try:
                    ensure_user_schema()
                    run("INSERT INTO users (username,display_name,password_hash,role,active,created_at,updated_at) VALUES (?,?,?,?,1,?,?)",
                        (username.strip(),display.strip(),user_hash(password),"admin" if role=="Quản trị viên" else "employee",now,now))
                    st.success("Đã tạo tài khoản."); st.rerun()
                except sqlite3.IntegrityError as e:
                    st.error(f"Không tạo được tài khoản: tên đăng nhập đã tồn tại hoặc dữ liệu bị trùng. Chi tiết: {e}")
                except sqlite3.OperationalError as e:
                    st.error(f"Lỗi cấu trúc/cơ sở dữ liệu khi tạo tài khoản: {e}. Hãy sao lưu cafe_data.db rồi mở lại ứng dụng.")
                except Exception as e:
                    st.error(f"Lỗi tạo tài khoản: {type(e).__name__}: {e}")
    try:
        ensure_user_schema()
        df=read_df("SELECT id,username,display_name,role,active FROM users ORDER BY role DESC,username")
    except Exception as e:
        st.error(f"Không thể tải danh sách tài khoản: {type(e).__name__}: {e}")
        return
    for _,r in df.iterrows():
        uid=int(r["id"])
        with st.container(border=True):
            a,b,c,d=st.columns([1,1.4,1,1.2])
            a.markdown(f"**{esc(r['username'])}**"); b.write(str(r["display_name"]))
            c.write("Quản trị" if r["role"]=="admin" else "Nhân viên")
            d.write("Hoạt động" if int(r["active"]) else "Đã khóa")
            if r["username"]==st.session_state.get("current_user",{}).get("username"):
                st.caption("Tài khoản đang đăng nhập"); continue
            x,y,z=st.columns(3)
            if x.button("Đổi mật khẩu",key=f"usrpw{uid}"): st.session_state[f"usrpw_open{uid}"]=True
            if y.button("Khóa / Mở",key=f"usractive{uid}"):
                if r["role"] == "admin" and int(r["active"]) and int(read_df("SELECT COUNT(*) AS n FROM users WHERE role='admin' AND active=1").iloc[0]["n"]) <= 1:
                    st.error("Không thể khóa quản trị viên hoạt động cuối cùng.")
                else:
                    run("UPDATE users SET active=?,updated_at=? WHERE id=?",(0 if int(r["active"]) else 1,now_vn().strftime(DT_FMT),uid)); st.rerun()
            if z.button("Xóa",key=f"usrdel{uid}"): st.session_state[f"usrdel_open{uid}"]=True
            if st.session_state.get(f"usrpw_open{uid}"):
                with st.form(f"usrpwform{uid}"):
                    pw=st.text_input("Mật khẩu mới",type="password"); save=st.form_submit_button("Lưu mật khẩu")
                if save:
                    if len(pw)<6: st.error("Mật khẩu tối thiểu 6 ký tự.")
                    else:
                        run("UPDATE users SET password_hash=?,updated_at=? WHERE id=?",(user_hash(pw),now_vn().strftime(DT_FMT),uid))
                        st.session_state.pop(f"usrpw_open{uid}",None); st.success("Đã đổi mật khẩu."); st.rerun()
            if st.session_state.get(f"usrdel_open{uid}"):
                st.warning("Xác nhận xóa tài khoản?")
                x,y=st.columns(2)
                if x.button("Xác nhận xóa",key=f"usrdelyes{uid}"):
                    if r["role"] == "admin" and int(read_df("SELECT COUNT(*) AS n FROM users WHERE role='admin' AND active=1").iloc[0]["n"]) <= 1:
                        st.error("Không thể xóa quản trị viên hoạt động cuối cùng.")
                    else:
                        run("DELETE FROM users WHERE id=?",(uid,)); st.rerun()
                if y.button("Hủy",key=f"usrdelno{uid}"): st.session_state.pop(f"usrdel_open{uid}",None); st.rerun()


def admin_view():
    if not st.session_state.get("current_user"):
        admin_login()
        return
    st.markdown(f"""<div class="brand-banner"><div><h1>🛎️ {esc(SET['shop_name'])} · Quản lý</h1>
        <p>Theo dõi đơn real-time & vận hành · {now_vn().strftime('%d/%m/%Y')}</p>
        <div class="chips">{"<span class='chip'>🟢 Đang nhận đơn</span>" if ACCEPTING else "<span class='chip off'>⏸️ Tạm ngưng nhận đơn</span>"}</div>
        </div></div>""", unsafe_allow_html=True)
    with kbox("row_adminhdr"):
        h1, h2, h3 = st.columns([1.4, 1.2, 1])
        h1.toggle("Nhận đơn online", value=ACCEPTING, key="acc_toggle", on_change=toggle_accepting)
        h2.button("← Trang khách", key="back_cust2", on_click=goto, args=("customer",))
        if h3.button("Đăng xuất", key="logout"):
            st.session_state.logout_confirm = True
    if st.session_state.get("logout_confirm", False):
        with st.container(border=True):
            st.warning("Bạn có chắc chắn muốn đăng xuất khỏi BrewDesk Coffee?")
            confirm_col, cancel_col = st.columns(2)
            if confirm_col.button("Có, đăng xuất", key="logout_yes", type="primary", use_container_width=True):
                st.session_state.is_admin = False
                st.session_state.current_user = None
                st.session_state.logout_confirm = False
                st.session_state.view = "admin"
                st.rerun()
            if cancel_col.button("Không, tiếp tục làm việc", key="logout_no", use_container_width=True):
                st.session_state.logout_confirm = False
                st.rerun()
    render_global_notifications()
    current = st.session_state.get("current_user") or {"display_name":"Quản trị viên","role":"admin"}
    st.caption(f"Đăng nhập: **{esc(current.get('display_name',''))}** · {'Quản trị viên' if current.get('role')=='admin' else 'Nhân viên'}")
    if current.get("role") == "admin":
        t1,t2,t3,t4,t5,t6=st.tabs(["🔔 Đơn hàng","📊 Báo cáo","🍹 Thực đơn","🎟️ Khuyến mãi","👥 Tài khoản","⚙️ Cài đặt"])
        with t1: tab_orders()
        with t2: tab_dashboard()
        with t3: tab_menu()
        with t4: tab_promo()
        with t5: tab_users()
        with t6: tab_settings()
    else:
        with st.tabs(["🔔 Đơn hàng"])[0]: tab_orders()


# ================= CHẠY =================
try:
    if st.session_state.view == "admin":
        admin_view()
    else:
        customer_view()
except Exception as _e:
    st.error("⚠️ Ứng dụng gặp lỗi. Chi tiết bên dưới (hãy chụp gửi người hỗ trợ).")
    st.exception(_e)
