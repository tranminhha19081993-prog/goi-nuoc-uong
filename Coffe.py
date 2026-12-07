import streamlit as st
import sqlite3
import pandas as pd
import os
import json
from datetime import datetime, timedelta
import io

# ================= CẤU HÌNH HỆ THỐNG =================
st.set_page_config(
    page_title="BrewDesk - Gọi Món & Quản Lý Quán",
    page_icon="☕",
    layout="wide",
    initial_sidebar_state="collapsed"
)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_FILE = os.path.join(BASE_DIR, "cafe_data.db")
IMG_DIR = os.path.join(BASE_DIR, "images")
ADMIN_PASS = "123456"  # Đổi mật khẩu Admin tại đây

if not os.path.exists(IMG_DIR):
    os.makedirs(IMG_DIR)

# ================= GIAO DIỆN CHUYÊN NGHIỆP (WEB + MOBILE) =================
st.markdown("""
<style>
/* Nền & phông chữ hiện đại */
.stApp { background-color: #f7f5f2; }

/* Banner tiêu đề */
.brand-banner {
    background: linear-gradient(135deg, #2c1810 0%, #5c3317 65%, #8c5228 100%);
    color: #ffffff; padding: 18px 22px; border-radius: 16px; margin-bottom: 16px;
    box-shadow: 0 6px 18px rgba(44, 24, 16, 0.14);
    display: flex; align-items: center; justify-content: space-between; flex-wrap: wrap; gap: 10px;
}
.brand-banner h1 { margin: 0; font-size: 1.45rem; font-weight: 700; }
.brand-banner p { margin: 4px 0 0 0; font-size: 0.9rem; color: #f3e5d8; }
.table-badge {
    background: rgba(255, 255, 255, 0.16); border: 1px solid rgba(255, 255, 255, 0.28);
    padding: 6px 14px; border-radius: 999px; font-weight: 600; font-size: 0.9rem; color: #fff;
}

/* Thẻ món ăn */
div[data-testid="stVerticalBlockBorderWrapper"] {
    border-radius: 14px !important; background-color: #ffffff !important;
    border: 1px solid #e8e1d9 !important; box-shadow: 0 2px 10px rgba(30, 20, 10, 0.04) !important;
    transition: transform 0.15s ease, box-shadow 0.15s ease;
}
div[data-testid="stVerticalBlockBorderWrapper"]:hover {
    box-shadow: 0 6px 16px rgba(30, 20, 10, 0.08) !important;
}

.item-price { color: #b91c1c; font-weight: 700; font-size: 1.02rem; margin: 2px 0 8px 0; }
.item-cat {
    display: inline-block; background-color: #f3ece4; color: #5c3317;
    font-size: 0.74rem; font-weight: 600; padding: 2px 8px; border-radius: 999px; margin-bottom: 6px;
}

/* Nút bấm dễ chạm trên mobile */
.stButton > button {
    border-radius: 10px !important; font-weight: 600 !important; min-height: 44px !important;
}

/* Tối ưu riêng cho màn hình điện thoại */
@media (max-width: 768px) {
    .brand-banner { padding: 14px 16px; border-radius: 12px; }
    .brand-banner h1 { font-size: 1.2rem; }
    .item-price { font-size: 0.95rem; }
    div[data-testid="stImage"] img {
        height: 120px !important; object-fit: cover !important; border-radius: 10px !important;
    }
    /* Giỏ hàng sticky trên mobile */
    .mobile-cart-sticky {
        position: sticky; bottom: 0; background: #fff; padding: 10px;
        border-top: 2px solid #2c1810; box-shadow: 0 -4px 10px rgba(0,0,0,0.1); z-index: 999;
    }
}

/* Ảnh món đồng đều trên desktop */
@media (min-width: 769px) {
    div[data-testid="stImage"] img {
        height: 165px !important; object-fit: cover !important; border-radius: 10px !important;
    }
}
</style>
""", unsafe_allow_html=True)

# ================= KHỞI TẠO DATABASE =================
def init_db():
    conn = sqlite3.connect(DB_FILE)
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
    
    if c.execute("SELECT COUNT(*) FROM menu").fetchone()[0] == 0:
        sample_menu = [
            ("Cà phê Sữa Đá", "Cà phê", 29000, "https://images.unsplash.com/photo-1559525839-b184a4d698c7?w=500", 1),
            ("Trà Đào Cam Sả", "Trà trái cây", 45000, "https://images.unsplash.com/photo-1556679343-c7306c1976bc?w=500", 1),
            ("Matcha Latte", "Đá xay & Latte", 49000, "https://images.unsplash.com/photo-1515823662972-da6a2e4d3002?w=500", 1),
            ("Bạc Xỉu", "Cà phê", 32000, "https://images.unsplash.com/photo-1461023058943-07fcbe16d735?w=500", 1),
            ("Nước Ép Cam Tươi", "Nước ép", 40000, "https://images.unsplash.com/photo-1613478223719-2ab802602423?w=500", 1),
        ]
        c.executemany("INSERT INTO menu (name, category, price, image_path, is_available) VALUES (?, ?, ?, ?, ?)", sample_menu)
    
    if c.execute("SELECT COUNT(*) FROM promos").fetchone()[0] == 0:
        c.execute("INSERT INTO promos VALUES ('GIAM10', 10, 'Giảm 10%')")
        c.execute("INSERT INTO promos VALUES ('KHAI_TRUONG', 20, 'Giảm 20%')")
    conn.commit()
    conn.close()

init_db()

# ================= HÀM HỖ TRỢ =================
def get_connection(): return sqlite3.connect(DB_FILE, check_same_thread=False)

def save_uploaded_image(uploaded_file):
    if not uploaded_file: return ""
    ext = uploaded_file.name.split(".")[-1]
    filename = f"{datetime.now().strftime('%Y%m%d%H%M%S%f')}.{ext}"
    filepath = os.path.join(IMG_DIR, filename)
    with open(filepath, "wb") as f: f.write(uploaded_file.getbuffer())
    return filepath

def play_notification_sound():
    sound_html = """<script>
    var ctx = new (window.AudioContext || window.webkitAudioContext)();
    function beep(freq, duration, delay) {
        setTimeout(function() {
            var osc = ctx.createOscillator(); var gain = ctx.createGain();
            osc.type = "sine"; osc.frequency.value = freq;
            osc.connect(gain); gain.connect(ctx.destination);
            osc.start(); gain.gain.exponentialRampToValueAtTime(0.00001, ctx.currentTime + duration);
            osc.stop(ctx.currentTime + duration);
        }, delay);
    }
    beep(880, 0.3, 0); beep(1108.73, 0.4, 250); beep(1318.51, 0.6, 500);
    </script>"""
    st.components.v1.html(sound_html, height=0)

def generate_sample_excel():
    df = pd.DataFrame({
        "Ten_Mon": ["Trà Vải Nhài", "Cà Phê Muối"], "Danh_Muc": ["Trà trái cây", "Cà phê"],
        "Gia_Tien": [42000, 35000], "Link_Hinh_Anh": ["https://via.placeholder.com/400x260", "https://via.placeholder.com/400x260"]
    })
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer: df.to_excel(writer, index=False, sheet_name='Menu')
    return output.getvalue()

def normalize_excel_df(df):
    rename_map = {}
    for col in df.columns:
        low = str(col).strip().lower()
        if low in ["ten_mon", "tên món", "name"]: rename_map[col] = "Ten_Mon"
        elif low in ["danh_muc", "danh mục", "category"]: rename_map[col] = "Danh_Muc"
        elif low in ["gia_tien", "giá tiền", "price"]: rename_map[col] = "Gia_Tien"
        elif low in ["link_hinh_anh", "hình ảnh", "image"]: rename_map[col] = "Link_Hinh_Anh"
    return df.rename(columns=rename_map)

# ================= QUẢN LÝ SESSION STATE =================
for k, v in {"cart": {}, "is_admin": False, "last_order_count": None}.items():
    if k not in st.session_state: st.session_state[k] = v

# ================= ĐIỀU HƯỚNG =================
query_params = st.query_params
default_table = query_params.get("ban", "Bàn 01")

with st.sidebar:
    st.markdown("### ☕ BREWDESK ORDER")
    role = st.radio("Chế độ sử dụng:", ["📱 Khách Gọi Món", "🔐 Chủ Quán (Admin)"], label_visibility="collapsed")
    st.divider()
    st.caption("💡 **Mẹo:** Mở menu trên điện thoại bằng cách bấm biểu tượng `>` ở góc trên bên trái.")

# ==============================================================================
# PHẦN 1: GIAO DIỆN KHÁCH GỌI MÓN
# ==============================================================================
if role == "📱 Khách Gọi Món":
    tables = [f"Bàn {i:02d}" for i in range(1, 21)] + ["Mang về (Take-away)"]
    default_idx = tables.index(default_table) if default_table in tables else 0
    
    col_top1, col_top2 = st.columns([2, 1])
    with col_top2:
        selected_table = st.selectbox("📍 Chọn số bàn:", tables, index=default_idx, label_visibility="collapsed")
    with col_top1:
        st.markdown(f"""
        <div class="brand-banner">
            <div><h1>☕ GỌI MÓN NHANH</h1><p>Chọn đồ uống yêu thích & gửi đơn trực tiếp tới quầy</p></div>
            <div class="table-badge">📍 {selected_table}</div>
        </div>""", unsafe_allow_html=True)

    # --- TÍNH NĂNG MỚI: TRA CỨU TRẠNG THÁI ĐƠN ---
    with st.expander("🔍 Kiểm tra trạng thái đơn hàng đã đặt", expanded=False):
        track_id = st.number_input("Nhập Mã đơn hàng (ID):", min_value=1, step=1, key="track_id")
        if st.button("Xem trạng thái", key="btn_track"):
            conn = get_connection()
            res = pd.read_sql_query("SELECT * FROM orders WHERE id = ?", conn, params=(track_id,))
            conn.close()
            if not res.empty:
                o = res.iloc[0]
                st.info(f"**Đơn #{o['id']}** | Bàn: {o['table_num']} | Trạng thái: **{o['status']}**")
            else:
                st.warning("Không tìm thấy mã đơn hàng này.")

    conn = get_connection()
    menu_df = pd.read_sql_query("SELECT * FROM menu WHERE is_available = 1", conn)
    conn.close()

    col_menu, col_cart = st.columns([2.15, 1.15], gap="large")
    
    with col_menu:
        st.markdown("### 📋 Thực đơn")
        categories = ["Tất cả"] + list(menu_df["category"].dropna().unique())
        # Dùng selectbox để tương thích mọi phiên bản Streamlit và tốt cho mobile
        selected_cat = st.selectbox("Danh mục đồ uống:", categories, label_visibility="collapsed") 
        
        search_q = st.text_input("🔍 Tìm tên món...", placeholder="Ví dụ: cà phê, trà đào...")
        filtered_df = menu_df if selected_cat == "Tất cả" else menu_df[menu_df["category"] == selected_cat]
        if search_q.strip():
            filtered_df = filtered_df[filtered_df["name"].str.contains(search_q.strip(), case=False, na=False)]
        
        if filtered_df.empty:
            st.info("Không tìm thấy món phù hợp.")
        else:
            cols = st.columns(3 if st.session_state.get("is_mobile", False) == False else 2) # Tối ưu số cột
            for idx, (_, row) in enumerate(filtered_df.iterrows()):
                with cols[idx % len(cols)]:
                    with st.container(border=True):
                        img_src = row["image_path"]
                        if img_src and (str(img_src).startswith("http") or os.path.exists(str(img_src))):
                            st.image(img_src, use_container_width=True)
                        else:
                            st.image("https://via.placeholder.com/400x260?text=Drink", use_container_width=True)
                        
                        st.markdown(f"<span class='item-cat'>{row['category'] or 'Đồ uống'}</span>", unsafe_allow_html=True)
                        st.markdown(f"**{row['name']}**")
                        st.markdown(f"<div class='item-price'>{row['price']:,.0f} đ</div>", unsafe_allow_html=True)
                        
                        item_id = str(row['id'])
                        current_qty = st.session_state.cart.get(item_id, {}).get("qty", 0)
                        btn_label = f"➕ Thêm ({current_qty})" if current_qty > 0 else "➕ Thêm vào đơn"
                        
                        if st.button(btn_label, key=f"add_{row['id']}", type="secondary", use_container_width=True):
                            if item_id in st.session_state.cart:
                                st.session_state.cart[item_id]["qty"] += 1
                            else:
                                st.session_state.cart[item_id] = {"name": row["name"], "price": float(row["price"]), "qty": 1}
                            st.toast(f"Đã thêm {row['name']}")
                            st.rerun()

    with col_cart:
        with st.container(border=True):
            st.markdown(f"### 🛒 Giỏ hàng · {selected_table}")
            if not st.session_state.cart:
                st.info("Chưa có món nào. Bấm **➕ Thêm vào đơn** để bắt đầu.")
            else:
                subtotal = 0
                items_to_remove = []
                for item_id, item in st.session_state.cart.items():
                    c1, c2, c3, c4 = st.columns([2.4, 1.3, 1.5, 0.7])
                    c1.markdown(f"**{item['name']}**\n<span style='color:#6b7280;font-size:0.82rem;'>{item['price']:,.0f}đ</span>", unsafe_allow_html=True)
                    c2.write(f"**x{item['qty']}**")
                    line_total = item['price'] * item['qty']
                    subtotal += line_total
                    c3.write(f"**{line_total:,.0f}đ**")
                    if c4.button("✕", key=f"del_{item_id}"): items_to_remove.append(item_id)
                
                for k in items_to_remove:
                    del st.session_state.cart[k]
                    st.rerun()
                
                st.divider()
                promo_input = st.text_input("🎟️ Mã khuyến mãi", placeholder="VD: GIAM10").strip().upper()
                discount_amount = 0
                if promo_input:
                    conn = get_connection()
                    promo_res = pd.read_sql_query("SELECT * FROM promos WHERE code = ?", conn, params=(promo_input,))
                    conn.close()
                    if not promo_res.empty:
                        pct = promo_res.iloc[0]["discount_percent"]
                        discount_amount = subtotal * (pct / 100.0)
                        st.success(f"Áp dụng mã **{promo_input}** (-{pct:.0f}%): -{discount_amount:,.0f} đ")
                    else: st.warning("Mã không hợp lệ.")
                
                final_total = max(0, subtotal - discount_amount)
                m1, m2 = st.columns(2)
                m1.metric("Tạm tính", f"{subtotal:,.0f} đ")
                m2.metric("Giảm giá", f"-{discount_amount:,.0f} đ")
                st.markdown(f"### 💰 Tổng thanh toán: :red[{final_total:,.0f} đ]")
                
                order_note = st.text_input("📝 Ghi chú cho quầy", placeholder="Ít đá, ít ngọt...")
                payment_method = st.radio("💳 Thanh toán:", ["Tiền mặt", "Chuyển khoản QR"], horizontal=True)
                
                if payment_method == "Chuyển khoản QR":
                    qr_url = f"https://img.vietqr.io/image/MB-0123456789-compact.png?amount={int(final_total)}&addInfo=Thanh%20toan%20{selected_table.replace(' ', '%20')}"
                    st.image(qr_url, caption="Quét mã VietQR", width=220)
                
                if st.button("🚀 GỬI ĐƠN GỌI MÓN", type="primary", use_container_width=True):
                    conn = get_connection()
                    c = conn.cursor()
                    c.execute('''INSERT INTO orders (table_num, items_json, subtotal, discount, total, payment_method, note, status, created_at)
                                 VALUES (?, ?, ?, ?, ?, ?, ?, 'Mới', ?)''',
                              (selected_table, json.dumps(list(st.session_state.cart.values()), ensure_ascii=False),
                               subtotal, discount_amount, final_total, payment_method, order_note,
                               datetime.now().strftime("%d/%m/%Y %H:%M:%S")))
                    conn.commit()
                    new_id = c.lastrowid
                    conn.close()
                    
                    st.session_state.cart = {}
                    st.success(f"✅ Đã gửi đơn **#{new_id}** cho **{selected_table}**! Quầy đang tiếp nhận.")
                    st.balloons()

# ==============================================================================
# PHẦN 2: GIAO DIỆN CHỦ QUÁN (ADMIN)
# ==============================================================================
elif role == "🔐 Chủ Quán (Admin)":
    if not st.session_state.is_admin:
        st.markdown("""
        <div class="brand-banner">
            <div><h1>🔐 ĐĂNG NHẬP CHỦ QUÁN</h1><p>Quản lý đơn hàng, thực đơn & doanh thu</p></div>
        </div>""", unsafe_allow_html=True)
        with st.container(border=True):
            pwd = st.text_input("Mật khẩu quản trị:", type="password", placeholder="Nhập mật khẩu...")
            if st.button("Đăng nhập hệ thống", type="primary", use_container_width=True):
                if pwd == ADMIN_PASS:
                    st.session_state.is_admin = True
                    st.rerun()
                else: st.error("Mật khẩu không đúng.")
        st.stop()

    col_h1, col_h2 = st.columns([5, 1])
    with col_h1:
        st.markdown("""
        <div class="brand-banner">
            <div><h1>🛎️ BẢNG ĐIỀU HÀNH CHỦ QUÁN</h1><p>Theo dõi real-time, phân tích doanh thu & quản lý vận hành</p></div>
        </div>""", unsafe_allow_html=True)
    with col_h2:
        if st.button("Đăng xuất", use_container_width=True):
            st.session_state.is_admin = False
            st.rerun()

    tab_dash, tab_orders, tab_menu, tab_promo = st.tabs([
        "📊 Dashboard", "🔔 Đơn Hàng", "🍹 Thực Đơn", "🎟️ Khuyến Mãi"
    ])

    # --- TAB DASHBOARD (TÍNH NĂNG MỚI) ---
    with tab_dash:
        conn = get_connection()
        df_orders = pd.read_sql_query("SELECT * FROM orders WHERE status != 'Hủy'", conn)
        conn.close()
        
        today_str = datetime.now().strftime("%d/%m/%Y")
        df_today = df_orders[df_orders["created_at"].str.contains(today_str)]
        
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("💰 Doanh thu hôm nay", f"{df_today['total'].sum():,.0f} đ")
        m2.metric("📊 Tổng đơn hôm nay", len(df_today))
        m3.metric("📈 Tổng doanh thu", f"{df_orders['total'].sum():,.0f} đ")
        m4.metric("🔴 Đơn cần xử lý", len(df_orders[df_orders["status"] == "Mới"]))

        st.divider()
        if not df_orders.empty:
            c_chart1, c_chart2 = st.columns(2)
            with c_chart1:
                st.subheader("📅 Doanh thu 7 ngày gần nhất")
                # Xử lý dữ liệu ngày tháng để vẽ biểu đồ
                df_orders['date'] = pd.to_datetime(df_orders['created_at'], format='%d/%m/%Y %H:%M:%S', errors='coerce').dt.date
                rev_by_day = df_orders.groupby('date')['total'].sum().tail(7)
                st.bar_chart(rev_by_day, color="#5c3317")
            
            with c_chart2:
                st.subheader("🏆 Top 5 món bán chạy")
                all_items = []
                for items_json in df_orders['items_json']:
                    all_items.extend(json.loads(items_json))
                df_items = pd.DataFrame(all_items)
                if not df_items.empty:
                    top_items = df_items.groupby('name')['qty'].sum().nlargest(5)
                    st.bar_chart(top_items, color="#b91c1c")

    # --- TAB ĐƠN HÀNG ---
    with tab_orders:
        @st.fragment(run_every="5s")
        def live_order_monitor():
            conn = get_connection()
            orders_df = pd.read_sql_query("SELECT * FROM orders ORDER BY id DESC", conn)
            conn.close()
            
            current_count = len(orders_df)
            if st.session_state.last_order_count is not None and current_count > st.session_state.last_order_count:
                play_notification_sound()
                st.toast("🔔 CÓ ĐƠN HÀNG MỚI!", icon="🚨")
            st.session_state.last_order_count = current_count

            k1, k2, k3 = st.columns(3)
            k1.metric("Đơn mới", len(orders_df[orders_df["status"] == "Mới"]))
            k2.metric("Đang pha chế", len(orders_df[orders_df["status"] == "Đang pha chế"]))
            k3.metric("Hoàn thành", len(orders_df[orders_df["status"] == "Hoàn thành"]))

            if orders_df.empty:
                st.info("Chưa có đơn hàng nào.")
                return

            for _, order in orders_df.iterrows():
                status_icon = {"Mới": "🔴", "Đang pha chế": "🟡", "Hoàn thành": "🟢", "Hủy": "⚫"}.get(order["status"], "⚪")
                with st.expander(f"{status_icon} Đơn #{order['id']} · {order['table_num']} · {order['total']:,.0f} đ · {order['created_at']}", expanded=(order["status"] == "Mới")):
                    items = json.loads(order["items_json"])
                    c1, c2 = st.columns([2, 1.2])
                    with c1:
                        st.markdown("**Danh sách món:**")
                        for it in items: st.write(f"• **{it['name']}** × {it['qty']} — *{it['price']*it['qty']:,.0f} đ*")
                        if order["note"]: st.warning(f"📝 Ghi chú: {order['note']}")
                    with c2:
                        st.write(f"**Thanh toán:** {order['payment_method']}")
                        st.markdown(f"**Tổng:** :red[{order['total']:,.0f} đ]")
                        
                        new_status = st.selectbox("Cập nhật:", ["Mới", "Đang pha chế", "Hoàn thành", "Hủy"],
                                                  index=["Mới", "Đang pha chế", "Hoàn thành", "Hủy"].index(order["status"]),
                                                  key=f"st_{order['id']}")
                        if new_status != order["status"]:
                            conn = get_connection()
                            conn.cursor().execute("UPDATE orders SET status = ? WHERE id = ?", (new_status, order["id"]))
                            conn.commit(); conn.close()
                            st.rerun()
                        
                        if st.button("🖨️ In hóa đơn", key=f"print_{order['id']}", use_container_width=True):
                            st.toast("Đang mở giao diện in...")
        live_order_monitor()

    # --- TAB THỰC ĐƠN ---
    with tab_menu:
        col_add, col_imp = st.columns(2, gap="large")
        with col_add:
            with st.container(border=True):
                st.subheader("➕ Thêm món mới")
                with st.form("add_item_form", clear_on_submit=True):
                    m_name = st.text_input("Tên đồ uống *")
                    m_cat = st.selectbox("Danh mục", ["Cà phê", "Trà trái cây", "Trà sữa", "Đá xay & Latte", "Nước ép", "Khác"])
                    m_price = st.number_input("Giá bán (VNĐ) *", min_value=0, step=1000, value=30000)
                    m_img_file = st.file_uploader("Tải ảnh lên", type=["jpg", "jpeg", "png"])
                    m_img_url = st.text_input("Hoặc nhập Link ảnh (URL)")
                    if st.form_submit_button("Lưu món mới", type="primary", use_container_width=True):
                        if m_name.strip():
                            img_path = save_uploaded_image(m_img_file) if m_img_file else m_img_url.strip()
                            conn = get_connection()
                            conn.cursor().execute("INSERT INTO menu (name, category, price, image_path) VALUES (?, ?, ?, ?)",
                                                  (m_name.strip(), m_cat, m_price, img_path))
                            conn.commit(); conn.close()
                            st.success(f"Đã thêm **{m_name}**."); st.rerun()
                        else: st.error("Vui lòng nhập tên món.")
        
        with col_imp:
            with st.container(border=True):
                st.subheader("📥 Import từ Excel")
                st.download_button("📄 Tải file Excel mẫu", data=generate_sample_excel(),
                                   file_name="Mau_Import_Menu.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                   use_container_width=True)
                excel_file = st.file_uploader("Chọn file Excel:", type=["xlsx"])
                if excel_file and st.button("🚀 Import", type="primary", use_container_width=True):
                    try:
                        df_up = normalize_excel_df(pd.read_excel(excel_file))
                        conn = get_connection(); c = conn.cursor(); count = 0
                        for _, r in df_up.iterrows():
                            if pd.notna(r.get("Ten_Mon")) and pd.notna(r.get("Gia_Tien")):
                                c.execute("INSERT INTO menu (name, category, price, image_path) VALUES (?, ?, ?, ?)",
                                          (str(r["Ten_Mon"]).strip(), str(r.get("Danh_Muc", "Khác")).strip(),
                                           float(r["Gia_Tien"]), str(r.get("Link_Hinh_Anh", "")).strip()))
                                count += 1
                        conn.commit(); conn.close()
                        st.success(f"Đã import **{count}** món."); st.rerun()
                    except Exception as e: st.error(f"Lỗi: {e}")

        st.divider()
        st.subheader("📋 Danh sách thực đơn")
        conn = get_connection()
        all_menu = pd.read_sql_query("SELECT id, name, category, price, is_available FROM menu ORDER BY id DESC", conn)
        conn.close()
        st.dataframe(all_menu, use_container_width=True, hide_index=True)
        
        c_edit1, c_edit2, c_edit3 = st.columns([1.2, 1.5, 1.3])
        with c_edit1: target_id = st.number_input("ID món:", min_value=1, step=1)
        with c_edit2:
            new_price = st.number_input("Giá mới:", min_value=0, step=1000, value=35000)
            if st.button("💾 Cập nhật giá", use_container_width=True):
                conn = get_connection(); conn.cursor().execute("UPDATE menu SET price = ? WHERE id = ?", (new_price, target_id))
                conn.commit(); conn.close(); st.success("Đã cập nhật."); st.rerun()
        with c_edit3:
            st.write(""); st.write("")
            if st.button("🗑️ Xóa món", use_container_width=True):
                conn = get_connection(); conn.cursor().execute("DELETE FROM menu WHERE id = ?", (target_id,))
                conn.commit(); conn.close(); st.success("Đã xóa."); st.rerun()

    # --- TAB KHUYẾN MÃI ---
    with tab_promo:
        with st.container(border=True):
            st.subheader("🎟️ Tạo mã khuyến mãi")
            c_p1, c_p2, c_p3 = st.columns(3)
            p_code = c_p1.text_input("Mã").strip().upper()
            p_pct = c_p2.number_input("Giảm (%)", min_value=1, max_value=100, value=10)
            p_desc = c_p3.text_input("Mô tả")
            if st.button("Lưu mã", type="primary"):
                if p_code:
                    conn = get_connection()
                    conn.cursor().execute("INSERT OR REPLACE INTO promos VALUES (?, ?, ?)", (p_code, p_pct, p_desc))
                    conn.commit(); conn.close()
                    st.success(f"Đã lưu mã **{p_code}**."); st.rerun()
        
        conn = get_connection()
        st.dataframe(pd.read_sql_query("SELECT * FROM promos", conn), use_container_width=True, hide_index=True)
        conn.close()
