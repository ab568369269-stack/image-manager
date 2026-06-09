"""
运营图片管理系统 - 云端版
部署到Streamlit Cloud，无需本地安装
"""

import streamlit as st
import sqlite3
import os
import hashlib
import numpy as np
from PIL import Image
from datetime import datetime
import json
import io
from sklearn.metrics.pairwise import cosine_similarity
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

# ============ 配置 ============
DB_PATH = "image_database.db"
IMAGE_DIR = "uploaded_images"
os.makedirs(IMAGE_DIR, exist_ok=True)

# 默认账号
DEFAULT_USERS = {
    "admin": {"password": "admin123", "role": "admin", "name": "管理员"},
    "operator": {"password": "op123", "role": "operator", "name": "运营人员"}
}

# ============ 数据库操作 ============
def init_db():
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute('''
        CREATE TABLE IF NOT EXISTS products (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            category TEXT NOT NULL,
            tags TEXT,
            image_path TEXT NOT NULL,
            image_hash TEXT,
            color_features TEXT,
            shape_features TEXT,
            created_at TEXT,
            usage_count INTEGER DEFAULT 0,
            notes TEXT,
            created_by TEXT,
            status TEXT DEFAULT 'active'
        )
    ''')
    c.execute('''
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT UNIQUE NOT NULL,
            password TEXT NOT NULL,
            role TEXT NOT NULL,
            name TEXT,
            created_at TEXT,
            last_login TEXT,
            status TEXT DEFAULT 'active'
        )
    ''')
    conn.commit()

    for username, info in DEFAULT_USERS.items():
        c.execute('SELECT id FROM users WHERE username = ?', (username,))
        if not c.fetchone():
            c.execute('''
                INSERT INTO users (username, password, role, name, created_at)
                VALUES (?, ?, ?, ?, ?)
            ''', (username, info["password"], info["role"], info["name"],
                  datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
    conn.commit()
    conn.close()

def verify_user(username, password):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute('SELECT username, role, name FROM users WHERE username = ? AND password = ? AND status = ?',
              (username, password, 'active'))
    row = c.fetchone()
    if row:
        c.execute('UPDATE users SET last_login = ? WHERE username = ?',
                  (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), username))
        conn.commit()
    conn.close()
    return row

def get_all_users():
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute('SELECT id, username, role, name, created_at, last_login, status FROM users')
    rows = c.fetchall()
    conn.close()
    return rows

def add_user(username, password, role, name):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    try:
        c.execute('''
            INSERT INTO users (username, password, role, name, created_at)
            VALUES (?, ?, ?, ?, ?)
        ''', (username, password, role, name, datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
        conn.commit()
        conn.close()
        return True
    except sqlite3.IntegrityError:
        conn.close()
        return False

def delete_user(user_id):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute('DELETE FROM users WHERE id = ?', (user_id,))
    conn.commit()
    conn.close()

def add_product(name, category, tags, image_path, created_by, notes=""):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    color_feat, shape_feat = extract_image_features(image_path)
    img_hash = compute_image_hash(image_path)
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    c.execute('''
        INSERT INTO products (name, category, tags, image_path, image_hash, color_features, shape_features, created_at, notes, created_by)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    ''', (name, category, tags, image_path, img_hash,
          json.dumps(color_feat.tolist()),
          json.dumps(shape_feat.tolist()),
          now, notes, created_by))
    conn.commit()
    product_id = c.lastrowid
    conn.close()
    return product_id

def get_all_products():
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute('SELECT * FROM products WHERE status = ? ORDER BY created_at DESC', ('active',))
    rows = c.fetchall()
    conn.close()
    return rows

def get_products_by_category(category):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute('SELECT * FROM products WHERE category = ? AND status = ? ORDER BY created_at DESC', (category, 'active'))
    rows = c.fetchall()
    conn.close()
    return rows

def search_by_name(keyword):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute('''
        SELECT * FROM products
        WHERE (name LIKE ? OR tags LIKE ? OR category LIKE ?) AND status = ?
        ORDER BY created_at DESC
    ''', (f'%{keyword}%', f'%{keyword}%', f'%{keyword}%', 'active'))
    rows = c.fetchall()
    conn.close()
    return rows

def get_all_categories():
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute('SELECT DISTINCT category FROM products WHERE status = ?', ('active',))
    rows = c.fetchall()
    conn.close()
    return [r[0] for r in rows]

def increment_usage(product_id):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute('UPDATE products SET usage_count = usage_count + 1 WHERE id = ?', (product_id,))
    conn.commit()
    conn.close()

def delete_product(product_id):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute('UPDATE products SET status = ? WHERE id = ?', ('deleted', product_id))
    conn.commit()
    conn.close()

def get_statistics():
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute('SELECT COUNT(*) FROM products WHERE status = ?', ('active',))
    total = c.fetchone()[0]
    c.execute('SELECT COUNT(DISTINCT category) FROM products WHERE status = ?', ('active',))
    cats = c.fetchone()[0]
    c.execute('SELECT SUM(usage_count) FROM products WHERE status = ?', ('active',))
    usage = c.fetchone()[0] or 0
    conn.close()
    return {"total": total, "categories": cats, "usage": usage}

def get_usage_report():
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute('''
        SELECT name, category, tags, usage_count, created_at, created_by, notes
        FROM products WHERE status = ? ORDER BY usage_count DESC
    ''', ('active',))
    rows = c.fetchall()
    conn.close()
    return rows

# ============ 图片特征提取 ============
def extract_image_features(image_path, size=(64, 64)):
    try:
        img = Image.open(image_path).convert('RGB')
        img = img.resize(size)
        arr = np.array(img)
        color_feat = np.zeros(48)
        for i in range(3):
            hist, _ = np.histogram(arr[:,:,i].flatten(), bins=16, range=(0, 256))
            color_feat[i*16:(i+1)*16] = hist / (hist.sum() + 1e-8)
        gray = np.mean(arr, axis=2)
        shape_feat = np.array([
            gray.mean(), gray.std(),
            np.percentile(gray, 25), np.percentile(gray, 50), np.percentile(gray, 75),
        ])
        return color_feat, shape_feat
    except Exception:
        return np.zeros(48), np.zeros(5)

def compute_image_hash(image_path):
    try:
        img = Image.open(image_path).convert('L').resize((16, 16))
        arr = np.array(img)
        mean_val = arr.mean()
        return ''.join(['1' if p >= mean_val else '0' for p in arr.flatten()])
    except:
        return ""

def hamming_distance(hash1, hash2):
    if len(hash1) != len(hash2):
        return 999
    return sum(c1 != c2 for c1, c2 in zip(hash1, hash2))

def search_similar_images(uploaded_image_path, top_k=12):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute('SELECT id, name, category, image_path, image_hash, color_features, shape_features FROM products WHERE status = ?', ('active',))
    rows = c.fetchall()
    conn.close()
    if not rows:
        return []
    q_color, q_shape = extract_image_features(uploaded_image_path)
    q_hash = compute_image_hash(uploaded_image_path)
    results = []
    for row in rows:
        pid, name, category, img_path, img_hash, color_json, shape_json = row
        db_color = np.array(json.loads(color_json))
        db_shape = np.array(json.loads(shape_json))
        color_sim = cosine_similarity([q_color], [db_color])[0][0]
        shape_sim = 1 - abs(q_shape - db_shape).mean() / 255.0
        hash_sim = 1 - hamming_distance(q_hash, img_hash) / 256.0
        score = color_sim * 0.5 + shape_sim * 0.2 + hash_sim * 0.3
        results.append((score, pid, name, category, img_path))
    results.sort(reverse=True, key=lambda x: x[0])
    return results[:top_k]

# ============ Excel 导入导出 ============
def export_to_excel():
    products = get_all_products()
    if not products:
        return None
    wb = Workbook()
    ws = wb.active
    ws.title = "产品图片库"
    headers = ["ID", "产品名称", "分类", "标签", "使用次数", "创建时间", "创建人", "备注"]
    ws.append(headers)
    for row in products:
        pid, name, category, tags, img_path, _, _, created_at, _, usage_count, notes, created_by, _ = row[:13]
        ws.append([pid, name, category, tags or "", usage_count, created_at, created_by or "", notes or ""])
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF")
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")
    for col in ws.columns:
        max_len = max(len(str(cell.value or "")) for cell in col)
        ws.column_dimensions[col[0].column_letter].width = min(max(max_len + 2, 8), 40)
    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer

def export_usage_report():
    rows = get_usage_report()
    if not rows:
        return None
    wb = Workbook()
    ws = wb.active
    ws.title = "复用统计报表"
    headers = ["产品名称", "分类", "标签", "使用次数", "创建时间", "创建人", "备注"]
    ws.append(headers)
    for row in rows:
        name, category, tags, usage_count, created_at, created_by, notes = row
        ws.append([name, category, tags or "", usage_count, created_at, created_by or "", notes or ""])
    header_fill = PatternFill(start_color="70AD47", end_color="70AD47", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF")
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")
    for col in ws.columns:
        max_len = max(len(str(cell.value or "")) for cell in col)
        ws.column_dimensions[col[0].column_letter].width = min(max(max_len + 2, 8), 40)
    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer

def import_from_excel(file_buffer, created_by):
    try:
        df = pd.read_excel(file_buffer)
        required_cols = ["产品名称", "分类"]
        for col in required_cols:
            if col not in df.columns:
                return False, f"Excel缺少必填列：{col}"
        success_count = 0
        for _, row in df.iterrows():
            name = str(row.get("产品名称", "")).strip()
            category = str(row.get("分类", "")).strip()
            if not name or not category:
                continue
            tags = str(row.get("标签", "")).strip()
            notes = str(row.get("备注", "")).strip()
            placeholder_img = os.path.join(IMAGE_DIR, f"placeholder_{datetime.now().strftime('%Y%m%d%H%M%S')}_{success_count}.png")
            if not os.path.exists(placeholder_img):
                img = Image.new('RGB', (200, 200), color=(200, 200, 200))
                img.save(placeholder_img)
            add_product(name, category, tags, placeholder_img, created_by, notes)
            success_count += 1
        return True, f"成功导入 {success_count} 条产品数据"
    except Exception as e:
        return False, f"导入失败：{str(e)}"

def create_import_template():
    wb = Workbook()
    ws = wb.active
    ws.title = "导入模板"
    headers = ["产品名称", "分类", "标签", "备注"]
    ws.append(headers)
    ws.append(["示例产品-夏季连衣裙", "女装/连衣裙", "红色,夏季,棉质", "这是示例数据"])
    ws.append(["示例产品-男士T恤", "男装/T恤", "白色,纯棉", ""])
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF")
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
    for col in ws.columns:
        max_len = max(len(str(cell.value or "")) for cell in col)
        ws.column_dimensions[col[0].column_letter].width = min(max(max_len + 2, 8), 40)
    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer

# ============ Streamlit UI ============
def login_page():
    st.set_page_config(page_title="运营图片管理系统 - 登录", page_icon="🖼️", layout="centered")
    col1, col2, col3 = st.columns([1, 2, 1])
    with col2:
        st.markdown("## 🖼️ 运营图片管理系统")
        st.markdown("#### Pro 版")
        st.markdown("---")
        username = st.text_input("用户名", placeholder="请输入用户名")
        password = st.text_input("密码", type="password", placeholder="请输入密码")
        if st.button("登录", type="primary", use_container_width=True):
            user = verify_user(username, password)
            if user:
                st.session_state["user"] = {"username": user[0], "role": user[1], "name": user[2]}
                st.rerun()
            else:
                st.error("用户名或密码错误")
        st.markdown("---")
        st.markdown("**默认账号：**")
        st.markdown("- 管理员：`admin` / `admin123`")
        st.markdown("- 运营人员：`operator` / `op123`")

def main_app():
    st.set_page_config(page_title="运营图片管理系统 Pro", page_icon="🖼️", layout="wide", initial_sidebar_state="expanded")
    user = st.session_state["user"]
    is_admin = user["role"] == "admin"

    st.markdown("""
    <style>
    .main-header { font-size: 2.2rem; font-weight: bold; color: #1f77b4; margin-bottom: 1rem; }
    .card { background-color: #f8f9fa; border-radius: 10px; padding: 15px; margin-bottom: 15px; border: 1px solid #dee2e6; }
    .product-name { font-size: 1.1rem; font-weight: bold; color: #333; }
    .product-category { color: #666; font-size: 0.9rem; }
    .similarity-score { color: #28a745; font-weight: bold; font-size: 1.1rem; }
    </style>
    """, unsafe_allow_html=True)

    with st.sidebar:
        st.markdown(f"## 🖼️ 图片管理系统")
        role_text = '管理员' if is_admin else '运营人员'
        st.markdown(f"**当前用户：** {user['name']} ({role_text})")
        st.markdown("---")
        menu_items = ["📤 上传图片", "📁 批量导入", "🔍 以图搜图", "📝 名称搜索", "📂 分类浏览", "📋 全部图片", "📊 数据报表"]
        if is_admin:
            menu_items.append("👥 用户管理")
        page = st.radio("功能菜单", menu_items)
        st.markdown("---")
        if st.button("🚪 退出登录", use_container_width=True):
            del st.session_state["user"]
            st.rerun()
        st.markdown("### 📊 统计信息")
        stats = get_statistics()
        st.metric("总图片数", stats["total"])
        st.metric("分类数", stats["categories"])
        st.metric("总复用次数", stats["usage"])

    # ========== 上传图片 ==========
    if page == "📤 上传图片":
        st.markdown('<div class="main-header">📤 上传产品图片</div>', unsafe_allow_html=True)
        col1, col2 = st.columns([1, 1])
        with col1:
            st.markdown("### 填写产品信息")
            product_name = st.text_input("产品名称 *", placeholder="例如：夏季连衣裙-红色")
            product_category = st.text_input("产品分类 *", placeholder="例如：女装/连衣裙")
            product_tags = st.text_input("标签（用逗号分隔）", placeholder="例如：红色,夏季,棉质")
            product_notes = st.text_area("备注", placeholder="其他说明信息...")
            uploaded_file = st.file_uploader("选择图片 *", type=['png', 'jpg', 'jpeg', 'webp'])
            if st.button("🚀 上传并保存", type="primary"):
                if not product_name or not product_category or not uploaded_file:
                    st.error("请填写必填项（产品名称、分类、图片）")
                else:
                    file_ext = uploaded_file.name.split('.')[-1]
                    safe_name = hashlib.md5(product_name.encode()).hexdigest()[:8]
                    filename = f"{safe_name}_{datetime.now().strftime('%Y%m%d%H%M%S')}.{file_ext}"
                    filepath = os.path.join(IMAGE_DIR, filename)
                    with open(filepath, "wb") as f:
                        f.write(uploaded_file.getbuffer())
                    tags = product_tags if product_tags else ""
                    notes = product_notes if product_notes else ""
                    pid = add_product(product_name, product_category, tags, filepath, user["username"], notes)
                    st.success(f"✅ 产品「{product_name}」上传成功！ID: {pid}")
        with col2:
            if uploaded_file:
                st.markdown("### 图片预览")
                st.image(uploaded_file, use_container_width=True)

    # ========== 批量导入 ==========
    elif page == "📁 批量导入":
        st.markdown('<div class="main-header">📁 批量导入</div>', unsafe_allow_html=True)
        st.info("下载模板，填写产品信息后上传，系统会自动创建产品记录。")
        col_a, col_b = st.columns([1, 1])
        with col_a:
            template_buffer = create_import_template()
            st.download_button(label="📥 下载Excel模板", data=template_buffer,
                file_name="产品导入模板.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        with col_b:
            excel_file = st.file_uploader("上传Excel文件", type=['xlsx', 'xls'])
            if excel_file:
                if st.button("开始导入Excel", type="primary"):
                    with st.spinner("正在导入..."):
                        success, msg = import_from_excel(excel_file, user["username"])
                        if success:
                            st.success(f"✅ {msg}")
                        else:
                            st.error(msg)

    # ========== 以图搜图 ==========
    elif page == "🔍 以图搜图":
        st.markdown('<div class="main-header">🔍 以图搜图</div>', unsafe_allow_html=True)
        st.info("上传一张产品图片，系统会自动找到相似的产品图片。")
        search_file = st.file_uploader("上传要搜索的图片", type=['png', 'jpg', 'jpeg', 'webp'])
        if search_file:
            col1, col2 = st.columns([1, 2])
            with col1:
                st.markdown("### 查询图片")
                st.image(search_file, use_container_width=True)
            with col2:
                st.markdown("### 搜索结果")
                temp_path = os.path.join(IMAGE_DIR, f"temp_search_{datetime.now().strftime('%Y%m%d%H%M%S')}.png")
                with open(temp_path, "wb") as f:
                    f.write(search_file.getbuffer())
                results = search_similar_images(temp_path, top_k=12)
                if not results:
                    st.warning("数据库中没有图片，请先上传一些产品图片。")
                else:
                    cols = st.columns(3)
                    for idx, (score, pid, name, category, img_path) in enumerate(results):
                        with cols[idx % 3]:
                            st.markdown(f'<div class="card">', unsafe_allow_html=True)
                            if os.path.exists(img_path):
                                st.image(img_path, use_container_width=True)
                            st.markdown(f'<div class="product-name">{name}</div>', unsafe_allow_html=True)
                            st.markdown(f'<div class="product-category">分类：{category}</div>', unsafe_allow_html=True)
                            st.markdown(f'<div class="similarity-score">相似度：{score*100:.1f}%</div>', unsafe_allow_html=True)
                            if st.button(f"✅ 复用此图", key=f"use_{pid}"):
                                increment_usage(pid)
                                st.success(f"已记录复用：{name}")
                            st.markdown('</div>', unsafe_allow_html=True)
                if os.path.exists(temp_path):
                    os.remove(temp_path)

    # ========== 名称搜索 ==========
    elif page == "📝 名称搜索":
        st.markdown('<div class="main-header">📝 按名称/标签搜索</div>', unsafe_allow_html=True)
        keyword = st.text_input("输入关键词", placeholder="输入产品名称或标签进行搜索...")
        if keyword:
            results = search_by_name(keyword)
            st.markdown(f"找到 **{len(results)}** 个结果")
            if results:
                cols = st.columns(4)
                for idx, row in enumerate(results):
                    pid, name, category, tags, img_path, _, _, created_at, _, usage_count, notes, created_by, _ = row[:13]
                    with cols[idx % 4]:
                        st.markdown(f'<div class="card">', unsafe_allow_html=True)
                        if os.path.exists(img_path):
                            st.image(img_path, use_container_width=True)
                        st.markdown(f'<div class="product-name">{name}</div>', unsafe_allow_html=True)
                        st.markdown(f'<div class="product-category">分类：{category}</div>', unsafe_allow_html=True)
                        if tags:
                            st.markdown(f'<div class="product-category">标签：{tags}</div>', unsafe_allow_html=True)
                        st.markdown(f'<div class="product-category">使用次数：{usage_count}</div>', unsafe_allow_html=True)
                        c1, c2 = st.columns(2)
                        with c1:
                            if st.button(f"复用", key=f"n_use_{pid}"):
                                increment_usage(pid)
                                st.success("已记录")
                        with c2:
                            if is_admin and st.button(f"删除", key=f"n_del_{pid}"):
                                delete_product(pid)
                                st.warning("已删除")
                                st.rerun()
                        st.markdown('</div>', unsafe_allow_html=True)
            else:
                st.info("未找到匹配的产品")

    # ========== 分类浏览 ==========
    elif page == "📂 分类浏览":
        st.markdown('<div class="main-header">📂 按分类浏览</div>', unsafe_allow_html=True)
        categories = get_all_categories()
        if not categories:
            st.info("暂无分类，请先上传图片")
        else:
            selected_category = st.selectbox("选择分类", categories)
            if selected_category:
                results = get_products_by_category(selected_category)
                st.markdown(f"分类「**{selected_category}**」共有 **{len(results)}** 个产品")
                cols = st.columns(4)
                for idx, row in enumerate(results):
                    pid, name, category, tags, img_path, _, _, created_at, _, usage_count, notes, created_by, _ = row[:13]
                    with cols[idx % 4]:
                        st.markdown(f'<div class="card">', unsafe_allow_html=True)
                        if os.path.exists(img_path):
                            st.image(img_path, use_container_width=True)
                        st.markdown(f'<div class="product-name">{name}</div>', unsafe_allow_html=True)
                        if tags:
                            st.markdown(f'<div class="product-category">标签：{tags}</div>', unsafe_allow_html=True)
                        st.markdown(f'<div class="product-category">使用次数：{usage_count}</div>', unsafe_allow_html=True)
                        c1, c2 = st.columns(2)
                        with c1:
                            if st.button(f"复用", key=f"c_use_{pid}"):
                                increment_usage(pid)
                                st.success("已记录")
                        with c2:
                            if is_admin and st.button(f"删除", key=f"c_del_{pid}"):
                                delete_product(pid)
                                st.warning("已删除")
                                st.rerun()
                        st.markdown('</div>', unsafe_allow_html=True)

    # ========== 全部图片 ==========
    elif page == "📋 全部图片":
        st.markdown('<div class="main-header">📋 全部图片库</div>', unsafe_allow_html=True)
        results = get_all_products()
        st.markdown(f"共有 **{len(results)}** 个产品")
        if results:
            cols = st.columns(4)
            for idx, row in enumerate(results):
                pid, name, category, tags, img_path, _, _, created_at, _, usage_count, notes, created_by, _ = row[:13]
                with cols[idx % 4]:
                    st.markdown(f'<div class="card">', unsafe_allow_html=True)
                    if os.path.exists(img_path):
                        st.image(img_path, use_container_width=True)
                    st.markdown(f'<div class="product-name">{name}</div>', unsafe_allow_html=True)
                    st.markdown(f'<div class="product-category">分类：{category}</div>', unsafe_allow_html=True)
                    if tags:
                        st.markdown(f'<div class="product-category">标签：{tags}</div>', unsafe_allow_html=True)
                    st.markdown(f'<div class="product-category">使用次数：{usage_count} | 上传：{created_at[:10]}</div>', unsafe_allow_html=True)
                    c1, c2 = st.columns(2)
                    with c1:
                        if st.button(f"复用", key=f"a_use_{pid}"):
                            increment_usage(pid)
                            st.success("已记录")
                    with c2:
                        if is_admin and st.button(f"删除", key=f"a_del_{pid}"):
                            delete_product(pid)
                            st.warning("已删除")
                            st.rerun()
                    st.markdown('</div>', unsafe_allow_html=True)
        else:
            st.info("图片库为空，请前往「上传图片」或「批量导入」添加产品")

    # ========== 数据报表 ==========
    elif page == "📊 数据报表":
        st.markdown('<div class="main-header">📊 数据报表</div>', unsafe_allow_html=True)
        col1, col2 = st.columns(2)
        with col1:
            st.markdown("### 导出产品库")
            excel_buffer = export_to_excel()
            if excel_buffer:
                st.download_button(label="📥 下载产品库Excel", data=excel_buffer,
                    file_name=f"产品图片库_{datetime.now().strftime('%Y%m%d')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            else:
                st.info("暂无数据可导出")
        with col2:
            st.markdown("### 导出复用报表")
            report_buffer = export_usage_report()
            if report_buffer:
                st.download_button(label="📥 下载复用统计报表", data=report_buffer,
                    file_name=f"复用统计报表_{datetime.now().strftime('%Y%m%d')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            else:
                st.info("暂无数据可导出")
        st.markdown("---")
        st.markdown("### 📈 复用统计概览")
        report_data = get_usage_report()
        if report_data:
            df = pd.DataFrame(report_data, columns=["产品名称", "分类", "标签", "使用次数", "创建时间", "创建人", "备注"])
            st.dataframe(df, use_container_width=True)
        else:
            st.info("暂无数据")

    # ========== 用户管理 ==========
    elif page == "👥 用户管理" and is_admin:
        st.markdown('<div class="main-header">👥 用户管理</div>', unsafe_allow_html=True)
        col1, col2 = st.columns([1, 2])
        with col1:
            st.markdown("### 添加新用户")
            new_username = st.text_input("用户名")
            new_password = st.text_input("密码", type="password")
            new_name = st.text_input("显示名称")
            new_role = st.selectbox("角色", ["operator", "admin"])
            if st.button("➕ 添加用户", type="primary"):
                if new_username and new_password:
                    if add_user(new_username, new_password, new_role, new_name):
                        st.success(f"✅ 用户 {new_username} 添加成功")
                        st.rerun()
                    else:
                        st.error("用户名已存在")
                else:
                    st.error("请填写用户名和密码")
        with col2:
            st.markdown("### 用户列表")
            users = get_all_users()
            if users:
                for u in users:
                    uid, uname, urole, uname_disp, ucreated, ulast, ustatus = u
                    with st.container():
                        col_a, col_b, col_c, col_d = st.columns([2, 2, 2, 1])
                        with col_a:
                            st.text(f"{uname_disp or uname}")
                        with col_b:
                            st.text(f"{'管理员' if urole == 'admin' else '运营人员'}")
                        with col_c:
                            st.text(f"{'正常' if ustatus == 'active' else '停用'}")
                        with col_d:
                            if uname != "admin" and st.button("删除", key=f"del_user_{uid}"):
                                delete_user(uid)
                                st.warning(f"用户 {uname} 已删除")
                                st.rerun()
                        st.markdown("---")
            else:
                st.info("暂无用户")

def main():
    init_db()
    if "user" not in st.session_state:
        login_page()
    else:
        main_app()

if __name__ == "__main__":
    main()
