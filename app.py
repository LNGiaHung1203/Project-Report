import streamlit as st
import pandas as pd
import plotly.express as px
import os
from datetime import date, timedelta, datetime

st.set_page_config(page_title="Báo cáo Dự án", page_icon="📊", layout="wide")

import plotly.io as pio
pio.templates.default = "plotly_white"

CACHE_DIR = "weekly_cache"
DONE_PATTERN = 'hoàn thành|done|xong|hủy|huỷ|hủ|cancel|đã đóng|đóng'

# ── Snapshot helpers ──────────────────────────────────────────────────────────
def get_week_bounds(d):
    s = d - timedelta(days=d.weekday())
    return s, s + timedelta(days=6)

def get_week_key(d):
    return (d - timedelta(days=d.weekday())).strftime("%Y-W%W")

def save_weekly_snapshot(dataframe, week_key):
    os.makedirs(CACHE_DIR, exist_ok=True)
    path = os.path.join(CACHE_DIR, f"{week_key}.pkl")
    dataframe.to_pickle(path)
    return path

def load_weekly_snapshot(week_key):
    path = os.path.join(CACHE_DIR, f"{week_key}.pkl")
    return pd.read_pickle(path) if os.path.exists(path) else None

def list_weekly_snapshots():
    if not os.path.exists(CACHE_DIR):
        return []
    return sorted([f[:-4] for f in os.listdir(CACHE_DIR) if f.endswith('.pkl')], reverse=True)

def delete_weekly_snapshot(week_key):
    path = os.path.join(CACHE_DIR, f"{week_key}.pkl")
    if os.path.exists(path):
        os.remove(path)
        return True
    return False

# ── Data loading ──────────────────────────────────────────────────────────────
@st.cache_data
def load_data(file_path):
    df = pd.read_excel(file_path)
    if 'Tên hiển thị' in df.columns and 'Nhiệm vụ' in df.columns:
        df = df.dropna(subset=['Tên hiển thị', 'Nhiệm vụ'], how='all').reset_index(drop=True)
    proj_cols = ['Công ty', 'Cơ hội', 'Giai đoạn', 'Khách hàng', 'Ngày bắt đầu', 'Ngày kết thúc',
                 'Trưởng dự án', 'Tàu', 'Tên hiển thị', 'Được tạo vào']
    existing = [c for c in proj_cols if c in df.columns]
    if existing:
        df[existing] = df[existing].ffill()
    if 'Nhiệm vụ' in df.columns:
        df['Nhiệm vụ Gốc'] = df['Nhiệm vụ'].str.replace(r'\s*\(\d+\)$', '', regex=True)
        df['Là Sub-task'] = df['Nhiệm vụ'].str.contains(r'\s*\(\d+\)$', regex=True, na=False)
    date_cols = ['Ngày bắt đầu', 'Ngày kết thúc', 'Được tạo vào', 'Nhiệm vụ/Được tạo vào',
                 'Nhiệm vụ/Cập nhật giai đoạn lần cuối', 'Nhiệm vụ/Giai đoạn/Sửa lần cuối vào',
                 'Nhiệm vụ/Giai đoạn/Cập nhật lần cuối vào', 'Nhiệm vụ/Giai đoạn/Được tạo vào']
    for c in date_cols:
        if c in df.columns:
            df[c] = pd.to_datetime(df[c], errors='coerce')
    if 'Nhiệm vụ/Được tạo vào' in df.columns and 'Nhiệm vụ/Cập nhật giai đoạn lần cuối' in df.columns:
        df['Thời gian chuyển đổi (Giờ)'] = (
            df['Nhiệm vụ/Cập nhật giai đoạn lần cuối'] - df['Nhiệm vụ/Được tạo vào']
        ).dt.total_seconds() / 3600
        df['Thời gian chuyển đổi (Ngày)'] = df['Thời gian chuyển đổi (Giờ)'] / 24
    return df

@st.cache_data
def load_acceptance(file_path):
    """Load file Biên bản nghiệm thu dự án."""
    acc = pd.read_excel(file_path)
    acc.columns = acc.columns.str.strip()
    for dc in ['Ngày hoàn thành', 'Ngày tạo']:
        if dc in acc.columns:
            acc[dc] = pd.to_datetime(acc[dc], errors='coerce')
    if 'Dự án' in acc.columns:
        acc['Dự án'] = acc['Dự án'].astype(str).str.strip()
    return acc

@st.cache_data
def load_done_day_map(file_path):
    m = pd.read_csv(file_path, encoding='utf-8-sig')
    m.columns = m.columns.str.strip()
    m = m.dropna(subset=['JOB'])
    m = m[~m['JOB'].str.strip().isin(['None', 'Chưa xác nhận', ''])]
    m['JOB'] = m['JOB'].str.strip()
    m['Done day'] = m['Done day'].replace(['', 'None'], pd.NA)
    m['Ngày HT thực tế'] = pd.to_datetime(m['Done day'], dayfirst=True, errors='coerce')
    m = m.dropna(subset=['Ngày HT thực tế']).copy()
    return m.groupby('JOB').agg({'Ngày HT thực tế': 'max'}).reset_index()

# ── Format helpers ─────────────────────────────────────────────────────────────
def fmt_dur(days):
    if pd.isna(days): return ""
    d, rem = int(days), days - int(days)
    h = int(rem * 24)
    m = int(((rem * 24) - h) * 60)
    parts = []
    if d: parts.append(f"{d}N")
    if h: parts.append(f"{h}G")
    if m or not parts: parts.append(f"{m}P")
    return " ".join(parts)

def fmt_dt(dt):
    if pd.isna(dt) or isinstance(dt, str): return dt
    return dt.strftime('%d/%m/%Y %H:%M')

# ── Sidebar ───────────────────────────────────────────────────────────────────
st.sidebar.header("📁 Dữ liệu")
uploaded_file     = st.sidebar.file_uploader("File Excel dự án (.xlsx)", type=["xlsx"])
st.sidebar.markdown("---")
uploaded_map_file = st.sidebar.file_uploader("File map Done Day (.csv)", type=["csv"])
st.sidebar.markdown("---")
uploaded_acc_file = st.sidebar.file_uploader("Biên bản nghiệm thu (.xlsx)", type=["xlsx"], key="acc_upload")

if uploaded_file is None:
    st.title("📊 Báo cáo Dự án")
    st.info("Vui lòng tải lên file Excel dữ liệu dự án ở thanh bên trái để bắt đầu.")
    st.stop()

try:
    df = load_data(uploaded_file)

    df_filled = df.copy()
    for col, val in [('Công ty', 'Chưa xác định'), ('Trưởng dự án', 'Chưa phân công'), ('Khách hàng', 'Không có')]:
        if col in df_filled.columns:
            df_filled[col] = df_filled[col].fillna(val)

    # ── Sidebar filters ───────────────────────────────────────────────────────
    st.sidebar.markdown("---")
    st.sidebar.header("🔍 Bộ lọc")
    filtered_df = df_filled.copy()

    if 'Được tạo vào' in filtered_df.columns:
        vd = filtered_df['Được tạo vào'].dropna()
        if not vd.empty:
            st.sidebar.markdown("**Lớp 1 — Ngày tạo Dự án**")
            rng = st.sidebar.date_input("Khoảng ngày tạo dự án", [vd.min().date(), vd.max().date()],
                                        min_value=vd.min().date(), max_value=vd.max().date(), key="pf")
            if len(rng) == 2:
                filtered_df = filtered_df[
                    (filtered_df['Được tạo vào'].dt.date >= rng[0]) &
                    (filtered_df['Được tạo vào'].dt.date <= rng[1])
                ]

    if 'Nhiệm vụ/Được tạo vào' in filtered_df.columns:
        vt = filtered_df['Nhiệm vụ/Được tạo vào'].dropna()
        if not vt.empty:
            st.sidebar.markdown("**Lớp 2 — Ngày tạo Nhiệm vụ** *(tùy chọn)*")
            if st.sidebar.checkbox("Bật lọc theo nhiệm vụ", value=False):
                trng = st.sidebar.date_input("Khoảng ngày tạo nhiệm vụ", [vt.min().date(), vt.max().date()],
                                             min_value=vt.min().date(), max_value=vt.max().date(), key="tf")
                if len(trng) == 2:
                    filtered_df = filtered_df[
                        filtered_df['Nhiệm vụ/Được tạo vào'].isna() |
                        ((filtered_df['Nhiệm vụ/Được tạo vào'].dt.date >= trng[0]) &
                         (filtered_df['Nhiệm vụ/Được tạo vào'].dt.date <= trng[1]))
                    ]

    # ── Pre-compute proj_stats ────────────────────────────────────────────────
    proj_stats = pd.DataFrame()
    if 'Giai đoạn' in filtered_df.columns and 'Nhiệm vụ/Giai đoạn/Tên' in filtered_df.columns:
        filtered_df['is_proj_done'] = filtered_df['Giai đoạn'].str.contains(DONE_PATTERN, case=False, na=False)
        filtered_df['is_task_done'] = filtered_df['Nhiệm vụ/Giai đoạn/Tên'].str.contains(DONE_PATTERN, case=False, na=False)
        tdf = filtered_df.dropna(subset=['Nhiệm vụ']).copy()
        tdf['Chi nhánh'] = tdf['Tên hiển thị'].str.extract(r'-([A-Za-z]+)-\d{2,4}\b').fillna('N/A').iloc[:, 0].str.upper()
        if not tdf.empty:
            af = {'is_proj_done': ('is_proj_done', 'first'), 'total_tasks': ('is_task_done', 'count'), 'done_tasks': ('is_task_done', 'sum')}
            for c, label in [('Trưởng dự án', 'Trưởng dự án'), ('Khách hàng', 'Khách hàng'), ('Giai đoạn', 'Giai đoạn Dự án'), ('Chi nhánh', 'Chi nhánh')]:
                if c in tdf.columns: af[label] = (c, 'first')
            proj_stats = tdf.groupby('Tên hiển thị').agg(**af).reset_index()

    # ══════════════════════════════════════════════════════════════════════════
    # MAIN LAYOUT
    # ══════════════════════════════════════════════════════════════════════════
    st.title("📊 Báo cáo Dự án")
    tab_overview, tab_weekly, tab_compare, tab_accept = st.tabs([
        "📊 Tổng Quan", "📅 Xem theo Tuần", "🔄 So sánh Tuần", "📄 Biên bản NT"
    ])

    # ══════════════════════════════════════════════════════════════════════════
    # TAB 1 — TỔNG QUAN
    # ══════════════════════════════════════════════════════════════════════════
    with tab_overview:

        # ── KPI block ─────────────────────────────────────────────────────────
        total_proj  = filtered_df['Tên hiển thị'].nunique() if 'Tên hiển thị' in filtered_df.columns else 0
        done_proj   = (filtered_df[filtered_df['Giai đoạn'].str.contains(DONE_PATTERN, case=False, na=False)]['Tên hiển thị'].nunique()
                       if 'Giai đoạn' in filtered_df.columns else 0)
        inprog_proj = total_proj - done_proj
        total_cust  = filtered_df['Khách hàng'].nunique() if 'Khách hàng' in filtered_df.columns else 0
        total_tasks = (filtered_df[~filtered_df['Là Sub-task']]['Nhiệm vụ'].nunique()
                       if 'Là Sub-task' in filtered_df.columns else 0)
        done_tasks  = (filtered_df[filtered_df['Nhiệm vụ/Giai đoạn/Tên'].str.contains(DONE_PATTERN, case=False, na=False)]['Nhiệm vụ'].nunique()
                       if 'Nhiệm vụ/Giai đoạn/Tên' in filtered_df.columns else 0)
        subtasks    = (filtered_df[filtered_df['Là Sub-task']]['Nhiệm vụ'].nunique()
                       if 'Là Sub-task' in filtered_df.columns else 0)
        avg_lt = ""
        if 'Thời gian chuyển đổi (Ngày)' in filtered_df.columns:
            v = filtered_df['Thời gian chuyển đổi (Ngày)'].dropna()
            if not v.empty: avg_lt = fmt_dur(v.mean())

        done_pct = f"{round(done_proj / total_proj * 100)}%" if total_proj else "—"

        with st.container(border=True):
            st.markdown("##### 🏆 Chỉ số tổng quan")
            k1, k2, k3, k4, k5, k6, k7 = st.columns(7)
            k1.metric("Tổng Dự án",          total_proj)
            k2.metric("Hoàn thành",           done_proj,   delta=done_pct)
            k3.metric("Đang thực hiện",       inprog_proj)
            k4.metric("Khách hàng",           total_cust)
            k5.metric("Nhiệm vụ chính",       total_tasks)
            k6.metric("NV Hoàn thành",        done_tasks)
            k7.metric("Lead-time TB",         avg_lt if avg_lt else "—")

        st.write("")

        # ── Charts row ────────────────────────────────────────────────────────
        ch1, ch2, ch3 = st.columns(3)

        with ch1:
            if 'Giai đoạn' in filtered_df.columns:
                pdist = (filtered_df[~filtered_df['Là Sub-task']]
                         .drop_duplicates('Tên hiển thị')
                         .dropna(subset=['Giai đoạn']))
                if not pdist.empty:
                    sc = pdist['Giai đoạn'].value_counts().reset_index()
                    sc.columns = ['Giai đoạn', 'Số lượng']
                    fig = px.bar(sc.sort_values('Số lượng'), x='Số lượng', y='Giai đoạn',
                                 orientation='h', title="Dự án theo Giai đoạn",
                                 text='Số lượng', color='Số lượng', color_continuous_scale='Blues')
                    fig.update_layout(showlegend=False, coloraxis_showscale=False,
                                      yaxis_title=None, margin=dict(l=0, r=0, t=40, b=0))
                    st.plotly_chart(fig, use_container_width=True)

        with ch2:
            if 'Nhiệm vụ/Được tạo vào' in filtered_df.columns:
                cdf = filtered_df.dropna(subset=['Nhiệm vụ/Được tạo vào']).copy()
                if not cdf.empty:
                    cdf['Tháng'] = cdf['Nhiệm vụ/Được tạo vào'].dt.to_period('M').astype(str)
                    ct = cdf.groupby('Tháng').size().reset_index(name='Số lượng')
                    fig = px.line(ct, x='Tháng', y='Số lượng', markers=True,
                                  title="Tạo mới Nhiệm vụ / Tháng", text='Số lượng')
                    fig.update_traces(textposition="top center")
                    fig.update_layout(margin=dict(l=0, r=0, t=40, b=0))
                    st.plotly_chart(fig, use_container_width=True)

        with ch3:
            upd_col = 'Nhiệm vụ/Cập nhật giai đoạn lần cuối'
            stg_col = 'Nhiệm vụ/Giai đoạn/Tên'
            if upd_col in filtered_df.columns:
                udf = filtered_df.dropna(subset=[upd_col]).copy()
                if stg_col in udf.columns:
                    udf = udf[udf[stg_col].str.contains(DONE_PATTERN, case=False, na=False)]
                if not udf.empty:
                    udf['Ngày'] = udf[upd_col].dt.date
                    ut = udf.groupby('Ngày').size().reset_index(name='Số lượng')
                    fig = px.bar(ut, x='Ngày', y='Số lượng', title="NV Hoàn thành / Ngày",
                                 text='Số lượng', color_discrete_sequence=['#4CAF50'])
                    fig.update_traces(textposition="outside")
                    fig.update_layout(margin=dict(l=0, r=0, t=40, b=0))
                    st.plotly_chart(fig, use_container_width=True)
                else:
                    st.info("Chưa có nhiệm vụ hoàn thành.")

        st.divider()

        # ── Sub-tabs ──────────────────────────────────────────────────────────
        s1, s2, s3, s4, s5 = st.tabs([
            "🏢 Chi nhánh", "📋 Đối chiếu Kế toán",
            "⏱️ Lead Time", "👤 Người cập nhật", "🗃️ Dữ liệu thô"
        ])

        # — Chi nhánh ————————————————————————————————————————————————————————
        with s1:
            if proj_stats.empty:
                st.info("Không có dữ liệu chi nhánh.")
            else:
                branches = sorted(proj_stats['Chi nhánh'].unique())
                # Tổng hợp nhanh toàn cục
                total_err = sum(
                    proj_stats[(proj_stats['Chi nhánh'] == b) &
                                ((proj_stats['is_proj_done'] == False) & (proj_stats['total_tasks'] > 0) & (proj_stats['done_tasks'] == proj_stats['total_tasks']) |
                                 (proj_stats['is_proj_done'] == True) & (proj_stats['done_tasks'] < proj_stats['total_tasks']))].shape[0]
                    for b in branches
                )
                if total_err:
                    st.error(f"⚠️ Tổng {total_err} vấn đề quy trình cần xử lý trên tất cả chi nhánh.")
                else:
                    st.success("✅ Tất cả chi nhánh tuân thủ quy trình tốt!")

                st.write("")
                for branch in branches:
                    b_stats = proj_stats[proj_stats['Chi nhánh'] == branch]
                    ok_df   = b_stats[(b_stats['is_proj_done']) & (b_stats['total_tasks'] > 0) & (b_stats['done_tasks'] == b_stats['total_tasks'])]
                    fgt_df  = b_stats[(~b_stats['is_proj_done']) & (b_stats['total_tasks'] > 0) & (b_stats['done_tasks'] == b_stats['total_tasks'])]
                    bad_df  = b_stats[(b_stats['is_proj_done']) & (b_stats['done_tasks'] < b_stats['total_tasks'])]
                    err_cnt = len(fgt_df) + len(bad_df)

                    with st.expander(f"{'🔴' if err_cnt else '🟢'} {branch}  —  {err_cnt} lỗi", expanded=err_cnt > 0):
                        m1, m2, m3 = st.columns(3)
                        m1.metric("✅ Xong & đủ Task", len(ok_df))
                        m2.metric("⚠️ Quên đóng DA",   len(fgt_df))
                        m3.metric("❌ Đóng ẩu",         len(bad_df))

                        rename = {'Tên hiển thị': 'Dự án', 'total_tasks': 'Tổng Task', 'done_tasks': 'Xong'}
                        show_c = ['Tên hiển thị', 'Trưởng dự án', 'Khách hàng', 'total_tasks', 'done_tasks']

                        if not fgt_df.empty:
                            st.warning("Dự án chưa đóng:")
                            st.dataframe(fgt_df[[c for c in show_c if c in fgt_df.columns]].rename(columns=rename), use_container_width=True)
                        if not bad_df.empty:
                            st.error("Dự án đóng ẩu (còn task chưa xong):")
                            st.dataframe(bad_df[[c for c in show_c if c in bad_df.columns]].rename(columns=rename), use_container_width=True)
                        if err_cnt == 0:
                            st.success("Chi nhánh này tuân thủ quy trình rất tốt!")

        # — Kế toán ——————————————————————————————————————————————————————————
        with s2:
            if uploaded_map_file is None:
                st.info("📌 Tải lên file **map Done Day.csv** ở thanh bên trái để kích hoạt đối chiếu.")
            else:
                try:
                    map_done = load_done_day_map(uploaded_map_file)
                    if 'Tên hiển thị' in filtered_df.columns and 'Giai đoạn' in filtered_df.columns:
                        odoo = filtered_df.drop_duplicates('Tên hiển thị')[['Tên hiển thị', 'Giai đoạn', 'Trưởng dự án', 'Khách hàng']].copy()
                        odoo['Odoo_Done'] = odoo['Giai đoạn'].str.contains(DONE_PATTERN, case=False, na=False)
                        merged = odoo.merge(map_done, left_on='Tên hiển thị', right_on='JOB', how='inner')
                        mm = merged[~merged['Odoo_Done']].copy()
                        mm['Ngày HT thực tế'] = mm['Ngày HT thực tế'].dt.strftime('%d/%m/%Y')
                        mm['Chi nhánh'] = mm['Tên hiển thị'].str.extract(r'-([A-Za-z]+)-\d{2,4}\b').fillna('N/A').iloc[:, 0].str.upper()

                        with st.container(border=True):
                            a1, a2, a3, a4 = st.columns(4)
                            a1.metric("JOB trong file KT",   map_done.shape[0])
                            a2.metric("Khớp với Odoo",       merged.shape[0])
                            a3.metric("Đã đóng đúng",        merged[merged['Odoo_Done']].shape[0])
                            a4.metric("⚠️ Chưa đóng",        mm.shape[0],
                                      delta=f"-{mm.shape[0]}" if mm.shape[0] else "0", delta_color="inverse")

                        if mm.empty:
                            st.success("✅ Tất cả dự án trong file kế toán đã đóng đúng trên Odoo!")
                        else:
                            st.warning(f"⚠️ {mm.shape[0]} dự án kế toán xong nhưng chưa đóng trên Odoo:")
                            for br in sorted(mm['Chi nhánh'].unique()):
                                bm = mm[mm['Chi nhánh'] == br]
                                with st.expander(f"📍 {br} — {len(bm)} dự án", expanded=True):
                                    st.dataframe(bm[['Tên hiển thị', 'Giai đoạn', 'Trưởng dự án', 'Khách hàng', 'Ngày HT thực tế']]
                                                 .rename(columns={'Tên hiển thị': 'Mã Dự án', 'Giai đoạn': 'Giai đoạn hiện tại', 'Ngày HT thực tế': 'Ngày HT (KT)'})
                                                 .reset_index(drop=True), use_container_width=True)

                        unmatched = map_done[~map_done['JOB'].isin(odoo['Tên hiển thị'])]
                        if not unmatched.empty:
                            with st.expander(f"❓ {len(unmatched)} JOB không tìm thấy trên Odoo", expanded=False):
                                ud = unmatched.copy()
                                ud['Ngày HT thực tế'] = ud['Ngày HT thực tế'].dt.strftime('%d/%m/%Y')
                                ud.columns = ['Mã JOB (KT)', 'Ngày HT (KT)']
                                st.dataframe(ud.reset_index(drop=True), use_container_width=True)
                except Exception as e:
                    st.error(f"Lỗi đọc file kế toán: {e}")

        # — Lead Time ————————————————————————————————————————————————————————
        with s3:
            if 'Thời gian chuyển đổi (Ngày)' not in filtered_df.columns:
                st.info("Không có dữ liệu lead time.")
            else:
                gc = ['Tên hiển thị'] + (['Giai đoạn'] if 'Giai đoạn' in filtered_df.columns else [])
                af2 = {'Nhiệm vụ': 'count', 'Thời gian chuyển đổi (Ngày)': 'mean'}
                if stg_col in filtered_df.columns:
                    af2[stg_col] = lambda x: x.mode().iloc[0] if not x.mode().empty else "—"
                pg = filtered_df.groupby(gc).agg(af2).reset_index()
                pg.rename(columns={'Tên hiển thị': 'Dự án', 'Nhiệm vụ': 'Tổng NV',
                                   'Thời gian chuyển đổi (Ngày)': 'Lead-time TB (Ngày)',
                                   stg_col: 'Giai đoạn NV chính'}, inplace=True)
                pg['Lead-time TB (Ngày)'] = pg['Lead-time TB (Ngày)'].round(2)
                pg['Định dạng'] = pg['Lead-time TB (Ngày)'].apply(fmt_dur)
                pg = pg.sort_values('Lead-time TB (Ngày)', ascending=False)

                lt_left, lt_right = st.columns([3, 2])
                with lt_left:
                    st.markdown("**Bảng tổng hợp Lead-time theo Dự án**")
                    st.dataframe(pg, use_container_width=True, height=320)
                with lt_right:
                    top10 = pg.head(10)
                    fig_lt = px.bar(top10.sort_values('Lead-time TB (Ngày)'),
                                    x='Lead-time TB (Ngày)', y='Dự án', orientation='h',
                                    title="Top 10 Dự án chậm nhất", text='Định dạng',
                                    color='Lead-time TB (Ngày)', color_continuous_scale='Reds')
                    fig_lt.update_layout(coloraxis_showscale=False, yaxis_title=None,
                                         margin=dict(l=0, r=0, t=40, b=0))
                    st.plotly_chart(fig_lt, use_container_width=True)

                st.markdown("**Xem chi tiết từng Dự án**")
                proj_list = ["— Chọn dự án —"] + list(pg['Dự án'].unique())
                sel = st.selectbox("", proj_list, label_visibility="collapsed")
                if sel != proj_list[0]:
                    ddf = filtered_df[filtered_df['Tên hiển thị'] == sel].copy()
                    cols_show = ['Nhiệm vụ', 'Nhiệm vụ Gốc', 'Là Sub-task',
                                 'Thời gian chuyển đổi (Ngày)', stg_col,
                                 'Nhiệm vụ/Được tạo vào', upd_col]
                    ac = [c for c in cols_show if c in ddf.columns]
                    if 'Thời gian chuyển đổi (Ngày)' in ddf.columns:
                        ddf = ddf.sort_values('Thời gian chuyển đổi (Ngày)', ascending=False)
                    ddf_disp = ddf[ac].copy()
                    if 'Thời gian chuyển đổi (Ngày)' in ddf_disp.columns:
                        ddf_disp.insert(ddf_disp.columns.get_loc('Thời gian chuyển đổi (Ngày)') + 1,
                                        'Lead-time', ddf_disp['Thời gian chuyển đổi (Ngày)'].apply(fmt_dur))
                        ddf_disp['Thời gian chuyển đổi (Ngày)'] = ddf_disp['Thời gian chuyển đổi (Ngày)'].round(2)
                    for dc in ['Nhiệm vụ/Được tạo vào', upd_col]:
                        if dc in ddf_disp.columns:
                            ddf_disp[dc] = ddf_disp[dc].apply(fmt_dt)
                    st.dataframe(ddf_disp, use_container_width=True, height=380)

        # — Người cập nhật ———————————————————————————————————————————————————
        with s4:
            lu_cols = [c for c in filtered_df.columns if 'Last Updated by' in c]
            if not lu_cols:
                st.info("Không tìm thấy cột 'Last Updated by' trong dữ liệu.")
            else:
                for i in range(0, len(lu_cols), 2):
                    row = st.columns(2)
                    for j in range(2):
                        if i + j < len(lu_cols):
                            cn = lu_cols[i + j]
                            with row[j]:
                                dc = (filtered_df[~filtered_df['Là Sub-task']][cn]
                                      .dropna().value_counts().reset_index())
                                dc.columns = [cn, 'Số lượng']
                                fig = px.bar(dc.sort_values('Số lượng'), x='Số lượng', y=cn,
                                             orientation='h', title=f"Cập nhật: {cn}",
                                             text='Số lượng', color='Số lượng', color_continuous_scale='GnBu')
                                fig.update_layout(coloraxis_showscale=False, yaxis_title=None,
                                                  margin=dict(l=0, r=0, t=40, b=0))
                                st.plotly_chart(fig, use_container_width=True)

        # — Dữ liệu thô ——————————————————————————————————————————————————————
        with s5:
            disp_cols = filtered_df.columns.tolist()
            for c in reversed(['Nhiệm vụ', stg_col, 'Thời gian chuyển đổi (Ngày)', upd_col]):
                if c in disp_cols:
                    disp_cols.insert(0, disp_cols.pop(disp_cols.index(c)))
            raw = filtered_df[disp_cols].copy()
            for dc in ['Ngày bắt đầu', 'Ngày kết thúc', 'Nhiệm vụ/Được tạo vào', upd_col,
                       'Nhiệm vụ/Giai đoạn/Sửa lần cuối vào', 'Nhiệm vụ/Giai đoạn/Cập nhật lần cuối vào']:
                if dc in raw.columns:
                    raw[dc] = raw[dc].apply(fmt_dt)
            if 'Thời gian chuyển đổi (Ngày)' in raw.columns:
                raw.insert(raw.columns.get_loc('Thời gian chuyển đổi (Ngày)') + 1,
                           'Lead-time', raw['Thời gian chuyển đổi (Ngày)'].apply(fmt_dur))
                raw['Thời gian chuyển đổi (Ngày)'] = raw['Thời gian chuyển đổi (Ngày)'].round(2)
                raw.drop(columns=['Thời gian chuyển đổi (Giờ)'], errors='ignore', inplace=True)
            st.dataframe(raw, use_container_width=True, height=500)

    # ══════════════════════════════════════════════════════════════════════════
    # TAB 2 — XEM THEO TUẦN
    # ══════════════════════════════════════════════════════════════════════════
    with tab_weekly:

        # ── Controls ──────────────────────────────────────────────────────────
        with st.container(border=True):
            ctl1, ctl2 = st.columns([2, 3])
            with ctl1:
                st.markdown("#### 📅 Chọn tuần")
                sel_date = st.date_input("Chọn ngày bất kỳ trong tuần:", value=date.today(), key="wdp",
                                         label_visibility="collapsed")
                ws, we = get_week_bounds(sel_date)
                wk = get_week_key(sel_date)
                st.markdown(f"**{wk}** &nbsp;·&nbsp; {ws.strftime('%d/%m/%Y')} → {we.strftime('%d/%m/%Y')}")
            with ctl2:
                st.markdown("#### 💾 Snapshot")
                snaps = list_weekly_snapshots()
                is_saved = wk in snaps
                sc1, sc2 = st.columns(2)
                with sc1:
                    lbl = f"🔄 Cập nhật {wk}" if is_saved else f"💾 Lưu {wk}"
                    if st.button(lbl, type="primary", use_container_width=True):
                        try:
                            save_weekly_snapshot(df, wk)
                            st.success(f"Đã lưu `{wk}`")
                            st.rerun()
                        except Exception as e:
                            st.error(str(e))
                with sc2:
                    if is_saved:
                        st.success(f"✅ Snapshot `{wk}` đã tồn tại")
                    else:
                        st.caption("Chưa có snapshot tuần này.")

        # ── Weekly data ───────────────────────────────────────────────────────
        ws_ts = pd.Timestamp(ws)
        we_ts = pd.Timestamp(we) + pd.Timedelta(hours=23, minutes=59, seconds=59)

        proj_w = pd.DataFrame()
        if 'Được tạo vào' in df_filled.columns:
            proj_w = df_filled.drop_duplicates('Tên hiển thị').copy()
            proj_w = proj_w[(proj_w['Được tạo vào'] >= ws_ts) & (proj_w['Được tạo vào'] <= we_ts)]

        task_new_w = pd.DataFrame()
        if 'Nhiệm vụ/Được tạo vào' in df_filled.columns:
            task_new_w = df_filled.dropna(subset=['Nhiệm vụ', 'Nhiệm vụ/Được tạo vào']).copy()
            if 'Là Sub-task' in task_new_w.columns:
                task_new_w = task_new_w[~task_new_w['Là Sub-task']]
            task_new_w = task_new_w[(task_new_w['Nhiệm vụ/Được tạo vào'] >= ws_ts) & (task_new_w['Nhiệm vụ/Được tạo vào'] <= we_ts)]

        task_done_w = pd.DataFrame()
        if upd_col in df_filled.columns:
            task_done_w = df_filled.dropna(subset=['Nhiệm vụ', upd_col]).copy()
            if stg_col in task_done_w.columns:
                task_done_w = task_done_w[task_done_w[stg_col].str.contains(DONE_PATTERN, case=False, na=False)]
            task_done_w = task_done_w[(task_done_w[upd_col] >= ws_ts) & (task_done_w[upd_col] <= we_ts)]

        # ── KPI row ───────────────────────────────────────────────────────────
        with st.container(border=True):
            wk1, wk2, wk3, wk4 = st.columns(4)
            wk1.metric("📁 Dự án tạo mới",         len(proj_w))
            wk2.metric("📋 Nhiệm vụ tạo mới",       len(task_new_w))
            wk3.metric("✅ Nhiệm vụ hoàn thành",     len(task_done_w))
            wk4.metric("🗂️ Snapshots đã lưu",        len(snaps))

        st.write("")

        # ── Data sections: 2-column layout ───────────────────────────────────
        left_w, right_w = st.columns([1, 1])

        with left_w:
            with st.expander(f"📁 Dự án tạo mới ({len(proj_w)})", expanded=True):
                if proj_w.empty:
                    st.info("Không có dự án nào tạo mới tuần này.")
                else:
                    pc = [c for c in ['Tên hiển thị', 'Giai đoạn', 'Trưởng dự án', 'Khách hàng', 'Được tạo vào'] if c in proj_w.columns]
                    pd_disp = proj_w[pc].copy()
                    if 'Được tạo vào' in pd_disp.columns:
                        pd_disp['Được tạo vào'] = pd_disp['Được tạo vào'].apply(fmt_dt)
                    st.dataframe(pd_disp.reset_index(drop=True), use_container_width=True)

            with st.expander(f"📋 Nhiệm vụ tạo mới ({len(task_new_w)})", expanded=True):
                if task_new_w.empty:
                    st.info("Không có nhiệm vụ nào tạo mới tuần này.")
                else:
                    tc = [c for c in ['Nhiệm vụ', 'Tên hiển thị', stg_col, 'Nhiệm vụ/Được tạo vào', 'Trưởng dự án'] if c in task_new_w.columns]
                    td_disp = task_new_w[tc].copy()
                    if 'Nhiệm vụ/Được tạo vào' in td_disp.columns:
                        td_disp['Nhiệm vụ/Được tạo vào'] = td_disp['Nhiệm vụ/Được tạo vào'].apply(fmt_dt)
                    st.dataframe(td_disp.reset_index(drop=True), use_container_width=True)

        with right_w:
            with st.expander(f"✅ Nhiệm vụ hoàn thành ({len(task_done_w)})", expanded=True):
                if task_done_w.empty:
                    st.info("Không có nhiệm vụ hoàn thành tuần này.")
                else:
                    dc_cols = [c for c in ['Nhiệm vụ', 'Tên hiển thị', stg_col, upd_col, 'Trưởng dự án', 'Thời gian chuyển đổi (Ngày)'] if c in task_done_w.columns]
                    dd = task_done_w[dc_cols].copy()
                    if upd_col in dd.columns:
                        dd[upd_col] = dd[upd_col].apply(fmt_dt)
                    if 'Thời gian chuyển đổi (Ngày)' in dd.columns:
                        dd.insert(dd.columns.get_loc('Thời gian chuyển đổi (Ngày)') + 1,
                                  'Lead-time', dd['Thời gian chuyển đổi (Ngày)'].apply(fmt_dur))
                        dd['Thời gian chuyển đổi (Ngày)'] = dd['Thời gian chuyển đổi (Ngày)'].round(2)
                    st.dataframe(dd.reset_index(drop=True), use_container_width=True)

                    if upd_col in task_done_w.columns:
                        tdw2 = task_done_w.copy()
                        tdw2['Ngày'] = tdw2[upd_col].dt.date
                        daily = tdw2.groupby('Ngày').size().reset_index(name='Hoàn thành')
                        fig_dw = px.bar(daily, x='Ngày', y='Hoàn thành',
                                        title="Hoàn thành theo ngày trong tuần",
                                        text='Hoàn thành', color_discrete_sequence=['#2196F3'])
                        fig_dw.update_traces(textposition='outside')
                        fig_dw.update_layout(margin=dict(l=0, r=0, t=40, b=20))
                        st.plotly_chart(fig_dw, use_container_width=True)

        st.divider()

        # ── Snapshot manager ──────────────────────────────────────────────────
        with st.expander(f"🗂️ Quản lý Snapshots ({len(snaps)} snapshot)", expanded=False):
            if not snaps:
                st.info("Chưa có snapshot nào.")
            else:
                for sn in snaps:
                    sn_path = os.path.join(CACHE_DIR, f"{sn}.pkl")
                    sn_df   = load_weekly_snapshot(sn)
                    rows    = sn_df.shape[0] if sn_df is not None else 0
                    mtime   = datetime.fromtimestamp(os.path.getmtime(sn_path)).strftime('%d/%m/%Y %H:%M') if os.path.exists(sn_path) else "—"
                    c1, c2, c3, c4 = st.columns([3, 2, 2, 1])
                    c1.markdown(f"**{sn}**")
                    c2.caption(f"{rows:,} dòng")
                    c3.caption(f"Lưu: {mtime}")
                    with c4:
                        if st.button("🗑️", key=f"d_{sn}", help=f"Xóa {sn}"):
                            delete_weekly_snapshot(sn)
                            st.rerun()

    # ══════════════════════════════════════════════════════════════════════════
    # TAB 3 — SO SÁNH TUẦN
    # ══════════════════════════════════════════════════════════════════════════
    with tab_compare:

        avail = list_weekly_snapshots()

        if not avail:
            st.info("Chưa có snapshot nào. Vào tab **Xem theo Tuần** để lưu snapshot trước.")
        else:
            # ── Selector ──────────────────────────────────────────────────────────
            with st.container(border=True):
                st.markdown("#### Chọn hai tuần để so sánh")
                sa_col, arr_col, sb_col = st.columns([5, 1, 5])
                with sa_col:
                    snap_a = st.selectbox("📦 Tuần A — cơ sở (cũ hơn)", avail, key="ca")
                with arr_col:
                    st.markdown("<div style='text-align:center;font-size:2rem;margin-top:1.8rem'>→</div>", unsafe_allow_html=True)
                with sb_col:
                    b_opts = ["⚡ Dữ liệu hiện tại"] + avail
                    snap_b = st.selectbox("📦 Tuần B — so sánh (mới hơn)", b_opts, key="cb")
                do_compare = st.button("🔍 Thực hiện So sánh", type="primary", use_container_width=True)

            if do_compare:
                df_a = load_weekly_snapshot(snap_a)
                if df_a is None:
                    st.error(f"Không tải được snapshot `{snap_a}`.")
                else:
                    label_b = "Dữ liệu hiện tại" if snap_b == b_opts[0] else snap_b
                    df_b = df.copy() if snap_b == b_opts[0] else load_weekly_snapshot(snap_b)
                    if df_b is None:
                        st.error(f"Không tải được snapshot `{snap_b}`.")
                    else:
                        st.session_state['cmp'] = {'a': df_a, 'b': df_b, 'la': snap_a, 'lb': label_b}

            if 'cmp' not in st.session_state:
                st.info("Chọn hai tuần và bấm **Thực hiện So sánh** để bắt đầu.")
            else:
                cmp = st.session_state['cmp']
                df_a, df_b = cmp['a'], cmp['b']
                la, lb = cmp['la'], cmp['lb']

                st.markdown(f"**So sánh:** `{la}` → `{lb}`")
                st.divider()

                # ── KPI delta ─────────────────────────────────────────────────────
                def _cnt_proj(d): return d['Tên hiển thị'].nunique() if 'Tên hiển thị' in d.columns else 0
                def _cnt_tasks(d):
                    if 'Nhiệm vụ' not in d.columns: return 0
                    return (d[~d['Là Sub-task']]['Nhiệm vụ'].nunique() if 'Là Sub-task' in d.columns else d['Nhiệm vụ'].nunique())
                def _cnt_done_p(d):
                    if 'Giai đoạn' not in d.columns: return 0
                    return d[d['Giai đoạn'].str.contains(DONE_PATTERN, case=False, na=False)]['Tên hiển thị'].nunique()
                def _cnt_done_t(d):
                    if stg_col not in d.columns: return 0
                    return d[d[stg_col].str.contains(DONE_PATTERN, case=False, na=False)]['Nhiệm vụ'].nunique()

                na_p, nb_p = _cnt_proj(df_a), _cnt_proj(df_b)
                na_t, nb_t = _cnt_tasks(df_a), _cnt_tasks(df_b)
                na_dp, nb_dp = _cnt_done_p(df_a), _cnt_done_p(df_b)
                na_dt, nb_dt = _cnt_done_t(df_a), _cnt_done_t(df_b)

                with st.container(border=True):
                    st.markdown("##### 📊 KPI tổng hợp")
                    d1, d2, d3, d4 = st.columns(4)
                    d1.metric("Tổng Dự án",      nb_p,  delta=f"{nb_p - na_p:+d}")
                    d2.metric("DA Hoàn thành",   nb_dp, delta=f"{nb_dp - na_dp:+d}")
                    d3.metric("Tổng Nhiệm vụ",   nb_t,  delta=f"{nb_t - na_t:+d}")
                    d4.metric("NV Hoàn thành",   nb_dt, delta=f"{nb_dt - na_dt:+d}")

                st.write("")

                # ── Sub-tabs: Projects | Tasks ────────────────────────────────────
                cmp_p, cmp_t = st.tabs(["📁 Dự án", "📋 Nhiệm vụ"])

                with cmp_p:
                    if 'Tên hiển thị' not in df_a.columns or 'Tên hiển thị' not in df_b.columns:
                        st.info("Không có cột 'Tên hiển thị'.")
                    else:
                        pa = set(df_a['Tên hiển thị'].dropna().unique())
                        pb = set(df_b['Tên hiển thị'].dropna().unique())
                        new_p, rem_p, com_p = pb - pa, pa - pb, pa & pb

                        with st.container(border=True):
                            pp1, pp2, pp3 = st.columns(3)
                            pp1.metric("✨ Dự án mới",        len(new_p), delta=f"+{len(new_p)}" if new_p else "0")
                            pp2.metric("🗑️ Dự án không còn", len(rem_p))
                            pp3.metric("🔗 Dự án chung",      len(com_p))

                        show_c = ['Tên hiển thị', 'Giai đoạn', 'Trưởng dự án', 'Khách hàng', 'Được tạo vào']

                        if new_p:
                            with st.expander(f"✨ {len(new_p)} Dự án mới xuất hiện trong {lb}", expanded=True):
                                np_df = df_b[df_b['Tên hiển thị'].isin(new_p)].drop_duplicates('Tên hiển thị')
                                nd = np_df[[c for c in show_c if c in np_df.columns]].copy()
                                if 'Được tạo vào' in nd.columns: nd['Được tạo vào'] = nd['Được tạo vào'].apply(fmt_dt)
                                st.dataframe(nd.reset_index(drop=True), use_container_width=True)

                        if rem_p:
                            with st.expander(f"🗑️ {len(rem_p)} Dự án không còn trong {lb}", expanded=False):
                                rd = df_a[df_a['Tên hiển thị'].isin(rem_p)].drop_duplicates('Tên hiển thị')
                                st.dataframe(rd[[c for c in ['Tên hiển thị', 'Giai đoạn', 'Trưởng dự án', 'Khách hàng'] if c in rd.columns]].reset_index(drop=True), use_container_width=True)

                        if com_p and 'Giai đoạn' in df_a.columns and 'Giai đoạn' in df_b.columns:
                            sa_idx = df_a.drop_duplicates('Tên hiển thị')[['Tên hiển thị', 'Giai đoạn']].set_index('Tên hiển thị')
                            sb_idx = df_b.drop_duplicates('Tên hiển thị')[['Tên hiển thị', 'Giai đoạn']].set_index('Tên hiển thị')
                            chg = [{'Dự án': p, f'Giai đoạn ({la})': sa_idx.loc[p, 'Giai đoạn'] if p in sa_idx.index else None,
                                               f'Giai đoạn ({lb})': sb_idx.loc[p, 'Giai đoạn'] if p in sb_idx.index else None}
                                   for p in com_p
                                   if (sa_idx.loc[p, 'Giai đoạn'] if p in sa_idx.index else None) !=
                                      (sb_idx.loc[p, 'Giai đoạn'] if p in sb_idx.index else None)]

                            newly_closed = [c for c in chg if pd.notna(c.get(f'Giai đoạn ({lb})')) and
                                            pd.Series([c[f'Giai đoạn ({lb})']]).str.contains(DONE_PATTERN, case=False, na=False).iloc[0]]

                            with st.expander(f"🔀 {len(chg)} Dự án đổi giai đoạn (trong đó {len(newly_closed)} mới đóng)", expanded=bool(newly_closed)):
                                if chg:
                                    cdf2 = pd.DataFrame(chg)
                                    cdf2['Mới hoàn thành'] = cdf2[f'Giai đoạn ({lb})'].str.contains(DONE_PATTERN, case=False, na=False)
                                    st.dataframe(cdf2.reset_index(drop=True), use_container_width=True)
                                else:
                                    st.success("Không có dự án nào đổi giai đoạn.")

                with cmp_t:
                    if 'Nhiệm vụ' not in df_a.columns or 'Nhiệm vụ' not in df_b.columns:
                        st.info("Không có cột 'Nhiệm vụ'.")
                    else:
                        ta_set = set(df_a['Nhiệm vụ'].dropna().unique())
                        tb_set = set(df_b['Nhiệm vụ'].dropna().unique())
                        new_t, rem_t, com_t = tb_set - ta_set, ta_set - tb_set, ta_set & tb_set

                        with st.container(border=True):
                            tp1, tp2, tp3 = st.columns(3)
                            tp1.metric("✨ Nhiệm vụ mới",        len(new_t), delta=f"+{len(new_t)}" if new_t else "0")
                            tp2.metric("🗑️ Nhiệm vụ không còn", len(rem_t))
                            tp3.metric("🔗 Nhiệm vụ chung",      len(com_t))

                        show_ct = ['Nhiệm vụ', 'Tên hiển thị', stg_col, 'Nhiệm vụ/Được tạo vào', 'Trưởng dự án']

                        if new_t:
                            with st.expander(f"✨ {len(new_t)} Nhiệm vụ mới", expanded=True):
                                ntdf = df_b[df_b['Nhiệm vụ'].isin(new_t)].copy()
                                ntd = ntdf[[c for c in show_ct if c in ntdf.columns]].copy()
                                if 'Nhiệm vụ/Được tạo vào' in ntd.columns:
                                    ntd['Nhiệm vụ/Được tạo vào'] = ntd['Nhiệm vụ/Được tạo vào'].apply(fmt_dt)
                                st.dataframe(ntd.reset_index(drop=True), use_container_width=True)

                        if stg_col in df_a.columns and stg_col in df_b.columns and com_t:
                            tsa_idx = df_a.drop_duplicates('Nhiệm vụ')[['Nhiệm vụ', stg_col]].set_index('Nhiệm vụ')
                            tsb_idx = df_b.drop_duplicates('Nhiệm vụ')[['Nhiệm vụ', stg_col]].set_index('Nhiệm vụ')
                            tchg = [{'Nhiệm vụ': t,
                                      f'Giai đoạn ({la})': tsa_idx.loc[t, stg_col] if t in tsa_idx.index else None,
                                      f'Giai đoạn ({lb})': tsb_idx.loc[t, stg_col] if t in tsb_idx.index else None}
                                    for t in com_t
                                    if (tsa_idx.loc[t, stg_col] if t in tsa_idx.index else None) !=
                                       (tsb_idx.loc[t, stg_col] if t in tsb_idx.index else None)]

                            new_done_t = [x for x in tchg if pd.notna(x.get(f'Giai đoạn ({lb})')) and
                                          pd.Series([x[f'Giai đoạn ({lb})']]).str.contains(DONE_PATTERN, case=False, na=False).iloc[0]]

                            with st.expander(f"🔀 {len(tchg)} Nhiệm vụ đổi giai đoạn (trong đó {len(new_done_t)} mới hoàn thành)",
                                             expanded=bool(new_done_t)):
                                if tchg:
                                    tcdf = pd.DataFrame(tchg)
                                    tcdf['Mới hoàn thành'] = tcdf[f'Giai đoạn ({lb})'].str.contains(DONE_PATTERN, case=False, na=False)
                                    st.dataframe(tcdf.reset_index(drop=True), use_container_width=True)
                                else:
                                    st.success("Không có nhiệm vụ nào đổi giai đoạn.")

                st.success(f"So sánh hoàn tất: **{la}** → **{lb}**")

    # ══════════════════════════════════════════════════════════════════════════
    # TAB 4 — BIÊN BẢN NGHIỆM THU
    # ══════════════════════════════════════════════════════════════════════════
    with tab_accept:
        st.markdown("### 📄 Đối chiếu Biên bản Nghiệm thu — Map Done Day — Odoo")
        st.markdown(
            "Kiểm tra 3 chiều: dự án **đã đóng trên Odoo**, "
            "**đã xác nhận hoàn thành theo kế toán (Map Done Day)** "
            "và **đã có biên bản nghiệm thu**."
        )

        # ── Upload reminder nếu thiếu file ────────────────────────────────────
        missing = []
        if uploaded_acc_file is None: missing.append("**Biên bản NT** (.xlsx)")
        if uploaded_map_file is None: missing.append("**Map Done Day** (.csv)")
        if missing:
            st.info(f"📌 Tải lên {' và '.join(missing)} ở thanh bên trái để kích hoạt đối chiếu.")

        # Odoo projects (từ filtered_df, lấy 1 dòng mỗi dự án)
        odoo_proj = pd.DataFrame()
        if 'Tên hiển thị' in filtered_df.columns and 'Giai đoạn' in filtered_df.columns:
            odoo_proj = (filtered_df
                         .drop_duplicates('Tên hiển thị')[['Tên hiển thị', 'Giai đoạn', 'Trưởng dự án', 'Khách hàng']]
                         .copy())
            odoo_proj['Odoo_Đã đóng'] = odoo_proj['Giai đoạn'].str.contains(DONE_PATTERN, case=False, na=False)
            odoo_proj = odoo_proj.rename(columns={'Tên hiển thị': 'Mã Dự án', 'Giai đoạn': 'Giai đoạn Odoo'})

        # Merge Map Done Day
        map_done = pd.DataFrame()
        if uploaded_map_file is not None:
            try:
                map_done = load_done_day_map(uploaded_map_file)
                map_done = map_done.rename(columns={'JOB': 'Mã Dự án', 'Ngày HT thực tế': 'KT_Ngày HT'})
            except Exception as e:
                st.error(f"Lỗi đọc Map Done Day: {e}")

        # Load Biên bản NT
        acc_df = pd.DataFrame()
        if uploaded_acc_file is not None:
            try:
                acc_df = load_acceptance(uploaded_acc_file)
                acc_df = acc_df.rename(columns={'Dự án': 'Mã Dự án'})
            except Exception as e:
                st.error(f"Lỗi đọc file Biên bản NT: {e}")

        if odoo_proj.empty:
            st.warning("Không có dữ liệu Odoo để đối chiếu.")
            st.stop()

        # ── Build reconciliation table ─────────────────────────────────────────
        recon = odoo_proj.copy()

        # Merge KT
        if not map_done.empty:
            recon = recon.merge(map_done[['Mã Dự án', 'KT_Ngày HT']], on='Mã Dự án', how='left')
            recon['KT_Có'] = recon['KT_Ngày HT'].notna()
        else:
            recon['KT_Có'] = False
            recon['KT_Ngày HT'] = pd.NaT

        # Merge Biên bản NT (có thể 1 dự án có nhiều BB → lấy cái mới nhất / hợp lệ nhất)
        BB_VALID = ['hoàn thành', 'đã xác nhận']  # trạng thái BB được coi là hợp lệ
        if not acc_df.empty and 'Mã Dự án' in acc_df.columns:
            # Ưu tiên BB hợp lệ (Hoàn thành / Đã xác nhận), nếu không thì lấy BB mới nhất
            acc_valid = acc_df[acc_df['Trạng thái'].str.lower().str.strip().isin(BB_VALID)].copy() if 'Trạng thái' in acc_df.columns else acc_df.copy()
            acc_any   = acc_df.copy()

            def _best_bb(sub):
                """Trả về dòng BB tốt nhất cho 1 dự án."""
                valid = sub[sub['Trạng thái'].str.lower().str.strip().isin(BB_VALID)] if 'Trạng thái' in sub.columns else pd.DataFrame()
                pool  = valid if not valid.empty else sub
                if 'Ngày tạo' in pool.columns:
                    pool = pool.sort_values('Ngày tạo', ascending=False)
                return pool.iloc[0]

            bb_best = acc_any.groupby('Mã Dự án').apply(_best_bb).reset_index(drop=True)
            bb_cols = ['Mã Dự án']
            for c in ['Số biên bản', 'Trạng thái', 'Ngày hoàn thành', 'Ngày tạo', 'Tàu']:
                if c in bb_best.columns:
                    bb_best = bb_best.rename(columns={c: f'BB_{c}'})
                    bb_cols.append(f'BB_{c}')
            recon = recon.merge(bb_best[bb_cols], on='Mã Dự án', how='left')
            recon['BB_Có'] = recon['BB_Số biên bản'].notna() if 'BB_Số biên bản' in recon.columns else False
            recon['BB_Hợp lệ'] = (recon['BB_Trạng thái'].str.lower().str.strip().isin(BB_VALID)
                                   if 'BB_Trạng thái' in recon.columns else False)
        else:
            recon['BB_Có']    = False
            recon['BB_Hợp lệ'] = False

        # Trạng thái tổng hợp
        def _tong_trang_thai(row):
            ok_odoo = row.get('Odoo_Đã đóng', False)
            ok_kt   = row.get('KT_Có', False)
            ok_bb   = row.get('BB_Hợp lệ', False)
            if ok_odoo and ok_kt and ok_bb:  return '✅ Đồng bộ'
            if ok_bb and not ok_odoo:         return '⚠️ BB xác nhận – Odoo chưa đóng'
            if ok_odoo and not ok_bb and row.get('BB_Có', False): return '🟡 Odoo đóng – BB còn Nháp'
            if ok_odoo and not ok_bb:         return '❌ Odoo đóng – Chưa có BB'
            if ok_kt and not ok_bb:           return '📋 KT xong – Chưa có BB'
            return '🔵 Đang xử lý'

        recon['Tình trạng'] = recon.apply(_tong_trang_thai, axis=1)

        # ── KPI tổng quan ─────────────────────────────────────────────────────
        n_odoo_done = recon['Odoo_Đã đóng'].sum()
        n_kt        = recon['KT_Có'].sum()
        n_bb_any    = recon['BB_Có'].sum()
        n_bb_valid  = recon['BB_Hợp lệ'].sum()
        n_sync      = (recon['Tình trạng'] == '✅ Đồng bộ').sum()

        with st.container(border=True):
            st.markdown("##### 📊 Tổng quan đối chiếu")
            k1, k2, k3, k4, k5, k6 = st.columns(6)
            k1.metric("Tổng Dự án (Odoo)",   len(recon))
            k2.metric("Odoo đã đóng",        int(n_odoo_done))
            k3.metric("KT đã xác nhận HT",   int(n_kt),       help="Có trong Map Done Day")
            k4.metric("Có Biên bản",          int(n_bb_any),   help="Bất kỳ trạng thái BB nào")
            k5.metric("BB hợp lệ",            int(n_bb_valid), help="Hoàn thành / Đã xác nhận")
            k6.metric("✅ Đồng bộ 3 chiều",   int(n_sync))

        st.write("")

        # ── Phân tích theo tình trạng ─────────────────────────────────────────
        status_order = [
            '⚠️ BB xác nhận – Odoo chưa đóng',
            '❌ Odoo đóng – Chưa có BB',
            '🟡 Odoo đóng – BB còn Nháp',
            '📋 KT xong – Chưa có BB',
            '✅ Đồng bộ',
            '🔵 Đang xử lý',
        ]

        # Cột để hiển thị trong bảng chi tiết
        disp_cols_recon = ['Mã Dự án', 'Giai đoạn Odoo', 'Trưởng dự án', 'Khách hàng',
                           'Odoo_Đã đóng', 'KT_Có', 'KT_Ngày HT',
                           'BB_Có', 'BB_Hợp lệ']
        for c in ['BB_Số biên bản', 'BB_Trạng thái', 'BB_Ngày hoàn thành', 'BB_Tàu']:
            if c in recon.columns:
                disp_cols_recon.append(c)
        disp_cols_recon.append('Tình trạng')
        disp_cols_recon = [c for c in disp_cols_recon if c in recon.columns]

        tab_s1, tab_s2, tab_s3, tab_s4, tab_s5 = st.tabs([
            "⚠️ Cần xử lý",
            "❌ Thiếu Biên bản",
            "🟡 BB Nháp",
            "✅ Đồng bộ",
            "🗃️ Toàn bộ dữ liệu",
        ])

        # — Cần xử lý (BB xác nhận nhưng Odoo chưa đóng) ————————————————————
        with tab_s1:
            urgent = recon[recon['Tình trạng'] == '⚠️ BB xác nhận – Odoo chưa đóng']
            if urgent.empty:
                st.success("Không có dự án nào BB đã xác nhận mà Odoo chưa đóng.")
            else:
                st.error(f"⚠️ **{len(urgent)}** dự án: Biên bản đã xác nhận/hoàn thành nhưng **Odoo vẫn chưa đóng** — cần cập nhật giai đoạn trên hệ thống!")
                # Group by chi nhánh
                urgent2 = urgent.copy()
                urgent2['Chi nhánh'] = urgent2['Mã Dự án'].str.extract(r'-([A-Za-z]+)-\d{2,4}\b').fillna('N/A').iloc[:, 0].str.upper()
                for br in sorted(urgent2['Chi nhánh'].unique()):
                    bdf = urgent2[urgent2['Chi nhánh'] == br]
                    with st.expander(f"📍 {br} — {len(bdf)} dự án", expanded=True):
                        bd = bdf[[c for c in disp_cols_recon if c in bdf.columns]].copy()
                        if 'KT_Ngày HT' in bd.columns:
                            bd['KT_Ngày HT'] = pd.to_datetime(bd['KT_Ngày HT'], errors='coerce').dt.strftime('%d/%m/%Y')
                        if 'BB_Ngày hoàn thành' in bd.columns:
                            bd['BB_Ngày hoàn thành'] = pd.to_datetime(bd['BB_Ngày hoàn thành'], errors='coerce').dt.strftime('%d/%m/%Y')
                        st.dataframe(bd.reset_index(drop=True), use_container_width=True)

        # — Thiếu Biên bản (Odoo đã đóng nhưng không có BB hoặc BB còn nháp) ──
        with tab_s2:
            no_bb = recon[recon['Tình trạng'].isin(['❌ Odoo đóng – Chưa có BB', '📋 KT xong – Chưa có BB'])]
            if no_bb.empty:
                st.success("Tất cả dự án đã đóng đều có biên bản.")
            else:
                grp_s2 = {
                    '❌ Odoo đóng – Chưa có BB': recon[recon['Tình trạng'] == '❌ Odoo đóng – Chưa có BB'],
                    '📋 KT xong – Chưa có BB':   recon[recon['Tình trạng'] == '📋 KT xong – Chưa có BB'],
                }
                for label, sub in grp_s2.items():
                    if sub.empty: continue
                    with st.expander(f"{label} — {len(sub)} dự án", expanded=True):
                        bd = sub[[c for c in disp_cols_recon if c in sub.columns]].copy()
                        if 'KT_Ngày HT' in bd.columns:
                            bd['KT_Ngày HT'] = pd.to_datetime(bd['KT_Ngày HT'], errors='coerce').dt.strftime('%d/%m/%Y')
                        st.dataframe(bd.reset_index(drop=True), use_container_width=True)

        # — BB còn Nháp dù Odoo đã đóng ──────────────────────────────────────
        with tab_s3:
            draft_bb = recon[recon['Tình trạng'] == '🟡 Odoo đóng – BB còn Nháp']
            if draft_bb.empty:
                st.success("Không có dự án nào BB vẫn đang ở trạng thái Nháp sau khi Odoo đã đóng.")
            else:
                st.warning(f"🟡 **{len(draft_bb)}** dự án: Odoo đã đóng nhưng Biên bản NT **vẫn còn là Nháp** — cần xác nhận biên bản.")
                bd = draft_bb[[c for c in disp_cols_recon if c in draft_bb.columns]].copy()
                if 'BB_Ngày hoàn thành' in bd.columns:
                    bd['BB_Ngày hoàn thành'] = pd.to_datetime(bd['BB_Ngày hoàn thành'], errors='coerce').dt.strftime('%d/%m/%Y')
                st.dataframe(bd.reset_index(drop=True), use_container_width=True)

        # — Đồng bộ hoàn toàn ─────────────────────────────────────────────────
        with tab_s4:
            synced = recon[recon['Tình trạng'] == '✅ Đồng bộ']
            if synced.empty:
                st.info("Chưa có dự án nào đồng bộ cả 3 chiều.")
            else:
                st.success(f"✅ **{len(synced)}** dự án đồng bộ hoàn toàn giữa Odoo, Kế toán và Biên bản NT.")
                bd = synced[[c for c in disp_cols_recon if c in synced.columns]].copy()
                if 'KT_Ngày HT' in bd.columns:
                    bd['KT_Ngày HT'] = pd.to_datetime(bd['KT_Ngày HT'], errors='coerce').dt.strftime('%d/%m/%Y')
                if 'BB_Ngày hoàn thành' in bd.columns:
                    bd['BB_Ngày hoàn thành'] = pd.to_datetime(bd['BB_Ngày hoàn thành'], errors='coerce').dt.strftime('%d/%m/%Y')
                st.dataframe(bd.reset_index(drop=True), use_container_width=True)

        # — Toàn bộ dữ liệu (có thể lọc) ──────────────────────────────────────
        with tab_s5:
            st.markdown("**Bảng đối chiếu đầy đủ**")

            # Filter theo tình trạng
            all_statuses = ['— Tất cả —'] + status_order
            sel_status = st.selectbox("Lọc theo Tình trạng:", all_statuses, key="acc_status_filter")

            # Filter theo chi nhánh
            recon_full = recon.copy()
            recon_full['Chi nhánh'] = recon_full['Mã Dự án'].str.extract(r'-([A-Za-z]+)-\d{2,4}\b').fillna('N/A').iloc[:, 0].str.upper()
            branches_acc = ['— Tất cả —'] + sorted(recon_full['Chi nhánh'].unique().tolist())
            sel_branch = st.selectbox("Lọc theo Chi nhánh:", branches_acc, key="acc_branch_filter")

            filtered_recon = recon_full.copy()
            if sel_status != '— Tất cả —':
                filtered_recon = filtered_recon[filtered_recon['Tình trạng'] == sel_status]
            if sel_branch != '— Tất cả —':
                filtered_recon = filtered_recon[filtered_recon['Chi nhánh'] == sel_branch]

            st.caption(f"Hiển thị {len(filtered_recon)} / {len(recon_full)} dự án")

            full_disp_cols = ['Mã Dự án', 'Chi nhánh', 'Giai đoạn Odoo', 'Trưởng dự án', 'Khách hàng',
                              'Odoo_Đã đóng', 'KT_Có', 'KT_Ngày HT',
                              'BB_Có', 'BB_Hợp lệ']
            for c in ['BB_Số biên bản', 'BB_Trạng thái', 'BB_Ngày hoàn thành', 'BB_Tàu']:
                if c in filtered_recon.columns:
                    full_disp_cols.append(c)
            full_disp_cols.append('Tình trạng')
            full_disp_cols = [c for c in full_disp_cols if c in filtered_recon.columns]

            fd = filtered_recon[full_disp_cols].copy()
            for dc in ['KT_Ngày HT', 'BB_Ngày hoàn thành']:
                if dc in fd.columns:
                    fd[dc] = pd.to_datetime(fd[dc], errors='coerce').dt.strftime('%d/%m/%Y')

            st.dataframe(fd.reset_index(drop=True), use_container_width=True, height=520)

            # Biểu đồ tổng hợp tình trạng
            st.markdown("**Phân bổ tình trạng đối chiếu**")
            stat_cnt = recon_full['Tình trạng'].value_counts().reset_index()
            stat_cnt.columns = ['Tình trạng', 'Số dự án']
            color_map = {
                '✅ Đồng bộ':                  '#4CAF50',
                '⚠️ BB xác nhận – Odoo chưa đóng': '#FF9800',
                '❌ Odoo đóng – Chưa có BB':    '#F44336',
                '🟡 Odoo đóng – BB còn Nháp':   '#FFC107',
                '📋 KT xong – Chưa có BB':      '#2196F3',
                '🔵 Đang xử lý':                '#9E9E9E',
            }
            fig_acc = px.bar(stat_cnt.sort_values('Số dự án', ascending=True),
                             x='Số dự án', y='Tình trạng', orientation='h',
                             title="Dự án theo Tình trạng đối chiếu",
                             text='Số dự án',
                             color='Tình trạng',
                             color_discrete_map=color_map)
            fig_acc.update_layout(showlegend=False, yaxis_title=None,
                                  margin=dict(l=0, r=20, t=40, b=0))
            st.plotly_chart(fig_acc, use_container_width=True)

        # ── Dự án trong BB không tìm thấy trên Odoo ──────────────────────────
        if not acc_df.empty and 'Mã Dự án' in acc_df.columns and not odoo_proj.empty:
            odoo_ids = set(odoo_proj['Mã Dự án'].dropna().unique())
            bb_ids   = set(acc_df['Mã Dự án'].dropna().unique())
            orphan_bb = bb_ids - odoo_ids
            if orphan_bb:
                with st.expander(f"❓ {len(orphan_bb)} Biên bản không khớp với dự án nào trong Odoo", expanded=False):
                    st.info("Các biên bản này có trong file NT nhưng mã dự án không tìm thấy trong dữ liệu Odoo hiện tại.")
                    orph_df = acc_df[acc_df['Mã Dự án'].isin(orphan_bb)].copy()
                    for dc in ['Ngày hoàn thành', 'Ngày tạo']:
                        if dc in orph_df.columns:
                            orph_df[dc] = orph_df[dc].dt.strftime('%d/%m/%Y')
                    st.dataframe(orph_df.reset_index(drop=True), use_container_width=True)

except Exception as e:
    st.error(f"Lỗi xử lý dữ liệu: {e}")
    st.exception(e)
