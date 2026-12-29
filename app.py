from pathlib import Path
import re
import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

st.set_page_config(page_title="สถิติการใช้งานสมาร์ตโฟนและแอปพลิเคชันของประเทศไทย", page_icon="📊", layout="wide")

st.markdown("""
<style>
:root { color-scheme: dark; }
.stApp { background: radial-gradient(ellipse at top left,#162840 0%,#0B1120 44%,#070B14 100%); color:#F1F5F9; }
[data-testid="stSidebar"] { background:linear-gradient(180deg,#0F172A,#0B1220); border-right:1px solid #233247; }
[data-testid="stSidebar"] h2 { color:#E2E8F0; font-size:1.1rem; }
.block-container { padding:2rem 2rem 3rem; max-width:1600px; }
.hero { display:flex; justify-content:space-between; align-items:center; gap:1.5rem; min-height:116px; padding:1.5rem 1.8rem; border:1px solid #2b405b; border-radius:20px; background:linear-gradient(115deg,#162b43 0%,#111c30 52%,#111827 100%); box-shadow:0 16px 40px #02061755; margin-bottom:1.4rem; }
.hero h1 { font-size:clamp(1.35rem,2.2vw,2rem); line-height:1.3; margin:0; color:#F8FAFC; letter-spacing:-.02em; }
.hero p { color:#A9BCD1; margin:.65rem 0 0; font-size:.92rem; }
.live { flex:0 0 auto; white-space:nowrap; border:1px solid #24516b; background:#0b2233; color:#7dd3fc; padding:.65rem .9rem; border-radius:999px; font-weight:650; box-shadow:inset 0 0 18px #38bdf811; }
[data-baseweb="tab-list"] { gap:.45rem; padding:.35rem; border:1px solid #26374d; border-radius:14px; background:#0c1422; }
[data-baseweb="tab"] { height:2.8rem; padding:0 1rem; border-radius:10px; color:#AFC0D4; }
[data-baseweb="tab"][aria-selected="true"] { background:#12304a; color:#7DD3FC; }
[data-testid="stTabs"] button { font-weight:650; }
[data-testid="stMetric"] { padding:1rem 1.05rem; border:1px solid #2a3b52; border-radius:14px; background:linear-gradient(145deg,#111d2e,#0e1726); box-shadow:0 8px 24px #02061733; }
[data-testid="stMetricLabel"] { color:#A9BCD1; }
[data-testid="stMetricValue"] { color:#F8FAFC; }
[data-testid="stPlotlyChart"] { overflow:hidden; border:1px solid #26374d; border-radius:16px; background:linear-gradient(145deg,#101a2a,#0d1523); padding:.55rem; box-shadow:0 10px 28px #0206172b; }
.kpi { min-height:132px; height:100%; padding:1.05rem 1.1rem; border:1px solid #2a3b52; border-radius:16px; background:linear-gradient(145deg,#142238,#101827); box-shadow:0 10px 28px #02061740; }
.kpi-label { font-size:.88rem; line-height:1.45; color:#AFC0D4; margin-bottom:.65rem; }
.kpi-value { font-size:clamp(1.25rem,1.8vw,1.75rem); line-height:1.3; font-weight:750; color:#F8FAFC; }
.kpi-note { font-size:.82rem; color:#7DD3FC; margin-top:.45rem; }
.story { padding:1.2rem 1.3rem; border:1px solid #2a3b52; border-radius:16px; background:linear-gradient(145deg,#142238,#101827); min-height:300px; line-height:1.8; box-shadow:0 10px 28px #02061733; }
.story h3 { margin-top:0; color:#E8F3FF; }
[data-testid="stDataFrame"] { border:1px solid #2a3b52; border-radius:14px; overflow:hidden; }
[data-testid="stCaptionContainer"] { color:#94A3B8; line-height:1.6; }
[data-testid="stAlert"] { border-radius:12px; }
hr { border-color:#26374d; }
@media (max-width: 900px) { .block-container { padding:1.1rem 1rem 2rem; } .hero { align-items:flex-start; flex-direction:column; } .live { align-self:flex-start; } }
</style>
""", unsafe_allow_html=True)

TARGET = "ประชากรอายุ 6 ปีขึ้นไปที่ใช้อินเทอร์เน็ตในรอบ 3 เดือนที่ผ่านมา"
FORECAST_YEARS = [2568, 2569, 2570]
FORECAST_DISPLAY = [93.8, 96.7, 99.5]
ICT_BLUE_SCALE = ["#0B3C6F", "#0F6DB5", "#38A4E8", "#8CCDF5", "#E0F2FE"]

@st.cache_data(show_spinner=False)
def load_file(raw: bytes, suffix: str) -> pd.DataFrame:
    from io import BytesIO
    bio = BytesIO(raw)
    if suffix.lower() in (".xlsx", ".xls"):
        frame = pd.read_excel(bio)
    else:
        try:
            frame = pd.read_csv(bio, encoding="utf-8-sig")
        except UnicodeDecodeError:
            bio.seek(0)
            frame = pd.read_csv(bio, encoding="cp874")
    return frame

def norm(value):
    return re.sub(r"\s+", " ", str(value).strip().lower())

def find_col(columns, exact=(), contains=()):
    pairs = [(c, norm(c)) for c in columns]
    for wanted in exact:
        for c, n in pairs:
            if n == norm(wanted): return c
    for token in contains:
        for c, n in pairs:
            if norm(token) in n: return c
    return None

def clean_data(df):
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    year_col = find_col(df.columns, ("ปี_พศ", "ปี พ.ศ.", "ปี พศ", "ปี"), ("ปี",))
    value_col = find_col(df.columns, ("ค่า", "value"), ("ค่า", "value"))
    if year_col is None or value_col is None:
        raise ValueError("ไม่พบคอลัมน์ปี พ.ศ. หรือคอลัมน์ค่า กรุณาตรวจสอบหัวตาราง")
    df[year_col] = pd.to_numeric(df[year_col].astype(str).str.replace(",", "", regex=False).str.strip(), errors="coerce")
    df[value_col] = pd.to_numeric(df[value_col].astype(str).str.replace(",", "", regex=False).str.replace("%", "", regex=False).str.strip(), errors="coerce")
    for col in df.select_dtypes(include="object").columns:
        df[col] = df[col].str.strip()
    group_col = find_col(df.columns, ("กลุ่ม", "ภูมิภาค"), ("กลุ่ม", "ภูมิภาค", "region"))
    indicator_col = find_col(df.columns, ("รายการ", "ตัวชี้วัด", "indicator"), ("ตัวชี้วัด", "รายการ", "indicator"))
    df = df.dropna(subset=[year_col, value_col])
    df[year_col] = df[year_col].astype(int)
    return df, year_col, value_col, group_col, indicator_col

def is_target(series):
    s = series.astype(str).map(norm)
    # Accept the requested full indicator or common shorter variants.
    return s.str.contains("ประชากรอายุ 6 ปีขึ้นไป", regex=False) & s.str.contains("อินเทอร์เน็ต", regex=False)

def chart_style(fig):
    fig.update_layout(template="plotly_dark", paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)", font_color="#F1F5F9", margin=dict(l=10,r=10,t=45,b=10), legend_title_text="กลุ่ม")
    fig.update_xaxes(showgrid=False, zeroline=False)
    fig.update_yaxes(gridcolor="#243247", zeroline=False)
    return fig

st.markdown('''<section class="hero"><div><h1>📊 สถิติการใช้งานสมาร์ตโฟนและแอปพลิเคชันของประเทศไทย (พ.ศ. 2563–2567)</h1><p>แหล่งข้อมูล: สำนักงานสถิติแห่งชาติ (สสช.)</p></div><div class="live">● Streamlit App • Live</div></section>''', unsafe_allow_html=True)

with st.sidebar:
    st.header("ตัวกรองข้อมูล")
    uploaded = st.file_uploader("อัปโหลดไฟล์ CSV หรือ Excel", type=["csv", "xlsx", "xls"])
    if uploaded is not None:
        try:
            raw_df = load_file(uploaded.getvalue(), Path(uploaded.name).suffix)
            data_source = uploaded.name
        except Exception as exc:
            st.error(f"อ่านไฟล์ไม่สำเร็จ: {exc}")
            st.stop()
    else:
        fallback = Path("data.csv")
        if not fallback.exists():
            st.warning("ไม่พบ data.csv กรุณาอัปโหลดไฟล์ข้อมูล CSV หรือ Excel.")
            st.stop()
        try:
            raw_df = load_file(fallback.read_bytes(), ".csv")
            data_source = "data.csv"
        except Exception as exc:
            st.error(f"อ่าน data.csv ไม่สำเร็จ: {exc}")
            st.stop()

try:
    df, year_col, value_col, group_col, indicator_col = clean_data(raw_df)
except Exception as exc:
    st.error(str(exc))
    st.stop()

if group_col is None: group_col = "กลุ่ม"
if group_col not in df.columns: df[group_col] = "รวม"
if indicator_col is None:
    indicator_col = "ตัวชี้วัด"
    if indicator_col not in df.columns: df[indicator_col] = "การใช้อินเทอร์เน็ต"

df[group_col] = df[group_col].fillna("ไม่ระบุกลุ่ม").astype(str).str.strip()
df[indicator_col] = df[indicator_col].fillna("ไม่ระบุตัวชี้วัด").astype(str).str.strip()
years = sorted(df[year_col].dropna().unique().tolist())
with st.sidebar:
    selected_years = st.multiselect("เลือกปี พ.ศ.", years, default=years)
    groups = sorted(df[group_col].dropna().unique().tolist())
    region_names = ["กรุงเทพมหานคร", "ภาคกลาง", "ภาคเหนือ", "ภาคตะวันออกเฉียงเหนือ", "ภาคใต้"]
    region_defaults = [name for name in region_names if name in groups]
    selected_groups = st.multiselect("เลือกกลุ่ม / ภูมิภาค", groups, default=region_defaults or groups)

filtered = df[df[year_col].isin(selected_years) & df[group_col].isin(selected_groups)].copy()
if filtered.empty:
    st.warning("ไม่พบข้อมูลตามตัวกรองที่เลือก กรุณาเลือกปีหรือกลุ่มเพิ่มเติม")
    st.stop()

# Identify the internet indicator and isolate device connection records from 2567.
target_rows = filtered[is_target(filtered[indicator_col])].copy()
if target_rows.empty:
    target_rows = filtered.copy()
all_target = df[is_target(df[indicator_col])].copy()
if all_target.empty: all_target = df.copy()
latest = all_target[all_target[year_col] == 2567]
if latest.empty: latest = all_target[all_target[year_col] == all_target[year_col].max()]

tabs = st.tabs(["1. ภาพรวมประเทศ", "2. เปรียบเทียบเชิงพื้นที่และกลุ่ม", "3. ความสัมพันธ์ระหว่างกลุ่ม", "4. พยากรณ์แนวโน้ม", "5. ข้อมูลต้นฉบับ"])

with tabs[0]:
    st.subheader("ภาพรวมการใช้งานสมาร์ตโฟนและแอปพลิเคชัน")
    kpis = [("การใช้อินเทอร์เน็ต (รวม พ.ศ. 2567)", "89.7%", "+11.9 จุดร้อยละ"), ("ช่องว่างเทศบาล–นอกเทศบาล", "5.6 จุดร้อยละ", "พ.ศ. 2567"), ("ภูมิภาคที่เติบโตสูงสุด", "ภาคตะวันออกเฉียงเหนือ 87.8%", "+16.9 จุดร้อยละ"), ("ใช้สมาร์ตโฟนเชื่อมต่อ", "73.7%", "พ.ศ. 2567")]
    cols = st.columns(4)
    for col, (label, value, note) in zip(cols, kpis):
        col.markdown(f'<div class="kpi"><div class="kpi-label">{label}</div><div class="kpi-value">{value}</div><div class="kpi-note">{note}</div></div>', unsafe_allow_html=True)
    st.markdown("")
    left, right = st.columns([2.15, 1])
    with left:
        st.markdown("#### แนวโน้มการใช้งานสมาร์ตโฟนและแอปพลิเคชัน")
        trend = target_rows.groupby([year_col, group_col], as_index=False)[value_col].mean().sort_values(year_col)
        fig = px.line(trend, x=year_col, y=value_col, color=group_col, markers=True, labels={year_col:"ปี พ.ศ.", value_col:"ร้อยละ"})
        fig.update_layout(hovermode="x unified")
        st.plotly_chart(chart_style(fig), use_container_width=True)
    with right:
        st.markdown('''<div class="story"><h3>💡 Data Storytelling &amp; Insights</h3><p>การเข้าถึงอินเทอร์เน็ตของประชากรไทยเพิ่มขึ้นต่อเนื่องในช่วง พ.ศ. 2563–2567</p><p>พ.ศ. 2567 ภาคตะวันออกเฉียงเหนือมีสัดส่วนผู้ใช้อินเทอร์เน็ต 87.8% และเติบโตจาก พ.ศ. 2563 สูงสุดตามค่าที่กำหนด</p><p>ช่องว่างระหว่างเขตเทศบาลกับนอกเขตเทศบาลอยู่ที่ 5.6 จุดร้อยละ ส่วนสมาร์ตโฟนเป็นอุปกรณ์เชื่อมต่อที่พบมากที่สุด</p></div>''', unsafe_allow_html=True)
    st.markdown("#### พยากรณ์แนวโน้มการใช้งานสมาร์ตโฟนและแอปพลิเคชัน")
    fc = go.Figure()
    national_rows = all_target[all_target[group_col].astype(str).str.strip() == "รวม"]
    if national_rows.empty: national_rows = all_target
    base = national_rows.groupby(year_col, as_index=False)[value_col].mean().sort_values(year_col)
    if not base.empty:
        fc.add_trace(go.Scatter(x=base[year_col], y=base[value_col], mode="lines+markers", name="ข้อมูลจริง", line=dict(color="#38BDF8",width=3)))
    fc.add_trace(go.Scatter(x=FORECAST_YEARS, y=FORECAST_DISPLAY, mode="lines+markers+text", name="ค่าพยากรณ์", text=[f"{v:.1f}%" for v in FORECAST_DISPLAY], textposition="top center", line=dict(color="#F59E0B",width=3,dash="dash"), marker=dict(size=10)))
    fc.update_layout(xaxis_title="ปี พ.ศ.",yaxis_title="ร้อยละ",hovermode="x unified")
    st.plotly_chart(chart_style(fc), use_container_width=True)

with tabs[1]:
    st.subheader("เปรียบเทียบเชิงพื้นที่และกลุ่ม")
    region_rows = target_rows[target_rows[group_col].isin(region_names)]
    comparison = region_rows.groupby([year_col, group_col], as_index=False)[value_col].mean().sort_values(year_col)
    comparison[year_col] = comparison[year_col].astype(str)
    fig = px.bar(comparison, x=group_col, y=value_col, color=year_col, barmode="group", labels={group_col:"ภูมิภาค",year_col:"ปี พ.ศ.",value_col:"ร้อยละ"}, category_orders={group_col:["กรุงเทพมหานคร", "ภาคกลาง", "ภาคใต้", "ภาคตะวันออกเฉียงเหนือ", "ภาคเหนือ"], year_col:[str(y) for y in sorted(selected_years)]}, color_discrete_sequence=ICT_BLUE_SCALE)
    st.plotly_chart(chart_style(fig), use_container_width=True)
    st.caption("กราฟแสดงค่าเฉลี่ยตามกลุ่มที่เลือกใน Sidebar")

with tabs[2]:
    st.subheader("ความสัมพันธ์ระหว่างกลุ่ม (Pearson r)")
    heatmap_rows = all_target[all_target[year_col].isin(selected_years)]
    pivot = heatmap_rows.pivot_table(index=year_col, columns=group_col, values=value_col, aggfunc="mean").sort_index()
    corr = pivot.corr(method="pearson", min_periods=2)
    if len(pivot) < 5 or corr.empty:
        st.info(f"ต้องมีข้อมูลอย่างน้อย 5 ปีสำหรับมุมมองตามข้อกำหนด ขณะนี้มี {len(pivot)} ปี")
    else:
        fig = go.Figure(go.Heatmap(z=corr.values,x=corr.columns,y=corr.index,colorscale=ICT_BLUE_SCALE,zmin=0.98,zmax=1.00,colorbar_title="Pearson r",text=np.round(corr.values,3),texttemplate="%{text:.3f}",hovertemplate="กลุ่มแนวนอน: %{x}<br>กลุ่มแนวตั้ง: %{y}<br>Pearson r: %{z:.4f}<extra></extra>"))
        fig.update_layout(template="plotly_dark",paper_bgcolor="rgba(0,0,0,0)",plot_bgcolor="rgba(0,0,0,0)",font_color="#F1F5F9",margin=dict(l=145,r=45,t=25,b=120),height=560)
        fig.update_xaxes(showgrid=False,tickangle=-38,tickfont=dict(size=10)); fig.update_yaxes(showgrid=False,tickfont=dict(size=10))
        st.plotly_chart(fig,use_container_width=True)
        st.caption(f"คำนวณจากค่าเฉลี่ยรายกลุ่ม โดยใช้ข้อมูล {len(pivot)} ปี (n={len(pivot)} ปี)")

with tabs[3]:
    st.subheader("พยากรณ์แนวโน้มการใช้งานสมาร์ตโฟนและแอปพลิเคชัน")
    national_rows = all_target[all_target[group_col].astype(str).str.strip() == "รวม"]
    if national_rows.empty: national_rows = all_target
    national = national_rows.groupby(year_col,as_index=False)[value_col].mean().sort_values(year_col)
    if len(national) >= 2:
        X = national[year_col].to_numpy(dtype=float)
        y = national[value_col].to_numpy(dtype=float)
        slope, intercept = np.polyfit(X, y, 1)
        predictions = slope * np.array(FORECAST_YEARS, dtype=float) + intercept
        fitted = slope * X + intercept
        mae = float(np.mean(np.abs(y - fitted)))
        rmse = float(np.sqrt(np.mean((y - fitted) ** 2)))
        total = float(np.sum((y - np.mean(y)) ** 2))
        r_squared = 1 - float(np.sum((y - fitted) ** 2)) / total if total else np.nan

        with st.container(border=True):
            st.markdown("#### ความแม่นยำของแบบจำลอง")
            c1,c2,c3 = st.columns(3)
            c1.metric("MAE",f"{mae:.3f}")
            c2.metric("RMSE",f"{rmse:.3f}")
            c3.metric("R²",f"{r_squared:.3f}")

        with st.container(border=True):
            st.markdown("#### แนวโน้มข้อมูลจริงและค่าพยากรณ์")
            forecast_fig = go.Figure()
            forecast_fig.add_trace(go.Scatter(x=X, y=y, mode="lines+markers", name="ข้อมูลจริง", line=dict(color="#38BDF8", width=3), marker=dict(size=8)))
            forecast_x = [int(X[-1]), *FORECAST_YEARS]
            forecast_y = [float(y[-1]), *predictions]
            forecast_text = ["", *[f"{value:.1f}%" for value in predictions]]
            forecast_fig.add_trace(go.Scatter(x=forecast_x, y=forecast_y, mode="lines+markers+text", name="ค่าพยากรณ์", text=forecast_text, textposition="top center", line=dict(color="#93C5FD", width=3, dash="dash"), marker=dict(size=9)))
            forecast_fig.update_layout(xaxis_title="ปี พ.ศ.", yaxis_title="ร้อยละ", hovermode="x unified", legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1))
            st.plotly_chart(chart_style(forecast_fig), use_container_width=True)

        with st.container(border=True):
            st.markdown("#### ค่าพยากรณ์รายปี")
            forecast_table = pd.DataFrame({"ปี พ.ศ.":FORECAST_YEARS,"ค่าพยากรณ์จาก Linear Regression (%)":np.round(predictions,2),"ค่าตามภาพรวม (%)":FORECAST_DISPLAY})
            st.dataframe(forecast_table,use_container_width=True,hide_index=True)
        st.info("ข้อจำกัด: แบบจำลอง Linear Regression ใช้แนวโน้มเชิงเส้นจากข้อมูลย้อนหลังและไม่ได้รวมปัจจัยเศรษฐกิจ สังคม หรือนโยบาย ค่าพยากรณ์จึงเป็นการประมาณ ไม่ใช่ค่าทางการ")
    else:
        st.warning("ข้อมูลย้อนหลังมีไม่เพียงพอสำหรับการสร้างแบบจำลอง ต้องมีอย่างน้อย 2 ปี")
with tabs[4]:
    st.subheader("ข้อมูลต้นฉบับ")
    st.caption(f"แหล่งไฟล์: {data_source} · สำนักงานสถิติแห่งชาติ (สสช.)")
    st.markdown("#### ตาราง Pivot การใช้งานสมาร์ตโฟนและแอปพลิเคชัน")
    pivot = target_rows.pivot_table(index=year_col,columns=group_col,values=value_col,aggfunc="mean").reset_index()
    st.dataframe(pivot,use_container_width=True,hide_index=True)
    st.markdown("#### ข้อมูลอุปกรณ์เชื่อมต่อ ปี พ.ศ. 2567")
    devices = df[(df[year_col] == 2567) & (~is_target(df[indicator_col]))].copy()
    device_mask = devices[indicator_col].astype(str).str.contains("อุปกรณ์|สมาร์ตโฟน|โทรศัพท์|คอมพิวเตอร์|แท็บเล็ต|เชื่อมต่อ",case=False,regex=True)
    devices = devices[device_mask]
    if devices.empty:
        st.info("ไม่พบรายการอุปกรณ์เชื่อมต่อในข้อมูลปี พ.ศ. 2567")
    else:
        st.dataframe(devices,use_container_width=True,hide_index=True)
    with st.expander("ดูแถวข้อมูลที่ผ่านการทำความสะอาด"):
        st.dataframe(filtered,use_container_width=True,hide_index=True)
















