import streamlit as st
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
import scipy.stats as stats
import re
import io
from docx import Document
from docx.shared import Inches

def sanitize_filename(name):
    name = re.sub(r'[\\/:*?"<>|]+', '_', str(name)).strip()
    return name or "Distribution_Capability_Report"

# ==========================================
# 0. SPC GRADING FUNCTIONS (English)
# ==========================================
def get_ca_grade(ca):
    abs_ca = abs(ca)
    if abs_ca <= 12.5: return 'A (Good)'
    elif abs_ca <= 25.0: return 'B (Fair)'
    elif abs_ca <= 50.0: return 'C (Poor)'
    else: return 'D (Inadequate)'

def get_cp_grade(cp):
    if cp >= 1.33: return 'A (Good)'
    elif cp >= 1.00: return 'B (Fair)'
    elif cp >= 0.67: return 'C (Poor)'
    else: return 'D (Inadequate)'

def get_cpk_grade(cpk):
    if cpk >= 1.67: return 'A+ (Excellent)'
    elif cpk >= 1.33: return 'A (Good)'
    elif cpk >= 1.00: return 'B (Fair)'
    elif cpk >= 0.67: return 'C (Poor)'
    else: return 'D (Inadequate)'

# ==========================================
# 0. WORD EXPORT FUNCTION
# ==========================================
# X-bar / R charts: equal-sized consecutive subgroups (no sorting).
XR_CONSTANTS = {2: (1.880, 0, 3.267), 3: (1.023, 0, 2.574),
                4: (0.729, 0, 2.282), 5: (0.577, 0, 2.114),
                6: (0.483, 0, 2.004), 7: (0.419, 0.076, 1.924),
                8: (0.373, 0.136, 1.864), 9: (0.337, 0.184, 1.816),
                10: (0.308, 0.223, 1.777)}

def simulation_passes_limits(values, method, n, lower, upper, ref_lower, ref_upper):
    """Screen whole synthetic draws; never modify or reorder observations."""
    v = np.asarray(values, dtype=float)
    if len(v) < 2 or not np.isfinite(v).all():
        return False
    for bound in (lower, ref_lower):
        if bound is not None and np.any(v < bound):
            return False
    for bound in (upper, ref_upper):
        if bound is not None and np.any(v > bound):
            return False
    if method.startswith("I-MR"):
        mr = np.abs(np.diff(v))
        m, r = v.mean(), mr.mean()
        return bool(r > 0 and np.all(v >= m-2.66*r) and np.all(v <= m+2.66*r)
                    and np.all(mr <= 3.267*r))
    k = len(v) // n
    if k < 2:
        return False
    g = v[:k*n].reshape(k, n)
    means, ranges = g.mean(axis=1), np.ptp(g, axis=1)
    m, r = means.mean(), ranges.mean()
    a2, d3, d4 = XR_CONSTANTS[n]
    return bool(r > 0 and np.all(means >= m-a2*r) and np.all(means <= m+a2*r)
                and np.all(ranges >= d3*r) and np.all(ranges <= d4*r))

def build_xr_charts(raw_data, n, synthetic=False):
    k, remainder = divmod(len(raw_data), n)
    if k < 2:
        return [], None, remainder
    groups = np.asarray(raw_data[:k*n], dtype=float).reshape(k, n)
    means = groups.mean(axis=1)
    ranges = np.ptp(groups, axis=1)
    center, rbar = means.mean(), ranges.mean()
    a2, d3, d4 = XR_CONSTANTS[n]
    if rbar <= 0:
        return [], None, remainder
    summary = pd.DataFrame({"Subgroup": np.arange(1, k+1), "Mean": means, "Range": ranges})
    figures = []
    for name, vals, cl, lcl, ucl, ylabel in [
        ("X-bar Control Chart", means, center, center-a2*rbar, center+a2*rbar, "Subgroup Mean"),
        ("R Control Chart", ranges, rbar, d3*rbar, d4*rbar, "Subgroup Range")]:
        fig, ax = plt.subplots(figsize=(11, 5))
        fig.patch.set_facecolor('#ffffff')
        ax.set_facecolor('#f8f9fa')
        x = np.arange(1, k+1)
        outside = (vals < lcl) | (vals > ucl)
        ax.plot(x, vals, color='#5B9BD5', marker='o', linewidth=1.5, markersize=5)
        ax.scatter(x[outside], vals[outside], color='red', s=45, zorder=5, label='Outside control limits') if outside.any() else None
        for label, v, color, ls in [('UCL', ucl, 'red', '--'), ('CL', cl, 'green', '-'), ('LCL', lcl, 'red', '--')]:
            ax.axhline(v, color=color, linestyle=ls, linewidth=1.4, label=f'{label} = {v:.4f}')
        ax.set_title(f'{name} (n={n}, k={k})', fontweight='bold', fontsize=13)
        ax.set_xlabel('Subgroup (input order)', fontweight='bold')
        ax.set_ylabel(ylabel, fontweight='bold')
        ax.set_xticks(x[::max(1, int(np.ceil(k/20)))])
        ax.grid(axis='y', linestyle='--', alpha=.6)
        ax.legend(loc='upper left', bbox_to_anchor=(1.01, 1), fontsize=9)
        ax.margins(y=.15)
        fig.tight_layout()
        figures.append((name, fig))
        summary[name + ' OOC'] = outside
    return figures, summary, remainder

def build_imr_charts(raw_data, synthetic=False):
    values = np.asarray(raw_data, dtype=float)
    if len(values) < 2:
        return [], None
    mr = np.abs(np.diff(values))
    center, mrbar = values.mean(), mr.mean()
    if mrbar <= 0:
        return [], None
    summary = {}
    figures = []
    for name, x, vals, cl, lcl, ucl, ylabel in [
        ("Individual Control Chart (I)", np.arange(1, len(values)+1), values,
         center, center-2.66*mrbar, center+2.66*mrbar, "Individual Value"),
        ("Moving Range Chart (MR)", np.arange(2, len(values)+1), mr,
         mrbar, 0.0, 3.267*mrbar, "Moving Range")]:
        fig, ax = plt.subplots(figsize=(11, 5))
        fig.patch.set_facecolor('#ffffff')
        ax.set_facecolor('#f8f9fa')
        outside = (vals < lcl) | (vals > ucl)
        ax.plot(x, vals, color='#5B9BD5', marker='o', linewidth=1.5, markersize=5)
        if outside.any():
            ax.scatter(x[outside], vals[outside], color='red', s=45, zorder=5, label='Outside control limits')
        for label, v, color, ls in [('UCL', ucl, 'red', '--'), ('CL', cl, 'green', '-'), ('LCL', lcl, 'red', '--')]:
            ax.axhline(v, color=color, linestyle=ls, linewidth=1.4, label=f'{label} = {v:.4f}')
        ax.set_title(name, fontweight='bold', fontsize=13)
        ax.set_xlabel('Observation (input order)', fontweight='bold')
        ax.set_ylabel(ylabel, fontweight='bold')
        ticks = x[::max(1, int(np.ceil(len(x)/20)))]
        ax.set_xticks(np.unique(np.r_[ticks, x[-1]]))
        ax.grid(axis='y', linestyle='--', alpha=.6)
        ax.legend(loc='upper left', bbox_to_anchor=(1.01, 1), fontsize=9)
        ax.margins(y=.15)
        fig.tight_layout()
        figures.append((name, fig))
        summary[name] = (int(outside.sum()), len(vals))
    return figures, summary

def generate_word_report(title, df_specs, fig, df_metrics, df_raw, synthetic=False, xr_figures=(), xr_note=None):
    doc = Document()
    doc.add_heading(title, 0)
    if synthetic:
        doc.add_paragraph("Synthetic simulation data — selected to meet specification and selected chart pointwise limits; not actual measured production data.")

    # 1. Specifications Table
    doc.add_heading('1. Specifications', level=1)
    doc.add_paragraph('Data Source: Simulation' if synthetic else 'Data Source: Manual Data Entry')
    t_specs = doc.add_table(rows=1, cols=len(df_specs.columns))
    t_specs.style = 'Table Grid'
    for i, col_name in enumerate(df_specs.columns):
        t_specs.cell(0, i).text = str(col_name)
    for row in df_specs.itertuples(index=False):
        row_cells = t_specs.add_row().cells
        for i, val in enumerate(row):
            row_cells[i].text = str(val)

    # 2. Chart
    doc.add_heading('2. Distribution State Chart', level=1)
    img_buf = io.BytesIO()
    fig.savefig(img_buf, format='png', bbox_inches='tight', dpi=300)
    img_buf.seek(0)
    doc.add_picture(img_buf, width=Inches(6.5))

    if xr_note:
        doc.add_paragraph(xr_note)
    for chart_name, chart_fig in xr_figures:
        doc.add_heading(chart_name, level=2)
        buf = io.BytesIO()
        chart_fig.savefig(buf, format="png", bbox_inches="tight", dpi=300)
        buf.seek(0)
        doc.add_picture(buf, width=Inches(6.5))

    # 3. Metrics Table
    doc.add_heading('3. Process Capability Summary', level=1)
    t_metrics = doc.add_table(rows=1, cols=len(df_metrics.columns))
    t_metrics.style = 'Table Grid'
    for i, col_name in enumerate(df_metrics.columns):
        t_metrics.cell(0, i).text = str(col_name)
    for row in df_metrics.itertuples(index=False):
        row_cells = t_metrics.add_row().cells
        for i, val in enumerate(row):
            row_cells[i].text = str(val)
            
    # 4. Input Data View Table
    doc.add_heading('4. Input Data View', level=1)
    t_raw = doc.add_table(rows=1, cols=len(df_raw.columns) + 1)
    t_raw.style = 'Table Grid'
    t_raw.cell(0, 0).text = "Row"
    for i, col_name in enumerate(df_raw.columns):
        t_raw.cell(0, i+1).text = str(col_name)
        
    for row_idx, row in enumerate(df_raw.itertuples(index=False)):
        row_cells = t_raw.add_row().cells
        row_cells[0].text = f"Row {row_idx + 1}"
        for i, val in enumerate(row):
            if pd.isna(val):
                row_cells[i+1].text = ""
            else:
                row_cells[i+1].text = f"{val:.4f}"
            
    doc_buf = io.BytesIO()
    doc.save(doc_buf)
    doc_buf.seek(0)
    return doc_buf

# ==========================================
# 1. STREAMLIT UI SETUP & SESSION STATE
# ==========================================
st.set_page_config(layout="wide", page_title="Process Capability & Distribution")

if "generate_clicked" not in st.session_state:
    st.session_state.generate_clicked = False
if "needs_update" not in st.session_state:
    st.session_state.needs_update = False

st.sidebar.header("Process Parameters")
report_title = st.sidebar.text_input("Report Title", value="Process Capability Analysis Report")

# --- TRỤC X TÙY CHỈNH TÊN ---
x_axis_label = st.sidebar.text_input("X-Axis Label (Tên trục X)", value="Measured Thickness (mm)")

st.sidebar.markdown("**Primary Standard**")
primary_standard_name = st.sidebar.text_input(
    "Primary Standard Name",
    value="YP"
)
primary_mode = st.sidebar.selectbox("Primary Limit Type", ("Two-sided", "Lower only", "Upper only"))
lsl = st.sidebar.number_input(
    "Primary LSL",
    value=0.330,
    format="%.3f",
    disabled=primary_mode == "Upper only"
)
usl = st.sidebar.number_input(
    "Primary USL",
    value=0.376,
    format="%.3f",
    disabled=primary_mode == "Lower only"
)
if primary_mode == "Upper only":
    lsl = None
if primary_mode == "Lower only":
    usl = None


st.sidebar.markdown("**Secondary / Reference Standard**")
secondary_standard_name = st.sidebar.text_input(
    "Secondary Standard Name",
    value="Reference Standard"
)
secondary_mode = st.sidebar.selectbox("Secondary Limit Type", ("Two-sided", "Lower only", "Upper only"))
secondary_lsl = st.sidebar.number_input(
    "Secondary LSL",
    value=0.320,
    format="%.3f",
    disabled=secondary_mode == "Upper only"
)
secondary_usl = st.sidebar.number_input(
    "Secondary USL",
    value=0.390,
    format="%.3f",
    disabled=secondary_mode == "Lower only"
)
if secondary_mode == "Upper only":
    secondary_lsl = None
if secondary_mode == "Lower only":
    secondary_usl = None


st.sidebar.markdown("---")
st.sidebar.header("Data Source")
data_source = st.sidebar.radio("Input Method:", ("Auto Generate (AI Target)", "Manual Data Entry"))

if data_source == "Auto Generate (AI Target)":
    sample_size = st.sidebar.number_input("Total Sample Size", value=75, step=1)
    st.sidebar.subheader("Target Capability (Grade A or higher)")
    target_cp_min = st.sidebar.number_input("Min Target Cp/Cpk", value=1.35) 
    target_cp_max = st.sidebar.number_input("Max Target Cp/Cpk", value=1.91)
    if primary_mode != "Two-sided":
        target_mean = st.sidebar.number_input("Target Mean (one-sided)", value=None, step=0.0001, format="%.4f", placeholder="Enter expected mean")
        st.sidebar.caption("Synthetic data only. Enter a mean above LSL or below USL. Std Dev is calculated automatically from Target Mean and target Cpk.")
else:
    st.sidebar.subheader("Paste Data")
    manual_input = st.sidebar.text_area("Raw Data Input (from Excel)", height=200)

if st.sidebar.button("Generate Reports"):
    st.session_state.generate_clicked = True
    st.session_state.needs_update = True

# ==========================================
# TASK 2: PROCESS CAPABILITY FORMULAS
# ==========================================
tab_analysis, tab_formulas = st.tabs([
    "1. Process Capability Analysis",
    "2. Process Capability Formulas"
])

with tab_formulas:
    st.header("2. Process Capability Formulas")
    st.subheader("製程能力指標的意義與判讀")
    st.markdown("""
| 指標 | 評估重點 | 判讀方式 |
|:---|:---|:---|
| **Ca（製程準確度）** | 製程平均值偏離規格中心多少？ | **越低越好。** 0% 表示平均值位於規格中心，100% 表示平均值已達規格上限或下限。 |
| **Cp（製程精密度）** | 相對於規格範圍，製程變異是否過大？ | **越高越好。** Cp 為 1.00 時，規格寬度等於 6 倍標準差。Cp 未考慮平均值是否偏移。 |
| **Cpk（製程能力指數）** | 同時考量平均值偏移與製程變異後，製程能否符合規格？ | **越高越好。** Cpk 為 1.00 時，平均值距離最近的規格界限為 3 倍標準差。若為負值，表示平均值已超出規格。 |
| **Cpl（下限製程能力指數）** | 平均值與規格下限（LSL）之間有多少餘裕？ | 數值越低，越需留意量測值低於規格下限的風險。 |
| **Cpu（上限製程能力指數）** | 平均值與規格上限（USL）之間有多少餘裕？ | 數值越低，越需留意量測值高於規格上限的風險。 |
""")
    st.markdown("""
**如何判斷改善方向？**

- **Cp 達標，但 Cpk 未達標**：優先確認平均值偏向哪一側，再調整製程，使平均值靠近規格中心。
- **Cp 未達標**：即使平均值回到規格中心，製程變異仍過大，應優先找出變異來源並降低波動。
""")
    st.caption(
        "雙邊規格取 Cpl 與 Cpu 中較小者作為 Cpk。單邊規格僅計算適用的 Cpl 或 Cpu 作為 Cpk，Ca 與 Cp 不適用。"
        "本程式採用整體樣本標準差，因此依一般區分組內與整體變異的定義，此處的 Cp、Cpk 分別相當於 Pp、Ppk。"
    )
    with st.expander("光澤度範例｜製程變異相同，為什麼 Cpk 會下降？"):
        st.markdown("""
假設光澤度規格為 **18–32 GU**，規格中心為 **25 GU**，兩組資料的標準差均為 **1.50 GU**。

| 平均值 | Ca | Cp | Cpk | 判讀 |
|:---|---:|---:|---:|:---|
| 25 GU | 0.00% | 1.56 | 1.56 | 平均值位於規格中心，距離上下限各 7 GU。 |
| 29 GU | 57.14% | 1.56 | 0.67 | 平均值偏高，距離規格上限僅剩 3 GU。 |

兩組資料的變異相同，因此 Cp 維持在 1.56。平均值由 25 GU 升至 29 GU 後，更接近規格上限，Cpk 因而降至 0.67。此時應優先查明光澤度偏高的原因。
""")
    st.divider()
    st.markdown("### 2.1 Basic Statistics")
    st.latex(r"\bar{x}=\frac{1}{n}\sum_{i=1}^{n}x_i")
    st.latex(r"s=\sqrt{\frac{\sum_{i=1}^{n}(x_i-\bar{x})^2}{n-1}}")
    st.caption("n = sample size; xᵢ = individual measurement; x̄ = sample mean; s = sample standard deviation (ddof=1).")
    st.markdown("### 2.2 Two-sided Specification Limits (LSL and USL)")
    st.latex(r"m=\frac{USL+LSL}{2},\qquad T=USL-LSL")
    st.latex(r"C_a=\frac{|\bar{x}-m|}{T/2}\times100\%")
    st.caption("Ca (Accuracy): absolute deviation from the specification midpoint relative to half the tolerance. Lower is better.")
    st.latex(r"C_p=\frac{USL-LSL}{6s}")
    st.caption("Cp (Precision): specification width relative to six sample standard deviations. Higher is better.")
    st.latex(r"C_{pl}=\frac{\bar{x}-LSL}{3s},\qquad C_{pu}=\frac{USL-\bar{x}}{3s}")
    st.latex(r"C_{pk}=\min(C_{pl},C_{pu})")
    st.caption("Cpk (Capability): distance to the nearer specification limit relative to three sample standard deviations.")
    st.markdown("**Example:** LSL = 420 MPa, USL = 480 MPa, Mean = 452 MPa, Std Dev = 5 MPa.")
    st.latex(r"C_a=\frac{|452-450|}{30}\times100\%=6.67\%")
    st.latex(r"C_p=\frac{60}{6\times5}=2.000")
    st.latex(r"C_{pk}=\min\left(\frac{32}{15},\frac{28}{15}\right)=1.867")
    st.markdown("### 2.3 One-sided Specification Limits")
    left, right = st.columns(2)
    with left:
        st.markdown("**Lower only (LSL)**")
        st.latex(r"C_{pk}=C_{pl}=\frac{\bar{x}-LSL}{3s}")
        st.write("Example: EL ≥ 25%, Mean = 30%, Std Dev = 1 percentage point.")
        st.latex(r"C_{pk}=\frac{30-25}{3\times1}=1.667")
    with right:
        st.markdown("**Upper only (USL)**")
        st.latex(r"C_{pk}=C_{pu}=\frac{USL-\bar{x}}{3s}")
        st.write("Example: Gloss ≤ 40 GU, Mean = 35 GU, Std Dev = 1 GU.")
        st.latex(r"C_{pk}=\frac{40-35}{3\times1}=1.667")
    st.info("Ca and Cp are N/A for one-sided specifications: there is no two-sided tolerance width or midpoint. A negative Cpk means the sample mean is outside the active specification.")
    st.markdown("### 2.4 Formula Comparison")
    st.table(pd.DataFrame({
        "Index": ["Ca", "Cp", "Cpl", "Cpu", "Cpk"],
        "Two-sided": ["Applicable", "Applicable", "Applicable", "Applicable", "min(Cpl, Cpu)"],
        "Lower only": ["N/A", "N/A", "Applicable", "N/A", "Cpl"],
        "Upper only": ["N/A", "N/A", "N/A", "Applicable", "Cpu"]
    }).set_index("Index"))
    st.markdown("### 2.5 Capability Grading (Current App Rules)")
    st.table(pd.DataFrame({
        "Grade": ["A+ (Excellent)", "A (Good)", "B (Fair)", "C (Poor)", "D (Inadequate)"],
        "Ca (%)": ["—", "0–12.5", ">12.5–25", ">25–50", ">50"],
        "Cp": ["—", "≥1.33", "1.00–<1.33", "0.67–<1.00", "<0.67"],
        "Cpk": ["≥1.67", "1.33–<1.67", "1.00–<1.33", "0.67–<1.00", "<0.67"]
    }).set_index("Grade"))
    st.markdown("### 2.6 Auto Generate (AI Target) — Simulation")
    st.latex(r"\sigma_{target}=\frac{USL-LSL}{6C_{p,target}}\quad\text{(two-sided)}")
    st.latex(r"\sigma_{target}=\frac{\mu_{target}-LSL}{3C_{pk,target}}\quad\text{(lower only)}")
    st.latex(r"\sigma_{target}=\frac{USL-\mu_{target}}{3C_{pk,target}}\quad\text{(upper only)}")
    st.caption("The app generates samples using the target parameters, then recalculates the indices using the actual generated sample mean and sample standard deviation.")
    st.warning("Indices require s > 0. This app uses overall sample standard deviation, so its Cp/Cpk values correspond to Pp/Ppk when the conventional within-subgroup definition of Cp/Cpk is used. Real process capability also requires a stable process and an appropriate distribution model. Synthetic data do not demonstrate actual production capability.")

    st.markdown("### 2.7 X-bar and R Control Chart Formulas")
    st.latex(r"\bar{x}_i=\frac{1}{n}\sum_{j=1}^{n}x_{ij},\qquad R_i=\max_j(x_{ij})-\min_j(x_{ij})")
    st.latex(r"\bar{\bar{x}}=\frac{1}{k}\sum_{i=1}^{k}\bar{x}_i,\qquad \bar R=\frac{1}{k}\sum_{i=1}^{k}R_i")
    st.markdown("**X-bar Chart**")
    st.latex(r"UCL=\bar{\bar{x}}+A_2\bar R,\quad CL=\bar{\bar{x}},\quad LCL=\bar{\bar{x}}-A_2\bar R")
    st.markdown("**R Chart**")
    st.latex(r"UCL=D_4\bar R,\quad CL=\bar R,\quad LCL=D_3\bar R")
    st.table(pd.DataFrame([(n, *c) for n,c in XR_CONSTANTS.items()], columns=["Subgroup size (n)", "A2", "D3", "D4"]).set_index("Subgroup size (n)"))
    st.caption("k = number of complete subgroups. Check R chart before X-bar. Limits are estimated from the displayed data, not LSL/USL. Real data must be in production order and form rational subgroups; simulated charts cannot establish actual stability.")

    st.markdown("### 2.8 Individual and Moving Range (I-MR) Control Chart Formulas")
    st.latex(r"MR_i=|x_i-x_{i-1}|,\quad \overline{MR}=\frac{1}{N-1}\sum_{i=2}^{N}MR_i")
    st.markdown("**Individual Chart (I)**")
    st.latex(r"UCL=\bar{x}+2.66\overline{MR},\quad CL=\bar{x},\quad LCL=\bar{x}-2.66\overline{MR}")
    st.markdown("**Moving Range Chart (MR)**")
    st.latex(r"UCL=3.267\overline{MR},\quad CL=\overline{MR},\quad LCL=0")
    st.caption("Use I-MR for individual measurements in production order. Use X-bar/R for rational subgroups. Check MR before I. Control limits are estimated from the data and are independent of specification limits.")

with tab_analysis:
    control_method = st.radio("Control Chart Method", ["I-MR Chart (Individual Measurement)", "X-bar & R Chart (Subgroup Measurement)"], key="spc_control_method")
    subgroup_size = 5
    if not control_method.startswith("I-MR"):
        subgroup_size = st.number_input("Subgroup Size (n)", min_value=2, max_value=10, value=5, step=1, key="xr_subgroup_size")
    # ==========================================
    # 2. XỬ LÝ DỮ LIỆU
    # ==========================================
    if st.session_state.generate_clicked:
    
        if (lsl is not None and usl is not None and usl <= lsl) or (secondary_lsl is not None and secondary_usl is not None and secondary_usl <= secondary_lsl):
            st.error("Input Error: USL must be greater than LSL.")
            st.stop()
        
        two_sided = lsl is not None and usl is not None
        center = (usl + lsl) / 2 if two_sided else None
        tolerance = usl - lsl if two_sided else None
    
        if data_source == "Auto Generate (AI Target)":
            settings = (lsl, usl, secondary_lsl, secondary_usl, sample_size,
                        target_cp_min, target_cp_max, target_mean if not two_sided else None,
                        control_method, int(subgroup_size))
            if st.session_state.get("simulation_settings") != settings:
                st.session_state.needs_update = True
        if st.session_state.needs_update:
            raw_data = None
        
            # --- DATA GENERATION (AUTO) ---
            if data_source == "Auto Generate (AI Target)":
                if sample_size < 2 or not (0 < target_cp_min <= target_cp_max) or (not two_sided and target_cp_max < 1.33):
                    st.error("Invalid sample size or target capability range.")
                    st.stop()
                if not two_sided:
                    if target_mean is None or not np.isfinite(target_mean):
                        st.error("Please enter a valid Target Mean for one-sided simulation.")
                        st.stop()
                    mean_distance = target_mean - lsl if lsl is not None else usl - target_mean
                    if not np.isfinite(mean_distance) or mean_distance <= 0:
                        st.error("Target Mean must be greater than LSL or less than USL, according to the active limit.")
                        st.stop()
                if not control_method.startswith("I-MR") and sample_size < 2 * subgroup_size:
                    st.error("X-bar/R requires at least two complete subgroups.")
                    st.stop()
                lower_bounds = [b for b in (lsl, secondary_lsl) if b is not None]
                upper_bounds = [b for b in (usl, secondary_usl) if b is not None]
                if lower_bounds and upper_bounds and max(lower_bounds) >= min(upper_bounds):
                    st.error("Primary and reference limits leave no positive-width feasible interval.")
                    st.stop()
                max_attempts = 10000
                for attempt in range(max_attempts):
                    t_cp = np.random.uniform(target_cp_min, target_cp_max)
                    if two_sided:
                        t_sigma = tolerance / (6 * t_cp)
                        max_off = 0.12 * (tolerance / 2) 
                        t_mean = center + np.random.choice([-1, 1]) * np.random.uniform(0.00, max_off)
                    else:
                        t_mean = target_mean
                        t_sigma = mean_distance / (3 * t_cp)

                    temp_raw = np.random.normal(loc=t_mean, scale=t_sigma, size=int(sample_size))
                    if not two_sided:
                        temp_raw = temp_raw - np.mean(temp_raw) + t_mean
                    temp_raw = np.round(temp_raw, 4)
                
                    c_mean = np.mean(temp_raw)
                    c_std = np.std(temp_raw, ddof=1)
                
                    if c_std == 0: 
                        continue
                    
                    if two_sided:
                        cp_v = tolerance / (6 * c_std)
                        cpk_v = min((usl - c_mean), (c_mean - lsl)) / (3 * c_std)
                        ca_v = (abs(c_mean - center) / (tolerance / 2)) * 100
                    
                        accepted = (cp_v >= 1.33) and (cpk_v >= 1.33) and (ca_v <= 12.5) and (cp_v <= target_cp_max + 0.1)
                    else:
                        cpk_v = (c_mean - lsl) / (3 * c_std) if lsl is not None else (usl - c_mean) / (3 * c_std)
                        accepted = max(1.33, target_cp_min) <= cpk_v <= target_cp_max

                    if accepted and simulation_passes_limits(temp_raw, control_method, int(subgroup_size), lsl, usl, secondary_lsl, secondary_usl):
                        raw_data = temp_raw
                        break
            
                if raw_data is None:
                    st.error("No synthetic draw met capability, specification and selected chart limits after 10,000 attempts. Review the limits, target mean, sample size or capability range.")
                    st.stop()
        
            # --- DATA PROCESSING (MANUAL) ---
            else:
                if not manual_input.strip():
                    st.warning("Please paste some data in the text area first.")
                    st.stop()
                try:
                    parsed = [float(x.strip()) for x in re.split(r'[,\n\t ]+', manual_input) if x.strip()]
                    raw_data = np.round(np.array(parsed), 4)
                
                    if len(raw_data) < 10:
                        st.error("Insufficient data for analysis. Need at least 10 data points.")
                        st.stop()
                except ValueError:
                    st.error("Format Error: Input must be numeric.")
                    st.stop()
                
            st.session_state.simulation_settings = settings if data_source == "Auto Generate (AI Target)" else None
            st.session_state.raw_data = raw_data
            st.session_state.raw_data_source = data_source
            st.session_state.needs_update = False

        if st.session_state.get("raw_data_source") != data_source:
            st.info("Input method changed. Click Generate Reports to analyze the new data source.")
            st.stop()
        raw_data = st.session_state.raw_data
        synthetic = st.session_state.get("raw_data_source", data_source) == "Auto Generate (AI Target)"

        # ==========================================
        # 3. TÍNH TOÁN NĂNG LỰC QUÁ TRÌNH
        # ==========================================
        raw_mean = np.mean(raw_data)
        raw_std = np.std(raw_data, ddof=1)
        if not np.isfinite(raw_data).all() or not np.isfinite(raw_std) or raw_std <= 0:
            st.error("Capability analysis requires finite data and a positive sample standard deviation.")
            st.stop()
        raw_cp = tolerance / (6 * raw_std) if two_sided else None
        raw_cpk = min((usl - raw_mean), (raw_mean - lsl)) / (3 * raw_std) if two_sided else ((raw_mean - lsl) / (3 * raw_std) if lsl is not None else (usl - raw_mean) / (3 * raw_std))
        raw_ca_val = (abs(raw_mean - center) / (tolerance / 2)) * 100 if two_sided else None

        # ==========================================
        # 4. HIỂN THỊ UI BÁO CÁO
        # ==========================================
        st.markdown(f"<h1 style='text-align: center; color: #2F5597;'>{report_title}</h1>", unsafe_allow_html=True)
        st.markdown("---")
    
        if synthetic:
            st.caption("Synthetic data selected to pass specification limits and the selected charts’ pointwise control limits. Not actual measured production data; not evidence of process stability.")
        st.markdown("### Specifications")
        st.caption("Data Source: Simulation" if synthetic else "Data Source: Manual Data Entry")
    
        def spec_display(name, lower, upper):
            if lower is not None and upper is not None:
                return f"{name} (+/-{(upper-lower)/2:.3f})", f"{lower:.3f} ~ {upper:.3f}"
            if lower is not None:
                return f"{name} (Lower only)", f"≥ {lower:.3f}"
            return f"{name} (Upper only)", f"≤ {upper:.3f}"

        primary_heading, primary_value = spec_display(primary_standard_name, lsl, usl)
        secondary_heading, secondary_value = spec_display(secondary_standard_name, secondary_lsl, secondary_usl)
        df_specs = pd.DataFrame({primary_heading: [primary_value], secondary_heading: [secondary_value]})
        st.table(df_specs)
    
        # --- BIỂU ĐỒ PHÂN BỐ CẢI TIẾN ---
        fig_dist, ax_dist = plt.subplots(figsize=(11, 7))
        fig_dist.patch.set_facecolor('#ffffff')
        ax_dist.set_facecolor('#f8f9fa')
    
        active_limits = [v for v in (lsl, usl, secondary_lsl, secondary_usl) if v is not None]
        if two_sided and secondary_lsl is not None and secondary_usl is not None and secondary_lsl <= lsl <= usl <= secondary_usl:
            plot_min = min(secondary_lsl, raw_data.min()) - (raw_std * 2)
            plot_max = max(secondary_usl, raw_data.max()) + (raw_std * 2)
        else:
            plot_min = min([raw_data.min()] + active_limits) - (raw_std * 2)
            plot_max = max([raw_data.max()] + active_limits) + (raw_std * 2)
    
        counts, bins, patches = ax_dist.hist(raw_data, bins=18, 
                                             color='#5B9BD5', edgecolor='white', linewidth=1.2, alpha=0.85, zorder=2)
    
        bin_width = bins[1] - bins[0]
        x_ax2 = np.linspace(plot_min, plot_max, 200)
        y_norm_scaled = stats.norm.pdf(x_ax2, raw_mean, raw_std) * len(raw_data) * bin_width
        ax_dist.plot(x_ax2, y_norm_scaled, color='#2F5597', linewidth=2.5, zorder=3)
    
        ax_dist.grid(axis='y', linestyle='--', alpha=0.6, zorder=1)
    
        # === GIẢI QUYẾT LỖI ĐÈ NHÃN BẰNG CÁCH NỚI RỘNG TRỤC Y VÀ PHÂN TẦNG (STAGGERING) ===
        y_max = ax_dist.get_ylim()[1]
        ax_dist.set_ylim(0, y_max * 1.30)  # Tăng thêm 30% khoảng không phía trên biểu đồ
    
        text_y_center = y_max * 1.15  # Tầng 1: YP Center (Cao nhất)
        text_y_top = y_max * 0.90     # Tầng 2: YP Limits (Thấp hơn hộp Stats)
        text_y_mid = y_max * 0.70     # Tầng 3: Secondary Limits
    
        bbox_center = dict(boxstyle="round,pad=0.3", fc="#e6ffe6", ec="green", alpha=0.9)
        bbox_yp = dict(boxstyle="round,pad=0.3", fc="#ffe6e6", ec="red", alpha=0.9)
        bbox_secondary = dict(boxstyle="round,pad=0.3", fc="#e6f2ff", ec="blue", alpha=0.9)
    
        # Vẽ Center
        if center is not None:
            ax_dist.axvline(center, color='green', linestyle='-', linewidth=1.5, alpha=0.8, zorder=4)
            ax_dist.text(center, text_y_center, f'{primary_standard_name} Center', color='darkgreen', 
                         ha='center', va='bottom', fontsize=10, fontweight='bold', bbox=bbox_center, zorder=5)

        # Vẽ YP Limits
        if lsl is not None:
            ax_dist.axvline(lsl, color='red', linestyle='--', linewidth=1.5, zorder=4)
            ax_dist.text(lsl, text_y_top, f'{primary_standard_name} LSL\nLower', color='darkred', 
                         ha='center', va='top', fontsize=9, fontweight='bold', bbox=bbox_yp, zorder=5)
    
        if usl is not None:
            ax_dist.axvline(usl, color='red', linestyle='--', linewidth=1.5, zorder=4)
            ax_dist.text(usl, text_y_top, f'{primary_standard_name} USL\nUpper', color='darkred', 
                         ha='center', va='top', fontsize=9, fontweight='bold', bbox=bbox_yp, zorder=5)

        # Vẽ Secondary Limits
        if secondary_lsl is not None:
            ax_dist.axvline(secondary_lsl, color='blue', linestyle='-.', linewidth=1.5, zorder=4)
            ax_dist.text(secondary_lsl, text_y_mid, f'{secondary_standard_name} LSL\nLower', color='darkblue', 
                         ha='center', va='bottom', fontsize=9, fontweight='bold', bbox=bbox_secondary, zorder=5)
    
        if secondary_usl is not None:
            ax_dist.axvline(secondary_usl, color='blue', linestyle='-.', linewidth=1.5, zorder=4)
            ax_dist.text(secondary_usl, text_y_mid, f'{secondary_standard_name} USL\nUpper', color='darkblue', 
                         ha='center', va='bottom', fontsize=9, fontweight='bold', bbox=bbox_secondary, zorder=5)

        # Stats Box an toàn ở góc phải trên cùng
        stats_text = f"Mean = {raw_mean:.4f}\nStd. Dev. = {raw_std:.4f}\nN = {len(raw_data)}"
        ax_dist.text(0.98, 0.96, stats_text, transform=ax_dist.transAxes,
                     fontsize=11, va='top', ha='right',
                     bbox=dict(boxstyle='square,pad=0.5', facecolor='white', edgecolor='gray', alpha=0.9), zorder=6)

        ax_dist.set_xlim(plot_min, plot_max)
    
        # --- ÁP DỤNG TRỤC X TÙY CHỈNH VÀO BIỂU ĐỒ ---
        ax_dist.set_xlabel(x_axis_label, fontsize=12, fontweight='bold', labelpad=15)
        ax_dist.set_ylabel('Number of Steel Coils', fontsize=12, fontweight='bold', labelpad=15)
    
        st.pyplot(fig_dist)
        chart_buf = io.BytesIO()
        fig_dist.savefig(chart_buf, format="png", bbox_inches="tight", dpi=300)
        st.download_button(
            label="📥 Download Chart (PNG)",
            data=chart_buf.getvalue(),
            file_name=f"{sanitize_filename(report_title)}_Chart{'_Simulation' if synthetic else ''}.png",
            mime="image/png",
            key="download_distribution_png"
        )
    
        st.markdown("---")
        st.markdown("### SPC Control Charts")
        if control_method.startswith("I-MR"):
            xr_figures, imr_summary = build_imr_charts(raw_data, synthetic)
            xr_note = (f"I-MR: {len(raw_data)} individual observations and {len(raw_data)-1} moving ranges. "
                       "Input order is preserved. Use actual production order for real data; statistical control limits are not specification limits.")
            st.caption(xr_note)
            if len(raw_data) < 20:
                st.warning("Fewer than 20 observations: control limits are preliminary.")
            if not xr_figures:
                st.warning("I-MR requires at least two observations and a positive average moving range.")
            if imr_summary is not None:
                i_count, i_total = imr_summary["Individual Control Chart (I)"]
                mr_count, mr_total = imr_summary["Moving Range Chart (MR)"]
                st.caption(f"Outside control limits: I = {i_count}/{i_total}; MR = {mr_count}/{mr_total}. Check MR chart first.")
        else:
            xr_figures, xr_summary, remainder = build_xr_charts(raw_data, int(subgroup_size), synthetic)
            k = len(raw_data) // int(subgroup_size)
            xr_note = (f"Consecutive subgroups: n={subgroup_size}, k={k}. "
                       f"Incomplete final subgroup: {remainder} observation(s) excluded from X-bar/R only. "
                       "Use rational subgroups in actual production order; statistical control limits are not specification limits.")
            st.caption(xr_note)
            if k < 20:
                st.warning("Fewer than 20 complete subgroups: control limits are preliminary.")
            if not xr_figures:
                st.warning("X-bar/R charts require at least two complete subgroups and positive average range.")
            if xr_summary is not None:
                st.caption(f"Outside control limits: X-bar = {int(xr_summary['X-bar Control Chart OOC'].sum())}/{k}; R = {int(xr_summary['R Control Chart OOC'].sum())}/{k}. Check R chart first.")
        for chart_name, chart_fig in xr_figures:
            st.pyplot(chart_fig)
            buf = io.BytesIO()
            chart_fig.savefig(buf, format="png", bbox_inches="tight", dpi=300)
            st.download_button(f"📥 Download {chart_name} (PNG)", data=buf.getvalue(),
                               file_name=f"{sanitize_filename(report_title)}_{chart_name.replace(' ', '_')}{'_Simulation' if synthetic else ''}.png",
                               mime="image/png", key=f"download_{chart_name}")
        st.markdown("---")
        st.markdown("### Process Capability Summary Table")
    
        df_metrics = pd.DataFrame({
            "Sample Size (N)": [len(raw_data)],
            f"{primary_standard_name} LSL": [f"{lsl:.3f}" if lsl is not None else "N/A"],
            f"{primary_standard_name} USL": [f"{usl:.3f}" if usl is not None else "N/A"],
            "Mean": [f"{raw_mean:.4f}"],
            "Std Dev": [f"{raw_std:.5f}"],
            "Accuracy (Ca)": [f"{raw_ca_val:.2f}%" if raw_ca_val is not None else "N/A"],
            "Precision (Cp)": [f"{raw_cp:.3f}" if raw_cp is not None else "N/A"],
            "Capability (Cpk)": [f"{raw_cpk:.3f}"],
            "Ca Grade": [get_ca_grade(raw_ca_val) if raw_ca_val is not None else "N/A"],
            "Cp Grade": [get_cp_grade(raw_cp) if raw_cp is not None else "N/A"],
            "Cpk Grade": [get_cpk_grade(raw_cpk)]
        })
    
        st.dataframe(df_metrics, hide_index=True, use_container_width=True)
        if not two_sided:
            st.caption("One-sided capability: Cpk = " + ("Cpl (lower limit)" if lsl is not None else "Cpu (upper limit)") + ". Cp and Ca are not applicable.")

        # --- INPUT DATA VIEW ---
        st.markdown("---")
        st.markdown("### Input Data View")
        st.write(f"Total samples recorded: **{len(raw_data)}**")
    
        cols = min(10, len(raw_data))
        rows = int(np.ceil(len(raw_data) / cols))
        padded_data = np.pad(raw_data, (0, (cols * rows) - len(raw_data)), constant_values=np.nan)
        df_raw_view = pd.DataFrame(padded_data.reshape(rows, cols))
        df_raw_view.columns = [f"Col {i+1}" for i in range(cols)]
        df_raw_view.index = [f"Row {i+1}" for i in range(rows)]
    
        st.dataframe(df_raw_view.style.format("{:.4f}", na_rep=""), use_container_width=True)
    
        # --- WORD EXPORT ---
        st.markdown("<br>", unsafe_allow_html=True)
        word_file = generate_word_report(report_title, df_specs, fig_dist, df_metrics, df_raw_view, synthetic=synthetic, xr_figures=xr_figures, xr_note=xr_note)
    
        st.download_button(
            label="📥 Download Report (Word)",
            data=word_file.getvalue(),
            file_name=f"{sanitize_filename(report_title)}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            type="primary"
        )

        plt.close(fig_dist)
        for _, chart_fig in xr_figures:
            plt.close(chart_fig)
