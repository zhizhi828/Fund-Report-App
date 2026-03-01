import streamlit as st
import pandas as pd
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
import matplotlib.patheffects as pe
import numpy as np
import io
import datetime
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

st.set_page_config(page_title="霆泉量化 - 报告生成系统", layout="wide")

# ================= 1. 完整历史数据加载 =================
@st.cache_data
def load_history():
    csv_data = """Date,柏霖,同道,同行,同欣,稳心
2026-02-13,0.9998,1.6373,1.3238,1.4837,1.5510
2026-02-06,0.9999,1.6501,1.3388,1.4787,1.5368
2026-01-29,1.0000,1.6632,1.3397,1.4862,1.5640
2026-01-23,nan,1.6795,1.3512,1.5266,1.5946
2026-01-16,nan,1.6216,1.3166,1.4763,1.5444
2026-01-09,nan,1.6100,1.3218,1.4637,1.5347
2025-12-31,nan,1.5372,1.2539,1.3628,1.4436
2025-12-26,nan,1.5407,1.2565,1.3720,1.4442
2025-12-19,nan,1.4989,1.2373,1.3186,1.3962
2025-12-12,nan,1.4859,1.2378,1.3088,1.3960
2025-12-05,nan,1.4833,1.2346,1.3155,1.3922
2025-11-28,nan,1.4822,1.2328,1.3051,1.3843
2025-11-21,nan,1.4536,1.2082,1.2499,1.3458
2025-11-14,nan,1.5071,1.2606,1.3428,1.4182
2025-11-07,nan,1.4774,1.2365,1.3176,1.4001
2025-10-31,nan,1.4476,1.2174,1.2857,1.3845
2025-10-24,nan,1.4443,1.2135,1.2723,1.3645
2025-10-17,nan,1.4429,1.2093,1.2414,1.3344
2025-10-10,nan,1.4570,1.2256,1.2695,1.3845
2025-09-30,nan,1.4635,1.2279,1.2703,1.3910
2025-09-26,nan,1.4445,1.2142,1.2477,1.3600
2025-09-19,nan,1.4541,1.2170,1.2526,1.3595
2025-09-12,nan,1.4529,1.2132,1.2492,1.3535
2025-09-05,nan,1.4176,1.1924,1.2141,1.3189
2025-08-29,nan,1.4516,1.2038,1.2397,1.3463
2025-08-22,nan,1.4513,1.2043,1.2425,1.3384
2025-08-15,nan,1.4123,1.1864,1.2127,1.2919
2025-08-08,nan,1.3368,1.1416,1.1628,1.2302
2025-08-01,nan,1.3071,1.1250,1.1274,1.1936
2025-07-25,nan,1.3134,1.1318,1.1322,1.2021
2025-07-18,nan,1.2995,1.1211,1.1102,1.1706
2025-07-11,nan,1.2942,1.1159,1.1041,1.1557
2025-07-04,nan,1.2664,1.0974,1.0760,1.1192
2025-06-27,nan,1.2703,1.0936,1.0714,1.1113
2025-06-20,nan,1.2228,1.0532,1.0363,1.0542
2025-06-13,nan,1.2415,1.0671,1.0570,1.0679
2025-06-06,nan,1.2318,1.0648,1.0494,1.0696
2025-05-30,nan,1.2194,1.0550,1.0260,1.0462
2025-05-23,nan,1.2109,1.0443,1.0219,1.0000
2025-05-16,nan,1.2190,1.0436,1.0298,nan
2025-05-09,nan,1.2132,1.0305,1.0189,nan
2025-04-30,nan,1.1897,1.0118,1.0069,nan
2025-04-25,nan,1.1983,1.0297,1.0142,nan
2025-04-18,nan,1.2024,1.0374,1.0123,nan
2025-04-11,nan,1.1802,1.0112,1.0041,nan
2025-04-03,nan,1.2013,1.0371,1.0215,nan
2025-03-28,nan,1.2078,1.0432,1.0296,nan
2025-03-21,nan,1.2355,1.0632,1.0498,nan
2025-03-14,nan,1.2828,1.1165,1.0971,nan
2025-03-07,nan,1.2914,1.1300,1.1141,nan
2025-02-28,nan,1.2850,1.1231,1.1065,nan
2025-02-21,nan,1.2965,1.1334,1.1111,nan
2025-02-14,nan,1.2668,1.1036,1.0746,nan
2025-02-07,nan,1.2378,1.0566,1.0506,nan
2025-01-27,nan,1.2094,1.0201,1.0126,nan
2025-01-24,nan,1.2207,1.0253,1.0270,nan
2025-01-17,nan,1.2249,1.0445,1.0318,nan
2025-01-10,nan,1.2111,1.0312,1.0119,nan
2025-01-03,nan,1.2316,1.0567,1.0322,nan"""
    df = pd.read_csv(io.StringIO(csv_data))
    df['Date'] = pd.to_datetime(df['Date'])
    df.replace('nan', np.nan, inplace=True)
    for col in ['柏霖', '同道', '同行', '同欣', '稳心']:
        df[col] = pd.to_numeric(df[col], errors='coerce')
    return df.sort_values('Date', ascending=False).reset_index(drop=True)

if 'df_hist' not in st.session_state:
    st.session_state.df_hist = load_history()

# ================= 网页布局与交互 =================
st.title("📈 霆泉量化周报自动生成系统")

col1, col2 = st.columns([1, 1])

with col1:
    st.subheader("1. 录入最新一期净值 (可选)")
    with st.form("add_data_form"):
        new_date = st.date_input("报告日期", datetime.date.today())
        col_a, col_b = st.columns(2)
        v1 = col_a.number_input("柏霖 净值", value=0.0000, format="%.4f")
        v2 = col_b.number_input("同道 净值", value=0.0000, format="%.4f")
        v3 = col_a.number_input("同行 净值", value=0.0000, format="%.4f")
        v4 = col_b.number_input("同欣 净值", value=0.0000, format="%.4f")
        v5 = col_a.number_input("稳心 净值", value=0.0000, format="%.4f")
        
        submitted = st.form_submit_button("📥 将新数据加入历史明细")
        if submitted:
            new_row = pd.DataFrame({
                'Date': [pd.to_datetime(new_date)],
                '柏霖': [v1 if v1 != 0 else np.nan],
                '同道': [v2 if v2 != 0 else np.nan],
                '同行': [v3 if v3 != 0 else np.nan],
                '同欣': [v4 if v4 != 0 else np.nan],
                '稳心': [v5 if v5 != 0 else np.nan]
            })
            st.session_state.df_hist = pd.concat([new_row, st.session_state.df_hist]).drop_duplicates(subset=['Date'], keep='first')
            st.session_state.df_hist = st.session_state.df_hist.sort_values('Date', ascending=False).reset_index(drop=True)
            st.success(f"{new_date} 的数据已更新至底层表！")

with col2:
    st.subheader("2. 编辑本周业绩汇总表 (直接在表格里修改)")
    # 初始化业绩汇总表格数据
    summary_data = pd.DataFrame({
        "产品名称": ["柏霖", "同道", "同行", "同欣", "稳心"],
        "本周涨跌": ["-0.01%", "-0.78%", "-1.12%", "0.34%", "0.92%"],
        "今年以来": ["-", "1.70%", "0.15%", "1.37%", "1.06%"],
        "成立以来": ["-0.02%", "63.73%", "32.38%", "48.37%", "55.10%"]
    })
    edited_summary = st.data_editor(summary_data, hide_index=True, use_container_width=True)

st.subheader("3. 编辑本周点评 (Market Review)")
review_text = st.text_area("请在此输入周报点评正文：", height=120, value="【市场纵览】\n本周市场整体维持震荡格局，结构性机会仍然存在，资金风格偏向业绩确定性方向。\n【各产品运行复盘】\n柏霖：本周净值表现平稳，策略延续既有配置节奏。\n同道：本周净值表现平稳，策略延续既有配置节奏。\n同行：本周净值表现平稳，策略延续既有配置节奏。\n同欣：本周净值表现平稳，策略延续既有配置节奏。\n稳心：本周净值表现平稳，策略延续既有配置节奏。")

# ================= 报表生成核心逻辑 =================
st.divider()
st.subheader("4. 确认无误后，生成最终文档")

def create_word_report():
    # 画图
    df_plot = st.session_state.df_hist.sort_values('Date').copy()
    plt.rcParams['font.sans-serif'] = ['Arial Unicode MS']
    plt.rcParams['axes.unicode_minus'] = False
    fig, ax = plt.subplots(figsize=(10, 4.5), dpi=250)
    colors = ['#C00000', '#1F497D', '#E37222', '#009688', '#673AB7']
    labels = ['柏霖', '同道', '同行', '同欣', '稳心']
    for i, col in enumerate(labels):
        series = df_plot.dropna(subset=[col])
        path_eff = [pe.SimpleLineShadow(offset=(1, -1), alpha=0.3, shadow_color='gray'), pe.Normal()]
        ax.plot(series['Date'], series[col], color=colors[i], label=col, 
                linewidth=3.5, solid_joinstyle='miter', path_effects=path_eff)

    ax.set_title('各产品最新净值走势图', fontsize=16, fontweight='bold', pad=15)
    ax.set_ylabel('单位净值', fontsize=12)
    ax.grid(True, axis='y', linestyle='-', color='#E0E0E0')
    ax.xaxis.set_major_formatter(mdates.DateFormatter('%Y-%m'))
    ax.spines['top'].set_visible(False)
    ax.spines['right'].set_visible(False)
    ax.legend(loc='upper left', frameon=True, ncol=5)
    plt.tight_layout()
    
    img_stream = io.BytesIO()
    plt.savefig(img_stream, format='png')
    img_stream.seek(0)
    plt.close()

    # 排版 Word
    doc = Document()
    def set_bg(cell, color):
        shd = OxmlElement('w:shd')
        shd.set(qn('w:fill'), color)
        cell._tc.get_or_add_tcPr().append(shd)

    def set_cell_text(cell, text, color_code=None, bold=False):
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(text)
        if bold: run.bold = True
        if color_code:
            run.font.color.rgb = RGBColor.from_string(color_code)

    # 标题
    doc.add_heading('霆泉量化周报', 0).alignment = 1
    report_date_str = new_date.strftime('%Y.%m.%d')
    doc.add_paragraph(f'发布日期：{report_date_str}\n').alignment = 1

    # 图表
    doc.add_heading('一、 最新净值走势图', level=1)
    doc.add_paragraph().add_run().add_picture(img_stream, width=Inches(6.0))

    # 业绩汇总表
    doc.add_heading('二、 产品业绩汇总', level=1)
    t1 = doc.add_table(rows=6, cols=4)
    t1.style = 'Light Grid Accent 1'
    headers = ["产品名称", "本周涨跌", "今年以来", "成立以来"]
    for i, h in enumerate(headers):
        cell = t1.rows[0].cells[i]
        set_cell_text(cell, h, color_code="FFFFFF", bold=True)
        set_bg(cell, "1F497D")

    for r_idx, row in edited_summary.iterrows():
        for c_idx, col_name in enumerate(headers):
            val = str(row[col_name])
            color = None
            if '%' in val and val != '-':
                try:
                    num = float(val.replace('%', ''))
                    if num > 0: color = "C00000" # 红
                    elif num < 0: color = "00B050" # 绿
                except: pass
            set_cell_text(t1.rows[r_idx+1].cells[c_idx], val, color_code=color)
        if (r_idx+1) % 2 == 0:
            for cell in t1.rows[r_idx+1].cells: set_bg(cell, "F2F2F2")

    # 本周点评
    doc.add_heading('三、 本周点评', level=1)
    lines = review_text.split('\n')
    for line in lines:
        if line.startswith('【'):
            doc.add_paragraph(line).bold = True
        else:
            p = doc.add_paragraph(line)
            if '：' in line and not line.startswith('本周'):
                p.style = 'List Bullet'

    # 历史附表
    doc.add_heading('\n四、 净值附表（倒序）', level=1)
    df_hist_print = st.session_state.df_hist
    t2 = doc.add_table(rows=len(df_hist_print) + 1, cols=6)
    t2.style = 'Light Grid Accent 1'
    headers2 = ['日期', '柏霖', '同道', '同行', '同欣', '稳心']
    for i, h in enumerate(headers2):
        cell = t2.rows[0].cells[i]
        set_cell_text(cell, h, color_code="FFFFFF", bold=True)
        set_bg(cell, "1F497D")

    for idx, row in df_hist_print.iterrows():
        r = idx + 1
        set_cell_text(t2.rows[r].cells[0], row['Date'].strftime('%Y-%m-%d'))
        for c_idx, col_name in enumerate(['柏霖', '同道', '同行', '同欣', '稳心']):
            val = row[col_name]
            text = f"{val:.4f}" if pd.notna(val) else "-"
            set_cell_text(t2.rows[r].cells[c_idx+1], text)
        if r % 2 == 0:
            for cell in t2.rows[r].cells: set_bg(cell, "F2F2F2")

    bio = io.BytesIO()
    doc.save(bio)
    bio.seek(0)
    return bio

if st.button("🌟 一键生成并下载专业版周报", use_container_width=True, type="primary"):
    word_file = create_word_report()
    st.download_button(
        label="📥 点击下载完整的 .docx 报告文件",
        data=word_file,
        file_name=f"霆泉量化周报_{new_date.strftime('%Y%m%d')}.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        use_container_width=True
    )