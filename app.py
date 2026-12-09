import os
import io
import re
import zipfile
import streamlit as st
import pandas as pd
import plotly.express as px
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.font_manager as fm
from matplotlib.backends.backend_pdf import PdfPages
from matplotlib.patches import FancyBboxPatch
from datetime import date, datetime
from zoneinfo import ZoneInfo

# 設定網頁版面
st.set_page_config(
    page_title="範疇一經費監控與管理儀表板",
    page_icon="💰",
    layout="wide"
)

FILE_DETAIL = '114~115年度_範疇一經費支用紀錄明細.xlsx'
FILE_BUDGET = '★範疇一經費115.08(8.27經服中心公佈).xlsx'

@st.cache_data
def load_data():
    df_summary = pd.read_excel(FILE_DETAIL, sheet_name='業務費總表')
    df_detail = pd.read_excel(FILE_DETAIL, sheet_name='明細表 ')
    df_capital = pd.read_excel(FILE_DETAIL, sheet_name='資本門')
    df_rent = pd.read_excel(FILE_DETAIL, sheet_name='業務費-租金')

    try:
        df_personnel_biz = pd.read_excel(FILE_DETAIL, sheet_name='業務費-人事費')
    except Exception:
        df_personnel_biz = pd.DataFrame()

    return df_summary, df_detail, df_capital, df_rent, df_personnel_biz

try:
    df_summary, df_detail, df_capital, df_rent, df_personnel_biz = load_data()
except Exception as e:
    st.error(f"讀取 Excel 檔案發生錯誤: {e}")
    st.stop()

# ==================== 🔒 密碼登入驗證保護 ====================
CORRECT_PASSWORD = "14379"

if "authenticated" not in st.session_state:
    st.session_state["authenticated"] = False

if not st.session_state["authenticated"]:
    st.title("🔒 範疇一經費管理系統 - 請先登入")
    st.markdown("本系統包含計畫經費機敏資料，請輸入存取密碼以繼續。")

    password_input = st.text_input("請輸入系統訪問密碼：", type="password")

    if st.button("登入系統"):
        if password_input == CORRECT_PASSWORD:
            st.session_state["authenticated"] = True
            st.rerun()
        else:
            st.error("❌ 密碼錯誤，請重新輸入。")

    st.stop()

# ==================== 初始化 Session State 用於即時記帳 ====================
if 'new_expenses' not in st.session_state:
    st.session_state['new_expenses'] = []

now_tw = datetime.now(ZoneInfo("Asia/Taipei")).strftime("%Y/%m/%d %H:%M")

# ==================== 圓環圖建立函式（保留比例數字，游標指過去顯示詳細金額） ====================
def make_donut(title, spent, budget, color_done, height=220, title_size=14, center_size=16, show_legend=False):
    rem = max(budget - spent, 0.0)
    pct = (spent / budget * 100) if budget > 0 else 0.0
    fig = px.pie(
        pd.DataFrame({
            '狀態': ['已核銷進度', '剩餘可用額度'],
            '金額': [spent, rem]
        }),
        names='狀態',
        values='金額',
        hole=0.65,
        color='狀態',
        color_discrete_map={'已核銷進度': color_done, '剩餘可用額度': '#3a3d42'},
        title=title
    )
    fig.update_traces(
        textinfo='percent',
        textfont_size=max(center_size - 3, 11),
        hovertemplate='<b>%{label}</b><br>金額：NT$ %{value:,.0f}<br>比例：%{percent}<extra></extra>'
    )
    fig.add_annotation(
        text=f"<b>{pct:.1f}%</b>",
        x=0.5, y=0.5, font_size=center_size, showarrow=False
    )
    fig.update_layout(
        height=height,
        showlegend=show_legend,
        title=dict(font=dict(size=title_size), x=0.5, xanchor='center'),
        margin=dict(t=42, b=12, l=12, r=12)
    )
    return fig

def sort_items_by_pct_desc(items):
    def _key(item):
        _, sp, bg, _ = item
        pct = (sp / bg * 100.0) if bg > 0 else 0.0
        return (-pct, item[0])
    return sorted(items, key=_key)

def extract_rent_months(df_rent_sub, pattern, fallback="尚無"):
    matched = df_rent_sub[df_rent_sub['品名'].astype(str).str.contains(pattern, na=False)]
    active = matched[matched['核銷金額'] > 0]
    if active.empty:
        return fallback

    months = []
    for item_name in active['品名'].astype(str):
        m = re.match(r'^(.+?)(?:-?租金|-?租機)', item_name.strip())
        prefix = m.group(1).strip() if m else item_name.strip()
        for part in re.split(r'[、,，]', prefix):
            part = part.strip()
            m_range = re.search(r'(\d{1,2})/\d{1,2}\s*[-~～至]\s*(\d{1,2})/\d{1,2}', part)
            if m_range:
                months.append(int(m_range.group(2)))
                continue
            m_month = re.match(r'^(\d{1,2})月?$', part)
            if m_month:
                months.append(int(m_month.group(1)))

    if not months:
        return fallback

    return f"{max(months)}月"

def render_pie_bottom_right_time(time_str):
    st.markdown(
        f"<div style='text-align: right; color: #9ca3af; font-size: 12px; margin-top: 4px;'>更新時間：{time_str}</div>",
        unsafe_allow_html=True
    )

# ==================== 報表繪圖與匯出函式（支援 PDF 與 PPTX 雙格式輸出） ====================
def get_cjk_font_prop():
    candidates = [
        "NotoSansCJK-Regular.ttc",
        "NotoSansTC-Regular.otf",
        "/usr/share/fonts/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
        "C:/Windows/Fonts/msjh.ttc",
        "/System/Library/Fonts/PingFang.ttc",
    ]
    for path in candidates:
        if os.path.exists(path):
            return fm.FontProperties(fname=path)
    return fm.FontProperties()

def draw_donut_ax(
    ax, title, spent, budget, color_done, fp,
    title_size=10, center_size=12, show_amounts=True,
    amount_size=7.2, show_sublabel=True
):
    rem = max(budget - spent, 0.0)
    pct = (spent / budget * 100) if budget > 0 else 0.0
    vals = [spent, rem] if (spent > 0 or rem > 0) else [0, 1]
    ax.pie(
        vals,
        startangle=90,
        counterclock=False,
        colors=[color_done, "#E5E7EB"],
        wedgeprops=dict(width=0.34, edgecolor="white", linewidth=1.2),
    )
    y_pct = 0.06 if show_sublabel else 0.0
    ax.text(0, y_pct, f"{pct:.1f}%", ha="center", va="center", fontsize=center_size, fontweight="bold", color="#111827", fontproperties=fp)
    if show_sublabel:
        ax.text(0, -0.24, "已核銷", ha="center", va="center", fontsize=max(center_size - 4, 6.5), color="#6B7280", fontproperties=fp)
    ax.set_title(title, fontsize=title_size, fontweight="bold", color="#1F2937", pad=4, fontproperties=fp)
    if show_amounts:
        ax.text(
            0, -1.14,
            f"已核銷 NT$ {spent:,.0f}\n預算 NT$ {budget:,.0f}",
            ha="center", va="top", fontsize=amount_size, color="#4B5563", fontproperties=fp
        )
    ax.set_aspect("equal")

def add_page_header(fig, fp, title_text, subtitle_text, now_str):
    header_box = FancyBboxPatch(
        (0.03, 0.89), 0.94, 0.08,
        boxstyle="round,pad=0.01,rounding_size=0.015",
        facecolor="#1E3A5F", edgecolor="none", transform=fig.transFigure, zorder=-1
    )
    fig.patches.append(header_box)
    fig.text(0.05, 0.942, title_text, fontsize=16.5, fontweight="bold", color="white", fontproperties=fp, zorder=5)
    fig.text(0.05, 0.906, subtitle_text, fontsize=9, color="#CBD5E1", fontproperties=fp, zorder=5)
    fig.text(0.95, 0.914, f"更新時間：{now_str}", ha="right", fontsize=9, color="#E2E8F0", fontproperties=fp, zorder=5)

def build_report_figures(
    now_str,
    total_spent, total_budget,
    pending_amt, chongzhang_amt, unreimbursed_amt,
    freq_spent, freq_budget,
    freq_row1, freq_row2, freq_row3,
    cap_spent, cap_budget, cap_items,
    summary_rows,
    figsize=(11.69, 8.27),
    dpi=200
):
    fp = get_cjk_font_prop()
    figs = []

    # ==================== 第 1 頁：範疇一總經費 ====================
    fig1 = plt.figure(figsize=figsize, dpi=dpi)
    fig1.patch.set_facecolor("#F8FAFC")
    add_page_header(
        fig1, fp,
        "範疇一計畫經費執行與核銷進度報表 — 總經費",
        "健康台灣深耕計畫 (115.12.15 核定版)｜第 1 頁：範疇一總體經費使用比例、預算執行摘要與沖帳追蹤",
        now_str
    )

    main_card1 = FancyBboxPatch(
        (0.03, 0.065), 0.94, 0.795,
        boxstyle="round,pad=0.01,rounding_size=0.015",
        facecolor="white", edgecolor="#E2E8F0", linewidth=1, transform=fig1.transFigure, zorder=-1
    )
    fig1.patches.append(main_card1)
    fig1.text(0.05, 0.832, "一、範疇一總體經費使用比例與預算對比", fontsize=12, fontweight="bold", color="#0F172A", fontproperties=fp, zorder=5)

    ax_tot = fig1.add_axes([0.055, 0.42, 0.24, 0.34], zorder=2)
    draw_donut_ax(ax_tot, "範疇一總體核銷比例", total_spent, total_budget, "#2563EB", fp, title_size=11, center_size=17, show_amounts=True, amount_size=8.0)

    kpis = [
        ("範疇一總預算上限", f"NT$ {total_budget:,.0f}", "#1E293B", "#F1F5F9"),
        ("累計已核銷金額", f"NT$ {total_spent:,.0f}", "#047857", "#ECFDF5"),
        ("剩餘可用經費", f"NT$ {max(total_budget - total_spent, 0):,.0f}", "#B45309", "#FFFBEB"),
    ]
    for i, (k_title, k_val, fg_c, bg_c) in enumerate(kpis):
        x0 = 0.33 + i * 0.212
        kbox = FancyBboxPatch(
            (x0, 0.685), 0.196, 0.095,
            boxstyle="round,pad=0.008,rounding_size=0.012",
            facecolor=bg_c, edgecolor="#E2E8F0", linewidth=0.8, transform=fig1.transFigure, zorder=1
        )
        fig1.patches.append(kbox)
        fig1.text(x0 + 0.012, 0.748, k_title, fontsize=8.8, color="#475569", fontproperties=fp, zorder=5)
        fig1.text(x0 + 0.012, 0.706, k_val, fontsize=12, fontweight="bold", color=fg_c, fontproperties=fp, zorder=5)

    ax_tbl = fig1.add_axes([0.33, 0.42, 0.62, 0.235], zorder=2)
    ax_tbl.axis("off")
    tbl = ax_tbl.table(
        cellText=summary_rows,
        colLabels=["經費門類", "預算金額", "已核銷金額", "剩餘可用", "執行率"],
        loc="center",
        cellLoc="right",
        colWidths=[0.30, 0.19, 0.19, 0.19, 0.13]
    )
    tbl.auto_set_font_size(False)
    tbl.set_fontsize(9.0)
    tbl.scale(1, 1.55)
    for (r, c), cell in tbl.get_celld().items():
        cell.get_text().set_fontproperties(fp)
        cell.set_edgecolor("#E2E8F0")
        if r == 0:
            cell.set_facecolor("#1E3A5F")
            cell.get_text().set_color("white")
            cell.get_text().set_weight("bold")
        elif r == len(summary_rows):
            cell.set_facecolor("#EFF6FF")
            cell.get_text().set_weight("bold")
        else:
            cell.set_facecolor("#FFFFFF" if r % 2 == 1 else "#F8FAFC")
        if c == 0:
            cell.get_text().set_ha("left")

    fig1.text(
        0.33, 0.365,
        "備註:人事費(執行人員獎勵、留任職涯獎金、研究助理)3筆費用由統籌單位辦理核銷，依100%核銷估算。",
        fontsize=8.3, color="#334155", fontproperties=fp, zorder=5
    )

    fig1.text(0.05, 0.30, "二、經費沖帳進度追蹤摘要", fontsize=11.5, fontweight="bold", color="#0F172A", fontproperties=fp, zorder=5)
    recon_kpis = [
        ("待沖帳項目總額", f"NT$ {pending_amt:,.0f}", "#92400E", "#FEF3C7"),
        ("已沖帳總額 (E欄加總)", f"NT$ {chongzhang_amt:,.0f}", "#065F46", "#D1FAE5"),
        ("剩餘未沖帳金額", f"NT$ {unreimbursed_amt:,.0f}", "#991B1B", "#FEE2E2"),
    ]
    for i, (r_title, r_val, fg_c, bg_c) in enumerate(recon_kpis):
        x0 = 0.055 + i * 0.305
        rbox = FancyBboxPatch(
            (x0, 0.14), 0.285, 0.125,
            boxstyle="round,pad=0.008,rounding_size=0.012",
            facecolor=bg_c, edgecolor="#E2E8F0", linewidth=0.8, transform=fig1.transFigure, zorder=1
        )
        fig1.patches.append(rbox)
        fig1.text(x0 + 0.015, 0.222, r_title, fontsize=9.5, color="#475569", fontproperties=fp, zorder=5)
        fig1.text(x0 + 0.015, 0.172, r_val, fontsize=13.5, fontweight="bold", color=fg_c, fontproperties=fp, zorder=5)

    fig1.text(0.96, 0.025, f"第 1 頁 / 共 3 頁 ｜ 更新時間：{now_str}", ha="right", fontsize=8, color="#64748B", fontproperties=fp, zorder=5)
    figs.append(fig1)

    # ==================== 第 2 頁：經常門經費 ====================
    fig2 = plt.figure(figsize=figsize, dpi=dpi)
    fig2.patch.set_facecolor("#F8FAFC")
    add_page_header(
        fig2, fp,
        "範疇一計畫經費執行與核銷進度報表 — 經常門",
        "健康台灣深耕計畫 (115.12.15 核定版)｜第 2 頁：經常門總體與三類細項（人事費、四大租金、業務費六項，依執行率 100%→0% 排列）",
        now_str
    )

    freq_card = FancyBboxPatch(
        (0.03, 0.065), 0.94, 0.795,
        boxstyle="round,pad=0.01,rounding_size=0.015",
        facecolor="white", edgecolor="#E2E8F0", linewidth=1, transform=fig2.transFigure, zorder=-1
    )
    fig2.patches.append(freq_card)
    fig2.text(0.05, 0.832, "一、經常門總體與各細項核銷比例（各類由左至右 100% → 0%）", fontsize=12, fontweight="bold", color="#0F172A", fontproperties=fp, zorder=5)

    ax_f_main = fig2.add_axes([0.045, 0.34, 0.20, 0.34], zorder=2)
    draw_donut_ax(ax_f_main, "經常門總體核銷", freq_spent, freq_budget, "#10B981", fp, title_size=11, center_size=16, show_amounts=True, amount_size=7.5)

    fig2.text(0.275, 0.775, "人事費（3 項）", fontsize=9.5, fontweight="bold", color="#047857", fontproperties=fp, zorder=5)
    for idx, (name, sp, bg, col) in enumerate(freq_row1):
        ax_sub = fig2.add_axes([0.275 + idx * 0.22, 0.605, 0.145, 0.135], zorder=2)
        draw_donut_ax(ax_sub, name, sp, bg, col, fp, title_size=8.8, center_size=10.5, show_amounts=True, amount_size=6.5, show_sublabel=False)

    fig2.text(0.275, 0.525, "業務費 — 四大租金專案（4 項）", fontsize=9.5, fontweight="bold", color="#0F766E", fontproperties=fp, zorder=5)
    for idx, (name, sp, bg, col) in enumerate(freq_row2):
        ax_sub = fig2.add_axes([0.27 + idx * 0.172, 0.355, 0.138, 0.135], zorder=2)
        draw_donut_ax(ax_sub, name, sp, bg, col, fp, title_size=8.8, center_size=10.5, show_amounts=True, amount_size=6.5, show_sublabel=False)

    fig2.text(0.275, 0.275, "業務費 — 各細項（6 項）", fontsize=9.5, fontweight="bold", color="#0369A1", fontproperties=fp, zorder=5)
    for idx, (name, sp, bg, col) in enumerate(freq_row3):
        ax_sub = fig2.add_axes([0.265 + idx * 0.115, 0.115, 0.102, 0.125], zorder=2)
        draw_donut_ax(ax_sub, name, sp, bg, col, fp, title_size=8.2, center_size=9.5, show_amounts=True, amount_size=6.0, show_sublabel=False)

    fig2.text(0.96, 0.025, f"第 2 頁 / 共 3 頁 ｜ 更新時間：{now_str}", ha="right", fontsize=8, color="#64748B", fontproperties=fp, zorder=5)
    figs.append(fig2)

    # ==================== 第 3 頁：資本門經費 ====================
    fig3 = plt.figure(figsize=figsize, dpi=dpi)
    fig3.patch.set_facecolor("#F8FAFC")
    add_page_header(
        fig3, fp,
        "範疇一計畫經費執行與核銷進度報表 — 資本門",
        "健康台灣深耕計畫 (115.12.15 核定版)｜第 3 頁：資本門總體與系統／設備採購核銷進度總覽",
        now_str
    )

    cap_card = FancyBboxPatch(
        (0.03, 0.065), 0.94, 0.795,
        boxstyle="round,pad=0.01,rounding_size=0.015",
        facecolor="white", edgecolor="#E2E8F0", linewidth=1, transform=fig3.transFigure, zorder=-1
    )
    fig3.patches.append(cap_card)
    fig3.text(0.05, 0.832, "一、資本門總體與設備／系統採購核銷比例", fontsize=12, fontweight="bold", color="#0F172A", fontproperties=fp, zorder=5)

    ax_c_main = fig3.add_axes([0.05, 0.33, 0.24, 0.35], zorder=2)
    draw_donut_ax(ax_c_main, "資本門總體核銷", cap_spent, cap_budget, "#3B82F6", fp, title_size=11.5, center_size=17, show_amounts=True, amount_size=7.8)

    for idx, (name, sp, bg, col) in enumerate(cap_items):
        row_i = idx // 3
        col_i = idx % 3
        ax_sub = fig3.add_axes([0.34 + col_i * 0.21, 0.55 - row_i * 0.35, 0.175, 0.21], zorder=2)
        draw_donut_ax(ax_sub, f"{idx + 1}. {name}", sp, bg, col, fp, title_size=9.5, center_size=12, show_amounts=True, amount_size=7.0)

    fig3.text(0.96, 0.025, f"第 3 頁 / 共 3 頁 ｜ 更新時間：{now_str}", ha="right", fontsize=8, color="#64748B", fontproperties=fp, zorder=5)
    figs.append(fig3)

    return figs

def generate_pdf_report_bytes(
    now_str,
    total_spent, total_budget,
    pending_amt, chongzhang_amt, unreimbursed_amt,
    freq_spent, freq_budget,
    freq_row1, freq_row2, freq_row3,
    cap_spent, cap_budget, cap_items,
    summary_rows
):
    figs = build_report_figures(
        now_str,
        total_spent, total_budget,
        pending_amt, chongzhang_amt, unreimbursed_amt,
        freq_spent, freq_budget,
        freq_row1, freq_row2, freq_row3,
        cap_spent, cap_budget, cap_items,
        summary_rows,
        figsize=(11.69, 8.27),
        dpi=200
    )
    buf = io.BytesIO()
    with PdfPages(buf) as pdf:
        for fig in figs:
            pdf.savefig(fig)
            plt.close(fig)
    buf.seek(0)
    return buf.getvalue()

def generate_pptx_report_bytes(
    now_str,
    total_spent, total_budget,
    pending_amt, chongzhang_amt, unreimbursed_amt,
    freq_spent, freq_budget,
    freq_row1, freq_row2, freq_row3,
    cap_spent, cap_budget, cap_items,
    summary_rows
):
    figs = build_report_figures(
        now_str,
        total_spent, total_budget,
        pending_amt, chongzhang_amt, unreimbursed_amt,
        freq_spent, freq_budget,
        freq_row1, freq_row2, freq_row3,
        cap_spent, cap_budget, cap_items,
        summary_rows,
        figsize=(13.333, 7.5),
        dpi=220
    )
    slide_pngs = []
    for fig in figs:
        img_buf = io.BytesIO()
        fig.savefig(img_buf, format="png", dpi=220)
        plt.close(fig)
        slide_pngs.append(img_buf.getvalue())

    cx = 12192000
    cy = 6858000
    n_slides = len(slide_pngs)

    content_types_slides = "\n".join(
        f'  <Override PartName="/ppt/slides/slide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
        for i in range(1, n_slides + 1)
    )
    content_types_xml = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
{content_types_slides}
</Types>'''

    root_rels_xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>'''

    pres_rels_slides = "\n".join(
        f'  <Relationship Id="rId{i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{i}.xml"/>'
        for i in range(1, n_slides + 1)
    )
    pres_rels_xml = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
{pres_rels_slides}
  <Relationship Id="rId{n_slides + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>
</Relationships>'''

    sld_id_list = "\n".join(
        f'    <p:sldId id="{255 + i}" r:id="rId{i + 1}"/>'
        for i in range(1, n_slides + 1)
    )
    presentation_xml = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" saveSubsetFonts="1">
  <p:sldMasterIdLst>
    <p:sldMasterId id="2147483648" r:id="rId1"/>
  </p:sldMasterIdLst>
  <p:sldIdLst>
{sld_id_list}
  </p:sldIdLst>
  <p:sldSz cx="{cx}" cy="{cy}"/>
  <p:notesSz cx="{cy}" cy="{cx}"/>
</p:presentation>'''

    slide_master_rels_xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>'''

    slide_master_xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg>
      <p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef>
    </p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst>
    <p:sldLayoutId id="2147483649" r:id="rId1"/>
  </p:sldLayoutIdLst>
</p:sldMaster>'''

    slide_layout_rels_xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>'''

    slide_layout_xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">
  <p:cSld name="Blank">
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>'''

    theme_xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">
  <a:themeElements>
    <a:clrScheme name="Office">
      <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
      <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="1E3A5F"/></a:dk2>
      <a:lt2><a:srgbClr val="F8FAFC"/></a:lt2>
      <a:accent1><a:srgbClr val="2563EB"/></a:accent1>
      <a:accent2><a:srgbClr val="10B981"/></a:accent2>
      <a:accent3><a:srgbClr val="14B8A6"/></a:accent3>
      <a:accent4><a:srgbClr val="3B82F6"/></a:accent4>
      <a:accent5><a:srgbClr val="F59E0B"/></a:accent5>
      <a:accent6><a:srgbClr val="64748B"/></a:accent6>
      <a:hlink><a:srgbClr val="0563C1"/></a:hlink>
      <a:folHlink><a:srgbClr val="954F72"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="Office">
      <a:majorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
      <a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="Office">
      <a:fillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
      </a:fillStyleLst>
      <a:lnStyleLst>
        <a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
        <a:ln w="25400"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
        <a:ln w="38100"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
      </a:lnStyleLst>
      <a:effectStyleLst>
        <a:effectStyle><a:effectLst/></a:effectStyle>
        <a:effectStyle><a:effectLst/></a:effectStyle>
        <a:effectStyle><a:effectLst/></a:effectStyle>
      </a:effectStyleLst>
      <a:bgFillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
      </a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>'''

    pptx_buf = io.BytesIO()
    with zipfile.ZipFile(pptx_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml)
        zf.writestr("_rels/.rels", root_rels_xml)
        zf.writestr("ppt/presentation.xml", presentation_xml)
        zf.writestr("ppt/_rels/presentation.xml.rels", pres_rels_xml)
        zf.writestr("ppt/slideMasters/slideMaster1.xml", slide_master_xml)
        zf.writestr("ppt/slideMasters/_rels/slideMaster1.xml.rels", slide_master_rels_xml)
        zf.writestr("ppt/slideLayouts/slideLayout1.xml", slide_layout_xml)
        zf.writestr("ppt/slideLayouts/_rels/slideLayout1.xml.rels", slide_layout_rels_xml)
        zf.writestr("ppt/theme/theme1.xml", theme_xml)

        for idx, png_bytes in enumerate(slide_pngs, start=1):
            zf.writestr(f"ppt/media/image{idx}.png", png_bytes)
            slide_rels_xml = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image{idx}.png"/>
</Relationships>'''
            slide_xml = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:pic>
        <p:nvPicPr>
          <p:cNvPr id="2" name="ReportSlide{idx}"/>
          <p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>
          <p:nvPr/>
        </p:nvPicPr>
        <p:blipFill>
          <a:blip r:embed="rId2"/>
          <a:stretch><a:fillRect/></a:stretch>
        </p:blipFill>
        <p:spPr>
          <a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
        </p:spPr>
      </p:pic>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>'''
            zf.writestr(f"ppt/slides/slide{idx}.xml", slide_xml)
            zf.writestr(f"ppt/slides/_rels/slide{idx}.xml.rels", slide_rels_xml)

    pptx_buf.seek(0)
    return pptx_buf.getvalue()

# ==================== 側邊欄導航 ====================
st.sidebar.header("🔍 系統導航")
menu = st.sidebar.radio("選擇功能模組", [
    "📌 總體經費摘要與支用比例",
    "💵 經常門統計 (含人事費與業務費)",
    "🏢 資本門統計",
    "📋 明細表",
    "➕ 新增記帳"
])

# 欄位精準對應明細表
cat_col = '會計核銷科目'
item_col = '實際購買品項'
total_amt_col = '核銷總額'
chongzhang_amt_col = '可沖帳額度'
actual_amt_col = '實際支出'

# 動態計算數據
all_details = pd.concat([df_detail, pd.DataFrame(st.session_state['new_expenses'])], ignore_index=True) if st.session_state['new_expenses'] else df_detail

excel_pending_sum = all_details[all_details[cat_col].isna() | (all_details[cat_col] == '待沖帳')][total_amt_col].sum()
total_pending = excel_pending_sum

# 自動計算 E 欄「可沖帳額度」總和
total_chongzhang_quota = all_details[chongzhang_amt_col].sum()

# 計算剩餘未沖帳金額
remaining_unreimbursed = total_pending - total_chongzhang_quota

# ==================== 115.12.15 核定經費預算基準 ====================
# 一、人事費（總預算 NT$ 48,285,552，年底均列為 100% 核銷）
ra_budget_100 = 475072.0
bonus_retain_budget_100 = 32677180.0
bonus_exec_budget_100 = 15133300.0
personnel_full_budget = ra_budget_100 + bonus_retain_budget_100 + bonus_exec_budget_100
personnel_spent_100 = personnel_full_budget

# 動態計算資本門各項目已核銷金額（從 df_capital 抓取，排除已刪除之 ERP 與總計列）
cap_df_raw = df_capital.iloc[1:, [1, 2, 5]].copy()
cap_df_raw.columns = ['發票號碼', '品名', '總計']
cap_df_raw = cap_df_raw[
    cap_df_raw['品名'].notna()
    & (cap_df_raw['品名'].astype(str).str.strip() != '')
    & (~cap_df_raw['品名'].astype(str).str.contains('ERP|總計', na=False))
]
cap_df_raw['總計'] = pd.to_numeric(cap_df_raw['總計'], errors='coerce').fillna(0)

ai_spent = cap_df_raw[cap_df_raw['品名'].astype(str).str.contains('AI排班', na=False)]['總計'].sum()
loc_spent = cap_df_raw[cap_df_raw['品名'].astype(str).str.contains('定位系統|定位點班', na=False)]['總計'].sum()
ilisten_spent = cap_df_raw[cap_df_raw['品名'].astype(str).str.contains('iListen|數位化溝通平台', na=False)]['總計'].sum()
scanner_spent = cap_df_raw[cap_df_raw['品名'].astype(str).str.contains('掃描機|掃描器', na=False)]['總計'].sum()
scale_spent = cap_df_raw[cap_df_raw['品名'].astype(str).str.contains('磅秤', na=False)]['總計'].sum()

total_cap_spent = cap_df_raw['總計'].sum()

# 動態計算租金各項目已核銷金額（嚴格抓 F 欄「核銷金額」，排除空白與總計列）
rent_df_raw = df_rent.iloc[1:, [0, 1, 2, 5, 6, 7]].copy()
rent_df_raw.columns = ['發票開立日期', '發票號碼', '品名', '核銷金額', '核銷單列印日期', '核銷案號']
rent_df_raw = rent_df_raw[
    rent_df_raw['品名'].notna()
    & (rent_df_raw['品名'].astype(str).str.strip() != '')
    & (~rent_df_raw['品名'].astype(str).str.contains('總計', na=False))
    & (~rent_df_raw['發票開立日期'].astype(str).str.contains('總計', na=False))
]
rent_df_raw['核銷金額'] = pd.to_numeric(rent_df_raw['核銷金額'], errors='coerce').fillna(0)

robot_rent_spent = rent_df_raw[rent_df_raw['品名'].astype(str).str.contains('機器人', na=False)]['核銷金額'].sum()
surgery_rent_spent = rent_df_raw[rent_df_raw['品名'].astype(str).str.contains('手術智慧排程|手術室排程', na=False)]['核銷金額'].sum()
app_rent_spent = rent_df_raw[rent_df_raw['品名'].astype(str).str.contains('智管家', na=False)]['核銷金額'].sum()
er_rent_spent = rent_df_raw[rent_df_raw['品名'].astype(str).str.contains('急診', na=False)]['核銷金額'].sum()

total_rent_spent = robot_rent_spent + surgery_rent_spent + app_rent_spent + er_rent_spent

robot_months_str = extract_rent_months(rent_df_raw, '機器人', fallback="尚無")
surgery_months_str = extract_rent_months(rent_df_raw, '手術智慧排程|手術室排程', fallback="尚無")
app_months_str = extract_rent_months(rent_df_raw, '智管家', fallback="尚無")
er_months_str = extract_rent_months(rent_df_raw, '急診', fallback="尚無")

# 業務費各細項預算與已核銷金額（依明細表實際核銷金額）
actual_spent = all_details.groupby(cat_col)[total_amt_col].sum().to_dict()
biz_budget_dict = {
    '餐費': 130000.0,
    '雜支費': 20000.0,
    '文具紙張': 7000.0,
    '印刷': 10000.0,
    '出席費': 90000.0,
    '國內旅費': 4200.0,
}
biz_six_spent_real = sum(float(actual_spent.get(k, 0.0)) for k in biz_budget_dict)

# 二、四大租金核定預算（115.12.15 核定）：13,642,704 + 1,757,098 + 3,074,653 + 90,667 = 18,565,122
rent_budget_robot = 13642704.0
rent_budget_surgery = 1757098.0
rent_budget_app = 3074653.0
rent_budget_er = 90667.0
rent_budget_total = rent_budget_robot + rent_budget_surgery + rent_budget_app + rent_budget_er

# 業務費與租金總預算：261,200 + 18,565,122 = 18,826,322
biz_and_rent_budget = sum(biz_budget_dict.values()) + rent_budget_total

# 三、資本門核定預算（115.12.15 核定）：3,570,000 + 1,960,000 + 720,000 + 6,902,740 + 1,340,000 = 14,492,740
cap_budget_ai = 2499000.0 + 1071000.0      # 3,570,000 (70%尾款 + 30%簽約金)
cap_budget_loc = 1960000.0
cap_budget_ilisten = 216000.0 + 504000.0   # 720,000 (30%簽約 + 70%尾款)
cap_budget_scanner = 6902740.0
cap_budget_scale = 1340000.0
cap_budget_all = cap_budget_ai + cap_budget_loc + cap_budget_ilisten + cap_budget_scanner + cap_budget_scale

# 彙總數據供畫面與報表共用（總經費 48,285,552 + 18,826,322 + 14,492,740 = 81,604,614）
p_spent = personnel_spent_100
b_spent = biz_six_spent_real + total_rent_spent
c_spent = total_cap_spent
total_spent_all = p_spent + b_spent + c_spent
total_budget_all = personnel_full_budget + biz_and_rent_budget + cap_budget_all

freq_budget_all = personnel_full_budget + biz_and_rent_budget
freq_spent_all = p_spent + b_spent

# 三種（人事費 / 四大租金 / 業務費細項）各自依執行率由高到低（100% -> 0%）排序
freq_row1_items = sort_items_by_pct_desc([
    ("碩士級研究助理", ra_budget_100, ra_budget_100, '#10B981'),
    ("留任與職涯獎金", bonus_retain_budget_100, bonus_retain_budget_100, '#10B981'),
    ("執行人員獎勵", bonus_exec_budget_100, bonus_exec_budget_100, '#10B981'),
])

freq_row2_rent_items = sort_items_by_pct_desc([
    ("AI機器人租金", robot_rent_spent, rent_budget_robot, '#14B8A6'),
    ("手術排程租金", surgery_rent_spent, rent_budget_surgery, '#14B8A6'),
    ("智管家App租金", app_rent_spent, rent_budget_app, '#14B8A6'),
    ("急診AI戰情租金", er_rent_spent, rent_budget_er, '#14B8A6'),
])

freq_row3_biz_items = sort_items_by_pct_desc([
    (item_name, float(actual_spent.get(item_name, 0.0)), b_amt, '#0EA5E9')
    for item_name, b_amt in biz_budget_dict.items()
])

cap_sub_items = [
    ("AI排班與加班預測系統", ai_spent, cap_budget_ai, '#3B82F6'),
    ("定位點班系統", loc_spent, cap_budget_loc, '#60A5FA'),
    ("iListen員工脈動平台", ilisten_spent, cap_budget_ilisten, '#2563EB'),
    ("全自動掃描機", scanner_spent, cap_budget_scanner, '#3B82F6'),
    ("智能磅秤", scale_spent, cap_budget_scale, '#60A5FA'),
]

summary_table_rows = [
    ["人事費 (經常門)", f"NT$ {personnel_full_budget:,.0f}", f"NT$ {p_spent:,.0f}", f"NT$ {personnel_full_budget - p_spent:,.0f}", "100.00%"],
    ["業務費與租金 (經常門)", f"NT$ {biz_and_rent_budget:,.0f}", f"NT$ {b_spent:,.0f}", f"NT$ {biz_and_rent_budget - b_spent:,.0f}", f"{(b_spent / biz_and_rent_budget * 100):.2f}%"],
    ["資本門", f"NT$ {cap_budget_all:,.0f}", f"NT$ {c_spent:,.0f}", f"NT$ {cap_budget_all - c_spent:,.0f}", f"{(c_spent / cap_budget_all * 100):.2f}%"],
    ["範疇一總經費合計", f"NT$ {total_budget_all:,.0f}", f"NT$ {total_spent_all:,.0f}", f"NT$ {total_budget_all - total_spent_all:,.0f}", f"{(total_spent_all / total_budget_all * 100):.2f}%"],
]

# ==================== 側邊欄一鍵匯出 PDF 與 PPTX 核銷報表 ====================
st.sidebar.markdown("---")
st.sidebar.subheader("📄 匯報報表輸出")
ts_file = datetime.now(ZoneInfo('Asia/Taipei')).strftime('%Y%m%d_%H%M')

pdf_report_bytes = generate_pdf_report_bytes(
    now_tw,
    total_spent_all, total_budget_all,
    total_pending, total_chongzhang_quota, remaining_unreimbursed,
    freq_spent_all, freq_budget_all,
    freq_row1_items, freq_row2_rent_items, freq_row3_biz_items,
    c_spent, cap_budget_all, cap_sub_items,
    summary_table_rows
)
st.sidebar.download_button(
    label="📥 下載 PDF 核銷報表",
    data=pdf_report_bytes,
    file_name=f"範疇一經費核銷報表_{ts_file}.pdf",
    mime="application/pdf",
    use_container_width=True
)

pptx_report_bytes = generate_pptx_report_bytes(
    now_tw,
    total_spent_all, total_budget_all,
    total_pending, total_chongzhang_quota, remaining_unreimbursed,
    freq_spent_all, freq_budget_all,
    freq_row1_items, freq_row2_rent_items, freq_row3_biz_items,
    c_spent, cap_budget_all, cap_sub_items,
    summary_table_rows
)
st.sidebar.download_button(
    label="📊 下載 PPT 核銷報表",
    data=pptx_report_bytes,
    file_name=f"範疇一經費核銷報表_{ts_file}.pptx",
    mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
    use_container_width=True
)

# 1. 總體經費摘要與支用比例
if menu == "📌 總體經費摘要與支用比例":
    st.title("📊 範疇一計畫經費監控與管理儀表板")
    st.markdown("依據 **115.12.15 核定經費表**、**經費支用標準** 與最新 **114~115年度經費支用紀錄明細** 即時掌握經費動態。")
    st.markdown("---")

    shared_legend = dict(orientation="h", yanchor="bottom", y=1.02, xanchor="center", x=0.5, title_text="")
    shared_title = dict(font=dict(size=16), x=0.5, xanchor="center", y=0.96)

    col_a, col_b = st.columns(2)
    with col_a:
        fig_tot = make_donut(
            title="範疇一總體經費使用比例",
            spent=total_spent_all,
            budget=total_budget_all,
            color_done='#2563EB',
            height=350,
            title_size=16,
            center_size=22,
            show_legend=True
        )
        fig_tot.update_traces(domain=dict(x=[0.12, 0.88], y=[0.10, 0.86]))
        fig_tot.update_annotations(x=0.5, y=0.48)
        fig_tot.update_layout(title=shared_title, legend=shared_legend, margin=dict(t=70, b=35, l=20, r=20))
        st.plotly_chart(fig_tot, use_container_width=True)

    with col_b:
        door_summary_bar = pd.DataFrame([
            {'經費門類': '人事費 (經常門)', '項目': '預算金額', '金額': personnel_full_budget},
            {'經費門類': '人事費 (經常門)', '項目': '已支用/核銷金額', '金額': p_spent},
            {'經費門類': '業務費與租金 (經常門)', '項目': '預算金額', '金額': biz_and_rent_budget},
            {'經費門類': '業務費與租金 (經常門)', '項目': '已支用/核銷金額', '金額': b_spent},
            {'經費門類': '資本門', '項目': '預算金額', '金額': cap_budget_all},
            {'經費門類': '資本門', '項目': '已支用/核銷金額', '金額': c_spent},
        ])
        fig_bar = px.bar(
            door_summary_bar,
            x='經費門類',
            y='金額',
            color='項目',
            barmode='group',
            title="三大經費門類預算與支用對比",
            color_discrete_map={'預算金額': '#7CC6FE', '已支用/核銷金額': '#0066CC'}
        )
        fig_bar.update_traces(
            hovertemplate='<b>%{x}</b><br>%{fullData.name}：NT$ %{y:,.0f}<extra></extra>'
        )
        fig_bar.update_layout(
            height=350,
            title=shared_title,
            legend=shared_legend,
            xaxis_title="",
            yaxis_title="",
            xaxis=dict(tickangle=0),
            margin=dict(t=70, b=35, l=50, r=20)
        )
        st.plotly_chart(fig_bar, use_container_width=True)

    st.markdown("---")
    st.subheader("📌 總體經費執行摘要與支用比例")

    total_remaining = total_budget_all - total_spent_all
    total_progress = (total_spent_all / total_budget_all * 100) if total_budget_all > 0 else 0

    html_table = f"""
    <style>
    .accounting-table {{
        width: 100%;
        border-collapse: collapse;
        font-family: sans-serif;
        font-size: 15px;
        background-color: white;
        color: #31333F;
        box-shadow: 0 1px 3px rgba(0,0,0,0.1);
        border-radius: 8px;
        overflow: hidden;
    }}
    .accounting-table th, .accounting-table td {{
        padding: 12px 16px;
        border-bottom: 1px solid #e0e0e0;
    }}
    .accounting-table th {{
        background-color: #f0f2f6;
        font-weight: 600;
        text-align: left;
    }}
    .accounting-table th:nth-child(n+2), .accounting-table td:nth-child(n+2) {{
        text-align: right;
    }}
    .accounting-table tr:hover {{
        background-color: #f8f9fa;
    }}
    .total-row {{
        font-weight: bold;
        background-color: #eef2f7 !important;
    }}
    </style>

    <table class="accounting-table">
      <tr>
        <th>經費門類</th>
        <th>預算金額</th>
        <th>已支用/核銷金額</th>
        <th>剩餘可用金額</th>
        <th>支用比例(%)</th>
      </tr>
      <tr>
        <td>人事費 (經常門，年底 100% 核銷)</td>
        <td>NT$ {personnel_full_budget:,.0f}</td>
        <td>NT$ {p_spent:,.0f}</td>
        <td>NT$ {personnel_full_budget - p_spent:,.0f}</td>
        <td>100.00%</td>
      </tr>
      <tr>
        <td>業務費與租金 (經常門，依明細與F欄真實核銷)</td>
        <td>NT$ {biz_and_rent_budget:,.0f}</td>
        <td>NT$ {b_spent:,.0f}</td>
        <td>NT$ {biz_and_rent_budget - b_spent:,.0f}</td>
        <td>{(b_spent / biz_and_rent_budget * 100):.2f}%</td>
      </tr>
      <tr>
        <td>資本門</td>
        <td>NT$ {cap_budget_all:,.0f}</td>
        <td>NT$ {c_spent:,.0f}</td>
        <td>NT$ {cap_budget_all - c_spent:,.0f}</td>
        <td>{(c_spent / cap_budget_all * 100):.2f}%</td>
      </tr>
      <tr class="total-row">
        <td>📌 範疇一總經費合計</td>
        <td>NT$ {total_budget_all:,.0f}</td>
        <td>NT$ {total_spent_all:,.0f}</td>
        <td>NT$ {total_remaining:,.0f}</td>
        <td>{total_progress:.2f}%</td>
      </tr>
    </table>
    """
    st.markdown(html_table, unsafe_allow_html=True)
    st.caption("備註:人事費(執行人員獎勵、留任職涯獎金、研究助理)3筆費用由統籌單位辦理核銷，依100%核銷估算。")
    st.markdown("---")

    st.subheader("📌 經費沖帳進度追蹤看板")
    col5, col6, col7 = st.columns(3)
    with col5:
        st.metric("⏳ 待沖帳項目總額", f"NT$ {total_pending:,.0f}")
    with col6:
        st.metric("🔍 已沖帳總額 (E欄加總)", f"NT$ {total_chongzhang_quota:,.0f}")
    with col7:
        st.metric("📊 剩餘未沖帳金額", f"NT$ {remaining_unreimbursed:,.0f}", delta_color="inverse")

    render_pie_bottom_right_time(now_tw)

# 2. 經常門統計
elif menu == "💵 經常門統計 (含人事費與業務費)":
    st.header("💵 經常門經費統計 (含人事費與業務費/租金)")

    left_col, right_col = st.columns([1.25, 2.75])

    with left_col:
        st.plotly_chart(
            make_donut(
                title="經常門總體核銷",
                spent=freq_spent_all,
                budget=freq_budget_all,
                color_done='#2ecc71',
                height=520,
                title_size=18,
                center_size=24,
                show_legend=True
            ),
            use_container_width=True
        )

    with right_col:
        r1 = st.columns(3)
        for idx, (title, sp, bg, col) in enumerate(freq_row1_items):
            with r1[idx]:
                st.plotly_chart(
                    make_donut(title, sp, bg, col, height=175, title_size=13, center_size=14, show_legend=False),
                    use_container_width=True
                )

        r2 = st.columns(4)
        for idx, (title, sp, bg, col) in enumerate(freq_row2_rent_items):
            with r2[idx]:
                st.plotly_chart(
                    make_donut(title, sp, bg, col, height=175, title_size=13, center_size=14, show_legend=False),
                    use_container_width=True
                )

        r3_top = st.columns(3)
        for idx, (title, sp, bg, col) in enumerate(freq_row3_biz_items[:3]):
            with r3_top[idx]:
                st.plotly_chart(
                    make_donut(title, sp, bg, col, height=170, title_size=13, center_size=14, show_legend=False),
                    use_container_width=True
                )

        r3_bot = st.columns(3)
        for idx, (title, sp, bg, col) in enumerate(freq_row3_biz_items[3:]):
            with r3_bot[idx]:
                st.plotly_chart(
                    make_donut(title, sp, bg, col, height=170, title_size=13, center_size=14, show_legend=False),
                    use_container_width=True
                )

    render_pie_bottom_right_time(now_tw)
    st.markdown("---")

    st.subheader(f"👤 一、人事費支用與預算標準 (總預算: NT$ {personnel_full_budget:,.0f}｜全數列為 100% 核銷)")
    personnel_data = [
        [
            "碩士級研究助理",
            f"NT$ {ra_budget_100:,.0f}",
            f"NT$ {ra_budget_100:,.0f}",
            "100.00%",
            "研究助理到職前之經費預算，可釋出 245,145 元供總計畫經費運用（年底預估全數核銷）。"
        ],
        [
            "獎金",
            f"NT$ {bonus_retain_budget_100:,.0f}",
            f"NT$ {bonus_retain_budget_100:,.0f}",
            "100.00%",
            "留任獎金及醫學中心職涯發展獎金：護理師、醫檢師、放射師等每季獎勵在職留任人員（年底預估全數核銷）。"
        ],
        [
            "獎金",
            f"NT$ {bonus_exec_budget_100:,.0f}",
            f"NT$ {bonus_exec_budget_100:,.0f}",
            "100.00%",
            "計畫執行人員獎勵（個人獎勵與科室獎勵，年底預估全數核銷）。"
        ]
    ]
    personnel_df = pd.DataFrame(
        personnel_data,
        columns=['項目', '預算金額 (NTD)', '已核銷金額 (NTD)', '核銷比例', '支用說明或編列基準']
    )
    personnel_df.index = range(1, len(personnel_df) + 1)
    st.dataframe(personnel_df, use_container_width=True)

    st.markdown("---")
    st.subheader("🏢 三、業務費 - 四大租金專案執行與目前核銷月份追蹤")
    rent_tracking_data = [
        ["目標3-AI機器人引進 (AI照護型)", rent_budget_robot, robot_rent_spent, robot_months_str, "機器人使用租金 (50台 * 5.7個月)"],
        ["目標2-手術室排程預測與管理系統", rent_budget_surgery, surgery_rent_spent, surgery_months_str, "手術室排程預測與管理系統租金"],
        ["目標1-員工智管家 App", rent_budget_app, app_rent_spent, app_months_str, "員工智管家 App 租金"],
        ["目標2-急診室AI檢傷分類戰情室", rent_budget_er, er_rent_spent, er_months_str, "急診室AI檢傷分類戰情室租金"]
    ]

    rent_stats = []
    for row in rent_tracking_data:
        name, b_val, s_val, months, desc = row
        rem_val = b_val - s_val
        prog = (s_val / b_val * 100) if b_val > 0 else 0
        rent_stats.append({
            '租金專案項目': name,
            '預算金額 (A)': f"NT$ {b_val:,.0f}",
            '已核銷金額 (B)': f"NT$ {s_val:,.0f}",
            '剩餘可用額度 (C)': f"NT$ {rem_val:,.0f}",
            '目前核銷月份': months,
            '核銷執行進度 (%)': f"{prog:.2f}%",
            '說明': desc
        })
    df_rent_tracking = pd.DataFrame(rent_stats)
    df_rent_tracking.index = range(1, len(df_rent_tracking) + 1)
    st.dataframe(df_rent_tracking, use_container_width=True)

    st.markdown("---")
    st.subheader("📊 四、業務費各細項實際執行狀況與餘額統計")
    biz_stats = []
    budget_dict = {**biz_budget_dict, '租金': rent_budget_total}

    for item_name, b_amt in budget_dict.items():
        spent = float(actual_spent.get(item_name, 0.0))
        if item_name == '租金':
            spent = total_rent_spent
        remaining = b_amt - spent
        progress = (spent / b_amt * 100) if b_amt > 0 else 0
        biz_stats.append({
            '項目': item_name,
            '預算金額 (A)': f"NT$ {b_amt:,.0f}",
            '已核銷支出 (B)': f"NT$ {spent:,.0f}",
            '剩餘可用餘額 (C)': f"NT$ {remaining:,.0f}",
            '執行進度 (%)': f"{progress:.2f}%"
        })

    df_biz_stats = pd.DataFrame(biz_stats)
    df_biz_stats.index = range(1, len(df_biz_stats) + 1)
    st.dataframe(df_biz_stats, use_container_width=True)

    st.markdown("### 🏢 業務費 - 租金細項執行清單")
    max_rent_col_idx = min(8, df_rent.shape[1] - 1)
    rent_col_indices = list(range(0, max_rent_col_idx + 1))
    rent_col_names_map = [
        '發票開立日期', '發票號碼', '品名', '數量',
        '總計(含稅)', '核銷金額', '核銷單列印日期', '核銷案號', '說明/備註'
    ]
    display_rent_df = df_rent.iloc[1:, rent_col_indices].copy()
    display_rent_df.columns = rent_col_names_map[:len(rent_col_indices)]
    display_rent_df = display_rent_df[
        display_rent_df['品名'].notna()
        & (display_rent_df['品名'].astype(str).str.strip() != '')
        & (~display_rent_df['品名'].astype(str).str.contains('總計', na=False))
        & (~display_rent_df['發票開立日期'].astype(str).str.contains('總計', na=False))
    ]
    parsed_dates = pd.to_datetime(display_rent_df['發票開立日期'], errors='coerce')
    display_rent_df['發票開立日期'] = parsed_dates.dt.strftime('%Y-%m-%d').fillna(
        display_rent_df['發票開立日期'].astype(str).str.split(' ').str[0]
    )
    if '總計(含稅)' in display_rent_df.columns:
        display_rent_df = display_rent_df.drop(columns=['總計(含稅)'])
    if '核銷金額' in display_rent_df.columns:
        display_rent_df['核銷金額'] = display_rent_df['核銷金額'].apply(
            lambda x: f"NT$ {float(x):,.0f}" if pd.notnull(x) and str(x).replace(',', '').replace('.', '').lstrip('-').isdigit() else x
        )
    display_rent_df.index = range(1, len(display_rent_df) + 1)
    st.dataframe(display_rent_df, use_container_width=True, height=480)

# 3. 資本門統計
elif menu == "🏢 資本門統計":
    st.header("🏢 資本門經費統計與設備採購追蹤")

    left_col, right_col = st.columns([1.35, 2.65])

    with left_col:
        st.plotly_chart(
            make_donut(
                title="資本門總體核銷",
                spent=total_cap_spent,
                budget=cap_budget_all,
                color_done='#3498db',
                height=380,
                title_size=18,
                center_size=24,
                show_legend=True
            ),
            use_container_width=True
        )

    with right_col:
        r1 = st.columns(3)
        for idx in range(3):
            title, sp, bg, col = cap_sub_items[idx]
            with r1[idx]:
                st.plotly_chart(
                    make_donut(title, sp, bg, col, height=180, title_size=13, center_size=14, show_legend=False),
                    use_container_width=True
                )

        r2 = st.columns(3)
        for idx in range(3, len(cap_sub_items)):
            title, sp, bg, col = cap_sub_items[idx]
            with r2[idx - 3]:
                st.plotly_chart(
                    make_donut(title, sp, bg, col, height=180, title_size=13, center_size=14, show_legend=False),
                    use_container_width=True
                )

    render_pie_bottom_right_time(now_tw)
    st.markdown("---")
    st.subheader("📋 一、資本門合併項目核銷進度清單")

    capital_tracking_data = [
        ["AI排班與加班預測系統", cap_budget_ai, ai_spent, "包含30%簽約金 (1,071,000) 及 70%尾款 (2,499,000)"],
        ["定位點班系統", cap_budget_loc, loc_spent, "加護病房設備室內定位系統建置案（議價後決標金額較預算低，釋出40,000元）"],
        ["iListen員工脈動平台", cap_budget_ilisten, ilisten_spent, "包含30%簽約 (216,000) 與 70%尾款 (504,000)"],
        ["全自動掃描機", cap_budget_scanner, scanner_spent, "數位病理專案所需（115.12.15核定 6,902,740 元，剩餘款由本院自籌）"],
        ["智能磅秤", cap_budget_scale, scale_spent, "擴大科技投資降低工作負荷-智慧量測系統（115.12.15核定 1,340,000 元）"],
    ]

    cap_stats = []
    for row in capital_tracking_data:
        name, b_val, s_val, desc = row
        rem_val = b_val - s_val
        prog = (s_val / b_val * 100) if b_val > 0 else 0
        cap_stats.append({
            '資本門專案項目': name,
            '預算編列金額 (A)': f"NT$ {b_val:,.0f}",
            '已核銷金額 (B)': f"NT$ {s_val:,.0f}",
            '剩餘可用額度 (C)': f"NT$ {rem_val:,.0f}",
            '核銷執行進度 (%)': f"{prog:.2f}%",
            '備註說明': desc
        })
    df_cap_tracking = pd.DataFrame(cap_stats)
    df_cap_tracking.index = range(1, len(df_cap_tracking) + 1)
    st.dataframe(df_cap_tracking, use_container_width=True)

    st.markdown("---")
    st.subheader("📄 二、資本門原始發票與核銷流水明細")
    cap_df = df_capital.iloc[1:, [0, 1, 2, 3, 4, 5, 6, 7, 8]].copy()
    cap_df.columns = ['發票開立日期', '發票號碼', '品名', '數量', '單價', '總計(含稅)', '核銷單列印日期', '核銷案號', '說明/備註']
    cap_df = cap_df[
        cap_df['品名'].notna()
        & (cap_df['品名'].astype(str).str.strip() != '')
        & (~cap_df['品名'].astype(str).str.contains('ERP|總計', na=False))
    ]
    cap_df['總計(含稅)'] = cap_df['總計(含稅)'].apply(lambda x: f"NT$ {x:,.0f}" if pd.notnull(x) and isinstance(x, (int, float)) else x)
    cap_df.index = range(1, len(cap_df) + 1)
    st.dataframe(cap_df, use_container_width=True)

# 4. 明細表
elif menu == "📋 明細表":
    st.header("📋 經費支用詳細明細與待沖帳管理")

    tab1, tab2, tab3 = st.tabs(["📄 全部流水帳", "⏳ 待沖帳項目清單", "🔍 可沖帳額度明細"])

    with tab1:
        st.dataframe(all_details, use_container_width=True)

    with tab2:
        pending_df = all_details[all_details[cat_col].isna() | (all_details[cat_col] == '待沖帳')].copy()
        st.dataframe(pending_df, use_container_width=True)
        st.warning(f"目前共有 {len(pending_df)} 筆待沖帳項目，總計核銷總額 NT$ {pending_df[total_amt_col].sum():,.0f} 元。")

    with tab3:
        chongzhang_df = all_details[all_details[chongzhang_amt_col] > 0].copy()
        st.dataframe(chongzhang_df, use_container_width=True)
        st.success(f"有設定可沖帳額度的項目共 {len(chongzhang_df)} 筆，可沖帳額度總計 NT$ {chongzhang_df[chongzhang_amt_col].sum():,.0f} 元。")

# 5. 新增記帳
elif menu == "➕ 新增記帳":
    st.header("➕ 記錄新的經費花費")
    st.markdown("完全對齊明細表 A-K 欄架構：可填寫發票日期、會計核銷科目、實際品項、核銷總額、可沖帳額度、實際支出、代墊人員與核銷案號。")

    with st.form("expense_form"):
        col1, col2 = st.columns(2)
        with col1:
            exp_date = st.date_input("發票/收據日期 (A欄)", value=date.today())
            exp_category = st.selectbox("會計核銷科目 (B欄)", ["餐費", "文具紙張", "印刷", "雜支費", "出席費", "國內旅費", "租金", "資本門", "待沖帳", "代墊還款"])
            exp_item = st.text_input("實際購買品項 (C欄)", value="")
            exp_total_amt = st.number_input("核銷總額 / 發票總額 (D欄)", min_value=0, value=1400, step=100)
        with col2:
            exp_chongzhang = st.number_input("可沖帳額度 (E欄)", min_value=0, value=0, step=50)
            exp_actual = st.number_input("實際支出 (F欄)", min_value=0, value=1400, step=50)
            exp_payer = st.text_input("代墊 / 借支人員", value="")
            exp_status = st.selectbox("還款狀態", ["V", "未還款", "-"])
            exp_case_no = st.text_input("核銷案號 (J欄)", value="")

        submitted = st.form_submit_button("💾 儲存這筆花費紀錄")
        if submitted:
            new_row = {
                "發票/收據日期": str(exp_date),
                cat_col: exp_category,
                item_col: exp_item,
                total_amt_col: exp_total_amt,
                chongzhang_amt_col: exp_chongzhang,
                actual_amt_col: exp_actual,
                "代墊 / 借支人員": exp_payer,
                "自科室借款": 0,
                "還款狀態": exp_status,
                "核銷單\n列印日期": "",
                "核銷案號\n(黃底未借支)": exp_case_no
            }
            st.session_state['new_expenses'].append(new_row)
            st.success(f"✅ 成功新增記錄！科目：**{exp_category}**，核銷總額：**${exp_total_amt:,.0f}** 元（可沖帳額度：**${exp_chongzhang:,.0f}** 元）。")

st.markdown("---")
st.markdown("<p style='text-align: center; color: gray;'>範疇一經費管理系統面板 | Powered by Streamlit & Pandas</p>", unsafe_allow_html=True)