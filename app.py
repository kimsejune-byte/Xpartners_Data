from __future__ import annotations

import io
import os
import tempfile
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
from openpyxl import load_workbook
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import Image, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

# -----------------------------
# Page config
# -----------------------------
st.set_page_config(
    page_title="Xpartners 연습장 대시보드",
    page_icon="📊",
    layout="wide",
)

# -----------------------------
# Theme
# -----------------------------
PALETTE = {
    "bg": "#F7F7F5",
    "card": "#FFFFFF",
    "text": "#202225",
    "muted": "#70757D",
    "line": "#DDDDDA",
    "navy": "#213547",
    "slate": "#5B6C7D",
    "blue": "#4C7DA6",
    "teal": "#6AA6A6",
    "gold": "#B88A44",
    "red": "#C36A5A",
}

PLOTLY_TEMPLATE = {
    "layout": {
        "paper_bgcolor": PALETTE["card"],
        "plot_bgcolor": PALETTE["card"],
        "font": {"family": "Arial, NanumGothic, sans-serif", "color": PALETTE["text"]},
        "title": {"font": {"size": 20, "color": PALETTE["text"]}},
        "margin": {"l": 40, "r": 30, "t": 70, "b": 40},
    }
}

LOCAL_FILE_CANDIDATES = [
    Path(__file__).with_name("xpartners_data.xlsx"),
    Path("xpartners_data.xlsx"),
]

# -----------------------------
# CSS
# -----------------------------
st.markdown(
    f"""
    <style>
    .stApp {{
        background: {PALETTE['bg']};
        color: {PALETTE['text']};
    }}
    .block-container {{
        padding-top: 2rem;
        padding-bottom: 2rem;
        max-width: 1450px;
    }}
    .hero {{
        background: linear-gradient(135deg, #ffffff 0%, #f7f7f5 100%);
        border: 1px solid {PALETTE['line']};
        border-radius: 18px;
        padding: 28px 30px;
        margin-bottom: 18px;
    }}
    .hero h1 {{
        font-size: 34px;
        line-height: 1.15;
        margin: 0 0 10px 0;
        color: {PALETTE['text']};
        font-weight: 700;
    }}
    .hero p {{
        color: {PALETTE['muted']};
        margin: 0;
        font-size: 14px;
    }}
    .kpi-card {{
        background: {PALETTE['card']};
        border: 1px solid {PALETTE['line']};
        border-radius: 16px;
        padding: 18px 18px 14px 18px;
        min-height: 132px;
    }}
    .kpi-label {{
        color: {PALETTE['muted']};
        font-size: 13px;
        margin-bottom: 10px;
    }}
    .kpi-value {{
        color: {PALETTE['text']};
        font-size: 28px;
        font-weight: 700;
        line-height: 1.15;
    }}
    .kpi-sub {{
        color: {PALETTE['muted']};
        font-size: 13px;
        margin-top: 8px;
    }}
    .section-card {{
        background: {PALETTE['card']};
        border: 1px solid {PALETTE['line']};
        border-radius: 18px;
        padding: 10px 12px 2px 12px;
        margin-top: 10px;
    }}
    .insight-card {{
        background: {PALETTE['card']};
        border: 1px solid {PALETTE['line']};
        border-radius: 18px;
        padding: 18px 22px;
        min-height: 340px;
    }}
    .insight-title {{
        font-size: 20px;
        font-weight: 700;
        color: {PALETTE['text']};
        margin-bottom: 10px;
    }}
    .small-note {{
        color: {PALETTE['muted']};
        font-size: 12px;
    }}
    </style>
    """,
    unsafe_allow_html=True,
)


# -----------------------------
# Utility functions
# -----------------------------
def find_local_file() -> Optional[Path]:
    for path in LOCAL_FILE_CANDIDATES:
        if path.exists():
            return path
    return None


def clean_branch(branch: str) -> str:
    if pd.isna(branch):
        return branch
    return str(branch).split("\n")[0].strip()


def year_label_short_to_full(y: int) -> str:
    if y < 100:
        return f"20{y}년"
    return f"{y}년"


def format_eok(value: float) -> str:
    return f"{value / 1e8:,.1f}억"


def format_people(value: float) -> str:
    return f"{value:,.0f}명"


def format_currency(value: float) -> str:
    return f"{value:,.0f}원"


def format_pct(value: Optional[float]) -> str:
    if value is None or pd.isna(value):
        return "-"
    return f"{value * 100:+.1f}%"


def parse_workbook(file_obj) -> pd.DataFrame:
    wb = load_workbook(file_obj, data_only=True)
    if "RAW_DATA" not in wb.sheetnames:
        raise ValueError("RAW_DATA 시트를 찾을 수 없습니다.")

    ws = wb["RAW_DATA"]
    month_row = 4
    months: List[Tuple[int, str]] = []
    for c in range(5, ws.max_column + 1, 2):
        label = ws.cell(month_row, c).value
        if label:
            months.append((c, str(label).strip()))

    records = []
    current_branch = None
    for r in range(8, ws.max_row + 1):
        branch = ws.cell(r, 3).value
        product = ws.cell(r, 4).value
        if branch:
            current_branch = str(branch).strip()
        if not product:
            continue
        for c, month_label in months:
            sales = ws.cell(r, c).value
            visitors = ws.cell(r, c + 1).value
            records.append(
                {
                    "branch_raw": current_branch,
                    "branch": clean_branch(current_branch),
                    "product": str(product).strip(),
                    "month_label": month_label,
                    "sales": float(sales or 0),
                    "visitors": float(visitors or 0),
                }
            )

    df = pd.DataFrame(records)
    if df.empty:
        raise ValueError("파싱된 데이터가 없습니다.")

    year_month = df["month_label"].str.extract(r"(?P<year>\d+)년\s*(?P<month>\d+)월")
    if year_month.isna().any().any():
        raise ValueError("월 라벨에서 연도/월을 추출하지 못했습니다.")

    df["year"] = year_month["year"].astype(int)
    df["month"] = year_month["month"].astype(int)
    df["year_full"] = 2000 + df["year"]
    df["year_label"] = df["year"].apply(year_label_short_to_full)
    df["month_name"] = df["month"].astype(str) + "월"
    df["ym_sort"] = df["year_full"] * 100 + df["month"]
    return df.sort_values(["year", "month", "branch", "product"]).reset_index(drop=True)


@st.cache_data(show_spinner=False)
def load_data_from_bytes(file_bytes: bytes) -> pd.DataFrame:
    return parse_workbook(io.BytesIO(file_bytes))


def build_filtered_views(
    df: pd.DataFrame,
    selected_branches: List[str],
    selected_products: List[str],
    selected_months: List[int],
) -> Dict[str, pd.DataFrame]:
    data = df.copy()
    data = data[data["branch"].isin(selected_branches)]
    data = data[data["month"].isin(selected_months)]

    non_total = data[data["product"] != "합계"].copy()
    non_total = non_total[non_total["product"].isin(selected_products)]

    if non_total.empty:
        display_base = data[data["product"] == "합계"].copy()
    else:
        display_base = (
            non_total.groupby(["branch", "branch_raw", "year", "year_full", "year_label", "month", "month_name", "month_label", "ym_sort"], as_index=False)[["sales", "visitors"]]
            .sum()
        )

    monthly = (
        display_base.groupby(["year", "year_full", "year_label", "month", "month_name", "ym_sort"], as_index=False)[["sales", "visitors"]]
        .sum()
        .sort_values(["year", "month"])
    )

    branch_rank = (
        display_base.groupby(["branch", "year", "year_label"], as_index=False)[["sales", "visitors"]]
        .sum()
        .sort_values(["year", "sales"], ascending=[True, False])
    )

    product_mix = (
        non_total.groupby(["product", "year", "year_label"], as_index=False)[["sales", "visitors"]]
        .sum()
        .sort_values(["year", "sales"], ascending=[True, False])
    )

    raw_download = non_total.copy().sort_values(["branch", "product", "year", "month"])

    return {
        "display_base": display_base,
        "monthly": monthly,
        "branch_rank": branch_rank,
        "product_mix": product_mix,
        "raw_download": raw_download,
    }


def make_growth(current: float, previous: float) -> Optional[float]:
    if previous == 0:
        return None
    return current / previous - 1


def build_monthly_sales_chart(monthly: pd.DataFrame) -> go.Figure:
    fig = px.line(
        monthly,
        x="month",
        y="sales",
        color="year_label",
        markers=True,
        template=PLOTLY_TEMPLATE,
        color_discrete_map={"2025년": PALETTE["slate"], "2026년": PALETTE["navy"], "25년": PALETTE["slate"], "26년": PALETTE["navy"]},
    )
    fig.update_layout(title="월별 매출 비교", xaxis_title="월", yaxis_title="매출")
    fig.update_yaxes(tickformat=",")
    return fig


def build_monthly_visitors_chart(monthly: pd.DataFrame) -> go.Figure:
    fig = px.bar(
        monthly,
        x="month",
        y="visitors",
        color="year_label",
        barmode="group",
        template=PLOTLY_TEMPLATE,
        color_discrete_map={"2025년": PALETTE["teal"], "2026년": PALETTE["blue"], "25년": PALETTE["teal"], "26년": PALETTE["blue"]},
    )
    fig.update_layout(title="월별 내장객 비교", xaxis_title="월", yaxis_title="내장객")
    fig.update_yaxes(tickformat=",")
    return fig


def build_branch_rank_chart(branch_rank: pd.DataFrame, selected_year_label: str) -> go.Figure:
    data = branch_rank[branch_rank["year_label"] == selected_year_label].sort_values("sales", ascending=True)
    fig = px.bar(
        data,
        x="sales",
        y="branch",
        orientation="h",
        template=PLOTLY_TEMPLATE,
        color_discrete_sequence=[PALETTE["navy"]],
    )
    fig.update_layout(title=f"{selected_year_label} 지점별 매출 순위", xaxis_title="매출", yaxis_title="")
    fig.update_xaxes(tickformat=",")
    return fig


def build_product_mix_chart(product_mix: pd.DataFrame) -> go.Figure:
    fig = px.bar(
        product_mix,
        x="product",
        y="sales",
        color="year_label",
        barmode="group",
        template=PLOTLY_TEMPLATE,
        color_discrete_map={"2025년": "#B6C2CE", "2026년": PALETTE["gold"], "25년": "#B6C2CE", "26년": PALETTE["gold"]},
    )
    fig.update_layout(title="상품군별 매출 구성", xaxis_title="상품군", yaxis_title="매출")
    fig.update_yaxes(tickformat=",")
    return fig


def find_korean_font() -> Tuple[Optional[str], Optional[str]]:
    from matplotlib import font_manager as fm

    candidates = ["NanumGothic", "NanumSquare", "NanumBarunGothic", "AppleGothic", "Malgun Gothic"]
    for name in candidates:
        try:
            font_path = fm.findfont(name, fallback_to_default=False)
            if font_path and os.path.exists(font_path):
                return name, font_path
        except Exception:
            continue
    return None, None


def register_korean_font() -> str:
    _, font_path = find_korean_font()
    if font_path:
        try:
            pdfmetrics.registerFont(TTFont("KoreanFont", font_path))
            return "KoreanFont"
        except Exception:
            pass
    return "Helvetica"


def generate_pdf_report(
    monthly: pd.DataFrame,
    branch_rank: pd.DataFrame,
    product_mix: pd.DataFrame,
    meta: Dict[str, str],
) -> bytes:
    import matplotlib.pyplot as plt

    font_name = register_korean_font()
    with tempfile.TemporaryDirectory() as tmpdir:
        chart1 = os.path.join(tmpdir, "sales.png")
        chart2 = os.path.join(tmpdir, "visitors.png")
        chart3 = os.path.join(tmpdir, "branch.png")

        matplotlib_font_name, _ = find_korean_font()
        if matplotlib_font_name:
            plt.rcParams["font.family"] = matplotlib_font_name
        plt.rcParams["axes.unicode_minus"] = False

        fig, ax = plt.subplots(figsize=(7.2, 3.2))
        for year_label, color in [("2025년", PALETTE["slate"]), ("2026년", PALETTE["navy"]), ("25년", PALETTE["slate"]), ("26년", PALETTE["navy"] )]:
            tmp = monthly[monthly["year_label"] == year_label]
            if len(tmp):
                ax.plot(tmp["month"], tmp["sales"] / 1e8, marker="o", linewidth=2.4, color=color, label=year_label)
        ax.set_title("월별 매출 비교")
        ax.set_xlabel("월")
        ax.set_ylabel("매출(억원)")
        ax.grid(axis="y", alpha=0.2)
        ax.legend(frameon=False)
        fig.tight_layout()
        fig.savefig(chart1, dpi=200)
        plt.close(fig)

        fig, ax = plt.subplots(figsize=(7.2, 3.2))
        years = list(monthly["year_label"].drop_duplicates())
        months = sorted(monthly["month"].unique())
        xpos = np.arange(len(months))
        width = 0.38 if len(years) <= 2 else max(0.2, 0.8 / max(len(years), 1))
        offsets = np.linspace(-width / 2, width / 2, max(len(years), 1))
        colors_map = {
            "2025년": PALETTE["teal"],
            "2026년": PALETTE["blue"],
            "25년": PALETTE["teal"],
            "26년": PALETTE["blue"],
        }
        for idx, year_label in enumerate(years):
            tmp = monthly[monthly["year_label"] == year_label].sort_values("month")
            ax.bar(xpos + offsets[idx], tmp["visitors"], width=width, color=colors_map.get(year_label, PALETTE["blue"]), label=year_label)
        ax.set_xticks(xpos)
        ax.set_xticklabels(months)
        ax.set_title("월별 내장객 비교")
        ax.set_xlabel("월")
        ax.set_ylabel("내장객")
        ax.grid(axis="y", alpha=0.2)
        ax.legend(frameon=False)
        fig.tight_layout()
        fig.savefig(chart2, dpi=200)
        plt.close(fig)

        branch_pdf = branch_rank.copy()
        if not branch_pdf.empty:
            latest_label = branch_pdf["year_label"].iloc[-1]
            branch_pdf = branch_pdf[branch_pdf["year_label"] == latest_label].sort_values("sales", ascending=True).tail(10)
            fig, ax = plt.subplots(figsize=(7.2, 4.2))
            ax.barh(branch_pdf["branch"], branch_pdf["sales"] / 1e8, color=PALETTE["navy"])
            ax.set_title(f"{latest_label} 지점별 매출 순위")
            ax.set_xlabel("매출(억원)")
            ax.grid(axis="x", alpha=0.2)
            fig.tight_layout()
            fig.savefig(chart3, dpi=200)
            plt.close(fig)

        buffer = io.BytesIO()
        doc = SimpleDocTemplate(buffer, pagesize=A4, rightMargin=16 * mm, leftMargin=16 * mm, topMargin=14 * mm, bottomMargin=14 * mm)
        styles = getSampleStyleSheet()
        title_style = ParagraphStyle("TitleKo", parent=styles["Heading1"], fontName=font_name, fontSize=18, leading=24, textColor=colors.HexColor(PALETTE["text"]))
        sub_style = ParagraphStyle("SubKo", parent=styles["BodyText"], fontName=font_name, fontSize=9.5, leading=14, textColor=colors.HexColor(PALETTE["muted"]))
        body_style = ParagraphStyle("BodyKo", parent=styles["BodyText"], fontName=font_name, fontSize=10.5, leading=16, textColor=colors.HexColor(PALETTE["text"]))

        years = sorted(monthly["year_label"].unique().tolist())
        if len(years) >= 2:
            cur = monthly[monthly["year_label"] == years[-1]][["sales", "visitors"]].sum()
            prev = monthly[monthly["year_label"] == years[0]][["sales", "visitors"]].sum()
        else:
            cur = monthly[["sales", "visitors"]].sum()
            prev = pd.Series({"sales": 0, "visitors": 0})

        sales_growth = make_growth(float(cur["sales"]), float(prev["sales"]))
        visitors_growth = make_growth(float(cur["visitors"]), float(prev["visitors"]))
        ticket_cur = float(cur["sales"] / cur["visitors"]) if float(cur["visitors"]) else 0

        story = []
        story.append(Paragraph("Xpartners 연습장 대시보드 리포트", title_style))
        story.append(Paragraph(meta.get("subtitle", "선택된 필터 기준 요약"), sub_style))
        story.append(Spacer(1, 8))

        table_data = [
            ["지표", "값"],
            [f"{years[-1] if years else '현재'} 누적 매출", format_eok(float(cur["sales"]))],
            [f"{years[-1] if years else '현재'} 누적 내장객", format_people(float(cur["visitors"]))],
            ["객단가", format_currency(ticket_cur)],
            ["매출 증감률", format_pct(sales_growth)],
            ["내장객 증감률", format_pct(visitors_growth)],
        ]
        t = Table(table_data, colWidths=[60 * mm, 90 * mm])
        t.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(PALETTE["navy"])),
                    ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                    ("FONTNAME", (0, 0), (-1, -1), font_name),
                    ("FONTSIZE", (0, 0), (-1, -1), 10),
                    ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor(PALETTE["line"])),
                    ("BACKGROUND", (0, 1), (-1, -1), colors.white),
                    ("TOPPADDING", (0, 0), (-1, -1), 6),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
                ]
            )
        )
        story.append(t)
        story.append(Spacer(1, 12))

        story.append(Paragraph("월별 비교 차트", body_style))
        story.append(Spacer(1, 6))
        story.append(Image(chart1, width=175 * mm, height=77 * mm))
        story.append(Spacer(1, 8))
        story.append(Image(chart2, width=175 * mm, height=77 * mm))
        story.append(Spacer(1, 10))
        if os.path.exists(chart3):
            story.append(Paragraph("지점별 순위", body_style))
            story.append(Spacer(1, 6))
            story.append(Image(chart3, width=175 * mm, height=98 * mm))
            story.append(Spacer(1, 10))

        if not product_mix.empty:
            story.append(Paragraph("상품군별 매출 요약", body_style))
            product_table = [["상품군", "연도", "매출"]]
            for _, row in product_mix.sort_values(["product", "year"]).iterrows():
                product_table.append([str(row["product"]), str(row["year_label"]), format_eok(float(row["sales"]))])
            pt = Table(product_table, colWidths=[55 * mm, 35 * mm, 60 * mm])
            pt.setStyle(
                TableStyle(
                    [
                        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(PALETTE["gold"])),
                        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                        ("FONTNAME", (0, 0), (-1, -1), font_name),
                        ("FONTSIZE", (0, 0), (-1, -1), 9.5),
                        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor(PALETTE["line"])),
                        ("TOPPADDING", (0, 0), (-1, -1), 5),
                        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
                    ]
                )
            )
            story.append(Spacer(1, 6))
            story.append(pt)

        doc.build(story)
        buffer.seek(0)
        return buffer.getvalue()


def export_filtered_csv(df: pd.DataFrame) -> bytes:
    output = io.StringIO()
    df.to_csv(output, index=False, encoding="utf-8-sig")
    return output.getvalue().encode("utf-8-sig")


# -----------------------------
# Load file
# -----------------------------
st.markdown(
    """
    <div class="hero">
      <h1>Xpartners 연습장 매출/내장객 대시보드</h1>
      <p>Streamlit 기반 인터랙티브 대시보드 · 작년/올해 비교 · 지점 순위 · 상품군 구성 · PDF 리포트 다운로드</p>
    </div>
    """,
    unsafe_allow_html=True,
)

uploaded_file = st.sidebar.file_uploader("엑셀 업로드 (.xlsx)", type=["xlsx"])
file_bytes: Optional[bytes] = None
source_label = ""

if uploaded_file is not None:
    file_bytes = uploaded_file.getvalue()
    source_label = f"업로드 파일: {uploaded_file.name}"
else:
    local_file = find_local_file()
    if local_file:
        file_bytes = local_file.read_bytes()
        source_label = f"기본 파일: {local_file.name}"

if not file_bytes:
    st.info("왼쪽 사이드바에서 엑셀 파일을 업로드하거나, app.py와 같은 폴더에 xpartners_data.xlsx를 넣어주세요.")
    st.stop()

try:
    df = load_data_from_bytes(file_bytes)
except Exception as e:
    st.error(f"파일을 읽는 중 오류가 발생했습니다: {e}")
    st.stop()

# -----------------------------
# Sidebar filters
# -----------------------------
st.sidebar.markdown("### 데이터 정보")
st.sidebar.caption(source_label)

all_branches = sorted(df["branch"].dropna().unique().tolist())
all_products = sorted(df.loc[df["product"] != "합계", "product"].dropna().unique().tolist())
all_months = sorted(df["month"].dropna().unique().tolist())
all_year_labels = sorted(df["year_label"].dropna().unique().tolist())

selected_branches = st.sidebar.multiselect("지점", all_branches, default=all_branches)
selected_products = st.sidebar.multiselect("상품군", all_products, default=all_products)
selected_months = st.sidebar.multiselect("월", all_months, default=all_months)
rank_year = st.sidebar.selectbox("지점 순위 기준 연도", all_year_labels, index=len(all_year_labels) - 1 if all_year_labels else 0)

if not selected_branches or not selected_products or not selected_months:
    st.warning("지점, 상품군, 월 필터에서 최소 1개 이상 선택해주세요.")
    st.stop()

views = build_filtered_views(df, selected_branches, selected_products, selected_months)
monthly = views["monthly"]
branch_rank = views["branch_rank"]
product_mix = views["product_mix"]
raw_download = views["raw_download"]

if monthly.empty:
    st.warning("현재 필터 조건에 해당하는 데이터가 없습니다.")
    st.stop()

# -----------------------------
# KPIs
# -----------------------------
years_present = sorted(monthly["year_label"].unique().tolist())
if len(years_present) >= 2:
    prev_label, cur_label = years_present[0], years_present[-1]
else:
    prev_label, cur_label = None, years_present[0]

current_totals = monthly[monthly["year_label"] == cur_label][["sales", "visitors"]].sum()
previous_totals = monthly[monthly["year_label"] == prev_label][["sales", "visitors"]].sum() if prev_label else pd.Series({"sales": 0.0, "visitors": 0.0})

sales_growth = make_growth(float(current_totals["sales"]), float(previous_totals["sales"])) if prev_label else None
visitors_growth = make_growth(float(current_totals["visitors"]), float(previous_totals["visitors"])) if prev_label else None
current_ticket = float(current_totals["sales"] / current_totals["visitors"]) if float(current_totals["visitors"]) else 0
previous_ticket = float(previous_totals["sales"] / previous_totals["visitors"]) if float(previous_totals["visitors"]) else 0

k1, k2, k3, k4 = st.columns(4)
with k1:
    st.markdown(
        f"""
        <div class="kpi-card">
          <div class="kpi-label">{cur_label} 누적 매출</div>
          <div class="kpi-value">{format_eok(float(current_totals['sales']))}</div>
          <div class="kpi-sub">전년 동기 대비 {format_pct(sales_growth)}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
with k2:
    st.markdown(
        f"""
        <div class="kpi-card">
          <div class="kpi-label">{cur_label} 누적 내장객</div>
          <div class="kpi-value">{format_people(float(current_totals['visitors']))}</div>
          <div class="kpi-sub">전년 동기 대비 {format_pct(visitors_growth)}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
with k3:
    st.markdown(
        f"""
        <div class="kpi-card">
          <div class="kpi-label">객단가</div>
          <div class="kpi-value">{format_currency(current_ticket)}</div>
          <div class="kpi-sub">비교 연도 객단가 {format_currency(previous_ticket) if previous_ticket else '-'}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
with k4:
    st.markdown(
        f"""
        <div class="kpi-card">
          <div class="kpi-label">필터 범위</div>
          <div class="kpi-value">{min(selected_months)}~{max(selected_months)}월</div>
          <div class="kpi-sub">지점 {len(selected_branches)}개 · 상품군 {len(selected_products)}개</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

# -----------------------------
# Charts
# -----------------------------
left, right = st.columns(2)
with left:
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.plotly_chart(build_monthly_sales_chart(monthly), use_container_width=True)
    st.markdown('</div>', unsafe_allow_html=True)
with right:
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.plotly_chart(build_monthly_visitors_chart(monthly), use_container_width=True)
    st.markdown('</div>', unsafe_allow_html=True)

left, mid, right = st.columns([1.15, 1.0, 0.85])
with left:
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.plotly_chart(build_branch_rank_chart(branch_rank, rank_year), use_container_width=True)
    st.markdown('</div>', unsafe_allow_html=True)
with mid:
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.plotly_chart(build_product_mix_chart(product_mix), use_container_width=True)
    st.markdown('</div>', unsafe_allow_html=True)
with right:
    month_peak = monthly[monthly["year_label"] == cur_label].sort_values("sales", ascending=False).iloc[0]
    rank_latest = branch_rank[branch_rank["year_label"] == rank_year].sort_values("sales", ascending=False)
    top_branch = rank_latest.iloc[0] if not rank_latest.empty else None
    weakest_branch = rank_latest.iloc[-1] if not rank_latest.empty else None
    st.markdown(
        f"""
        <div class="insight-card">
          <div class="insight-title">핵심 인사이트</div>
          <p>• {cur_label} 누적 매출은 <b>{format_eok(float(current_totals['sales']))}</b>, 전년 동기 대비 <b>{format_pct(sales_growth)}</b></p>
          <p>• {cur_label} 누적 내장객은 <b>{format_people(float(current_totals['visitors']))}</b>, 전년 동기 대비 <b>{format_pct(visitors_growth)}</b></p>
          <p>• 최고 매출 월은 <b>{int(month_peak['month'])}월</b>이며 매출은 <b>{format_eok(float(month_peak['sales']))}</b></p>
          <p>• {rank_year} 매출 1위 지점은 <b>{top_branch['branch'] if top_branch is not None else '-'}</b></p>
          <p>• 현재 필터 기준 최하위 지점은 <b>{weakest_branch['branch'] if weakest_branch is not None else '-'}</b></p>
          <div class="small-note">※ 필터가 바뀌면 인사이트와 PDF 리포트도 함께 갱신됩니다.</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

# -----------------------------
# Data tables & download
# -----------------------------
st.markdown("### 다운로드")
d1, d2 = st.columns([1, 1])
with d1:
    st.download_button(
        label="필터 적용 데이터 CSV 다운로드",
        data=export_filtered_csv(raw_download),
        file_name="xpartners_filtered_data.csv",
        mime="text/csv",
        use_container_width=True,
    )
with d2:
    subtitle = f"{', '.join(years_present)} / {min(selected_months)}~{max(selected_months)}월 / 지점 {len(selected_branches)}개 / 상품군 {len(selected_products)}개"
    pdf_bytes = generate_pdf_report(monthly, branch_rank, product_mix, {"subtitle": subtitle})
    st.download_button(
        label="PDF 리포트 다운로드",
        data=pdf_bytes,
        file_name="xpartners_dashboard_report.pdf",
        mime="application/pdf",
        use_container_width=True,
    )

with st.expander("원본 형태에 가까운 상세 데이터 보기"):
    st.dataframe(
        raw_download[["branch", "product", "year_label", "month", "sales", "visitors"]],
        use_container_width=True,
        hide_index=True,
    )

st.caption("팁: 기본 파일 없이 실행하려면 사이드바에서 엑셀을 업로드하세요. 기본 파일을 함께 두면 즉시 실행됩니다.")
