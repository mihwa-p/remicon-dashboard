"""
레미콘 계열사 월별 실적·예산 모니터링 대시보드
- 실행 방법: .venv\\Scripts\\streamlit.exe run app.py
"""

import re
from datetime import datetime
from html import escape
from io import BytesIO
from pathlib import Path

import pandas as pd
import plotly.graph_objects as go
import streamlit as st
from openpyxl.styles import Font

# ---------------------------------------------------------------
# 1. 화면 기본 설정
# ---------------------------------------------------------------
st.set_page_config(page_title="레미콘 실적 대시보드", page_icon="📊", layout="wide")

DATA_FILE = Path(__file__).parent / "data" / "sample_data.xlsx"

# 그래프·표 색상 (계획은 연한 파랑, 실적은 진한 파랑, 경고는 빨강)
PLAN_COLOR = "#84b9f3"
ACTUAL_COLOR = "#257de0"
WARNING_RED = "#dc3c3d"

# 툴팁 색상과 항목명-값 사이 간격
TOOLTIP_TEXT = "#191919"     # 값 (진한 검정)
TOOLTIP_LABEL = "#777777"    # 항목명 (회색)
TOOLTIP_BORDER = "#dddddd"   # 테두리 (옅은 회색)
GAP = " " * 4           # 줄바꿈 없는 빈칸 4개

# 모든 그래프가 함께 쓰는 툴팁 모양: 흰 배경, 옅은 회색 테두리, 글자 14
TOOLTIP_STYLE = dict(
    bgcolor="white",
    bordercolor=TOOLTIP_BORDER,
    font=dict(size=14, color=TOOLTIP_TEXT),
    align="left",
)

# 월별 추이: 작년 실적 선 색 (회색)과 지표별 설정
LAST_YEAR_COLOR = "#9e9e9e"
METRICS = {
    # 지표: (실적 열, 계획 열, 단위, 숫자 형식)
    "판매량": dict(actual="판매량", plan="판매계획량", unit="㎥", fmt=",.0f"),
    "매출액": dict(actual="매출액", plan="매출계획", unit="백만원", fmt=",.1f"),
    "영업이익": dict(actual="영업이익", plan="영업이익계획", unit="백만원", fmt=",.1f"),
}


# ---------------------------------------------------------------
# 2. 데이터 불러오기·검사 (샘플 데이터와 업로드 파일 모두 같은 검사를 거침)
# ---------------------------------------------------------------
# 엑셀 양식: 시트 이름 → (모든 열, 숫자여야 하는 열)
SHEET_SPEC = {
    "월별실적": (
        ["월", "사업장", "판매량", "판매계획량", "매출액", "매출계획", "영업이익", "영업이익계획"],
        ["판매량", "판매계획량", "매출액", "매출계획", "영업이익", "영업이익계획"],
    ),
    "거래처별판매": (
        ["월", "사업장", "거래처구분", "판매량", "판매단가", "수금계획", "수금실적"],
        ["판매량", "판매단가", "수금계획", "수금실적"],
    ),
    "예산실적": (
        ["월", "사업장", "비용구분", "계정과목", "계획예산", "실행예산"],
        ["계획예산", "실행예산"],
    ),
}
MAX_PROBLEMS_SHOWN = 15  # 문제가 많을 때 화면에 보여줄 최대 개수


def normalize_month(value) -> str | None:
    """'월' 칸을 '2026-10' 형식 글자로 통일. 알아볼 수 없으면 None
    (엑셀이 2026-10을 날짜로 바꿔 저장한 경우, '2026년 10월', '2026.10'도 허용)"""
    if isinstance(value, (pd.Timestamp, datetime)):
        return value.strftime("%Y-%m")
    match = re.fullmatch(r"\s*(\d{4})\s*[-./년]\s*(\d{1,2})\s*월?\s*", str(value))
    if match and 1 <= int(match.group(2)) <= 12:
        return f"{match.group(1)}-{int(match.group(2)):02d}"
    return None


def clean_sheets(raw: dict[str, pd.DataFrame]) -> tuple[dict[str, pd.DataFrame], list[str]]:
    """엑셀 시트들을 검사하고 정리. (정리된 시트들, 문제 목록)을 돌려줌. 문제 목록이 비어 있어야 사용 가능
    - 시트·열 이름이 양식과 같은지
    - '월'이 '연도-월' 형식인지
    - 숫자 칸에 글자가 섞이지 않았는지 (천 단위 쉼표 '1,234'는 숫자로 인정)"""
    problems = []
    missing_sheets = [name for name in SHEET_SPEC if name not in raw]
    if missing_sheets:
        problems.append(
            f"시트가 없습니다: {', '.join(missing_sheets)} "
            f"(올린 파일의 시트: {', '.join(map(str, raw)) or '없음'})"
        )

    cleaned = {}
    for name, (columns, numeric_cols) in SHEET_SPEC.items():
        if name not in raw:
            continue
        df = raw[name].copy()
        df.columns = [str(c).strip() for c in df.columns]
        missing_cols = [c for c in columns if c not in df.columns]
        if missing_cols:
            problems.append(f"'{name}' 시트에 없는 열: {', '.join(missing_cols)}")
            continue
        df = df[columns].dropna(how="all")  # 완전히 빈 줄은 무시
        excel_row = df.index + 2            # 엑셀 줄 번호 (1행은 열 이름)

        # 월: '2026-10' 형식으로 통일
        months = df["월"].map(lambda v: None if pd.isna(v) else normalize_month(v))
        for row, value in zip(excel_row[months.isna()], df.loc[months.isna(), "월"]):
            shown = "빈칸" if pd.isna(value) else f"'{value}'"
            problems.append(f"'{name}' 시트 {row}번째 줄 '월' 칸: {shown} → 2026-10 같은 '연도-월' 형식이어야 합니다")
        df["월"] = months

        # 글자 열: 앞뒤 빈칸 제거
        for col in [c for c in columns if c not in numeric_cols and c != "월"]:
            df[col] = df[col].where(df[col].isna(), df[col].astype(str).str.strip())

        # 숫자 열: 글자가 섞인 칸 찾기
        for col in numeric_cols:
            text = df[col].astype("string").str.replace(",", "", regex=False).str.strip()
            numbers = pd.to_numeric(text, errors="coerce")
            bad = df[col].notna() & text.ne("").fillna(False) & numbers.isna()
            for row, value in zip(excel_row[bad], df.loc[bad, col]):
                problems.append(f"'{name}' 시트 {row}번째 줄 '{col}' 칸: '{value}' → 숫자가 아닙니다")
            df[col] = numbers
        cleaned[name] = df.reset_index(drop=True)

    if not problems and cleaned["월별실적"]["판매량"].isna().all():
        problems.append("'월별실적' 시트에 실적(판매량)이 들어 있는 달이 하나도 없습니다")
    return cleaned, problems


@st.cache_data  # 샘플 파일은 한 번 읽어 기억해 둠 (업로드 파일은 기억 저장소에 넣지 않음)
def load_sample(path: Path) -> dict[str, pd.DataFrame]:
    cleaned, _ = clean_sheets(pd.read_excel(path, sheet_name=None))
    return cleaned


def read_upload(uploaded) -> tuple[dict[str, pd.DataFrame], list[str]]:
    """업로드한 엑셀을 읽고 검사. 결과는 이 화면(세션)의 st.session_state에만 보관하고 서버에 저장하지 않음
    같은 파일이면 화면이 바뀔 때마다 다시 읽지 않도록 파일 번호(file_id)로 확인"""
    saved = st.session_state.get("upload")
    if saved and saved["file_id"] == uploaded.file_id:
        return saved["data"], saved["problems"]
    try:
        raw = pd.read_excel(uploaded, sheet_name=None)
        data, problems = clean_sheets(raw)
    except Exception:
        data, problems = {}, ["엑셀 파일을 읽을 수 없습니다. .xlsx 형식의 엑셀 파일인지 확인해 주세요."]
    st.session_state["upload"] = {"file_id": uploaded.file_id, "data": data, "problems": problems}
    return data, problems


@st.cache_data
def make_template() -> bytes:
    """업로드 양식 엑셀: 3개 시트, 열 이름, 예시 2줄 (월 칸은 '글자' 서식이라 엑셀이 날짜로 바꾸지 않음)"""
    examples = {
        "월별실적": [
            ["2026-11", "A레미콘", 36000, 36960, 3820.5, 3921.1, 330.2, 345.1],
            ["2026-11", "B레미콘", 29800, 30590, 3040.0, 3119.3, 205.4, 212.1],
        ],
        "거래처별판매": [
            ["2026-11", "A레미콘", "법인", 21600, 106400, 2250.3, 2180.7],
            ["2026-11", "A레미콘", "개인단종", 9000, 103700, 920.5, 880.2],
        ],
        "예산실적": [
            ["2026-11", "A레미콘", "제조경비", "원재료비", 2300.0, 2280.5],
            ["2026-11", "A레미콘", "판관비", "급여", 120.0, 118.3],
        ],
    }
    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        for name, (columns, _) in SHEET_SPEC.items():
            pd.DataFrame(examples[name], columns=columns).to_excel(writer, sheet_name=name, index=False)
            sheet = writer.sheets[name]
            for cell in sheet[1]:  # 열 이름 줄: 굵게, 칸 너비
                cell.font = Font(bold=True)
                sheet.column_dimensions[cell.column_letter].width = max(12, len(str(cell.value)) * 2 + 4)
            for row in range(2, 501):  # 월 칸(A열)은 글자 서식
                sheet.cell(row=row, column=1).number_format = "@"
    return buffer.getvalue()


def to_korean_month(ym: str) -> str:
    """'2026-10' → '2026년 10월'"""
    year, month = ym.split("-")
    return f"{year}년 {int(month)}월"


def previous_year(ym: str) -> str:
    """'2026-10' → '2025-10'"""
    year, month = ym.split("-")
    return f"{int(year) - 1}-{month}"


def month_total(df: pd.DataFrame, ym: str) -> dict | None:
    """선택한 달의 4개 사업장 합계. 실적이 없는 달이면 None"""
    rows = df[df["월"] == ym]
    if rows.empty or rows["판매량"].isna().all():
        return None
    total = rows[["판매량", "판매계획량", "매출액", "매출계획", "영업이익", "영업이익계획"]].sum()
    total["영업이익률"] = total["영업이익"] / total["매출액"] * 100
    total["영업이익률계획"] = total["영업이익계획"] / total["매출계획"] * 100
    return total.to_dict()


# ---------------------------------------------------------------
# 3. 증감 표시 만들기 (증가 초록 ▲, 감소 빨강 ▼)
# ---------------------------------------------------------------
def change_text(current: float, base: float | None, is_rate: bool = False) -> str:
    """
    is_rate=False: 증감률(%)로 표시   예) ▲ 3.2%
    is_rate=True : 차이(%p)로 표시    예) ▼ 0.8%p  (영업이익률처럼 이미 %인 값)
    """
    if base is None or pd.isna(base) or (not is_rate and base == 0):
        return ":gray[비교 데이터 없음]"

    if is_rate:
        diff = current - base
        text = f"{abs(diff):.1f}%p"
    else:
        diff = (current - base) / abs(base) * 100
        text = f"{abs(diff):.1f}%"

    if round(diff, 1) > 0:
        return f":green[▲ {text}]"
    if round(diff, 1) < 0:
        return f":red[▼ {text}]"
    return f":gray[－ {text}]"


def kpi_card(label: str, value: str, vs_plan: str, vs_last_year: str) -> None:
    """KPI 카드 1개: 제목, 큰 숫자, 계획 대비, 전년 동월 대비"""
    with st.container(border=True):
        st.markdown(f"**{label}**")
        st.markdown(
            f"<div style='font-size:2rem; font-weight:700; line-height:1.3'>{value}</div>",
            unsafe_allow_html=True,
        )
        st.markdown(f"계획 대비 &nbsp; {vs_plan}")
        st.markdown(f"전년 동월 대비 &nbsp; {vs_last_year}")


# ---------------------------------------------------------------
# 4. 사업장 비교용 계산·그래프·표
# ---------------------------------------------------------------
def add_rates(rows: pd.DataFrame) -> pd.DataFrame:
    """영업이익률과 계획 달성률 계산"""
    rows = rows.copy()
    rows["영업이익률"] = rows["영업이익"] / rows["매출액"] * 100
    rows["계획 영업이익률"] = rows["영업이익계획"] / rows["매출계획"] * 100
    rows["판매량 달성률"] = rows["판매량"] / rows["판매계획량"] * 100
    rows["매출 달성률"] = rows["매출액"] / rows["매출계획"] * 100
    rows["영업이익 달성률"] = rows["영업이익"] / rows["영업이익계획"] * 100
    return rows


def site_summary(df: pd.DataFrame, ym: str) -> pd.DataFrame:
    """선택한 달의 사업장별 실적과 계획 달성률"""
    rows = df[df["월"] == ym].sort_values("사업장").reset_index(drop=True)
    return add_rates(rows)


def with_total_row(sites: pd.DataFrame) -> pd.DataFrame:
    """사업장 표 맨 아래에 '합계' 줄 추가
    - 금액·판매량은 더하고, 비율은 더한 값으로 다시 계산 (사업장 비율의 평균이 아님)"""
    sum_cols = ["판매량", "판매계획량", "매출액", "매출계획", "영업이익", "영업이익계획"]
    total = sites[sum_cols].sum().to_frame().T
    total.insert(0, "사업장", "합계")
    return pd.concat([sites, add_rates(total)], ignore_index=True)


def bold_total_row(row: pd.Series) -> list[str]:
    """합계 줄은 굵은 글씨"""
    style = "font-weight: 700" if row["사업장"] == "합계" else ""
    return [style] * len(row)


def rate_label(rate: float) -> str:
    """막대 위 달성률 글자: '95.3%'. 100% 미만은 빨간 글씨"""
    text = f"{rate:.1f}%"
    if round(rate, 1) < 100:
        return f"<span style='color:{WARNING_RED}'><b>{text}</b></span>"
    return text


def tooltip_line(label: str, value: str) -> str:
    """툴팁 한 줄: 회색 항목명 + 굵은 값"""
    return f"<span style='color:{TOOLTIP_LABEL}'>{label}</span>{GAP}<b>{value}</b>"


def tooltip_html(row: pd.Series, plan_col: str, actual_col: str, rate_col: str) -> str:
    """사업장 하나의 툴팁 내용
    사업장명(굵게) / 빈 줄 / 금액 2줄 / 빈 줄 / 비율 3줄"""
    # 항목명 길이를 맞추기 위해 한글 폭의 빈칸(　)을 채움 → 값이 세로로 대략 나란히 보임
    lines = [
        f"<b>{row['사업장']}</b>",
        "",
        tooltip_line("계획", f"{row[plan_col]:,.1f} 백만원"),
        tooltip_line("실적", f"{row[actual_col]:,.1f} 백만원"),
        "",
        tooltip_line("계획 달성률　　", f"{row[rate_col]:.1f}%"),
        tooltip_line("실적 영업이익률", f"{row['영업이익률']:.1f}%"),
        tooltip_line("계획 영업이익률", f"{row['계획 영업이익률']:.1f}%"),
    ]
    return "<br>".join(lines)


def plan_vs_actual_chart(
    rows: pd.DataFrame, plan_col: str, actual_col: str, rate_col: str
) -> go.Figure:
    """사업장별 계획(연한 파랑)과 실적(진한 파랑)을 나란히 놓은 막대그래프
    실적 막대 위에는 계획 달성률을 표시"""
    # 툴팁(마우스를 올리면 뜨는 상자): 계획·실적 막대 모두 같은 상자를 보여줌
    hover_texts = [tooltip_html(row, plan_col, actual_col, rate_col) for _, row in rows.iterrows()]

    fig = go.Figure()
    for name, col, color in [("계획", plan_col, PLAN_COLOR), ("실적", actual_col, ACTUAL_COLOR)]:
        is_actual = name == "실적"
        fig.add_bar(
            name=name,
            x=rows["사업장"],
            y=rows[col],
            marker_color=color,
            hovertext=hover_texts,
            hovertemplate="%{hovertext}<extra></extra>",  # <extra></extra>: 옆에 붙는 계열 이름 숨김
            text=[rate_label(r) for r in rows[rate_col]] if is_actual else None,
            textposition="outside" if is_actual else None,  # 막대 바깥(위쪽)에 글자
            cliponaxis=False,  # 글자가 그래프 영역 밖으로 나가도 잘리지 않게
        )
    fig.update_layout(
        barmode="group",          # 막대를 나란히
        bargap=0.35,              # 사업장 사이 간격
        bargroupgap=0.08,         # 계획·실적 막대 사이 간격
        barcornerradius=4,        # 막대 끝을 살짝 둥글게
        hovermode="closest",      # 마우스를 올린 막대에 툴팁 하나만
        hoverlabel=TOOLTIP_STYLE,
        height=340,
        margin=dict(t=30, b=10, l=10, r=10),
        legend=dict(orientation="h", x=0, y=1.12),
        uniformtext=dict(minsize=11, mode="show"),  # 막대 위 글자 크기를 모두 같게
        # 막대 위 글자가 들어갈 자리를 위해 세로축을 15% 여유 있게
        yaxis=dict(title="백만원", tickformat=",",
                   range=[0, rows[[plan_col, actual_col]].max().max() * 1.15]),
    )
    return fig


def red_if_below_plan(value: float) -> str:
    """계획 달성률이 100% 미만이면 빨간 글씨
    (화면에 보이는 소수점 1자리 기준: 99.97%는 '100.0%'로 보이므로 빨간색으로 칠하지 않음)"""
    return f"color: {WARNING_RED}; font-weight: 600" if round(value, 1) < 100 else ""


# ---------------------------------------------------------------
# 5. 월별 추이용 계산·그래프
# ---------------------------------------------------------------
def yearly_table(df: pd.DataFrame, site: str, metric: str, year: int) -> pd.DataFrame:
    """1~12월 표: 올해 실적, 작년 실적, 올해 계획 (사업장 '전체'면 4곳 합계)"""
    m = METRICS[metric]
    rows = df if site == "전체" else df[df["사업장"] == site]
    # min_count=1: 실적이 비어 있는 달(2026년 11~12월)을 0이 아닌 '빈 값'으로 유지
    by_month = rows.groupby("월")[[m["actual"], m["plan"]]].sum(min_count=1)
    this_year = by_month.reindex([f"{year}-{mm:02d}" for mm in range(1, 13)])
    last_year = by_month.reindex([f"{year - 1}-{mm:02d}" for mm in range(1, 13)])
    return pd.DataFrame({
        "월": range(1, 13),
        "올해 실적": this_year[m["actual"]].to_numpy(),
        "작년 실적": last_year[m["actual"]].to_numpy(),
        "올해 계획": this_year[m["plan"]].to_numpy(),
    })


def fmt_amount(value: float, metric: str) -> str:
    """판매량은 '12,345 ㎥', 금액은 '1,234.5 백만원'. 값이 없으면 '-'"""
    if pd.isna(value):
        return "-"
    m = METRICS[metric]
    return f"{value:{m['fmt']}} {m['unit']}"


def trend_tooltip(row: pd.Series, metric: str, site: str, year: int) -> str:
    """월별 추이 툴팁: 제목(굵게) / 빈 줄 / 실적·계획 3줄 / 빈 줄 / 비율 2줄"""
    actual, last, plan = row["올해 실적"], row["작년 실적"], row["올해 계획"]
    rate = "-" if pd.isna(actual) or not plan else f"{actual / plan * 100:.1f}%"
    if pd.isna(actual) or pd.isna(last) or not last:
        yoy = "-"
    else:
        change = (actual - last) / abs(last) * 100
        yoy = f"{'▲' if change > 0 else '▼' if change < 0 else '－'} {abs(change):.1f}%"
    lines = [
        f"<b>{year}년 {int(row['월'])}월 · {site}</b>",
        "",
        tooltip_line(f"{year}년 실적", fmt_amount(actual, metric)),
        tooltip_line(f"{year - 1}년 실적", fmt_amount(last, metric)),
        tooltip_line(f"{year}년 계획", fmt_amount(plan, metric)),
        "",
        tooltip_line("계획 달성률", rate),
        tooltip_line("전년 증감률", yoy),
    ]
    return "<br>".join(lines)


def trend_chart(table: pd.DataFrame, metric: str, site: str, year: int, base_month: int) -> go.Figure:
    """1~12월 꺾은선: 올해 실적(진한 파랑), 작년 실적(회색), 올해 계획(연한 파랑 점선)"""
    hover_texts = [trend_tooltip(row, metric, site, year) for _, row in table.iterrows()]
    lines = [
        # (열 이름, 범례 이름, 색, 선 모양)
        ("올해 실적", f"{year}년 실적", ACTUAL_COLOR, "solid"),
        ("작년 실적", f"{year - 1}년 실적", LAST_YEAR_COLOR, "solid"),
        ("올해 계획", f"{year}년 계획", PLAN_COLOR, "dash"),
    ]
    fig = go.Figure()
    for col, name, color, dash in lines:
        if table[col].isna().all():  # 데이터가 없는 선(예: 2024년 실적)은 그리지 않음
            continue
        fig.add_scatter(
            x=table["월"],
            y=table[col],
            name=name,
            mode="lines+markers",
            line=dict(color=color, width=2, dash=dash),
            marker=dict(size=8),
            hovertext=hover_texts,
            hovertemplate="%{hovertext}<extra></extra>",
        )
    # 기준월 세로 점선
    fig.add_vline(
        x=base_month, line_dash="dot", line_color="#888888", line_width=1.5,
        annotation_text=f"기준월 {base_month}월", annotation_position="top",
        annotation_font=dict(size=12, color="#888888"),
    )
    fig.update_layout(
        hovermode="closest",
        hoverlabel=TOOLTIP_STYLE,
        height=380,
        margin=dict(t=40, b=10, l=10, r=10),
        legend=dict(orientation="h", x=0, y=1.15),
        xaxis=dict(tickvals=list(range(1, 13)), ticktext=[f"{mm}월" for mm in range(1, 13)],
                   range=[0.5, 12.5]),
        yaxis=dict(title=METRICS[metric]["unit"], tickformat=","),
    )
    return fig


def annual_progress(df: pd.DataFrame, site: str, metric: str, year: int, base_month: int) -> dict:
    """진도 관련 숫자 계산
    - 연간 진도율       = 1월~기준월 누적 실적 ÷ 1~12월 계획 합계 × 100
    - 누적 계획 대비 달성률 = 1월~기준월 누적 실적 ÷ 1월~기준월 누적 계획 × 100
      (계획에 이미 계절성(겨울 비수기 등)이 반영돼 있어, 연간 진도율의 한계를 보완)"""
    m = METRICS[metric]
    rows = df if site == "전체" else df[df["사업장"] == site]
    rows = rows[rows["월"].str.startswith(f"{year}-")]
    until_base = rows["월"].str[5:].astype(int) <= base_month
    cum_actual = rows.loc[until_base, m["actual"]].sum()
    cum_plan = rows.loc[until_base, m["plan"]].sum()
    annual_plan = rows[m["plan"]].sum()
    return {
        "누적 실적": cum_actual,
        "누적 계획": cum_plan,
        "연간 계획": annual_plan,
        "연간 진도율": cum_actual / annual_plan * 100,
        "누적 달성률": cum_actual / cum_plan * 100,
    }


# ---------------------------------------------------------------
# 6. 예산 집행 모니터링용 계산·그래프·표
# ---------------------------------------------------------------
def budget_by_account(df: pd.DataFrame, site: str, ym: str) -> pd.DataFrame:
    """계정별 당월·누적(1월~기준월) 계획예산, 실행예산, 집행률"""
    rows = df if site == "전체" else df[df["사업장"] == site]
    year, month = ym[:4], int(ym[5:])
    in_year = rows[rows["월"].str.startswith(f"{year}-")]
    cumulative = in_year[in_year["월"].str[5:].astype(int) <= month]
    keys = ["비용구분", "계정과목"]

    this_month = rows[rows["월"] == ym].groupby(keys, sort=False)[["계획예산", "실행예산"]].sum()
    cum = cumulative.groupby(keys, sort=False)[["계획예산", "실행예산"]].sum()
    table = pd.concat([this_month.add_prefix("당월 "), cum.add_prefix("누적 ")], axis=1).reset_index()
    return add_budget_metrics(table).sort_values("당월 집행률", ascending=False).reset_index(drop=True)


BUDGET_COLUMNS = ["계획예산", "실행예산", "예산 잔액", "집행률"]


def add_budget_metrics(table: pd.DataFrame) -> pd.DataFrame:
    """예산 잔액(= 계획예산 − 실행예산)과 집행률 계산, 열 순서 정리
    열 순서: 비용구분, 계정과목, 당월 계획·실행·잔액·집행률, 누적 계획·실행·잔액·집행률"""
    table = table.copy()
    for period in ["당월", "누적"]:
        table[f"{period} 예산 잔액"] = table[f"{period} 계획예산"] - table[f"{period} 실행예산"]
        table[f"{period} 집행률"] = table[f"{period} 실행예산"] / table[f"{period} 계획예산"] * 100
    order = ["비용구분", "계정과목"] + [f"{p} {c}" for p in ["당월", "누적"] for c in BUDGET_COLUMNS]
    return table[order]


def budget_report_table(accounts: pd.DataFrame) -> pd.DataFrame:
    """보고서용 계정별 표
    제조경비 계정들(당월 집행률 높은 순) → 제조경비 소계 → 판관비 계정들 → 판관비 소계 → 합계"""
    amount_cols = [f"{p} {c}" for p in ["당월", "누적"] for c in ["계획예산", "실행예산"]]

    def total_row(rows: pd.DataFrame, label: str) -> pd.DataFrame:
        sums = rows[amount_cols].sum()
        return pd.DataFrame([{"비용구분": label, "계정과목": "", **sums}])

    parts = []
    for cost_type in ["제조경비", "판관비"]:
        group = accounts[accounts["비용구분"] == cost_type].sort_values("당월 집행률", ascending=False)
        if group.empty:  # 업로드 파일에 이 비용구분이 없으면 소계 줄도 만들지 않음
            continue
        parts += [group, total_row(group, f"{cost_type} 소계")]
    parts.append(total_row(accounts, "합계"))
    # 소계·합계 줄의 잔액·집행률은 더한 금액으로 다시 계산 (계정 비율의 평균이 아님)
    return add_budget_metrics(pd.concat(parts, ignore_index=True))


def budget_summary(accounts: pd.DataFrame, period: str) -> pd.DataFrame:
    """제조경비·판관비·합계별 계획예산, 실행예산, 집행률 (period: '당월' 또는 '누적')"""
    cols = [f"{period} 계획예산", f"{period} 실행예산"]
    by_type = accounts.groupby("비용구분", sort=False)[cols].sum()
    by_type = by_type.reindex(["제조경비", "판관비"])
    by_type.loc["합계"] = by_type.sum()
    by_type.columns = ["계획예산", "실행예산"]
    by_type["집행률"] = by_type["실행예산"] / by_type["계획예산"] * 100
    return by_type.reset_index(names="구분")


def is_over_budget(rate: float) -> bool:
    """집행률 100% 초과 여부 (화면에 보이는 소수점 1자리 기준: 100.04%는 '100.0%'라 초과 아님)"""
    return round(rate, 1) > 100


def budget_rate_style(rate: float) -> str:
    """집행률 글자색: 100% 초과만 빨간 굵은 글씨"""
    return f"color: {WARNING_RED}; font-weight: 600" if is_over_budget(rate) else ""


def bold_total_label(row: pd.Series) -> list[str]:
    """요약 표의 '합계' 줄은 굵은 글씨"""
    return ["font-weight: 700" if row["구분"] == "합계" else ""] * len(row)


# 계정별 표 배경색 (반투명: 밝은 화면·어두운 화면 모두에서 글자가 읽히도록)
TOTAL_ROW_BG = "rgba(128, 128, 128, 0.14)"   # 소계·합계 줄: 옅은 회색
RATE_COLUMN_BG = "rgba(245, 140, 40, 0.12)"  # 집행률 두 열: 옅은 주황 (열을 눈에 띄게)


HEADER_BG = "rgba(90, 170, 240, 0.18)"  # 제목행(열 이름 줄): 연하늘색

# 계정별 표 꾸밈 (HTML 표에 적용하는 CSS)
# - 소계·합계 줄의 회색이 집행률 열의 주황보다 우선 (tr.total td 규칙이 더 구체적이라 이김)
BUDGET_TABLE_CSS = f"""
<style>
.budget-wrap {{ overflow-x: auto; }}
.budget-report {{ width: 100%; border-collapse: collapse; font-size: 0.9rem; }}
.budget-report th, .budget-report td {{
    border: 1px solid rgba(128, 128, 128, 0.25); padding: 6px 10px; white-space: nowrap;
}}
.budget-report th {{ background: {HEADER_BG}; font-weight: 600; text-align: center; vertical-align: middle; }}
.budget-report td.num {{ text-align: right; font-variant-numeric: tabular-nums; }}
.budget-report td.rate {{ background: {RATE_COLUMN_BG}; }}
.budget-report td.group {{ vertical-align: middle; text-align: center; font-weight: 600; }}
.budget-report tr.total td {{ background: {TOTAL_ROW_BG}; font-weight: 700; }}
.budget-report .red {{ color: {WARNING_RED}; font-weight: 700; }}
</style>
"""


def budget_report_html(report: pd.DataFrame, label: str) -> str:
    """보고서형 계정별 표를 HTML로 만들기 (셀 병합 포함)
    - 비용구분: 같은 그룹 계정 줄들을 세로로 합친 한 칸 (rowspan)
    - 소계·합계: 비용구분·계정과목 두 칸을 가로로 합친 한 칸 (colspan)"""
    value_cols = [f"{p} {c}" for p in ["당월", "누적"] for c in BUDGET_COLUMNS]

    def value_cells(row: pd.Series) -> str:
        cells = []
        for col in value_cols:
            value = row[col]
            if col.endswith("집행률"):
                red = " red" if is_over_budget(value) else ""
                cells.append(f"<td class='num rate{red}'>{value:.1f}%</td>")
            else:
                red = " red" if col.endswith("잔액") and round(value, 1) < 0 else ""
                cells.append(f"<td class='num{red}'>{value:,.1f}</td>")
        return "".join(cells)

    is_total = report["비용구분"].str.endswith("소계") | (report["비용구분"] == "합계")
    group_sizes = report[~is_total]["비용구분"].value_counts()  # 그룹별 계정 수 = 세로로 합칠 줄 수

    # 제목행 2줄: 위 줄은 '당월'·'누적'을 가로로 합친 칸, 아래 줄은 세부 열 이름 (표 폭을 줄이려고)
    header = (
        "<tr><th rowspan='2'>비용구분</th><th rowspan='2'>계정과목</th>"
        + "".join(f"<th colspan='{len(BUDGET_COLUMNS)}'>{p}</th>" for p in ["당월", "누적"])
        + "</tr><tr>"
        + "".join(f"<th>{escape(c)}</th>" for _ in ["당월", "누적"] for c in BUDGET_COLUMNS)
        + "</tr>"
    )
    body, seen = [], set()
    for i, row in report.iterrows():
        if is_total[i]:
            first = f"<td colspan='2'>{escape(row['비용구분'])}</td>"
            body.append(f"<tr class='total'>{first}{value_cells(row)}</tr>")
            continue
        group_cell = ""
        if row["비용구분"] not in seen:  # 그룹 첫 줄에만 합친 칸을 넣음
            seen.add(row["비용구분"])
            size = group_sizes[row["비용구분"]]
            group_cell = f"<td class='group' rowspan='{size}'>{escape(row['비용구분'])}</td>"
        body.append(f"<tr>{group_cell}<td>{escape(row['계정과목'])}</td>{value_cells(row)}</tr>")

    return (
        f"{BUDGET_TABLE_CSS}<div class='budget-wrap'>"
        f"<table class='budget-report' aria-label='{escape(label)}'>"
        f"<thead>{header}</thead><tbody>{''.join(body)}</tbody></table></div>"
    )


# ---------------------------------------------------------------
# 7. 화면 그리기
# ---------------------------------------------------------------
# ---------------- 사이드바: 데이터 선택 (화면 5. 엑셀 업로드) ----------------
data = load_sample(DATA_FILE)
data_label = "샘플 데이터 (가상)"
upload_problems: list[str] = []

with st.sidebar:
    st.header("데이터")
    uploaded = st.file_uploader(
        "월 마감 엑셀 업로드", type=["xlsx"],
        help="업로드 양식과 같은 시트·열 이름의 엑셀을 올리면 대시보드 전체가 그 데이터로 바뀝니다. "
             "파일은 서버에 저장되지 않고, 이 화면을 보는 동안에만 사용됩니다.",
    )
    if uploaded is None:
        st.session_state.pop("upload", None)  # 파일을 지우면 기억해 둔 업로드 데이터도 지움
    else:
        upload_data, upload_problems = read_upload(uploaded)
        if not upload_problems:
            data, data_label = upload_data, f"업로드: {uploaded.name}"
    st.download_button(
        "업로드 양식 다운로드", data=make_template(), file_name="실적예산_업로드양식.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        icon=":material/download:", width="stretch", on_click="ignore",
    )

monthly = data["월별실적"]
budget = data["예산실적"]

# 실적이 있는 달만 기준월로 고를 수 있음 (최근 월이 맨 위 = 기본값)
actual_months = sorted(monthly.dropna(subset=["판매량"])["월"].unique(), reverse=True)

with st.sidebar:
    st.header("조회 조건")
    selected = st.selectbox("기준월", actual_months, index=0, format_func=to_korean_month)

st.title("레미콘 계열사 월별 실적 대시보드")

# 지금 보고 있는 데이터 표시
if data_label.startswith("업로드"):
    st.badge(data_label, icon=":material/upload_file:", color="blue")
else:
    st.badge(data_label, icon=":material/science:", color="gray")

# 업로드 파일에 문제가 있으면: 무엇이 틀렸는지 알려주고 샘플 데이터 유지
if upload_problems:
    shown = upload_problems[:MAX_PROBLEMS_SHOWN]
    more = len(upload_problems) - len(shown)
    body = "\n".join(f"- {p}" for p in shown)
    if more > 0:
        body += f"\n- 외 {more}건"
    st.error(
        body + "\n\n파일을 고친 뒤 다시 올려 주세요. 지금은 샘플 데이터를 보여줍니다.",
        title=f"업로드한 파일({uploaded.name})을 사용할 수 없습니다 · 문제 {len(upload_problems)}건",
        icon=":material/error:",
    )

site_count = monthly["사업장"].nunique()
st.caption(f"기준월: {to_korean_month(selected)} · {site_count}개 사업장 합계")

st.subheader("요약 KPI")

now = month_total(monthly, selected)
last = month_total(monthly, previous_year(selected)) or {}

cards = [
    # (카드 제목, 표시할 값, 계획 열 이름, 값 열 이름, %p 여부)
    ("판매량 (㎥)", f"{now['판매량']:,.0f}", "판매계획량", "판매량", False),
    ("매출액 (백만원)", f"{now['매출액']:,.1f}", "매출계획", "매출액", False),
    ("영업이익 (백만원)", f"{now['영업이익']:,.1f}", "영업이익계획", "영업이익", False),
    ("영업이익률 (%)", f"{now['영업이익률']:.1f}%", "영업이익률계획", "영업이익률", True),
]

columns = st.columns(4)
for col, (label, value, plan_key, key, is_rate) in zip(columns, cards):
    with col:
        kpi_card(
            label,
            value,
            vs_plan=change_text(now[key], now[plan_key], is_rate),
            vs_last_year=change_text(now[key], last.get(key), is_rate),
        )

st.caption("계획 대비·전년 동월 대비는 증감률(%), 영업이익률은 차이(%p)로 표시합니다. 금액 단위: 백만원")

# ---------------- 화면 선택: 화면 2∼4 중 하나만 보여줌 (요약 KPI는 항상 보임) ----------------
# - 기준월·업로드 데이터는 사이드바에 있어 항상 유지됨
# - 각 화면 안의 선택 버튼은 persist_state="page"로, 화면이 숨겨져 있는 동안에도 선택값을 기억함
VIEWS = {"사업장 비교": "🏭", "월별 추이": "📈", "예산 집행": "💰"}
chart_config = {"displayModeBar": False}  # 그래프 위 영어 도구 막대 숨김
base_year, base_month = int(selected[:4]), int(selected[5:])
site_options = ["전체", *sorted(monthly["사업장"].unique())]

# 상위 메뉴: 구분선 → 안내 문구 → 버튼 → (바로 아래) 테두리 상자
# 화면에서 버튼 묶음(세그먼트 버튼) 모양은 이 메뉴 하나뿐. 화면 안 선택은 드롭다운으로 만든다
SELECT_WIDTH = 180  # 화면 안 드롭다운 폭 (px)
st.divider()
st.caption("상세 화면 선택")
view = st.segmented_control(
    "화면 선택", list(VIEWS), default="사업장 비교", required=True, key="view",
    format_func=lambda name: f"{VIEWS[name]} {name}", label_visibility="collapsed",
)

# 메뉴 바로 아래 테두리 상자: 선택한 화면 전체를 넣고, 맨 위에 화면 제목(소제목 크기)
with st.container(border=True):
    st.subheader(f"{VIEWS[view]} {view}")

    # ---------------- 화면 2. 사업장 비교 ----------------
    if view == "사업장 비교":
        sites = site_summary(monthly, selected)

        left, right = st.columns(2)
        with left:
            st.markdown("**매출액: 계획 vs 실적**")
            st.plotly_chart(
                plan_vs_actual_chart(sites, "매출계획", "매출액", "매출 달성률"),
                config=chart_config,
                alt=f"{to_korean_month(selected)} 사업장별 매출액 계획과 실적 비교",
            )
        with right:
            st.markdown("**영업이익: 계획 vs 실적**")
            st.plotly_chart(
                plan_vs_actual_chart(sites, "영업이익계획", "영업이익", "영업이익 달성률"),
                config=chart_config,
                alt=f"{to_korean_month(selected)} 사업장별 영업이익 계획과 실적 비교",
            )

        # 사업장별 표 + 합계 줄: 계획 달성률 100% 미만은 빨간 글씨
        rate_cols = ["판매량 달성률", "매출 달성률", "영업이익 달성률"]
        table = with_total_row(sites)[["사업장", "판매량", "매출액", "영업이익", "영업이익률", *rate_cols]]
        st.dataframe(
            table.style.apply(bold_total_row, axis=1).map(red_if_below_plan, subset=rate_cols),
            hide_index=True,
            column_config={
                "판매량": st.column_config.NumberColumn("판매량 (㎥)", format="%,d"),
                "매출액": st.column_config.NumberColumn("매출액 (백만원)", format="%,.1f"),
                "영업이익": st.column_config.NumberColumn("영업이익 (백만원)", format="%,.1f"),
                "영업이익률": st.column_config.NumberColumn("영업이익률", format="%.1f%%"),
                **{col: st.column_config.NumberColumn(col, format="%.1f%%") for col in rate_cols},
            },
            alt=f"{to_korean_month(selected)} 사업장별 판매량·매출액·영업이익과 계획 달성률",
        )
        st.caption("계획 달성률 = 실적 ÷ 계획 × 100. 100% 미만(계획 미달)은 빨간 글씨로 표시합니다.")

    # ---------------- 화면 3. 월별 추이 ----------------
    elif view == "월별 추이":
        # 화면 안 선택은 드롭다운으로 (상위 메뉴 버튼과 헷갈리지 않게), 좁은 폭으로 왼쪽에 나란히
        with st.container(horizontal=True):
            metric = st.selectbox(
                "지표", list(METRICS), index=list(METRICS).index("매출액"), key="trend_metric",
                width=SELECT_WIDTH, persist_state="page")  # 다른 화면에 갔다 와도 선택값 유지
            trend_site = st.selectbox(
                "사업장", site_options, index=0, key="trend_site",
                width=SELECT_WIDTH, persist_state="page")

        trend = yearly_table(monthly, trend_site, metric, base_year)
        # 올해 실적은 기준월까지만 표시 (기준월 이후는 아직 마감 전으로 봄)
        trend.loc[trend["월"] > base_month, "올해 실적"] = float("nan")

        st.markdown(f"**{metric} 월별 추이 · {trend_site}**")
        st.plotly_chart(
            trend_chart(trend, metric, trend_site, base_year, base_month),
            config=chart_config,
            alt=f"{base_year}년 {trend_site} {metric} 월별 실적, 전년 실적, 계획 비교",
        )
        if trend["작년 실적"].isna().all():
            st.caption(f"{base_year - 1}년 실적 데이터가 없어 작년 선은 표시하지 않습니다.")

        # 진도율: 시간 경과율 카드 1장 + 지표별(판매량·매출액·영업이익) 카드 3장
        st.markdown(f"**연간 진도 · {trend_site}** ({base_year}년 1월∼{base_month}월 기준)")
        progress_cols = st.columns(1 + len(METRICS))

        with progress_cols[0], st.container(border=True, height="stretch"):
            st.markdown("**시간 경과율**")
            st.metric("기준월 ÷ 12", f"{base_month / 12 * 100:.1f}%")
            st.caption(f"1년 12개월 중 {base_month}개월 경과")

        for col, name in zip(progress_cols[1:], METRICS):
            p = annual_progress(monthly, trend_site, name, base_year, base_month)
            cum_rate = f"{p['누적 달성률']:.1f}%"
            if round(p["누적 달성률"], 1) < 100:  # 100% 미만은 빨간 글씨 (다른 화면과 같은 규칙)
                cum_rate = f":red[**{cum_rate}**]"
            with col, st.container(border=True, height="stretch"):
                st.markdown(f"**{name}**")
                st.metric("연간 진도율", f"{p['연간 진도율']:.1f}%")
                st.markdown(f"누적 계획 대비 달성률 &nbsp; {cum_rate}")
                st.caption(
                    f"누적 실적 {fmt_amount(p['누적 실적'], name)}  \n"
                    f"누적 계획 {fmt_amount(p['누적 계획'], name)}  \n"
                    f"연간 계획 {fmt_amount(p['연간 계획'], name)}"
                )

        st.caption(
            "연간 진도율 = 누적 실적 ÷ 연간 계획 · 시간 경과율 = 기준월 ÷ 12 · "
            "누적 계획 대비 달성률 = 누적 실적 ÷ 기준월까지 누적 계획 (100% 미만은 빨간 글씨). "
            "레미콘은 겨울(12∼2월)이 비수기라 연간 진도율을 시간 경과율과 단순 비교하기 어렵습니다. "
            "계절성이 반영된 누적 계획 대비 달성률을 함께 보세요."
        )

    # ---------------- 화면 4. 예산 집행 모니터링 ----------------
    elif view == "예산 집행":
        budget_site = st.selectbox(
            "사업장", site_options, index=0, key="budget_site",
            width=SELECT_WIDTH, persist_state="page")  # 다른 화면에 갔다 와도 선택값 유지
        site_budget = budget if budget_site == "전체" else budget[budget["사업장"] == budget_site]
        has_budget = site_budget.loc[site_budget["월"] == selected, "실행예산"].notna().any()

        if not has_budget:  # 업로드 파일에 그 달 예산이 없을 때
            st.info(f"{to_korean_month(selected)} · {budget_site}의 예산 실적 데이터가 없습니다.",
                    icon=":material/info:")
        else:
            accounts = budget_by_account(budget, budget_site, selected)

            # 상단 요약: 제조경비·판관비·합계, 당월과 누적을 나란히
            summary_config = {
                "계획예산": st.column_config.NumberColumn("계획예산 (백만원)", format="%,.1f"),
                "실행예산": st.column_config.NumberColumn("실행예산 (백만원)", format="%,.1f"),
                "집행률": st.column_config.NumberColumn("집행률", format="%.1f%%"),
            }
            sum_left, sum_right = st.columns(2)
            for col, period, title in [
                (sum_left, "당월", f"당월 ({to_korean_month(selected)})"),
                (sum_right, "누적", f"누적 ({base_year}년 1월∼{base_month}월)"),
            ]:
                with col:
                    st.markdown(f"**{title} · {budget_site}**")
                    summary = budget_summary(accounts, period)
                    st.dataframe(
                        summary.style.apply(bold_total_label, axis=1).map(budget_rate_style, subset=["집행률"]),
                        hide_index=True,
                        column_config=summary_config,
                        alt=f"{title} {budget_site} 비용구분별 예산 집행 요약",
                    )

            # 예산 초과 계정 경고 박스 (당월 기준)
            over = accounts[accounts["당월 집행률"].map(is_over_budget)]
            if over.empty:
                st.success("당월 예산을 초과한 계정이 없습니다.", title="초과 계정 없음", icon=":material/check_circle:")
            else:
                names = ", ".join(f"{r['계정과목']}({r['당월 집행률']:.1f}%)" for _, r in over.iterrows())
                st.error(names, title=f"예산 초과 계정 {len(over)}개 (당월)", icon=":material/warning:")

            # 계정별 표 (보고서 형식): 비용구분별 계정 → 소계, 맨 아래 합계
            # 셀 병합(세로·가로로 칸 합치기)은 Streamlit 표 기능에 없어서, HTML 표를 직접 만들어 st.html로 표시
            st.html(budget_report_html(
                budget_report_table(accounts),
                label=f"{to_korean_month(selected)} {budget_site} 계정별 예산 집행 현황",
            ))
            st.caption(
                "금액 단위: 백만원. 예산 잔액 = 계획예산 − 실행예산, 집행률 = 실행예산 ÷ 계획예산 × 100. "
                "집행률 열은 옅은 주황 배경으로 구분하고, 100% 초과 집행률과 마이너스 잔액(예산 초과 사용)은 "
                "빨간 굵은 글씨로 표시합니다. 비용구분 안에서는 당월 집행률 높은 순으로 정렬합니다."
            )
