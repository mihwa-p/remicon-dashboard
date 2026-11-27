"""
레미콘 계열사 월별 실적·예산 모니터링 대시보드
- 실행 방법: .venv\\Scripts\\streamlit.exe run app.py
"""

from pathlib import Path

import pandas as pd
import streamlit as st

# ---------------------------------------------------------------
# 1. 화면 기본 설정
# ---------------------------------------------------------------
st.set_page_config(page_title="레미콘 실적 대시보드", page_icon="📊", layout="wide")

DATA_FILE = Path(__file__).parent / "data" / "sample_data.xlsx"


# ---------------------------------------------------------------
# 2. 데이터 불러오기
#    @st.cache_data: 한 번 읽은 엑셀을 기억해 두어, 화면을 바꿀 때마다 다시 읽지 않게 함
# ---------------------------------------------------------------
@st.cache_data
def load_monthly(path: Path) -> pd.DataFrame:
    return pd.read_excel(path, sheet_name="월별실적")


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
# 4. 화면 그리기
# ---------------------------------------------------------------
monthly = load_monthly(DATA_FILE)

# 실적이 있는 달만 기준월로 고를 수 있음 (최근 월이 맨 위 = 기본값)
actual_months = sorted(monthly.dropna(subset=["판매량"])["월"].unique(), reverse=True)

with st.sidebar:
    st.header("조회 조건")
    selected = st.selectbox("기준월", actual_months, index=0, format_func=to_korean_month)

st.title("레미콘 계열사 월별 실적 대시보드")
st.caption(f"기준월: {to_korean_month(selected)} · 4개 사업장(A·B·C·D레미콘) 합계 · 가상 데이터")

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
