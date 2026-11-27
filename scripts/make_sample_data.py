"""
가상 데이터 생성 스크립트
- 실행하면 data/sample_data.xlsx 파일을 새로 만듭니다.
- 실제 회사 데이터가 아닌, 규칙에 따라 만든 가상 데이터입니다.
- 실행 방법: .venv\\Scripts\\python.exe scripts\\make_sample_data.py
"""

from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

# 같은 결과가 매번 나오도록 난수 시드를 고정합니다.
rng = np.random.default_rng(2026)

# ---------------------------------------------------------------
# 1. 기본 설정
# ---------------------------------------------------------------
OUTPUT = Path(__file__).resolve().parent.parent / "data" / "sample_data.xlsx"

# 계획은 2025-01 ~ 2026-12, 실적은 2026-10까지만 있습니다.
ALL_MONTHS = pd.period_range("2025-01", "2026-12", freq="M")
LAST_ACTUAL = pd.Period("2026-10", freq="M")

# 사업장별 규모(평균 월 판매량 ㎥), 기본 판매단가(원/㎥), 기본 영업이익률(%)
# 2026년 판매량 증감률(실적), 2026년 계획 증가율
SITES = {
    "A레미콘": dict(volume=32000, price=104000, margin=7.5, growth=0.03, plan_growth=0.05),
    "B레미콘": dict(volume=27000, price=101000, margin=5.5, growth=-0.03, plan_growth=0.03),
    "C레미콘": dict(volume=23000, price=99000, margin=4.5, growth=0.04, plan_growth=0.04),
    "D레미콘": dict(volume=20000, price=97000, margin=3.0, growth=0.01, plan_growth=0.04),
}

# 월별 계절 지수: 겨울(12~2월) 비수기, 봄(4~5월)·가을(9~11월) 성수기, 여름 장마철 약간 감소
SEASON = {1: 0.74, 2: 0.78, 3: 1.00, 4: 1.12, 5: 1.12, 6: 1.00,
          7: 0.88, 8: 0.88, 9: 1.05, 10: 1.13, 11: 1.10, 12: 0.80}

# 설·추석이 있는 달 (2025 설 1월, 추석 10월 / 2026 설 2월, 추석 9월)
HOLIDAY_MONTHS = {"2025-01", "2025-10", "2026-02", "2026-09"}
WINTER = {12, 1, 2}
PROPERTY_TAX_MONTHS = {7, 9}

# 거래처구분별 판매량 비중과 단가 차이 (법인이 가장 비싸고, 개인단종·관수는 더 낮음)
CUSTOMERS = {
    "법인": dict(share=0.60, price_adj=1.00),
    "개인단종": dict(share=0.25, price_adj=0.975),
    "관수": dict(share=0.15, price_adj=0.96),
}
# 거래처 비중을 반영한 평균 단가 배율 (매출계획 계산용)
MIX_PRICE = sum(c["share"] * c["price_adj"] for c in CUSTOMERS.values())

# 영업이익 실적은 계획의 50%~150% 안에 있어야 함
PROFIT_RANGE = (0.5, 1.5)

# 계정과목: (비용구분, 매출 대비 기본 비율, 성격)
#  - variable: 판매량에 따라 움직이는 비용
#  - fixed: 판매량과 관계없이 거의 일정한 비용
ACCOUNTS = [
    ("제조경비", "원재료비", None, "residual"),  # 나머지 금액으로 맞춤
    ("제조경비", "운반비", 0.120, "variable"),
    ("제조경비", "유류비", 0.030, "variable"),
    ("제조경비", "전력비", 0.015, "variable"),
    ("제조경비", "가스수도료", 0.005, "fixed"),
    ("제조경비", "차량유지비", 0.020, "fixed"),
    ("제조경비", "설비보수비", 0.015, "fixed"),
    ("제조경비", "노무인건비", 0.050, "fixed"),
    ("제조경비", "감가상각비", 0.020, "fixed"),
    ("판관비", "급여", 0.030, "fixed"),
    ("판관비", "여비교통비", 0.003, "fixed"),
    ("판관비", "업무추진비", 0.005, "fixed"),
    ("판관비", "지급수수료", 0.008, "fixed"),
    ("판관비", "세금과공과", 0.003, "fixed"),
]

# 경고 표시 확인용: 실행예산이 계획예산을 초과하도록 만들 (사업장, 계정, 해당 월들, 초과 배율)
OVERRUNS = [
    ("B레미콘", "유류비", ["2026-03", "2026-04", "2026-05", "2026-06"], 1.18),
    ("D레미콘", "설비보수비", ["2026-07", "2026-08", "2026-10"], 1.45),
    ("C레미콘", "업무추진비", ["2026-09", "2026-10"], 1.30),
    ("A레미콘", "운반비", ["2026-10"], 1.12),
    ("D레미콘", "가스수도료", ["2026-01", "2026-02"], 1.25),
    ("B레미콘", "지급수수료", ["2025-11", "2025-12"], 1.35),
]


def special_factor(account: str, period: pd.Period) -> float:
    """계절·명절·세금 납부 달처럼 특정 달에 비용이 늘어나는 규칙"""
    ym = str(period)
    f = 1.0
    if account == "노무인건비" and ym in HOLIDAY_MONTHS:
        f *= 1.8  # 명절상여
    if account == "업무추진비" and ym in HOLIDAY_MONTHS:
        f *= 2.5  # 명절 선물
    if account == "가스수도료" and period.month in WINTER:
        f *= 3.0  # 결빙 방지용 LPG
    if account == "세금과공과" and period.month in PROPERTY_TAX_MONTHS:
        f *= 4.0  # 재산세 납부
    return f


def overrun_factor(site: str, account: str, period: pd.Period) -> float:
    for s, a, months, factor in OVERRUNS:
        if s == site and a == account and str(period) in months:
            return factor
    return 1.0


def plan_costs_for(conf, period, sales, volume_ratio, margin_pct):
    """계획예산: 계정별 비용을 만들고, 원재료비는 '매출 - 다른 비용 - 목표 영업이익'으로 맞춥니다."""
    avg_sales = conf["volume"] * conf["price"] / 1e6  # 평균 월 매출(백만원)
    costs = {}
    for _, account, ratio, kind in ACCOUNTS:
        if kind == "residual":
            continue
        base = avg_sales * ratio * (volume_ratio if kind == "variable" else 1)
        costs[account] = round(base * special_factor(account, period), 1)

    profit = round(sales * margin_pct / 100, 1)
    costs["원재료비"] = round(sales - profit - sum(costs.values()), 1)
    profit = round(sales - sum(costs.values()), 1)  # 반올림 차이까지 정확히 맞춤
    return costs, profit


def actual_costs_for(site, period, plan_costs, plan_profit, volume_vs_plan, sales):
    """실행예산(실제 쓴 돈): 계획예산을 기준으로 만듭니다.
    - 판매량에 따라 움직이는 비용(원재료비·운반비 등)은 판매량이 계획보다 많으면 함께 늘어남
    - 고정비는 대부분 계획보다 조금 덜 씀 (90~100%)
    - OVERRUNS에 적은 항목만 일부러 크게 초과
    """
    costs = {}
    for _, account, _, kind in ACCOUNTS:
        plan = plan_costs[account]
        if kind in ("variable", "residual"):
            value = plan * volume_vs_plan * rng.uniform(0.97, 1.01)
        else:
            value = plan * rng.uniform(0.90, 1.00)
        costs[account] = round(value * overrun_factor(site, account, period), 1)

    # 영업이익이 허용 범위를 벗어나면 원재료비로 조정
    #  - 영업이익률 1~10%
    #  - 영업이익 실적은 계획의 50~150%
    low = max(sales * 0.01, plan_profit * PROFIT_RANGE[0])
    high = min(sales * 0.10, plan_profit * PROFIT_RANGE[1])
    profit = sales - sum(costs.values())
    if profit < low or profit > high:
        # 경계에 딱 붙지 않도록 범위 안쪽으로 조금 들여서 맞춤 (반올림 오차 여유 포함)
        gap = rng.uniform(0.03, 0.12) * (high - low) + 0.2
        target = low + gap if profit < low else high - gap
        costs["원재료비"] = round(costs["원재료비"] + profit - target, 1)
    profit = round(sales - sum(costs.values()), 1)
    return costs, profit


# ---------------------------------------------------------------
# 2. 데이터 만들기
# ---------------------------------------------------------------
monthly_rows, customer_rows, budget_rows = [], [], []
prev_type_sales = {}  # 지난달 거래처구분별 매출 (수금계획 계산용)

for site, conf in SITES.items():
    for period in ALL_MONTHS:
        ym = str(period)
        season = SEASON[period.month]
        is_2026 = period.year == 2026
        has_actual = period <= LAST_ACTUAL

        # ---- 계획 ----
        plan_growth = 1 + (conf["plan_growth"] if is_2026 else 0.02)
        plan_volume = int(round(np.clip(conf["volume"] * season * plan_growth, 15000, 40000), -1))
        plan_price = conf["price"] * (1.03 if is_2026 else 1.0) * MIX_PRICE
        plan_sales = round(plan_volume * plan_price / 1e6, 1)
        plan_margin = conf["margin"] + (season - 1) * 8 + 0.5
        if ym in HOLIDAY_MONTHS:
            plan_margin -= 0.5
        plan_margin = np.clip(plan_margin, 1.5, 10)
        plan_costs, plan_profit = plan_costs_for(
            conf, period, plan_sales, plan_volume / conf["volume"], plan_margin)

        # ---- 실적 ----
        if has_actual:
            growth = 1 + (conf["growth"] if is_2026 else 0)
            volume = int(np.clip(conf["volume"] * season * growth * rng.normal(1, 0.04), 15000, 40000))
            price = conf["price"] * (1.025 if is_2026 else 1.0) * rng.normal(1, 0.01)

            # 거래처구분별로 판매량 나누기 (합계가 정확히 맞도록 마지막은 나머지)
            shares = np.array([c["share"] for c in CUSTOMERS.values()]) * rng.uniform(0.85, 1.15, 3)
            shares /= shares.sum()
            split = (shares * volume).astype(int)
            split[-1] = volume - split[:-1].sum()

            sales_won = 0  # 원 단위 정수로 더해야 반올림 오차 없이 시트 간 합계가 정확히 맞음
            for (ctype, cconf), v in zip(CUSTOMERS.items(), split):
                unit_price = int(round(np.clip(price * cconf["price_adj"], 90000, 110000), -2))
                sales_won += int(v) * unit_price
                type_sales = v * unit_price / 1e6

                # 수금계획 = 지난달 매출 회수 예정분, 수금실적 = 계획 × 수금율
                collect_plan = prev_type_sales.get((site, ctype), type_sales)
                if ctype == "관수":
                    rate = rng.uniform(0.55, 1.35)  # 관수는 예산 집행 시기에 따라 변동 큼
                else:
                    rate = np.clip(rng.normal(0.96, 0.06), 0.80, 1.10)
                customer_rows.append({
                    "월": ym, "사업장": site, "거래처구분": ctype,
                    "판매량": int(v), "판매단가": unit_price,
                    "수금계획": round(collect_plan, 1), "수금실적": round(collect_plan * rate, 1),
                })
                prev_type_sales[(site, ctype)] = type_sales
            sales = round(sales_won / 1e6, 1)
            costs, profit = actual_costs_for(
                site, period, plan_costs, plan_profit, volume / plan_volume, sales)
        else:
            volume = sales = profit = None
            costs = {}

        monthly_rows.append({
            "월": ym, "사업장": site,
            "판매량": volume, "판매계획량": plan_volume,
            "매출액": sales, "매출계획": plan_sales,
            "영업이익": profit, "영업이익계획": plan_profit,
        })

        for cost_type, account, _, _ in ACCOUNTS:
            budget_rows.append({
                "월": ym, "사업장": site, "비용구분": cost_type, "계정과목": account,
                "계획예산": plan_costs[account], "실행예산": costs.get(account),
            })

monthly = pd.DataFrame(monthly_rows).sort_values(["월", "사업장"], kind="stable")
customers = pd.DataFrame(customer_rows).sort_values(["월", "사업장"], kind="stable")
budget = pd.DataFrame(budget_rows).sort_values(["월", "사업장"], kind="stable")

# ---------------------------------------------------------------
# 3. 엑셀로 저장하고 보기 좋게 꾸미기
# ---------------------------------------------------------------
OUTPUT.parent.mkdir(parents=True, exist_ok=True)
with pd.ExcelWriter(OUTPUT, engine="openpyxl") as writer:
    monthly.to_excel(writer, sheet_name="월별실적", index=False)
    customers.to_excel(writer, sheet_name="거래처별판매", index=False)
    budget.to_excel(writer, sheet_name="예산실적", index=False)

wb = load_workbook(OUTPUT)
header_fill = PatternFill("solid", fgColor="DDEBF7")
INT_COLS = {"판매량", "판매계획량", "판매단가"}
for ws in wb.worksheets:
    ws.freeze_panes = "A2"  # 첫 줄(제목) 고정
    for col in ws.iter_cols(min_row=1, max_row=ws.max_row):  # 제목 줄 + 모든 데이터 줄
        cell = col[0]
        cell.font = Font(bold=True)
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")
        ws.column_dimensions[cell.column_letter].width = max(10, len(str(cell.value)) * 2 + 4)
        fmt = "#,##0" if cell.value in INT_COLS else "#,##0.0"
        for c in col[1:]:
            if isinstance(c.value, (int, float)):
                c.number_format = fmt
wb.save(OUTPUT)

print(f"저장 완료: {OUTPUT}")
print(f"  월별실적 {len(monthly)}행, 거래처별판매 {len(customers)}행, 예산실적 {len(budget)}행")
