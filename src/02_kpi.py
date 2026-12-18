"""
02_kpi.py
정리된 주문 데이터로 배송 KPI를 계산하고, 기간·지역·카테고리·판매자별로 집계한다.

입력 : data/processed/orders_clean.csv   (01_load_clean.py 결과)
출력 : data/processed/orders_kpi.csv      (주문별 KPI 컬럼 추가)
       data/processed/kpi_*.csv           (집계표 여러 개)
실행 : 프로젝트 폴더에서  python src/02_kpi.py
"""

from pathlib import Path

import pandas as pd

# 터미널 출력에서 한글 폭(영문 2칸)을 맞춰 표가 어긋나지 않게
pd.set_option("display.unicode.east_asian_width", True)
pd.set_option("display.unicode.ambiguous_as_wide", True)
pd.set_option("display.width", 200)

BASE_DIR = Path(__file__).resolve().parents[1]
PROC_DIR = BASE_DIR / "data" / "processed"

DATE_COLS = [
    "order_purchase_timestamp",
    "order_approved_at",
    "order_delivered_carrier_date",
    "order_delivered_customer_date",
    "order_estimated_delivery_date",
    "shipping_limit_date",
]

WEEKDAY_KR = ["월", "화", "수", "목", "금", "토", "일"]

# 브라질 5개 권역
REGION = {
    **dict.fromkeys(["SP", "RJ", "MG", "ES"], "남동부"),
    **dict.fromkeys(["PR", "SC", "RS"], "남부"),
    **dict.fromkeys(["DF", "GO", "MT", "MS"], "중서부"),
    **dict.fromkeys(["BA", "SE", "AL", "PE", "PB", "RN", "CE", "PI", "MA"], "북동부"),
    **dict.fromkeys(["AM", "PA", "AC", "RO", "RR", "AP", "TO"], "북부"),
}
REGION_ORDER = ["남동부", "남부", "중서부", "북동부", "북부"]

MIN_ORDERS_MONTH = 100   # 이보다 주문이 적은 달은 '표본 적음'으로 표시
MIN_ORDERS_GROUP = 30    # 카테고리·판매자 순위는 주문 30건 이상만


# ---------------------------------------------------------------
# 1. 주문별 KPI 컬럼 만들기
# ---------------------------------------------------------------
def add_kpi_columns(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    day = pd.Timedelta(days=1)

    # 리드타임 (일 단위, 소수점 포함)
    df["ship_lead_days"] = (df["order_delivered_carrier_date"] - df["order_approved_at"]) / day
    df["delivery_lead_days"] = (df["order_delivered_customer_date"] - df["order_delivered_carrier_date"]) / day
    df["total_lead_days"] = (df["order_delivered_customer_date"] - df["order_purchase_timestamp"]) / day

    # 정시 배송: 도착 '날짜'가 예정일 이내
    delivered_date = df["order_delivered_customer_date"].dt.normalize()
    estimated_date = df["order_estimated_delivery_date"].dt.normalize()
    df["on_time"] = delivered_date <= estimated_date

    # 지연일 (정시 배송이면 0)
    df["delay_days"] = ((delivered_date - estimated_date) / day).clip(lower=0)

    # 출고 기한 준수: 택배사 인계 시각이 출고 기한 이내
    df["ship_on_time"] = df["order_delivered_carrier_date"] <= df["shipping_limit_date"]

    # 지연 구간 (리뷰 분석용)
    df["delay_bucket"] = pd.cut(
        df["delay_days"],
        bins=[-1, 0, 3, 7, float("inf")],
        labels=["정시", "1~3일 지연", "4~7일 지연", "8일 이상 지연"],
    )

    # 판매자-고객 위치 관계
    df["customer_region"] = df["customer_state"].map(REGION)
    df["seller_region"] = df["main_seller_state"].map(REGION)
    df["same_state"] = df["customer_state"] == df["main_seller_state"]

    # 시간 정보
    ts = df["order_purchase_timestamp"]
    df["order_month"] = ts.dt.to_period("M").astype(str)
    df["order_weekday"] = ts.dt.day_of_week.map(lambda i: WEEKDAY_KR[i])
    df["order_hour"] = ts.dt.hour
    return df


# ---------------------------------------------------------------
# 2. KPI 집계 함수 (어떤 기준으로 묶어도 같은 지표가 나오게)
# ---------------------------------------------------------------
def summarize(df: pd.DataFrame, by=None) -> pd.DataFrame:
    def calc(g: pd.DataFrame) -> pd.Series:
        late = g[~g["on_time"]]
        return pd.Series({
            "주문수": len(g),
            "정시배송률(%)": g["on_time"].mean() * 100,
            "출고기한준수율(%)": g["ship_on_time"].mean() * 100,
            "평균 출고 리드타임(일)": g["ship_lead_days"].mean(),
            "평균 배송 리드타임(일)": g["delivery_lead_days"].mean(),
            "평균 전체 리드타임(일)": g["total_lead_days"].mean(),
            "지연 주문수": len(late),
            "평균 지연일(지연 주문)": late["delay_days"].mean() if len(late) else 0,
            "평균 리뷰점수": g["review_score"].mean(),
        })

    if by is None:
        return calc(df).to_frame("값").reset_index().rename(columns={"index": "지표"})
    out = df.groupby(by, observed=True).apply(calc, include_groups=False).reset_index()
    out["주문수"] = out["주문수"].astype(int)
    out["지연 주문수"] = out["지연 주문수"].astype(int)
    return out.round(2)


# ---------------------------------------------------------------
# 3. 실행
# ---------------------------------------------------------------
if __name__ == "__main__":
    src = PROC_DIR / "orders_clean.csv"
    if not src.exists():
        raise FileNotFoundError("orders_clean.csv가 없습니다. 01_load_clean.py를 먼저 실행하세요.")

    df = pd.read_csv(src, parse_dates=DATE_COLS)
    df = add_kpi_columns(df)
    # 엑셀은 15자리가 넘는 숫자를 글자로 읽으므로, 저장할 때만 소수 둘째 자리로 반올림
    # (집계는 반올림 전 값으로 계산)
    lead_cols = ["ship_lead_days", "delivery_lead_days", "total_lead_days", "delay_days"]
    df.assign(**{c: df[c].round(2) for c in lead_cols}).to_csv(
        PROC_DIR / "orders_kpi.csv", index=False, encoding="utf-8-sig")

    # 전체 요약
    overall = summarize(df)
    overall["값"] = overall["값"].round(2)

    # 월별 (표본 적은 달 표시)
    monthly = summarize(df, "order_month")
    monthly["비고"] = monthly["주문수"].apply(lambda n: "표본 적음" if n < MIN_ORDERS_MONTH else "")

    # 요일 x 시간대 주문량 (피크타임)
    peak = (
        df.pivot_table(index="order_weekday", columns="order_hour",
                       values="order_id", aggfunc="count", fill_value=0)
        .reindex(WEEKDAY_KR)
    )

    # 지역별 (정시배송률 낮은 순)
    by_state = summarize(df, "customer_state").sort_values("정시배송률(%)")

    # 카테고리별, 판매자별 (주문 30건 이상, 지연 주문 많은 순)
    by_cat = summarize(df, "main_category")
    by_cat = by_cat[by_cat["주문수"] >= MIN_ORDERS_GROUP].sort_values("정시배송률(%)")

    by_seller = summarize(df, "main_seller_id")
    by_seller = by_seller[by_seller["주문수"] >= MIN_ORDERS_GROUP].sort_values("정시배송률(%)")

    # 지연 구간별 리뷰 점수
    review = (
        df.groupby("delay_bucket", observed=True)
        .agg(주문수=("order_id", "count"), 평균리뷰점수=("review_score", "mean"),
             **{"1~2점 비율(%)": ("review_score", lambda s: (s <= 2).mean() * 100)})
        .round(2)
        .reset_index()
    )

    # 지연 구간 비교: 출고가 늦었나, 배송이 늦었나
    late = df[~df["on_time"]]
    stage = pd.DataFrame({
        "구분": ["정시 주문", "지연 주문"],
        "평균 출고 리드타임(일)": [df.loc[df["on_time"], "ship_lead_days"].mean(), late["ship_lead_days"].mean()],
        "평균 배송 리드타임(일)": [df.loc[df["on_time"], "delivery_lead_days"].mean(), late["delivery_lead_days"].mean()],
        "출고기한 초과 비율(%)": [(~df.loc[df["on_time"], "ship_on_time"]).mean() * 100,
                             (~late["ship_on_time"]).mean() * 100],
    }).round(2)

    # 판매자 거리: 같은 주 vs 다른 주
    same_state = summarize(df, "same_state")
    same_state["same_state"] = same_state["same_state"].map({True: "같은 주", False: "다른 주"})
    same_state = same_state.rename(columns={"same_state": "판매자-고객"}).sort_values("판매자-고객")

    # 고객 권역별
    by_region = summarize(df, "customer_region")
    by_region["customer_region"] = pd.Categorical(by_region["customer_region"], REGION_ORDER, ordered=True)
    by_region = by_region.sort_values("customer_region").rename(columns={"customer_region": "고객 권역"})

    # 고객 권역별로 어느 권역 판매자에게 샀나 (%)
    seller_share = (pd.crosstab(df["customer_region"], df["seller_region"], normalize="index") * 100).round(1)
    seller_share = seller_share.reindex(index=REGION_ORDER, columns=REGION_ORDER, fill_value=0)
    seller_share.index.name = "고객 권역"
    seller_share = seller_share.reset_index()

    # 북동부 고객: 판매자 권역별 KPI
    ne = summarize(df[df["customer_region"] == "북동부"], "seller_region")
    ne = ne[ne["주문수"] >= MIN_ORDERS_GROUP]
    ne = ne.rename(columns={"seller_region": "판매자 권역"}).sort_values("평균 전체 리드타임(일)")

    outputs = {
        "kpi_overall.csv": overall,
        "kpi_monthly.csv": monthly,
        "kpi_peak_weekday_hour.csv": peak.reset_index(),
        "kpi_state.csv": by_state,
        "kpi_category.csv": by_cat,
        "kpi_seller.csv": by_seller,
        "kpi_review_by_delay.csv": review,
        "kpi_stage_compare.csv": stage,
        "kpi_same_state.csv": same_state,
        "kpi_region.csv": by_region,
        "kpi_seller_share.csv": seller_share,
        "kpi_northeast_by_seller.csv": ne,
    }
    for name, table in outputs.items():
        table.to_csv(PROC_DIR / name, index=False, encoding="utf-8-sig")

    # 핵심 결과 출력
    print("=== 전체 KPI ===")
    print(overall.to_string(index=False))
    print("\n=== 정시 vs 지연 주문: 어느 구간이 늦었나 ===")
    print(stage.to_string(index=False))
    print("\n=== 지연 구간별 리뷰 점수 ===")
    print(review.to_string(index=False))
    print("\n=== 정시배송률 낮은 지역 TOP 5 ===")
    print(by_state.head(5)[["customer_state", "주문수", "정시배송률(%)", "평균 전체 리드타임(일)"]].to_string(index=False))
    print("\n=== 판매자와 고객이 같은 주 vs 다른 주 ===")
    print(same_state[["판매자-고객", "주문수", "정시배송률(%)", "평균 출고 리드타임(일)",
                      "평균 배송 리드타임(일)", "평균 전체 리드타임(일)"]].to_string(index=False))
    print("\n=== 북동부 고객: 판매자 권역별 ===")
    print(ne[["판매자 권역", "주문수", "정시배송률(%)", "평균 전체 리드타임(일)"]].to_string(index=False))
    busiest = peak.stack().idxmax()
    print(f"\n주문이 가장 많은 시간대: {busiest[0]}요일 {busiest[1]}시")
    print(f"\n저장 위치: {PROC_DIR}")
