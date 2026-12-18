"""
01_load_clean.py
원본 Olist CSV를 불러와 정리하고, 주문 1건 = 1행인 분석용 데이터를 만든다.

입력 : data/ 폴더의 Olist 원본 CSV 6개
출력 : data/processed/orders_clean.csv   (분석용 주문 데이터)
       data/processed/cleaning_log.csv   (단계별 제거 건수 기록)
실행 : 프로젝트 폴더에서  python src/01_load_clean.py
"""

from pathlib import Path

import pandas as pd

# ---------------------------------------------------------------
# 0. 경로 설정
# ---------------------------------------------------------------
BASE_DIR = Path(__file__).resolve().parents[1]
DATA_DIR = BASE_DIR / "data"
OUT_DIR = DATA_DIR / "processed"
OUT_DIR.mkdir(parents=True, exist_ok=True)

FILES = {
    "orders": "olist_orders_dataset.csv",
    "items": "olist_order_items_dataset.csv",
    "customers": "olist_customers_dataset.csv",
    "products": "olist_products_dataset.csv",
    "category_en": "product_category_name_translation.csv",
    "reviews": "olist_order_reviews_dataset.csv",
    "sellers": "olist_sellers_dataset.csv",
}

ORDER_DATE_COLS = [
    "order_purchase_timestamp",       # 주문 시각
    "order_approved_at",              # 결제 승인 시각
    "order_delivered_carrier_date",   # 택배사 인계 시각
    "order_delivered_customer_date",  # 고객 도착 시각
    "order_estimated_delivery_date",  # 예정 도착일
]

log = []  # 정리 단계별 건수 기록


def record(step: str, before: int, after: int) -> None:
    """정리 단계마다 몇 건이 빠졌는지 기록한다."""
    log.append({"단계": step, "이전": before, "이후": after, "제거": before - after})
    print(f"[{step}] {before:,} -> {after:,} (제거 {before - after:,})")


# ---------------------------------------------------------------
# 1. 불러오기
# ---------------------------------------------------------------
def load() -> dict:
    data = {}
    for key, name in FILES.items():
        path = DATA_DIR / name
        if not path.exists():
            raise FileNotFoundError(f"{path} 파일이 없습니다. data/ 폴더를 확인하세요.")
        data[key] = pd.read_csv(path)
        print(f"불러옴: {name} {data[key].shape}")
    return data


# ---------------------------------------------------------------
# 2. 주문 정리
# ---------------------------------------------------------------
def clean_orders(orders: pd.DataFrame) -> pd.DataFrame:
    df = orders.copy()

    # 날짜 형식 변환 (변환 안 되는 값은 빈 값으로)
    for col in ORDER_DATE_COLS:
        df[col] = pd.to_datetime(df[col], errors="coerce")

    # 배송 완료 주문만
    n = len(df)
    df = df[df["order_status"] == "delivered"]
    record("배송 완료 주문만 남기기", n, len(df))

    # 날짜가 하나라도 빈 주문 제거
    n = len(df)
    df = df.dropna(subset=ORDER_DATE_COLS)
    record("날짜 누락 주문 제거", n, len(df))

    # 시간 순서가 맞지 않는 주문 제거
    # 주문 <= 결제 승인 <= 택배사 인계 <= 고객 도착
    n = len(df)
    ok = (
        (df["order_approved_at"] >= df["order_purchase_timestamp"])
        & (df["order_delivered_carrier_date"] >= df["order_approved_at"])
        & (df["order_delivered_customer_date"] >= df["order_delivered_carrier_date"])
    )
    df = df[ok]
    record("시간 순서 오류 주문 제거", n, len(df))

    return df


# ---------------------------------------------------------------
# 3. 주문 상품을 주문 단위로 묶기
# ---------------------------------------------------------------
def summarize_items(items, products, category_en) -> pd.DataFrame:
    it = items.copy()
    it["shipping_limit_date"] = pd.to_datetime(it["shipping_limit_date"], errors="coerce")

    # 카테고리 영어명 붙이기
    prod = products[["product_id", "product_category_name"]].merge(
        category_en, on="product_category_name", how="left"
    )
    it = it.merge(prod, on="product_id", how="left")
    it["category"] = (
        it["product_category_name_english"]
        .fillna(it["product_category_name"])
        .fillna("unknown")
    )

    # 한 주문에 상품이 여러 개일 수 있음 -> 주문 단위로 요약
    # 대표 카테고리/판매자는 첫 번째 상품(order_item_id == 1) 기준
    it = it.sort_values(["order_id", "order_item_id"])
    summary = it.groupby("order_id").agg(
        item_count=("order_item_id", "count"),
        seller_count=("seller_id", "nunique"),
        main_seller_id=("seller_id", "first"),
        main_category=("category", "first"),
        total_price=("price", "sum"),
        total_freight=("freight_value", "sum"),
        shipping_limit_date=("shipping_limit_date", "min"),  # 가장 빠른 출고 기한
    )
    return summary.reset_index()


# ---------------------------------------------------------------
# 4. 리뷰 점수 (한 주문에 리뷰가 여러 개면 평균)
# ---------------------------------------------------------------
def summarize_reviews(reviews: pd.DataFrame) -> pd.DataFrame:
    return (
        reviews.groupby("order_id")["review_score"]
        .mean()
        .rename("review_score")
        .reset_index()
    )


# ---------------------------------------------------------------
# 5. 합치기
# ---------------------------------------------------------------
def build(data: dict) -> pd.DataFrame:
    orders = clean_orders(data["orders"])
    items = summarize_items(data["items"], data["products"], data["category_en"])
    reviews = summarize_reviews(data["reviews"])
    customers = data["customers"][
        ["customer_id", "customer_unique_id", "customer_city", "customer_state"]
    ]

    df = orders.merge(customers, on="customer_id", how="left")

    n = len(df)
    df = df.merge(items, on="order_id", how="inner")  # 상품 정보 없는 주문은 제외
    record("상품 정보 없는 주문 제거", n, len(df))

    df = df.merge(reviews, on="order_id", how="left")  # 리뷰는 없어도 유지

    # 대표 판매자의 위치(주) 붙이기
    sellers = data["sellers"][["seller_id", "seller_state"]].rename(
        columns={"seller_id": "main_seller_id", "seller_state": "main_seller_state"})
    df = df.merge(sellers, on="main_seller_id", how="left")
    return df


# ---------------------------------------------------------------
# 실행
# ---------------------------------------------------------------
if __name__ == "__main__":
    data = load()
    df = build(data)

    df.to_csv(OUT_DIR / "orders_clean.csv", index=False, encoding="utf-8-sig")
    pd.DataFrame(log).to_csv(OUT_DIR / "cleaning_log.csv", index=False, encoding="utf-8-sig")

    print("\n완료")
    print(f"분석용 주문 수: {len(df):,}")
    print(f"주문 기간: {df['order_purchase_timestamp'].min().date()} ~ "
          f"{df['order_purchase_timestamp'].max().date()}")
    print(f"리뷰 없는 주문: {df['review_score'].isna().sum():,}")
    print(f"저장 위치: {OUT_DIR}")
