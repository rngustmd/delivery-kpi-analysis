"""
03_export.py
02_kpi.py 결과로 배송 KPI 엑셀 리포트를 만든다.

입력 : data/processed/kpi_*.csv, orders_kpi.csv, cleaning_log.csv
출력 : output/배송KPI리포트.xlsx
실행 : 프로젝트 폴더에서  python src/03_export.py
"""

from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.layout import Layout, ManualLayout
from openpyxl.chart.text import RichText
from openpyxl.drawing.text import CharacterProperties, Paragraph, ParagraphProperties
from openpyxl.drawing.text import Font as DrawingFont
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BASE_DIR = Path(__file__).resolve().parents[1]
PROC_DIR = BASE_DIR / "data" / "processed"
OUT_DIR = BASE_DIR / "output"
OUT_DIR.mkdir(exist_ok=True)
OUT_FILE = OUT_DIR / "배송KPI리포트.xlsx"

ON_TIME_TARGET = 90.0  # 정시배송률 기준선(%). 이보다 낮으면 빨간색 표시

# ---------------------------------------------------------------
# 스타일
# ---------------------------------------------------------------
FONT = "맑은 고딕"
NAVY = "1F3864"
HEADER_FILL = PatternFill("solid", fgColor=NAVY)
CARD_FILL = PatternFill("solid", fgColor="EEF2F8")
RED_FILL = PatternFill("solid", fgColor="F8D7DA")
THIN = Side(style="thin", color="D0D5DD")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def read(name: str) -> pd.DataFrame:
    path = PROC_DIR / name
    if not path.exists():
        raise FileNotFoundError(f"{name}이 없습니다. 02_kpi.py를 먼저 실행하세요.")
    return pd.read_csv(path)


def write_table(ws, df: pd.DataFrame, start_row: int = 1, start_col: int = 1,
                number_format: str = "#,##0.00"):
    """표를 쓰고 헤더 서식, 테두리, 열 너비를 맞춘다. 마지막 행 번호를 돌려준다."""
    for j, col in enumerate(df.columns):
        c = ws.cell(row=start_row, column=start_col + j, value=str(col))
        c.font = Font(name=FONT, bold=True, color="FFFFFF")
        c.fill = HEADER_FILL
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
        c.border = BORDER

    for i, row in enumerate(df.itertuples(index=False), start=1):
        for j, val in enumerate(row):
            if isinstance(val, float) and pd.isna(val):
                val = None
            c = ws.cell(row=start_row + i, column=start_col + j, value=val)
            c.font = Font(name=FONT)
            c.border = BORDER
            c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            if isinstance(val, (int, float)) and not isinstance(val, bool):
                c.number_format = "#,##0" if float(val).is_integer() and "수" in str(df.columns[j]) else number_format

    for j, col in enumerate(df.columns):
        letter = get_column_letter(start_col + j)
        longest = max([len(str(col))] + [len(str(v)) for v in df.iloc[:, j].head(200)])
        ws.column_dimensions[letter].width = min(max(10, longest * 1.6), 40)
    ws.row_dimensions[start_row].height = 32
    return start_row + len(df)


def col_letter_of(df: pd.DataFrame, name: str, start_col: int = 1) -> str:
    return get_column_letter(start_col + list(df.columns).index(name))


def highlight_below_target(ws, df, col_name, first_row, last_row):
    letter = col_letter_of(df, col_name)
    ws.conditional_formatting.add(
        f"{letter}{first_row}:{letter}{last_row}",
        CellIsRule(operator="lessThan", formula=[str(ON_TIME_TARGET)], fill=RED_FILL),
    )


def _text(size, bold=False):
    """차트 글자 크기·글꼴 지정용"""
    cp = CharacterProperties(sz=int(size * 100), b=bold,
                             latin=DrawingFont(typeface=FONT), ea=DrawingFont(typeface=FONT))
    return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=cp), endParaRPr=cp)])


def _title_font(title_obj, size, bold):
    """문자열로 넣은 제목의 글자 크기를 바꾸고, 그래프 위에 겹치지 않게 함"""
    title_obj.overlay = False
    for para in title_obj.tx.rich.p:
        for run in para.r or []:
            run.rPr = CharacterProperties(sz=int(size * 100), b=bold,
                                          latin=DrawingFont(typeface=FONT), ea=DrawingFont(typeface=FONT))


def show_axes(chart, x_title=None, y_title=None, y_format=None, legend_bottom=False):
    """엑셀에서 차트가 겹치지 않게 정리한다.
    - openpyxl 3.1은 축을 숨김 상태로 저장하므로 축 표시를 켬
    - 제목·축 제목·범례가 그래프 위에 겹치지 않게 하고, 그래프 영역 위치를 직접 잡음
    - 막대·선 색이 하나씩 달라지지 않게 함
    """
    chart.varyColors = False
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    chart.x_axis.txPr = _text(9)
    chart.y_axis.txPr = _text(9)
    if y_format:
        chart.y_axis.number_format = y_format
        chart.y_axis.numFmt.sourceLinked = False
    if chart.title is not None:
        _title_font(chart.title, 12, True)
    if x_title:
        chart.x_axis.title = x_title
        _title_font(chart.x_axis.title, 9, False)
    if y_title:
        chart.y_axis.title = y_title
        _title_font(chart.y_axis.title, 9, False)

    # 그래프 영역: 위는 제목, 왼쪽은 세로축, 아래는 가로축 글자·범례 자리를 남김
    bottom = 0.30 if x_title else 0.16
    if legend_bottom and chart.legend is not None:
        chart.legend.position = "b"
        chart.legend.overlay = False
        chart.legend.txPr = _text(9)
        bottom += 0.12
    top, left = 0.15, 0.15
    chart.layout = Layout(manualLayout=ManualLayout(
        layoutTarget="inner", xMode="edge", yMode="edge",
        x=left, y=top, w=1 - left - 0.04, h=1 - top - bottom))


def title(ws, text: str, sub: str = ""):
    ws["A1"] = text
    ws["A1"].font = Font(name=FONT, size=16, bold=True, color=NAVY)
    if sub:
        ws["A2"] = sub
        ws["A2"].font = Font(name=FONT, size=10, color="667085")


# ---------------------------------------------------------------
# 시트 만들기
# ---------------------------------------------------------------
def sheet_dashboard(wb, overall, monthly):
    ws = wb.active
    ws.title = "요약 대시보드"
    title(ws, "이커머스 배송 KPI 리포트",
          f"데이터: Olist 브라질 이커머스 (배송 완료 주문) | 정시배송률 기준선 {ON_TIME_TARGET:.0f}%")

    kpi = dict(zip(overall["지표"], overall["값"]))
    cards = [
        ("분석 주문수", kpi["주문수"], "#,##0", "건"),
        ("정시배송률", kpi["정시배송률(%)"], "0.0", "%"),
        ("출고기한 준수율", kpi["출고기한준수율(%)"], "0.0", "%"),
        ("평균 전체 리드타임", kpi["평균 전체 리드타임(일)"], "0.0", "일"),
        ("평균 출고 리드타임", kpi["평균 출고 리드타임(일)"], "0.0", "일"),
        ("평균 배송 리드타임", kpi["평균 배송 리드타임(일)"], "0.0", "일"),
        ("지연 주문 평균 지연일", kpi["평균 지연일(지연 주문)"], "0.0", "일"),
        ("평균 리뷰점수", kpi["평균 리뷰점수"], "0.00", "점"),
    ]
    # 카드 4개 x 2줄 (카드 하나 = 2열)
    for idx, (label, value, fmt, unit) in enumerate(cards):
        r = 4 + (idx // 4) * 3
        c = 1 + (idx % 4) * 3
        ws.merge_cells(start_row=r, start_column=c, end_row=r, end_column=c + 1)
        ws.merge_cells(start_row=r + 1, start_column=c, end_row=r + 1, end_column=c + 1)
        lab = ws.cell(row=r, column=c, value=label)
        val = ws.cell(row=r + 1, column=c, value=value)
        lab.font = Font(name=FONT, size=10, color="475467")
        val.font = Font(name=FONT, size=18, bold=True, color=NAVY)
        val.number_format = f'{fmt}"{unit}"'
        for rr in (r, r + 1):
            for cc in (c, c + 1):
                ws.cell(row=rr, column=cc).fill = CARD_FILL
        lab.alignment = val.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[r + 1].height = 30
    for c in range(1, 13):
        ws.column_dimensions[get_column_letter(c)].width = 14

    # 월별 추이 차트 (표본 적은 달 제외) - 데이터는 월별 KPI 시트 참조
    ws["A11"] = "월별 주문수와 정시배송률 (주문 100건 이상인 달)"
    ws["A11"].font = Font(name=FONT, size=12, bold=True, color=NAVY)
    return ws


def sheet_monthly(wb, monthly):
    ws = wb.create_sheet("월별 KPI")
    title(ws, "월별 KPI", "비고에 '표본 적음'이 있는 달은 주문이 100건 미만이라 해석에 주의")
    last = write_table(ws, monthly, start_row=4)
    highlight_below_target(ws, monthly, "정시배송률(%)", 5, last)
    ws.freeze_panes = "B5"
    return ws, last


def add_monthly_charts(dash, mws, monthly, last):
    # 주문 100건 이상인 달이 끊기지 않고 가장 길게 이어지는 구간만 차트에 사용
    ok = (monthly["비고"].fillna("") == "").tolist()
    best_start, best_len, start = 0, 0, None
    for i, flag in enumerate(ok + [False]):
        if flag and start is None:
            start = i
        elif not flag and start is not None:
            if i - start > best_len:
                best_start, best_len = start, i - start
            start = None
    first_ok = 5 + best_start                 # 엑셀 행 번호 (데이터는 5행부터)
    last_ok = first_ok + best_len - 1
    month_col = col_letter_of(monthly, "order_month")
    cats = Reference(mws, range_string=f"'월별 KPI'!{month_col}{first_ok}:{month_col}{last_ok}")

    orders_idx = list(monthly.columns).index("주문수") + 1
    rate_idx = list(monthly.columns).index("정시배송률(%)") + 1

    bar = BarChart()
    bar.title = "월별 주문수"
    bar.add_data(Reference(mws, min_col=orders_idx, min_row=first_ok, max_row=last_ok),
                 titles_from_data=False)
    bar.set_categories(cats)
    bar.legend = None
    bar.height, bar.width = 8.5, 12.5

    line = LineChart()
    line.title = "월별 정시배송률(%)"
    line.add_data(Reference(mws, min_col=rate_idx, min_row=first_ok, max_row=last_ok),
                  titles_from_data=False)
    line.set_categories(cats)
    for sr in line.series:
        sr.smooth = False
    line.legend = None
    line.height, line.width = 8.5, 12.5
    line.y_axis.scaling.min = 60   # 정시배송률 축 60~100%
    line.y_axis.scaling.max = 100
    line.y_axis.majorUnit = 10

    show_axes(bar, "월", "주문수(건)", y_format="#,##0")
    show_axes(line, "월", "정시배송률(%)", y_format="0")
    dash.add_chart(bar, "A13")
    dash.add_chart(line, "G13")


def sheet_peak(wb, peak):
    ws = wb.create_sheet("피크타임")
    title(ws, "요일 x 시간대 주문수", "색이 진할수록 주문이 많은 시간대")
    peak = peak.rename(columns={"order_weekday": "요일"})
    peak.columns = ["요일"] + [f"{c}시" for c in peak.columns[1:]]
    last = write_table(ws, peak, start_row=4, number_format="#,##0")
    last_col = get_column_letter(peak.shape[1])
    ws.conditional_formatting.add(
        f"B5:{last_col}{last}",
        ColorScaleRule(start_type="min", start_color="FFFFFF", end_type="max", end_color="1F6FB2"),
    )
    for c in range(2, peak.shape[1] + 1):
        ws.column_dimensions[get_column_letter(c)].width = 8.5  # 1,035처럼 네 자리 숫자도 들어가게
    return ws


def sheet_stage(wb, stage):
    ws = wb.create_sheet("구간 비교")
    title(ws, "정시 주문 vs 지연 주문: 어느 구간이 늦었나",
          "출고 리드타임 = 결제 승인 → 택배사 인계 / 배송 리드타임 = 택배사 인계 → 고객 도착")
    last = write_table(ws, stage, start_row=4)
    chart = BarChart()
    chart.type = "col"
    chart.grouping = "clustered"
    chart.title = "구간별 평균 리드타임(일)"
    data = Reference(ws, min_col=2, max_col=3, min_row=4, max_row=last)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=1, min_row=5, max_row=last))
    chart.height, chart.width = 7.5, 14
    show_axes(chart, None, "리드타임(일)", y_format="0", legend_bottom=True)
    ws.add_chart(chart, "A9")
    return ws


def sheet_review(wb, review):
    ws = wb.create_sheet("지연과 리뷰")
    title(ws, "배송 지연 구간별 리뷰 점수", "지연이 길어질수록 1~2점 리뷰 비율이 어떻게 변하는지")
    review = review.rename(columns={"delay_bucket": "지연 구간"})
    last = write_table(ws, review, start_row=4)
    chart = BarChart()
    chart.title = "지연 구간별 평균 리뷰 점수"
    chart.add_data(Reference(ws, min_col=3, min_row=4, max_row=last), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=1, min_row=5, max_row=last))
    chart.legend = None
    chart.y_axis.scaling.min = 0
    chart.y_axis.scaling.max = 5
    chart.height, chart.width = 7.5, 14
    show_axes(chart, "지연 구간", "평균 리뷰 점수", y_format="0.0")
    ws.add_chart(chart, "A10")
    return ws


def sheet_group(wb, name, df, key_label, note):
    ws = wb.create_sheet(name)
    title(ws, name, note)
    df = df.rename(columns={df.columns[0]: key_label})
    last = write_table(ws, df, start_row=4)
    highlight_below_target(ws, df, "정시배송률(%)", 5, last)
    ws.freeze_panes = "B5"
    ws.auto_filter.ref = f"A4:{get_column_letter(df.shape[1])}{last}"
    return ws


def sheet_distance(wb, same_state, by_region, share, ne):
    ws = wb.create_sheet("판매자 거리")
    title(ws, "판매자와 고객의 거리가 배송에 주는 영향",
          "판매자 위치 = 주문의 대표 판매자(첫 번째 상품) 주소의 주")
    blocks = [
        ("1. 판매자와 고객이 같은 주 vs 다른 주", same_state, "#,##0.00"),
        ("2. 고객 권역별 KPI", by_region, "#,##0.00"),
        ("3. 고객 권역별 판매자 권역 비중(%)", share, "0.0"),
        ("4. 북동부 고객: 판매자 권역별 KPI (주문 30건 이상)", ne, "#,##0.00"),
    ]
    row = 4
    first_table_rows = None
    for label, table, fmt in blocks:
        ws.cell(row=row, column=1, value=label).font = Font(name=FONT, size=12, bold=True, color=NAVY)
        last = write_table(ws, table, start_row=row + 1, number_format=fmt)
        if first_table_rows is None:
            first_table_rows = (row + 1, last, table)
        row = last + 3
    ws.column_dimensions["A"].width = 16

    # 같은 주 vs 다른 주 리드타임 비교 차트
    hdr, last, table = first_table_rows
    c1 = list(table.columns).index("평균 출고 리드타임(일)") + 1
    c2 = list(table.columns).index("평균 배송 리드타임(일)") + 1
    chart = BarChart()
    chart.type = "col"
    chart.grouping = "stacked"
    chart.overlap = 100
    chart.title = "같은 주 vs 다른 주: 구간별 리드타임(일)"
    chart.add_data(Reference(ws, min_col=c1, max_col=c2, min_row=hdr, max_row=last), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=1, min_row=hdr + 1, max_row=last))
    chart.height, chart.width = 7.5, 13
    show_axes(chart, None, "리드타임(일)", y_format="0", legend_bottom=True)
    ws.add_chart(chart, f"{get_column_letter(table.shape[1] + 3)}4")
    return ws


def sheet_late_orders(wb, orders):
    ws = wb.create_sheet("지연 주문 목록")
    title(ws, "지연 주문 목록", "지연일이 긴 순서. 필터로 지역·카테고리별로 골라 볼 수 있음")
    cols = {
        "order_id": "주문번호",
        "order_purchase_timestamp": "주문 시각",
        "order_estimated_delivery_date": "예정 도착일",
        "order_delivered_customer_date": "실제 도착일",
        "delay_days": "지연일",
        "ship_on_time": "출고기한 준수",
        "ship_lead_days": "출고 리드타임(일)",
        "delivery_lead_days": "배송 리드타임(일)",
        "customer_state": "고객 지역",
        "main_seller_state": "판매자 지역",
        "main_category": "카테고리",
        "main_seller_id": "판매자",
        "review_score": "리뷰점수",
    }
    late = orders.loc[~orders["on_time"], list(cols)].rename(columns=cols)
    late = late.sort_values("지연일", ascending=False)
    late["출고기한 준수"] = late["출고기한 준수"].map({True: "준수", False: "초과"})
    for c in ["출고 리드타임(일)", "배송 리드타임(일)"]:
        late[c] = late[c].round(1)
    last = write_table(ws, late, start_row=4, number_format="0.0")
    ws.freeze_panes = "B5"
    ws.auto_filter.ref = f"A4:{get_column_letter(late.shape[1])}{last}"
    return ws


def sheet_about(wb, log):
    ws = wb.create_sheet("데이터 설명")
    title(ws, "데이터와 KPI 정의")
    info = pd.DataFrame({
        "항목": ["데이터 출처", "분석 대상", "정시 배송", "출고기한 준수", "출고 리드타임",
               "배송 리드타임", "전체 리드타임", "지연일", "집계 기준"],
        "설명": [
            "Kaggle - Brazilian E-Commerce Public Dataset by Olist",
            "배송 완료(delivered) 주문 중 날짜가 모두 있고 시간 순서가 맞는 주문",
            "고객 도착 날짜가 예정 도착일 이내",
            "택배사 인계 시각이 판매자 출고 기한 이내 (상품이 여러 개면 가장 빠른 기한)",
            "결제 승인 → 택배사 인계",
            "택배사 인계 → 고객 도착",
            "주문 → 고객 도착",
            "고객 도착 날짜 - 예정 도착일 (정시면 0)",
            "카테고리·판매자는 주문 30건 이상만 집계, 대표 카테고리·판매자는 주문의 첫 번째 상품 기준",
        ],
    })
    last = write_table(ws, info, start_row=4)
    ws.column_dimensions["B"].width = 80
    ws.cell(row=last + 2, column=1, value="데이터 정리 기록").font = Font(name=FONT, size=12, bold=True, color=NAVY)
    write_table(ws, log, start_row=last + 3, number_format="#,##0")
    ws.column_dimensions["A"].width = 26
    return ws


# ---------------------------------------------------------------
# 실행
# ---------------------------------------------------------------
if __name__ == "__main__":
    overall = read("kpi_overall.csv")
    monthly = read("kpi_monthly.csv")
    peak = read("kpi_peak_weekday_hour.csv")
    state = read("kpi_state.csv")
    category = read("kpi_category.csv")
    seller = read("kpi_seller.csv")
    review = read("kpi_review_by_delay.csv")
    stage = read("kpi_stage_compare.csv")
    log = read("cleaning_log.csv")
    orders = read("orders_kpi.csv")
    same_state = read("kpi_same_state.csv")
    region = read("kpi_region.csv")
    seller_share = read("kpi_seller_share.csv")
    northeast = read("kpi_northeast_by_seller.csv")

    wb = Workbook()
    dash = sheet_dashboard(wb, overall, monthly)
    mws, mlast = sheet_monthly(wb, monthly)
    add_monthly_charts(dash, mws, monthly, mlast)
    sheet_peak(wb, peak)
    sheet_stage(wb, stage)
    sheet_review(wb, review)
    sheet_group(wb, "지역별", state, "고객 지역", "정시배송률 낮은 순. 빨간색은 기준선 미달")
    sheet_group(wb, "카테고리별", category, "카테고리", "주문 30건 이상, 정시배송률 낮은 순")
    sheet_group(wb, "판매자별", seller, "판매자", "주문 30건 이상, 정시배송률 낮은 순")
    sheet_distance(wb, same_state, region, seller_share, northeast)
    sheet_late_orders(wb, orders)
    sheet_about(wb, log)

    wb.save(OUT_FILE)
    print(f"엑셀 리포트 저장: {OUT_FILE}")
    print("시트:", ", ".join(wb.sheetnames))
