"""
Giai đoạn 1: Làm sạch dữ liệu mẫu, Funnel Analysis, RFM Segmentation,
xuất báo cáo Excel và dữ liệu Star Schema cho Power BI.

Input : 2019-Nov_sample_500k_by_user.parquet
Output: Bao_Cao_Funnel_RFM.xlsx
        powerbi_data/Fact_Events.csv, Dim_Users.csv, Dim_Products.csv, Dim_Date.csv
"""
import os
import time

import duckdb
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

SRC = "2019-Nov_sample_500k_by_user.parquet"
OUT_XLSX = os.environ.get("REPORT_XLSX", "Bao_Cao_Funnel_RFM.xlsx")
PBI_DIR = "powerbi_data"
RFM_REF_DATE = "2019-12-01"     # mốc tính Recency (yêu cầu của Kevin)
MIN_VIEWS_CATEGORY = 1000       # ngưỡng lượt xem tối thiểu để đưa danh mục vào bảng
MIN_VIEWS_BRAND = 1000          # ngưỡng lượt xem tối thiểu để đưa thương hiệu vào bảng

t0 = time.time()
con = duckdb.connect()

# ---------------------------------------------------------------------------
# 1) LÀM SẠCH & CHUẨN HÓA
# ---------------------------------------------------------------------------
raw_rows = con.execute(f"SELECT COUNT(*) FROM '{SRC}'").fetchone()[0]

# Bỏ dòng trùng lặp hoàn toàn (mọi cột giống nhau), chuẩn hóa null -> 'Unknown'
con.execute(f"""
    CREATE TABLE events_raw AS
    SELECT DISTINCT
        event_time, event_type, product_id, category_id,
        COALESCE(NULLIF(TRIM(category_code), ''), 'Unknown') AS category_code,
        COALESCE(NULLIF(TRIM(brand), ''), 'Unknown')         AS brand,
        price, user_id, user_session
    FROM '{SRC}'
""")
dedup_rows = con.execute("SELECT COUNT(*) FROM events_raw").fetchone()[0]

# Dim_Products: 1 dòng / product_id. Một số sản phẩm có brand/category khác nhau giữa
# các event -> lấy giá trị xuất hiện nhiều nhất, ưu tiên giá trị khác 'Unknown'.
con.execute("""
    CREATE TABLE dim_products AS
    WITH b AS (
        SELECT product_id, brand,
               ROW_NUMBER() OVER (PARTITION BY product_id
                   ORDER BY (brand = 'Unknown'), COUNT(*) DESC, brand) AS rn
        FROM events_raw GROUP BY product_id, brand
    ), c AS (
        SELECT product_id, category_id, category_code,
               ROW_NUMBER() OVER (PARTITION BY product_id
                   ORDER BY (category_code = 'Unknown'), COUNT(*) DESC, category_code) AS rn
        FROM events_raw GROUP BY product_id, category_id, category_code
    )
    SELECT c.product_id,
           c.category_id,
           c.category_code,
           SPLIT_PART(c.category_code, '.', 1) AS main_category,
           CASE WHEN c.category_code = 'Unknown' THEN 'Unknown'
                WHEN STRPOS(c.category_code, '.') = 0 THEN c.category_code
                ELSE SPLIT_PART(c.category_code, '.', 2) END AS sub_category,
           b.brand
    FROM c JOIN b USING (product_id)
    WHERE c.rn = 1 AND b.rn = 1
""")
conflict_products = con.execute("""
    SELECT COUNT(*) FROM (
        SELECT product_id FROM events_raw GROUP BY 1
        HAVING COUNT(DISTINCT brand) > 1 OR COUNT(DISTINCT category_code) > 1)
""").fetchone()[0]

# Bảng event sạch, gắn thuộc tính sản phẩm đã chuẩn hóa
con.execute("""
    CREATE TABLE events AS
    SELECT ROW_NUMBER() OVER (ORDER BY e.event_time, e.user_id, e.product_id) AS event_id,
           e.event_time,
           CAST(e.event_time AS DATE) AS event_date,
           e.event_type, e.product_id, e.user_id, e.user_session, e.price,
           p.main_category, p.sub_category, p.category_code, p.brand
    FROM events_raw e JOIN dim_products p USING (product_id)
""")
null_cat = con.execute(f"SELECT COUNT(*) FROM '{SRC}' WHERE category_code IS NULL").fetchone()[0]
null_brand = con.execute(f"SELECT COUNT(*) FROM '{SRC}' WHERE brand IS NULL").fetchone()[0]
zero_price = con.execute("SELECT COUNT(*) FROM events WHERE price <= 0").fetchone()[0]
print(f"[1] Clean: {raw_rows:,} -> {dedup_rows:,} dòng ({time.time()-t0:.0f}s)")

# ---------------------------------------------------------------------------
# 2) FUNNEL
# ---------------------------------------------------------------------------
FUNNEL_COLS = """
    COUNT(*) FILTER (WHERE event_type = 'view')     AS views,
    COUNT(*) FILTER (WHERE event_type = 'cart')     AS carts,
    COUNT(*) FILTER (WHERE event_type = 'purchase') AS purchases,
    ROUND(COALESCE(SUM(price) FILTER (WHERE event_type = 'purchase'), 0), 2) AS revenue
"""
ov = con.execute(f"""
    SELECT {FUNNEL_COLS},
        COUNT(DISTINCT user_id) FILTER (WHERE event_type = 'view')     AS u_view,
        COUNT(DISTINCT user_id) FILTER (WHERE event_type = 'cart')     AS u_cart,
        COUNT(DISTINCT user_id) FILTER (WHERE event_type = 'purchase') AS u_purchase,
        COUNT(DISTINCT user_session) FILTER (WHERE event_type = 'purchase') AS orders,
        COUNT(DISTINCT user_id) AS users
    FROM events
""").fetchone()
views, carts, purchases, revenue, u_view, u_cart, u_purchase, orders, users = ov


def funnel_by(col, min_views):
    rows = con.execute(f"""
        SELECT {col} AS grp, {FUNNEL_COLS}
        FROM events GROUP BY 1
        HAVING COUNT(*) FILTER (WHERE event_type = 'view') >= {min_views}
        ORDER BY views DESC
    """).fetchall()
    excluded = con.execute(f"""
        SELECT COUNT(*), COALESCE(SUM(v), 0) FROM (
            SELECT {col}, COUNT(*) FILTER (WHERE event_type = 'view') v
            FROM events GROUP BY 1) WHERE v < {min_views}
    """).fetchone()
    return rows, excluded


cat_rows, cat_excl = funnel_by("main_category", MIN_VIEWS_CATEGORY)
brand_rows, brand_excl = funnel_by("brand", MIN_VIEWS_BRAND)
print(f"[2] Funnel: {len(cat_rows)} danh mục, {len(brand_rows)} thương hiệu")

# ---------------------------------------------------------------------------
# 3) RFM (chỉ khách đã mua)
#   R = số ngày từ lần mua cuối tới 2019-12-01
#   F = số đơn hàng = số user_session khác nhau có purchase
#   M = tổng price của các event purchase
#   R, M: chia ngũ phân vị (NTILE 5). F: dữ liệu 1 tháng, ~2/3 khách chỉ có 1 đơn nên
#   không chia ngũ phân vị được -> dùng ngưỡng cố định 1 / 2 / 3 / 4-5 / 6+.
# ---------------------------------------------------------------------------
con.execute(f"""
    CREATE TABLE rfm AS
    WITH base AS (
        SELECT user_id,
               MAX(event_date)              AS last_purchase_date,
               DATE_DIFF('day', MAX(event_date), DATE '{RFM_REF_DATE}') AS recency_days,
               COUNT(DISTINCT user_session) AS frequency,
               ROUND(SUM(price), 2)         AS monetary
        FROM events WHERE event_type = 'purchase'
        GROUP BY user_id
    ), scored AS (
        SELECT *,
               6 - NTILE(5) OVER (ORDER BY recency_days ASC, user_id) AS r_score,
               CASE WHEN frequency >= 6 THEN 5 WHEN frequency >= 4 THEN 4
                    ELSE frequency END                                AS f_score,
               NTILE(5) OVER (ORDER BY monetary ASC, user_id)          AS m_score
        FROM base
    )
    SELECT *,
           CAST(r_score AS VARCHAR) || CAST(f_score AS VARCHAR) || CAST(m_score AS VARCHAR) AS rfm_score,
           CASE
               WHEN r_score = 5 AND f_score >= 4                     THEN 'Champions'
               WHEN r_score >= 3 AND f_score >= 4                    THEN 'Loyal Customers'
               WHEN r_score >= 4 AND f_score BETWEEN 2 AND 3         THEN 'Potential Loyalists'
               WHEN r_score = 5 AND f_score = 1                      THEN 'New Customers'
               WHEN r_score = 4 AND f_score = 1                      THEN 'Promising'
               WHEN r_score = 3 AND f_score = 3                      THEN 'Need Attention'
               WHEN r_score = 3 AND f_score <= 2                     THEN 'About to Sleep'
               WHEN r_score <= 2 AND f_score = 5                     THEN 'Cannot Lose Them'
               WHEN r_score <= 2 AND f_score BETWEEN 3 AND 4         THEN 'At Risk'
               ELSE 'Hibernating'
           END AS segment
    FROM scored
""")
rfm_rows = con.execute("""
    SELECT user_id, last_purchase_date, recency_days, frequency, monetary,
           r_score, f_score, m_score, rfm_score, segment
    FROM rfm ORDER BY monetary DESC
""").fetchall()
print(f"[3] RFM: {len(rfm_rows):,} khách đã mua")

SEGMENTS = [
    ("Champions", "R=5, F=4-5", "Mua gần đây, mua nhiều lần. Ưu đãi VIP, early access."),
    ("Loyal Customers", "R=3-4, F=4-5", "Mua đều đặn. Upsell, chương trình tích điểm."),
    ("Potential Loyalists", "R=4-5, F=2-3", "Mới mua vài lần. Khuyến khích mua thêm để thành khách trung thành."),
    ("New Customers", "R=5, F=1", "Vừa mua lần đầu. Onboarding, gợi ý sản phẩm liên quan."),
    ("Promising", "R=4, F=1", "Mua 1 lần khá gần đây. Voucher cho lần mua thứ 2."),
    ("Need Attention", "R=3, F=3", "Trung bình về mọi mặt. Ưu đãi có thời hạn."),
    ("About to Sleep", "R=3, F=1-2", "Bắt đầu im ắng. Nhắc lại sản phẩm đã xem, voucher nhỏ."),
    ("At Risk", "R=1-2, F=3-4", "Từng mua khá nhiều nhưng lâu rồi chưa quay lại. Win-back."),
    ("Cannot Lose Them", "R=1-2, F=5", "Từng mua rất nhiều nhưng đã lâu. Liên hệ cá nhân hóa."),
    ("Hibernating", "R=1-2, F=1-2", "Mua ít và đã lâu. Chi phí thấp, chiến dịch tái kích hoạt."),
]

# ---------------------------------------------------------------------------
# 4) EXCEL
# ---------------------------------------------------------------------------
# Executive BI design standard (executive_design_standard.md): 1 font Segoe UI,
# thang slate trung tính + 1 màu nhấn #1D4ED8, viền mảnh, không nền header đậm.
FONT = "Segoe UI"
SEMI = "Segoe UI Semibold"
INK, SLATE7, SLATE6, SLATE4 = "0F172A", "334155", "475569", "94A3B8"
LINE, ROWLINE, PAGE = "E2E8F0", "F1F5F9", "F3F5F9"
ACCENT, BAD = "1D4ED8", "B91C1C"
NAVY = INK
f_title = Font(name=SEMI, size=14, color=INK)
f_h = Font(name=SEMI, size=10, color=SLATE6)
f_b = Font(name=FONT, size=10, color=INK)
f_bold = Font(name=SEMI, size=10, color=INK)
f_note = Font(name=FONT, size=10, color=SLATE6)
f_alert = Font(name=SEMI, size=10, color=BAD)
f_muted = Font(name=FONT, size=10, color=SLATE4)
fill_h = PatternFill("solid", fgColor="FFFFFF")
fill_ins = PatternFill("solid", fgColor=PAGE)
thin = Side(style="thin", color=ROWLINE)
border = Border(bottom=thin)
h_border = Border(bottom=Side(style="thin", color="CBD5E1"))
PCT = "0.0%"
INT = "#,##0"
MONEY = "#,##0.00"

wb = Workbook()


def header(ws, row, labels, col=1):
    for i, lab in enumerate(labels):
        c = ws.cell(row=row, column=col + i, value=lab)
        c.font, c.fill, c.border = f_h, fill_h, h_border
        c.alignment = Alignment(horizontal="left" if i == 0 else "right",
                                vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 30


def put(ws, row, col, value, fmt=None, font=f_b):
    c = ws.cell(row=row, column=col, value=value)
    c.font = font
    c.border = border
    if fmt:
        c.number_format = fmt
    return c


def widths(ws, ws_widths):
    for i, w in enumerate(ws_widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def insight_block(ws, row, title, lines, ncols):
    ws.cell(row=row, column=1, value=title).font = Font(name=SEMI, size=12, color=INK)
    for i, line in enumerate(lines, start=1):
        ws.merge_cells(start_row=row + i, start_column=1, end_row=row + i, end_column=ncols)
        c = ws.cell(row=row + i, column=1, value="• " + line)
        c.font, c.fill = Font(name=FONT, size=10, color=SLATE7), fill_ins
        c.alignment = Alignment(wrap_text=True, vertical="center", indent=1)
        ws.row_dimensions[row + i].height = 30
    return row + len(lines) + 1


# ---- Sheet Funnel_Overview -------------------------------------------------
ws = wb.active
ws.title = "Funnel_Overview"
ws["A1"] = "Funnel Overview: View → Cart → Purchase (tháng 11/2019, mẫu 500K dòng)"
ws["A1"].font = f_title
ws["A2"] = (f"Nguồn: {SRC} sau làm sạch ({dedup_rows:,} event, {users:,} user). "
            "Số đếm là giá trị tổng hợp bằng DuckDB; các tỷ lệ là công thức Excel.")
ws["A2"].font = f_note

header(ws, 4, ["Chỉ số", "Theo lượt event", "Theo số user (unique)", "Ghi chú"])
r = 5
put(ws, r, 1, "Total Views"); put(ws, r, 2, views, INT); put(ws, r, 3, u_view, INT)
put(ws, r, 4, "Số lượt / số user có event 'view'")
r = 6
put(ws, r, 1, "Total Carts"); put(ws, r, 2, carts, INT); put(ws, r, 3, u_cart, INT)
put(ws, r, 4, "Số lượt / số user có event 'cart'")
r = 7
put(ws, r, 1, "Total Purchases"); put(ws, r, 2, purchases, INT); put(ws, r, 3, u_purchase, INT)
put(ws, r, 4, "Số lượt / số user có event 'purchase'")
rates = [
    ("View → Cart %", "=IFERROR({c}6/{c}5,0)", "Carts / Views"),
    ("Cart → Purchase %", "=IFERROR({c}7/{c}6,0)",
     "Purchases / Carts. Dữ liệu có purchase không qua cart nên tỷ lệ theo event có thể cao"),
    ("Overall Conversion Rate", "=IFERROR({c}7/{c}5,0)", "Purchases / Views"),
    ("Drop-off View → Cart", "=1-{c}8", "Tỷ lệ rơi bỏ ở bước 1"),
    ("Drop-off Cart → Purchase", "=1-{c}9", "Tỷ lệ rơi bỏ ở bước 2"),
]
for i, (lab, f, note) in enumerate(rates):
    r = 8 + i
    put(ws, r, 1, lab, font=f_bold)
    put(ws, r, 2, f.format(c="B"), PCT)
    put(ws, r, 3, f.format(c="C"), PCT)
    put(ws, r, 4, note)
r = 13
put(ws, r, 1, "Bước rơi bỏ nhiều nhất", font=f_bold)
put(ws, r, 2, '=IF(B11>=B12,"View → Cart","Cart → Purchase")', font=f_alert)
put(ws, r, 3, '=IF(C11>=C12,"View → Cart","Cart → Purchase")', font=f_alert)
put(ws, r, 4, "So sánh 2 dòng Drop-off phía trên")

header(ws, 15, ["Doanh thu", "Giá trị", "", "Ghi chú"])
put(ws, 16, 1, "Total Revenue"); put(ws, 16, 2, revenue, MONEY); put(ws, 16, 4, "Tổng price của event purchase (đơn vị theo dataset, giả định USD)")
put(ws, 17, 1, "Total Orders"); put(ws, 17, 2, orders, INT); put(ws, 17, 4, "Số user_session có purchase")
put(ws, 18, 1, "Average Order Value"); put(ws, 18, 2, "=IFERROR(B16/B17,0)", MONEY); put(ws, 18, 4, "Revenue / Orders")
put(ws, 19, 1, "Revenue per Buyer"); put(ws, 19, 2, "=IFERROR(B16/C7,0)", MONEY); put(ws, 19, 4, "Revenue / số user đã mua")

v2c, c2p, conv = carts / views, purchases / carts, purchases / views
uv2c, uc2p = u_cart / u_view, u_purchase / u_cart
ins = [
    f"Bước rơi bỏ nhiều nhất là View → Cart: chỉ {v2c:.1%} lượt xem dẫn tới thêm giỏ hàng "
    f"(rơi {1-v2c:.1%}). Theo user: {uv2c:.1%} người xem có thêm giỏ.",
    f"Cart → Purchase đạt {c2p:.1%} theo lượt và {uc2p:.1%} theo user, tức là khi khách đã thêm giỏ "
    "thì khả năng mua khá cao. Ưu tiên cải thiện trang sản phẩm (giá, ảnh, review) hơn là checkout.",
    f"Overall Conversion Rate theo lượt là {conv:.2%}; "
    f"{u_purchase/u_view:.1%} user có xem đã mua ít nhất 1 lần.",
]
end = insight_block(ws, 21, "Nhận xét (Insight)", ins, 4)

notes = [
    f"Dòng gốc: {raw_rows:,}. Bỏ {raw_rows-dedup_rows:,} dòng trùng lặp hoàn toàn → {dedup_rows:,} dòng.",
    f"category_code null: {null_cat:,} dòng → 'Unknown'. brand null: {null_brand:,} dòng → 'Unknown'.",
    "main_category = phần trước dấu '.' đầu tiên của category_code; sub_category = phần thứ hai.",
    f"{conflict_products:,} product_id có brand/category khác nhau giữa các event → lấy giá trị phổ biến nhất (ưu tiên khác 'Unknown').",
    f"{zero_price:,} event có price ≤ 0: giữ lại trong funnel, đóng góp 0 vào doanh thu.",
    "event_time ở múi giờ UTC; ngày (event_date) lấy theo UTC.",
]
insight_block(ws, end + 1, "Ghi chú làm sạch dữ liệu", notes, 4)
widths(ws, [30, 18, 22, 80])
ws.freeze_panes = "A5"


# ---- Funnel_By_Category / Funnel_By_Brand ---------------------------------
def funnel_sheet(name, label, rows, excluded, min_views, unknown_name="Unknown"):
    ws = wb.create_sheet(name)
    ws["A1"] = f"Funnel theo {label}"
    ws["A1"].font = f_title
    ws["A2"] = (f"Chỉ giữ {label} có ≥ {min_views:,} lượt view để tránh nhiễu. "
                f"Loại {excluded[0]:,} nhóm ({excluded[1]:,} lượt view). Tỷ lệ, rơi bỏ và xếp hạng là công thức Excel.")
    ws["A2"].font = f_note
    ws["A3"] = "Ngưỡng lượt view tối thiểu:"; ws["A3"].font = f_bold
    c = ws["B3"]; c.value = min_views; c.number_format = INT
    c.font = Font(name=SEMI, size=10, color=ACCENT)
    c.comment = Comment("Ngưỡng do Claude chọn (≈0,2% tổng view của mẫu). Thay đổi cần chạy lại phase1_funnel_rfm.py.", "Claude")

    # Insight (tính từ dữ liệu, loại nhóm Unknown khi xếp hạng)
    known = [x for x in rows if x[0] != unknown_name]
    rate = lambda x: (x[2] / x[1], (x[3] / x[2]) if x[2] else 0, x[3] / x[1])
    best_conv = max(known, key=lambda x: rate(x)[2])
    worst_conv = min(known, key=lambda x: rate(x)[2])
    best_v2c = max(known, key=lambda x: rate(x)[0])
    top_rev = max(known, key=lambda x: x[4])
    tot_v = sum(x[1] for x in rows); tot_c = sum(x[2] for x in rows); tot_p = sum(x[3] for x in rows)
    drop1, drop2 = 1 - tot_c / tot_v, 1 - tot_p / tot_c
    n_drop1 = sum(1 for x in rows if 1 - rate(x)[0] >= 1 - rate(x)[1])
    ins = [
        f"Bước khách rơi đi nhiều nhất là View → Cart ở {n_drop1}/{len(rows)} {label} "
        f"(rơi bỏ chung {drop1:.1%}, so với {drop2:.1%} ở Cart → Purchase).",
        f"Chuyển đổi tốt nhất: {best_conv[0]} (Overall {rate(best_conv)[2]:.2%}, View → Cart {rate(best_conv)[0]:.1%}). "
        f"Thấp nhất: {worst_conv[0]} ({rate(worst_conv)[2]:.2%}).",
        f"Tỷ lệ thêm giỏ cao nhất: {best_v2c[0]} ({rate(best_v2c)[0]:.1%}). "
        f"Doanh thu lớn nhất: {top_rev[0]} ({top_rev[4]:,.0f}).",
    ]
    end = insight_block(ws, 5, "Nhận xét (Insight, không xếp hạng nhóm 'Unknown')", ins, 12)

    h = end + 1
    header(ws, h, [label.capitalize(), "Views", "Carts", "Purchases", "Revenue",
                   "View → Cart %", "Cart → Purchase %", "Overall Conv. %",
                   "Drop View → Cart", "Drop Cart → Purchase", "Bước rơi nhiều nhất",
                   "Hạng Overall Conv."])
    first = h + 1
    last = h + len(rows)
    for i, (g, v, ca, p, rev) in enumerate(rows):
        r = first + i
        put(ws, r, 1, g, font=f_muted if g == unknown_name else f_b)
        put(ws, r, 2, v, INT); put(ws, r, 3, ca, INT); put(ws, r, 4, p, INT); put(ws, r, 5, rev, MONEY)
        put(ws, r, 6, f"=IFERROR(C{r}/B{r},0)", PCT)
        put(ws, r, 7, f"=IFERROR(D{r}/C{r},0)", PCT)
        put(ws, r, 8, f"=IFERROR(D{r}/B{r},0)", "0.00%")
        put(ws, r, 9, f"=1-F{r}", PCT)
        put(ws, r, 10, f"=1-G{r}", PCT)
        put(ws, r, 11, f'=IF(I{r}>=J{r},"View → Cart","Cart → Purchase")')
        put(ws, r, 12, f"=RANK(H{r},$H${first}:$H${last})", "0")
    r = last + 1
    put(ws, r, 1, "Tổng (các nhóm trên)", font=f_bold)
    for col in (2, 3, 4, 5):
        L = get_column_letter(col)
        put(ws, r, col, f"=SUM({L}{first}:{L}{last})", MONEY if col == 5 else INT, f_bold)
    put(ws, r, 6, f"=IFERROR(C{r}/B{r},0)", PCT, f_bold)
    put(ws, r, 7, f"=IFERROR(D{r}/C{r},0)", PCT, f_bold)
    put(ws, r, 8, f"=IFERROR(D{r}/B{r},0)", "0.00%", f_bold)
    put(ws, r, 9, f"=1-F{r}", PCT, f_bold)
    put(ws, r, 10, f"=1-G{r}", PCT, f_bold)
    widths(ws, [24, 11, 10, 11, 14, 15, 19, 17, 18, 20, 20, 15])
    ws.freeze_panes = ws.cell(row=first, column=2)
    ws.auto_filter.ref = f"A{h}:L{last}"


funnel_sheet("Funnel_By_Category", "danh mục", cat_rows, cat_excl, MIN_VIEWS_CATEGORY)
funnel_sheet("Funnel_By_Brand", "thương hiệu", brand_rows, brand_excl, MIN_VIEWS_BRAND)

# ---- RFM_Customers (chi tiết) ---------------------------------------------
wc = wb.create_sheet("RFM_Customers")
header(wc, 1, ["user_id", "Last Purchase", "Recency (ngày)", "Frequency (đơn)", "Monetary",
               "R", "F", "M", "RFM Score", "Segment"])
for i, row in enumerate(rfm_rows, start=2):
    for j, val in enumerate(row, start=1):
        c = wc.cell(row=i, column=j, value=val)
        c.font = f_b
    wc.cell(row=i, column=2).number_format = "yyyy-mm-dd"
    wc.cell(row=i, column=5).number_format = MONEY
n_last = len(rfm_rows) + 1
widths(wc, [13, 13, 14, 15, 13, 5, 5, 5, 10, 20])
wc.freeze_panes = "A2"
wc.auto_filter.ref = f"A1:J{n_last}"

# ---- RFM_Segmentation -------------------------------------------------------
ws = wb.create_sheet("RFM_Segmentation", 3)
ws["A1"] = "RFM Segmentation: khách hàng đã mua (mốc Recency 2019-12-01)"
ws["A1"].font = f_title
ws["A2"] = (f"{len(rfm_rows):,} khách đã mua. Chi tiết từng khách ở sheet RFM_Customers; "
            "bảng dưới dùng COUNTIF/SUMIF/AVERAGEIF trên sheet đó.")
ws["A2"].font = f_note

header(ws, 4, ["Segment", "Số khách", "% Khách", "Doanh thu", "% Doanh thu",
               "Doanh thu / khách", "Recency TB (ngày)", "Frequency TB", "Quy tắc (R, F)", "Gợi ý hành động"])
rng = f"RFM_Customers!$J$2:$J${n_last}"
for i, (seg, rule, act) in enumerate(SEGMENTS):
    r = 5 + i
    put(ws, r, 1, seg, font=f_bold)
    put(ws, r, 2, f'=COUNTIF({rng},A{r})', INT)
    put(ws, r, 3, f"=IFERROR(B{r}/$B$15,0)", PCT)
    put(ws, r, 4, f'=SUMIF({rng},A{r},RFM_Customers!$E$2:$E${n_last})', MONEY)
    put(ws, r, 5, f"=IFERROR(D{r}/$D$15,0)", PCT)
    put(ws, r, 6, f"=IFERROR(D{r}/B{r},0)", MONEY)
    put(ws, r, 7, f'=IFERROR(AVERAGEIF({rng},A{r},RFM_Customers!$C$2:$C${n_last}),0)', "0.0")
    put(ws, r, 8, f'=IFERROR(AVERAGEIF({rng},A{r},RFM_Customers!$D$2:$D${n_last}),0)', "0.00")
    put(ws, r, 9, rule)
    put(ws, r, 10, act)
r = 15
put(ws, r, 1, "Tổng", font=f_bold)
put(ws, r, 2, "=SUM(B5:B14)", INT, f_bold)
put(ws, r, 3, "=SUM(C5:C14)", PCT, f_bold)
put(ws, r, 4, "=SUM(D5:D14)", MONEY, f_bold)
put(ws, r, 5, "=SUM(E5:E14)", PCT, f_bold)
put(ws, r, 6, "=IFERROR(D15/B15,0)", MONEY, f_bold)
put(ws, r, 7, f"=AVERAGE(RFM_Customers!$C$2:$C${n_last})", "0.0", f_bold)
put(ws, r, 8, f"=AVERAGE(RFM_Customers!$D$2:$D${n_last})", "0.00", f_bold)

# Insight RFM (tính bằng Python)
seg_stats = {s[0]: [0, 0.0] for s in SEGMENTS}
for row in rfm_rows:
    seg_stats[row[9]][0] += 1
    seg_stats[row[9]][1] += float(row[4])
tot_c = len(rfm_rows); tot_m = sum(v[1] for v in seg_stats.values())
top_seg = max(seg_stats.items(), key=lambda kv: kv[1][1])
big_seg = max(seg_stats.items(), key=lambda kv: kv[1][0])
champ_loyal = seg_stats["Champions"][0] + seg_stats["Loyal Customers"][0]
champ_loyal_m = seg_stats["Champions"][1] + seg_stats["Loyal Customers"][1]
risk = seg_stats["At Risk"][0] + seg_stats["Cannot Lose Them"][0]
risk_m = seg_stats["At Risk"][1] + seg_stats["Cannot Lose Them"][1]
f1 = sum(1 for x in rfm_rows if x[3] == 1)
ins = [
    f"Nhóm giá trị cao (Champions + Loyal Customers): {champ_loyal:,} khách ({champ_loyal/tot_c:.1%}) "
    f"nhưng tạo {champ_loyal_m/tot_m:.1%} doanh thu.",
    f"Nhóm đông nhất: {big_seg[0]} ({big_seg[1][0]:,} khách, {big_seg[1][0]/tot_c:.1%}). "
    f"Nhóm có doanh thu lớn nhất: {top_seg[0]} ({top_seg[1][1]/tot_m:.1%} doanh thu).",
    f"Nguy cơ rời bỏ (At Risk + Cannot Lose Them): {risk:,} khách, {risk_m/tot_m:.1%} doanh thu, nên ưu tiên win-back.",
    f"{f1/tot_c:.1%} khách chỉ có 1 đơn trong tháng, nên F dùng ngưỡng cố định thay vì ngũ phân vị.",
]
end = insight_block(ws, 17, "Nhận xét (Insight)", ins, 10)

method = [
    "Recency = số ngày từ ngày mua cuối tới 2019-12-01 (mua ngày 30/11 → 1). R score: chia 5 nhóm đều theo Recency, gần nhất = 5.",
    "Frequency = số đơn hàng = số user_session khác nhau có purchase. F score cố định: 1 đơn=1, 2=2, 3=3, 4-5=4, ≥6=5.",
    "Monetary = tổng price của các event purchase. M score: chia 5 nhóm đều theo Monetary, cao nhất = 5.",
    "Segment dựa trên R và F theo bảng phân nhóm RFM phổ biến (cột 'Quy tắc'); M dùng để xếp hạng/ưu tiên trong nhóm.",
]
insight_block(ws, end + 1, "Phương pháp tính", method, 10)
widths(ws, [22, 11, 10, 14, 12, 16, 16, 13, 30, 60])
ws.freeze_panes = "A5"

for sh in wb.worksheets:
    if sh.title != "RFM_Customers":
        sh.sheet_view.showGridLines = False
    sh.sheet_properties.tabColor = "CBD5E1"
wb.calculation.fullCalcOnLoad = True
wb.save(OUT_XLSX)
print(f"[4] Excel: {OUT_XLSX} ({time.time()-t0:.0f}s)")

# ---------------------------------------------------------------------------
# 5) STAR SCHEMA CSV CHO POWER BI
# ---------------------------------------------------------------------------
os.makedirs(PBI_DIR, exist_ok=True)


def to_csv(sql, name):
    path = f"{PBI_DIR}/{name}"
    con.execute(f"COPY ({sql}) TO '{path}' (HEADER, DELIMITER ',')")
    n = con.execute(f"SELECT COUNT(*) FROM ({sql})").fetchone()[0]
    print(f"    {path}: {n:,} dòng")


# Fact: 1 dòng / event
to_csv("""
    SELECT event_id,
           STRFTIME(event_time, '%Y-%m-%d %H:%M:%S') AS event_time,
           event_date AS date_key,
           event_type, product_id, user_id, user_session, price
    FROM events ORDER BY event_id
""", "Fact_Events.csv")

# Dim_Users: 1 dòng / user (mọi user có event, khách chưa mua = 'Non-buyer')
to_csv("""
    SELECT u.user_id,
           u.first_event_date, u.last_event_date, u.total_events, u.total_sessions,
           (r.user_id IS NOT NULL) AS is_buyer,
           r.last_purchase_date, r.recency_days, r.frequency, r.monetary,
           r.r_score, r.f_score, r.m_score, r.rfm_score,
           COALESCE(r.segment, 'Non-buyer') AS rfm_segment,
           CASE COALESCE(r.segment, 'Non-buyer')
               WHEN 'Champions' THEN 1 WHEN 'Loyal Customers' THEN 2
               WHEN 'Potential Loyalists' THEN 3 WHEN 'New Customers' THEN 4
               WHEN 'Promising' THEN 5 WHEN 'Need Attention' THEN 6
               WHEN 'About to Sleep' THEN 7 WHEN 'At Risk' THEN 8
               WHEN 'Cannot Lose Them' THEN 9 WHEN 'Hibernating' THEN 10
               ELSE 11 END AS segment_sort
    FROM (
        SELECT user_id, MIN(event_date) AS first_event_date, MAX(event_date) AS last_event_date,
               COUNT(*) AS total_events, COUNT(DISTINCT user_session) AS total_sessions
        FROM events GROUP BY user_id
    ) u LEFT JOIN rfm r USING (user_id)
    ORDER BY u.user_id
""", "Dim_Users.csv")

# Dim_Products: 1 dòng / product_id
to_csv("""
    SELECT product_id, category_id, category_code, main_category, sub_category, brand
    FROM dim_products ORDER BY product_id
""", "Dim_Products.csv")

# Dim_Date: cả năm 2019 liên tục (1/1 - 31/12), không trống ngày
to_csv("""
    SELECT d::DATE AS date,
           YEAR(d) AS year,
           'Q' || QUARTER(d) AS quarter,
           YEAR(d) || '-Q' || QUARTER(d) AS year_quarter,
           MONTH(d) AS month_number,
           STRFTIME(d, '%b') AS month,
           STRFTIME(d, '%Y-%m') AS year_month,
           YEAR(d) * 100 + MONTH(d) AS year_month_number,
           ISODOW(d) AS weekday_number,
           STRFTIME(d, '%a') AS weekday,
           ISODOW(d) > 5 AS is_weekend,
           WEEKOFYEAR(d) AS iso_week
    FROM RANGE(DATE '2019-01-01', DATE '2020-01-01', INTERVAL 1 DAY) t(d)
""", "Dim_Date.csv")

print(f"Xong ({time.time()-t0:.0f}s)")
