"""
Bước 2: nâng cấp Bao_Cao_Funnel_RFM.xlsx thành Excel Dashboard theo
executive_design_standard.md (Executive BI: nền slate, 1 màu nhấn #1D4ED8,
viền 1px, 1 font Segoe UI, biểu đồ xám và chỉ tô nhấn điểm chính, không emoji).

Thứ tự chạy:
  1) phase1_funnel_rfm.py   -> tạo lại Bao_Cao_Funnel_RFM.xlsx + powerbi_data/*.csv
  2) build_dashboard.py      -> thêm sheet Dashboard, Chart_Data, Data_For_Pivot
  3) add_pivot.ps1           -> hoàn thiện biểu đồ + chèn PivotTable/PivotChart/Slicer (Excel COM)

openpyxl làm mất PivotTable/Slicer khi lưu, nên script này từ chối chạy trên file
đã có sheet Pivot_Analysis. Khi đó chạy lại bước 1 trước.
"""
import os
import sys

import duckdb
from openpyxl import load_workbook
from openpyxl.chart import BarChart, DoughnutChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.series import DataPoint
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

XLSX = os.environ.get("REPORT_XLSX", "Bao_Cao_Funnel_RFM.xlsx")
PBI = "powerbi_data"
MIN_VIEWS = 1000

wb = load_workbook(XLSX)
if "Pivot_Analysis" in wb.sheetnames:
    sys.exit("File đã có PivotTable. Chạy lại phase1_funnel_rfm.py trước, rồi chạy script này.")
for name in ("Dashboard", "Chart_Data", "Data_For_Pivot"):
    if name in wb.sheetnames:
        del wb[name]

# ---- Design tokens (executive_design_standard.md / custom_theme.json) -------
FONT, SEMI = "Segoe UI", "Segoe UI Semibold"
INK, SLATE7, SLATE6, SLATE5, SLATE4, SLATE3 = "0F172A", "334155", "475569", "64748B", "94A3B8", "CBD5E1"
LINE, PAGE, WHITE = "E2E8F0", "F3F5F9", "FFFFFF"
ACCENT, ACCENT_MID, ACCENT_LIGHT = "1D4ED8", "3B82F6", "93C5FD"
PCT, INT, MONEY = "0.0%", "#,##0", "#,##0"

con = duckdb.connect()
con.execute(f"""
    CREATE VIEW ev AS
    SELECT f.date_key, f.event_type, f.price, f.user_id,
           p.main_category, p.brand, u.rfm_segment
    FROM '{PBI}/Fact_Events.csv' f
    JOIN '{PBI}/Dim_Products.csv' p USING (product_id)
    JOIN '{PBI}/Dim_Users.csv' u USING (user_id)
""")


def top10(col):
    return con.execute(f"""
        SELECT {col},
               COUNT(*) FILTER (WHERE event_type = 'view') AS v,
               COUNT(*) FILTER (WHERE event_type = 'purchase') AS p
        FROM ev WHERE {col} <> 'Unknown'
        GROUP BY 1 HAVING v >= {MIN_VIEWS}
        ORDER BY p / v DESC LIMIT 10
    """).fetchall()


top_cat, top_brand = top10("main_category"), top10("brand")

# ---------------------------------------------------------------------------
# Chart_Data: dữ liệu nguồn cho biểu đồ (link công thức tới các sheet báo cáo)
# ---------------------------------------------------------------------------
cd = wb.create_sheet("Chart_Data")
cd.sheet_view.showGridLines = False
f_semi = Font(name=SEMI, size=10, color=SLATE6)
f_norm = Font(name=FONT, size=10, color=INK)
f_note = Font(name=FONT, size=10, color=SLATE6)
h_line = Border(bottom=Side(style="thin", color=SLATE3))


def cd_put(r, c, v, fmt=None, font=f_norm, head=False):
    cell = cd.cell(row=r, column=c, value=v)
    cell.font = f_semi if head else font
    if head:
        cell.border = h_line
    if fmt:
        cell.number_format = fmt
    return cell


cd_put(1, 1, "Dữ liệu nguồn cho biểu đồ ở sheet Dashboard. Không sửa tay.", font=f_note)
cd_put(3, 1, "Bước", head=True); cd_put(3, 2, "Số lượt", head=True)
for i, (lab, ref) in enumerate([("View", "B5"), ("Cart", "B6"), ("Purchase", "B7")]):
    cd_put(4 + i, 1, lab); cd_put(4 + i, 2, f"=Funnel_Overview!{ref}", INT)

for col0, title, rows in ((4, "Danh mục", top_cat), (8, "Thương hiệu", top_brand)):
    cd_put(3, col0, title, head=True); cd_put(3, col0 + 1, "Views", head=True)
    cd_put(3, col0 + 2, "Overall Conv. %", head=True)
    # Excel bar ngang vẽ từ dưới lên -> ghi đảo ngược để hạng 1 nằm trên cùng
    for i, (g, v, p) in enumerate(reversed(rows)):
        r = 4 + i
        cd_put(r, col0, g); cd_put(r, col0 + 1, v, INT)
        L = get_column_letter(col0 + 1)
        cd_put(r, col0 + 2, f"=IFERROR({p}/{L}{r},0)", "0.00%")
cd_put(15, 4, f"Top 10 theo Overall Conversion (Purchases/Views), chỉ nhóm ≥ {MIN_VIEWS:,} view, bỏ 'Unknown'.",
       font=f_note)

for j, h in enumerate(["Segment", "% Khách", "% Doanh thu", "Doanh thu / khách"]):
    cd_put(3, 12 + j, h, head=True)
for i in range(10):
    r, src = 4 + i, 5 + i
    cd_put(r, 12, f"=RFM_Segmentation!A{src}")
    cd_put(r, 13, f"=RFM_Segmentation!C{src}", PCT)
    cd_put(r, 14, f"=RFM_Segmentation!E{src}", PCT)
    cd_put(r, 15, f"=RFM_Segmentation!F{src}", MONEY)

cd_put(3, 17, "Nhóm", head=True); cd_put(3, 18, "% Khách", head=True); cd_put(3, 19, "% Doanh thu", head=True)
cd_put(4, 17, "Champions + Loyal")
cd_put(4, 18, "=RFM_Segmentation!C5+RFM_Segmentation!C6", PCT)
cd_put(4, 19, "=RFM_Segmentation!E5+RFM_Segmentation!E6", PCT)
cd_put(5, 17, "Các nhóm còn lại")
cd_put(5, 18, "=1-R4", PCT)
cd_put(5, 19, "=1-S4", PCT)
for c, w in zip("ABCDEFGHIJKLMNOPQRS", [12, 12, 2, 16, 10, 14, 2, 16, 10, 14, 2, 20, 10, 12, 16, 2, 20, 10, 12]):
    cd.column_dimensions[c].width = w

# ---------------------------------------------------------------------------
# Data_For_Pivot: bảng tổng hợp sạch, grain = ngày x danh mục x thương hiệu x nhóm RFM
# ---------------------------------------------------------------------------
dp = wb.create_sheet("Data_For_Pivot")
rows = con.execute("""
    SELECT date_key, main_category, brand, rfm_segment,
           COUNT(*) FILTER (WHERE event_type = 'view')     AS views,
           COUNT(*) FILTER (WHERE event_type = 'cart')     AS carts,
           COUNT(*) FILTER (WHERE event_type = 'purchase') AS purchases,
           ROUND(COALESCE(SUM(price) FILTER (WHERE event_type = 'purchase'), 0), 2) AS revenue
    FROM ev GROUP BY ALL ORDER BY ALL
""").fetchall()
dp.append(["date", "main_category", "brand", "rfm_segment", "views", "carts", "purchases", "revenue"])
for r in rows:
    dp.append(list(r))
last = len(rows) + 1
for r in dp.iter_rows(min_row=2, max_row=last, min_col=1, max_col=1):
    r[0].number_format = "yyyy-mm-dd"
tbl = Table(displayName="tblPivotData", ref=f"A1:H{last}")
tbl.tableStyleInfo = TableStyleInfo(name="TableStyleLight1", showRowStripes=False)
dp.add_table(tbl)
for c, w in zip("ABCDEFGH", [12, 16, 18, 20, 9, 9, 11, 12]):
    dp.column_dimensions[c].width = w
dp.freeze_panes = "A2"
print(f"Data_For_Pivot: {len(rows):,} dòng")

# ---------------------------------------------------------------------------
# Dashboard
# ---------------------------------------------------------------------------
ws = wb.create_sheet("Dashboard", 0)
ws.sheet_view.showGridLines = False
ws.sheet_view.zoomScale = 85
ws.sheet_properties.tabColor = ACCENT

LAST_COL, LAST_ROW = 16, 59      # vùng canvas A1:P64; P = lề phải
fill_page = PatternFill("solid", fgColor=PAGE)
fill_white = PatternFill("solid", fgColor=WHITE)
fill_band = PatternFill("solid", fgColor=INK)
s_line = Side(style="thin", color=LINE)
s_accent = Side(style="thick", color=ACCENT)

# Lưới: 5 khối x (2 cột nội dung + 1 cột khe). A và P là lề ngoài.
ws.column_dimensions["A"].width = 3
for k in range(5):
    for c in (2 + 3 * k, 3 + 3 * k):
        ws.column_dimensions[get_column_letter(c)].width = 15
    ws.column_dimensions[get_column_letter(4 + 3 * k)].width = 2.5
for r in range(1, LAST_ROW + 1):
    for c in range(1, LAST_COL + 1):
        ws.cell(row=r, column=c).fill = fill_page


def box(r0, c0, r1, c1, accent_left=False):
    """Card trắng, viền 1px #E2E8F0; tuỳ chọn accent bar bên trái."""
    for r in range(r0, r1 + 1):
        for c in range(c0, c1 + 1):
            cell = ws.cell(row=r, column=c)
            cell.fill = fill_white
            left = (s_accent if accent_left else s_line) if c == c0 else None
            cell.border = Border(left=left,
                                 right=s_line if c == c1 else None,
                                 top=s_line if r == r0 else None,
                                 bottom=s_line if r == r1 else None)


# Header band (chữ ký thiết kế): navy #0F172A, chữ trắng Semibold, không emoji
for r in (1, 2):
    for c in range(1, LAST_COL + 1):
        ws.cell(row=r, column=c).fill = fill_band
ws.row_dimensions[1].height = 34
ws.row_dimensions[2].height = 20
t = ws["B1"]
t.value = "Funnel & RFM Performance · eCommerce, tháng 11/2019"
t.font = Font(name=SEMI, size=16, color=WHITE)
t.alignment = Alignment(vertical="bottom")
s = ws["B2"]
s.value = ("Mẫu 500K event theo user · Nguồn: 2019-Nov_sample_500k_by_user.parquet · "
           "Chi tiết ở các sheet Funnel_*, RFM_* · Lọc động ở sheet Pivot_Analysis")
s.font = Font(name=FONT, size=10, color=SLATE3)
s.alignment = Alignment(vertical="top")
ws.row_dimensions[3].height = 10

# KPI cards: 5 thẻ, mỗi thẻ 2 cột (B-C, E-F, H-I, K-L, N-O), khe là cột D, G, J, M.
cards = [
    ("TỔNG VIEW", "=Funnel_Overview!B5", '#,##0.0,"K"',
     '=TEXT(Funnel_Overview!C5,"#,##0")&" người xem"'),
    ("TỔNG CART", "=Funnel_Overview!B6", '#,##0.0,"K"',
     '="View → Cart "&TEXT(Funnel_Overview!B8,"0.0%")'),
    ("TỔNG PURCHASE", "=Funnel_Overview!B7", '#,##0.0,"K"',
     '="Cart → Purchase "&TEXT(Funnel_Overview!B9,"0.0%")'),
    ("OVERALL CONVERSION", "=Funnel_Overview!B10", "0.00%",
     '="Rơi bỏ View → Cart "&TEXT(Funnel_Overview!B11,"0.0%")'),
    ("DOANH THU", "=Funnel_Overview!B16", '#,##0.00,,"M"',
     '="AOV "&TEXT(Funnel_Overview!B18,"#,##0")&" · "&TEXT(Funnel_Overview!B17,"#,##0")&" đơn"'),
]
KPI_R0, KPI_R1 = 4, 7
for k, (label, val, fmt, sub) in enumerate(cards):
    c0 = 2 + k * 3
    c1 = c0 + 1
    box(KPI_R0, c0, KPI_R1, c1, accent_left=True)
    L0, L1 = get_column_letter(c0), get_column_letter(c1)
    ws.merge_cells(f"{L0}{KPI_R0}:{L1}{KPI_R0}")
    ws.merge_cells(f"{L0}{KPI_R0 + 1}:{L1}{KPI_R0 + 2}")
    ws.merge_cells(f"{L0}{KPI_R1}:{L1}{KPI_R1}")
    h = ws[f"{L0}{KPI_R0}"]; h.value = label
    h.font = Font(name=SEMI, size=9, color=SLATE6)
    h.alignment = Alignment(horizontal="left", vertical="bottom", indent=1)
    v = ws[f"{L0}{KPI_R0 + 1}"]; v.value = val; v.number_format = fmt
    v.font = Font(name=SEMI, size=24, color=INK)
    v.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    sb = ws[f"{L0}{KPI_R1}"]; sb.value = sub
    sb.font = Font(name=FONT, size=10, color=SLATE6)
    sb.alignment = Alignment(horizontal="left", vertical="top", indent=1)
ws.row_dimensions[KPI_R0].height = 22
ws.row_dimensions[KPI_R0 + 1].height = 20
ws.row_dimensions[KPI_R0 + 2].height = 20
ws.row_dimensions[KPI_R1].height = 22
ws.row_dimensions[8].height = 12


def section(row, text, sub=None):
    c = ws.cell(row=row, column=2, value=text)
    c.font = Font(name=SEMI, size=12, color=INK)
    c.alignment = Alignment(vertical="bottom")
    ws.row_dimensions[row].height = 24
    if sub:
        d = ws.cell(row=row, column=8, value=sub)
        d.font = Font(name=FONT, size=10, color=SLATE6)
        d.alignment = Alignment(vertical="bottom")


def labels(series, fmt):
    dl = DataLabelList()
    dl.showVal = True
    dl.showSerName = dl.showCatName = dl.showLegendKey = dl.showPercent = False
    dl.numFmt = fmt
    series.dLbls = dl


def solid(hex_):
    return GraphicalProperties(solidFill=hex_)


def base_bar(title, w, h):
    ch = BarChart(); ch.type = "bar"; ch.style = 1
    ch.title = title; ch.title.overlay = False
    ch.width, ch.height = w, h
    ch.legend = None
    ch.roundedCorners = False
    ch.gapWidth = 45
    ch.y_axis.majorGridlines = None
    ch.y_axis.delete = True          # data label thay cho trục giá trị
    ch.x_axis.delete = False
    return ch


section(9, "Funnel Analysis", "Khách rơi bỏ chủ yếu trước khi thêm giỏ hàng")

# Phễu: thang một sắc độ (đậm -> nhạt)
funnel = base_bar("Rơi bỏ 95% ở bước View → Cart", 9.8, 8.2)
funnel.add_data(Reference(cd, min_col=2, min_row=3, max_row=6), titles_from_data=True)
funnel.set_categories(Reference(cd, min_col=1, min_row=4, max_row=6))
funnel.x_axis.scaling.orientation = "maxMin"
s0 = funnel.series[0]
s0.graphicalProperties = solid(ACCENT)
for idx, col in ((1, ACCENT_MID), (2, ACCENT_LIGHT)):
    pt = DataPoint(idx=idx); pt.graphicalProperties = solid(col); s0.dPt.append(pt)
labels(s0, "#,##0")
max_views = con.execute("SELECT COUNT(*) FROM ev WHERE event_type = 'view'").fetchone()[0]
funnel.y_axis.scaling.max = max_views * 1.25   # chừa chỗ cho data label
ws.add_chart(funnel, "B11")


def top_chart(col0, title, anchor):
    ch = base_bar(title, 9.8, 8.2)
    ch.add_data(Reference(cd, min_col=col0 + 2, min_row=3, max_row=13), titles_from_data=True)
    ch.set_categories(Reference(cd, min_col=col0, min_row=4, max_row=13))
    s = ch.series[0]
    s.graphicalProperties = solid(SLATE3)
    pt = DataPoint(idx=9); pt.graphicalProperties = solid(ACCENT); s.dPt.append(pt)   # hạng 1
    labels(s, "0.00%")
    ws.add_chart(ch, anchor)


tc, tb = top_cat[0], top_brand[0]
top_chart(4, f"{tc[0].capitalize()} dẫn đầu top 10 danh mục ({tc[2]/tc[1]:.2%})", "G11")
top_chart(8, f"{tb[0].capitalize()} dẫn đầu top 10 thương hiệu ({tb[2]/tb[1]:.2%})", "L11")

section(28, "RFM Segmentation", "Champions + Loyal: ít khách, tỷ trọng doanh thu lớn")

# Cột nhóm: % khách (slate nhạt) vs % doanh thu (slate đậm), nhấn Champions + Loyal
rfm = BarChart(); rfm.type = "col"; rfm.style = 1; rfm.grouping = "clustered"
rfm.add_data(Reference(cd, min_col=13, max_col=14, min_row=3, max_row=13), titles_from_data=True)
rfm.set_categories(Reference(cd, min_col=12, min_row=4, max_row=13))
rfm.series[0].graphicalProperties = solid(SLATE3)
rfm.series[1].graphicalProperties = solid(SLATE5)
for idx in (0, 1):
    pt = DataPoint(idx=idx); pt.graphicalProperties = solid(ACCENT); rfm.series[1].dPt.append(pt)
labels(rfm.series[1], "0%")
rfm.y_axis.number_format = "0%"
rfm.y_axis.majorGridlines = None
rfm.y_axis.delete = True
rfm.x_axis.delete = False
rfm.gapWidth = 70
rfm.overlap = -10
rfm.title = "Champions + Loyal tạo phần doanh thu vượt xa tỷ trọng khách"
rfm.title.overlay = False
rfm.width, rfm.height = 19.6, 9.6
rfm.roundedCorners = False
rfm.legend.position = "t"
rfm.legend.overlay = False
ws.add_chart(rfm, "B30")

dn = DoughnutChart(holeSize=62)
dn.add_data(Reference(cd, min_col=18, max_col=19, min_row=3, max_row=5), titles_from_data=True)
dn.set_categories(Reference(cd, min_col=17, min_row=4, max_row=5))
for s in dn.series:
    p0 = DataPoint(idx=0); p0.graphicalProperties = solid(ACCENT)
    p1 = DataPoint(idx=1); p1.graphicalProperties = solid(LINE)
    s.dPt = [p0, p1]
    labels(s, "0.0%")
dn.title = "6,6% khách tạo 31,2% doanh thu"
dn.title.overlay = False
dn.width, dn.height = 9.8, 9.6
dn.roundedCorners = False
dn.legend.position = "b"
dn.legend.overlay = False
ws.add_chart(dn, "L30")

# Insight card
section(50, "Insight chính")
ins_refs = ["Funnel_Overview!A22", "Funnel_Overview!A23", "Funnel_By_Category!A7",
            "Funnel_By_Brand!A7", "RFM_Segmentation!A18", "RFM_Segmentation!A20"]
box(51, 2, 51 + len(ins_refs) + 1, LAST_COL - 1)
for i, ref in enumerate(ins_refs):
    r = 52 + i
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=LAST_COL - 1)
    cell = ws.cell(row=r, column=2, value=f"={ref}")
    cell.font = Font(name=FONT, size=10, color=SLATE7)
    cell.alignment = Alignment(wrap_text=True, vertical="center", indent=1)
    cell.fill = fill_white
    cell.border = Border(left=s_line, right=s_line)
    ws.row_dimensions[r].height = 26

ws.print_area = f"A1:{get_column_letter(LAST_COL)}{LAST_ROW}"
ws.page_setup.orientation = "landscape"
ws.page_setup.fitToWidth = 1
ws.sheet_properties.pageSetUpPr.fitToPage = True
wb.active = 0
for sh in wb.worksheets:
    sh.sheet_view.tabSelected = sh.title == "Dashboard"

wb.calculation.fullCalcOnLoad = True
wb.save(XLSX)
print("Đã lưu", XLSX, wb.sheetnames)
