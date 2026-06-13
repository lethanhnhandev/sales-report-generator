import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, Reference

df = pd.read_csv("sales_data.csv")
df["total"] = df["quantity"] * df["unit_price"]

wb = Workbook()
ws = wb.active
ws.title = "Sales Data"

# Định nghĩa style dùng chung
header_font = Font(bold=True, color="FFFFFF")
header_fill = PatternFill("solid", start_color="4472C4")
thin_border = Border(left=Side(style="thin"), right=Side(style="thin"),
                      top=Side(style="thin"), bottom=Side(style="thin"))
center = Alignment(horizontal="center")


# Ghi header (dòng 1)
headers = ["Date", "Product","Category", "Quantity", "Unit Price", "Total"]
for col, h in enumerate(headers, start=1):
    c = ws.cell(row=1, column=col, value=h)
    c.font = header_font
    c.fill = header_fill
    c.alignment = center
    c.border = thin_border

# Ghi dữ liệu (dòng 2 trở xuống)
for i, row in df.iterrows():
    r = i + 2  # dòng Excel = index pandas (bắt đầu 0) + 2
    values = [row["date"], row["product"], row["category"],
              row["quantity"], row["unit_price"],
              row["quantity"] * row["unit_price"]]
    for col, val in enumerate(values, start=1):
        c = ws.cell(row=r, column=col, value=val)
        c.border = thin_border
        if col >= 4:  # Quantity, Unit Price, Total -> căn giữa
            c.alignment = center

# Dòng Grand Total
last_row = len(df) + 1          # dòng dữ liệu cuối cùng trong Excel
total_row = last_row + 1        # dòng tổng, ngay dưới

c = ws.cell(row=total_row, column=5, value="Grand Total:")
c.font = Font(bold=True)
c.alignment = Alignment(horizontal="right")

c = ws.cell(row=total_row, column=6, value=f"=SUM(F2:F{last_row})")
c.font = Font(bold=True)
c.alignment = center

# Chỉnh độ rộng cột cho dễ nhìn
widths = {"A": 12, "B": 18, "C": 14, "D": 10, "E": 12, "F": 12}
for col, w in widths.items():
    ws.column_dimensions[col].width = w

# ── Tổng hợp doanh thu theo Category ──────────────────────
df["total"] = df["quantity"] * df["unit_price"]
summary = df.groupby("category")["total"].sum().reset_index()
summary = df.groupby("category")["total"].sum().reset_index()
from openpyxl.chart import BarChart, Reference

# ── Tổng hợp doanh thu theo Category ──────────────────────
df["total"] = df["quantity"] * df["unit_price"]
summary = df.groupby("category")["total"].sum().reset_index()

# Tạo sheet mới
ws2 = wb.create_sheet("Summary")

# Ghi header
ws2.cell(row=1, column=1, value="Category")
ws2.cell(row=1, column=2, value="Total Revenue")
for col in (1, 2):
    c = ws2.cell(row=1, column=col)
    c.font = header_font
    c.fill = header_fill
    c.alignment = center

# Ghi dữ liệu tổng hợp
for i, row in summary.iterrows():
    r = i + 2
    ws2.cell(row=r, column=1, value=row["category"])
    ws2.cell(row=r, column=2, value=row["total"])

ws2.column_dimensions["A"].width = 16
ws2.column_dimensions["B"].width = 16

# ── Vẽ biểu đồ cột ─────────────────────────────────────────
chart = BarChart()
chart.title = "Revenue by Category"
chart.y_axis.title = "Revenue ($)"
chart.x_axis.title = "Category"

last_summary_row = len(summary) + 1  # =3 (2 category)

data = Reference(ws2, min_col=2, min_row=1, max_row=last_summary_row)
categories = Reference(ws2, min_col=1, min_row=2, max_row=last_summary_row)

chart.add_data(data, titles_from_data=True)
chart.set_categories(categories)

ws2.add_chart(chart, "D2")  # đặt chart bắt đầu từ ô D2
wb.save("sales_report.xlsx")
print("Done!")