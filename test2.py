# test_create_heavy_file.py
import openpyxl
from openpyxl. styles import PatternFill
from openpyxl.formatting.rule import CellIsRule
import os

wb = openpyxl. Workbook()
ws = wb.active
ws.title = "Heavy Sheet"

print("🔨 Đang tạo file test nặng...")

# 1. Thêm 1000 công thức VOLATILE
print("📝 Thêm 1000 công thức động...")
for i in range(1, 1001):
    ws[f'A{i}'] = '=NOW()'
    ws[f'B{i}'] = '=RAND()'

# 2. Thêm 500 công thức phức tạp
print("🔢 Thêm 500 công thức phức tạp...")
for i in range(1, 501):
    ws[f'C{i}'] = f'=IF(AND(A{i}>0,B{i}<1),SUM(A1: A{i}),AVERAGE(B1:B{i}))'

# 3. Thêm 100 Conditional Formatting rules (FIX:  Bỏ dấu cách)
print("🎨 Thêm 100 quy tắc Conditional Formatting...")
for i in range(100):
    red_fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
    range_str = f'D{i*10+1}:D{i*10+10}'
    ws.conditional_formatting. add(
        range_str,
        CellIsRule(operator='greaterThan', formula=['50'], fill=red_fill)
    )

# 4. Format 10000 hàng trống
print("📏 Format 10000 hàng trống...")
yellow_fill = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')
for i in range(2000, 12000):
    ws[f'E{i}']. fill = yellow_fill

# 5. Thêm Named Ranges
print("📛 Thêm 20 Named Ranges...")
for i in range(20):
    wb.defined_names.add(openpyxl.workbook.defined_name.DefinedName(f'MyRange{i}', attr_text=f"'Heavy Sheet'!$A${i+1}:$C${i+1}"))

# Lưu file
print("💾 Đang lưu file...")
wb.save('test_heavy.xlsx')

file_size = os.path.getsize('test_heavy.xlsx') / 1024 / 1024
print(f"\n✅ Đã tạo file test:  test_heavy.xlsx ({file_size:.2f} MB)")
print("\n📊 Nội dung:")
print("  ✅ 1000 công thức động (NOW, RAND)")
print("  ✅ 500 công thức phức tạp (IF, AND, SUM, AVERAGE)")
print("  ✅ 100 Conditional Formatting rules")
print("  ✅ 10000 hàng có format nhưng trống")
print("  ✅ 20 Named Ranges")
print("\n🎯 Dùng file này để test công cụ tối ưu!")