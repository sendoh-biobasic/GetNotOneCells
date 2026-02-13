import openpyxl
from openpyxl.styles import PatternFill

# ===== 配置部分 =====
file_path = r"C:\Users\User\Desktop\Try\marked_RAW MATERIAL unit and SAP check_modified.xlsx"  # 修改为你的文件路径
sheet_name = None  # 指定sheet名，例如 "Sheet1"，留空则使用第一个
save_path = file_path.replace(".xlsx", "_orange.xlsx")  # 输出文件名

# ===== 打开工作簿 =====
wb = openpyxl.load_workbook(file_path)
ws = wb[sheet_name] if sheet_name else wb.active

# ===== 设置橙色填充样式 =====
orange_fill = PatternFill(start_color="FFA500", end_color="FFA500", fill_type="solid")

# ===== 遍历 E 列 (第5列) =====
for row in range(2, ws.max_row + 1):  # 从第2行开始（跳过表头）
    cell = ws.cell(row=row, column=5)
    value = str(cell.value).strip() if cell.value is not None else ""

    # 判断是否不等于 "1"
    if value != "1":
        cell.fill = orange_fill

# ===== 保存新文件 =====
wb.save(save_path)
print(f"✅ 扫描完成！不是1的单元格已标记为橙色，结果保存在：{save_path}")
