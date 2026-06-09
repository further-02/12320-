import openpyxl

src_path = "data/老年人数据(1)_分类.xlsx"
r3_path = "data/老年人数据_R3.xlsx"
r6_path = "data/老年人数据_R6.xlsx"

wb = openpyxl.load_workbook(src_path, read_only=True)
ws = wb.active

headers = [cell.value for cell in next(ws.iter_rows(min_row=1, max_row=1))]

wb_r3 = openpyxl.Workbook()
ws_r3 = wb_r3.active
ws_r3.append(headers)

wb_r6 = openpyxl.Workbook()
ws_r6 = wb_r6.active
ws_r6.append(headers)

count_r3 = 0
count_r6 = 0

for row in ws.iter_rows(min_row=2, values_only=True):
    r_label = row[-1]  # R标签 is the last column
    if r_label and "R3" in str(r_label):
        ws_r3.append(list(row))
        count_r3 += 1
    if r_label and "R6" in str(r_label):
        ws_r6.append(list(row))
        count_r6 += 1

wb.close()
wb_r3.save(r3_path)
wb_r6.save(r6_path)

print(f"R3: {count_r3} 行 -> {r3_path}")
print(f"R6: {count_r6} 行 -> {r6_path}")
