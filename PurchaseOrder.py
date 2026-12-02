import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox
from tkinter.scrolledtext import ScrolledText
import os
from datetime import datetime
import win32com.client as win32
import re

# =========================
# UI Initialization
# =========================
root = tk.Tk()
root.title("SAP Multi-Location Inventory Aggregator V12.0")
root.geometry("1100x900")

# Variables
location1_path = tk.StringVar()
location2_path = tk.StringVar()
location3_path = tk.StringVar()
location4_path = tk.StringVar()
raw_path = tk.StringVar()


def browse_file(var, title):
    p = filedialog.askopenfilename(
        title=title,
        filetypes=[("Excel", "*.xlsx *.xls *.xlsm")]
    )
    if p:
        var.set(p)


# UI Layout
frame_top = tk.LabelFrame(root, text="File Selection", padx=10, pady=10)
frame_top.pack(fill="x", padx=15, pady=10)

tk.Label(frame_top, text="Location 1 (Required)", fg="red").grid(row=0, column=0, sticky="w")
tk.Entry(frame_top, textvariable=location1_path, width=80).grid(row=0, column=1, padx=5)
tk.Button(frame_top, text="Browse", command=lambda: browse_file(location1_path, "Select Location 1 Inventory")).grid(
    row=0, column=2)

tk.Label(frame_top, text="Location 2 (Optional)").grid(row=1, column=0, sticky="w")
tk.Entry(frame_top, textvariable=location2_path, width=80).grid(row=1, column=1, padx=5)
tk.Button(frame_top, text="Browse", command=lambda: browse_file(location2_path, "Select Location 2 Inventory")).grid(
    row=1, column=2)

tk.Label(frame_top, text="Location 3 (Optional)").grid(row=2, column=0, sticky="w")
tk.Entry(frame_top, textvariable=location3_path, width=80).grid(row=2, column=1, padx=5)
tk.Button(frame_top, text="Browse", command=lambda: browse_file(location3_path, "Select Location 3 Inventory")).grid(
    row=2, column=2)

tk.Label(frame_top, text="Location 4 (Optional)").grid(row=3, column=0, sticky="w")
tk.Entry(frame_top, textvariable=location4_path, width=80).grid(row=3, column=1, padx=5)
tk.Button(frame_top, text="Browse", command=lambda: browse_file(location4_path, "Select Location 4 Inventory")).grid(
    row=3, column=2)

tk.Frame(frame_top, height=2, bg="gray").grid(row=4, column=0, columnspan=3, sticky="ew", pady=10)

tk.Label(frame_top, text="Raw Material Template", fg="blue").grid(row=5, column=0, sticky="w")
tk.Entry(frame_top, textvariable=raw_path, width=80).grid(row=5, column=1, padx=5)
tk.Button(frame_top, text="Browse", command=lambda: browse_file(raw_path, "Select Raw Material Template")).grid(row=5,
                                                                                                                column=2)

log = ScrolledText(root, font=("Consolas", 10), height=20, bg="#ffffff", fg="#000000")
log.pack(fill="both", expand=True, padx=15, pady=5)


def log_msg(msg, level="INFO"):
    prefix = {"INFO": "    ", "SUCCESS": "[OK]", "ERROR": "[ER]", "WARN": "[!!]"}.get(level, "    ")
    log.insert("end", f"{prefix} {msg}\n")
    log.see("end")
    root.update_idletasks()


# =========================
# Special Item Conversion Configuration
# =========================
# 在这里添加需要特殊转换的物料代码及其转换规则
SPECIAL_ITEM_CONVERSIONS = {
    # 格式: '物料代码前缀': {'from_unit': '原单位', 'to_unit': '目标单位', 'factor': 转换系数}
    'Z007614': {'from_unit': 'PK', 'to_unit': 'G', 'factor': 100},  # 1 PK = 100 G

    # 可以继续添加其他特殊物料:
    # 'Z007615': {'from_unit': 'BOX', 'to_unit': 'EA', 'factor': 50},  # 1 BOX = 50 EA
    # 'A123456': {'from_unit': 'DRUM', 'to_unit': 'L', 'factor': 200},  # 1 DRUM = 200 L
}


def apply_special_conversion(code, qty, unit):
    """
    检查物料代码是否需要特殊转换，如果需要则进行转换

    参数:
        code: 物料代码 (如 Z007614-0001)
        qty: 数量
        unit: 单位

    返回:
        (转换后的数量, 转换后的单位)
    """
    # 提取前7位物料代码前缀
    if not code or len(str(code)) < 7:
        return qty, unit

    prefix = str(code)[:7].upper()

    # 检查是否在特殊转换列表中
    if prefix in SPECIAL_ITEM_CONVERSIONS:
        conversion = SPECIAL_ITEM_CONVERSIONS[prefix]
        from_unit = normalize_unit(conversion['from_unit'])
        current_unit = normalize_unit(unit)

        # 如果当前单位匹配需要转换的单位
        if current_unit == from_unit:
            new_qty = qty * conversion['factor']
            new_unit = conversion['to_unit']
            log_msg(f"  [SPECIAL] {prefix}: {qty} {unit} → {new_qty} {new_unit}", "INFO")
            return new_qty, new_unit

    # 不需要转换，返回原值
    return qty, unit


# =========================
# Item-Specific Unit Equivalence (仅特定物料的单位等价组)
# =========================
# 在这里添加需要按固定比率(通常1:1:1)互相换算的特定物料代码前缀
# 格式: '物料代码前缀': {单位1, 单位2, 单位3, ...}  # 这些单位之间按 1:1 处理
# 注意: 每个物料代码是独立判断的，不同行的物料互不影响
ITEM_UNIT_EQUIVALENCE = {
    # 第一组 (Step 4 某一行的 B/C/D 列): F990004, F605113, 1002301
    'F990004': {'EA', 'PK', 'PCS'},
    'F605113': {'EA', 'PK', 'PCS'},
    '1002301': {'EA', 'PK', 'PCS'},

    # 第二组 (Step 4 另一行的 B/C/D 列): 1001678, F605115, 1002300
    '1001678': {'EA', 'PK', 'PCS'},
    'F605115': {'EA', 'PK', 'PCS'},
    '1002300': {'EA', 'PK', 'PCS'},

    # 可以继续添加其他特定物料的单位等价组:
    # '物料前缀': {'单位A', '单位B'},
}

# =========================
# Item-Specific Step 4 Conversion (仅在 Step 4 计算 I列 时使用)
# =========================
# 用于 Step 1 单位(如 PK)与 Step 4 H列单位之间有专属换算率的物料
# 只影响 Step 4 的 I列，不会改动 Step 1 的数据 (所以不影响 Step 2/3 自带的公式)
# 格式: '物料代码前7位': {'from_unit': 'Step 1 里的单位', 'factor': 换算到 H列单位的倍数}
ITEM_STEP4_CONVERSIONS = {
    'F605004': {'from_unit': 'PK', 'factor': 10},  # 1 PK = 10 个 H列单位 (请核对)
    'F605002': {'from_unit': 'PK', 'factor': 10},
    'F605006': {'from_unit': 'PK', 'factor': 10},
    'F605010': {'from_unit': 'PK', 'factor': 10},
    'F605012': {'from_unit': 'PK', 'factor': 5},
    'F606001': {'from_unit': 'CS', 'factor': 100},
    'F606002': {'from_unit': 'CS', 'factor': 60},
    'F606005': {'from_unit': 'CS', 'factor': 70},
    'F606007': {'from_unit': 'CS', 'factor': 48},

    # 可以继续添加:
    # 'F123456': {'from_unit': 'BOX', 'factor': 24},
}

# =========================
# Unit Conversion Logic
# =========================
UNIT_CONVERSIONS = {
    # Mass conversions (基准: g)
    'KG': 1000, 'G': 1, 'MG': 0.001, 'UG': 0.000001,
    'kg': 1000, 'g': 1, 'mg': 0.001, 'ug': 0.000001,

    # Volume conversions (基准: ml)
    'L': 1000, 'ML': 1, 'UL': 0.001,
    'l': 1000, 'ml': 1, 'ul': 0.001,

    # Activity conversions (基准: U)
    'KU': 1000, 'U': 1,
    'ku': 1000, 'u': 1,
}


def normalize_unit(unit_str):
    """标准化单位字符串"""
    if not unit_str or pd.isna(unit_str):
        return ""
    return str(unit_str).strip().upper()


def convert_quantity(qty, from_unit, to_unit, prefix=None):
    """
    转换数量从 from_unit 到 to_unit
    返回: 转换后的数量, 如果无法转换则返回原数量

    参数:
        prefix: 物料代码前7位，用于检查是否属于特定物料的单位等价组
    """
    try:
        qty_float = float(qty)
    except (ValueError, TypeError):
        return 0  # 如果数量无法转换，返回0

    from_unit_norm = normalize_unit(from_unit)
    to_unit_norm = normalize_unit(to_unit)

    if not from_unit_norm or not to_unit_norm or from_unit_norm == to_unit_norm:
        return qty_float

    # 检查是否属于特定物料的专属换算率 (Step 4 专用)
    if prefix and prefix in ITEM_STEP4_CONVERSIONS:
        rule = ITEM_STEP4_CONVERSIONS[prefix]
        if from_unit_norm == normalize_unit(rule['from_unit']):
            return qty_float * rule['factor']

    # 检查是否属于特定物料的单位等价组 (按1:1处理)
    if prefix and prefix in ITEM_UNIT_EQUIVALENCE:
        equivalence_set = ITEM_UNIT_EQUIVALENCE[prefix]
        if from_unit_norm in equivalence_set and to_unit_norm in equivalence_set:
            return qty_float

    # 查找通用转换关系
    from_factor = UNIT_CONVERSIONS.get(from_unit_norm)
    to_factor = UNIT_CONVERSIONS.get(to_unit_norm)

    if from_factor is not None and to_factor is not None:
        # 先转换到基准单位，再转换到目标单位
        return qty_float * from_factor / to_factor

    # 如果无法转换，按1:1处理
    return qty_float


# =========================
# Core Logic
# =========================
def read_location_data(file_path, location_name):
    try:
        log_msg(f"Reading {location_name}: {os.path.basename(file_path)}")
        df = pd.read_excel(file_path, sheet_name="Sheet1")
        total_rows = len(df)
        data = []
        sum_indices = [5, 7, 8, 9, 10, 11]

        for idx, r in df.iterrows():
            code = str(r.iloc[0]).strip() if pd.notna(r.iloc[0]) else ""
            unit = str(r.iloc[4]).strip() if pd.notna(r.iloc[4]) else ""
            if code and code.upper() != "MATERIAL":
                row_sum = 0
                for col_idx in sum_indices:
                    val = r.iloc[col_idx] if pd.notna(r.iloc[col_idx]) else 0
                    try:
                        row_sum += float(val)
                    except:
                        continue
                data.append({'code': code, 'unit': unit, 'qty': row_sum})
        log_msg(f"Completed: {len(data)} items extracted", "SUCCESS")
        return data
    except Exception as e:
        log_msg(f"Failed to read {location_name}: {e}", "ERROR")
        raise


def merge_locations(locations_data):
    log_msg("Merging data from all locations...")
    merged = {}
    for location_data in locations_data:
        for item in location_data:
            code = item['code']
            qty = item['qty']
            unit = item['unit']

            # 应用特殊物料转换
            converted_qty, converted_unit = apply_special_conversion(code, qty, unit)

            if code not in merged:
                merged[code] = {'unit': converted_unit, 'total_qty': converted_qty}
            else:
                merged[code]['total_qty'] += converted_qty
                if not merged[code]['unit'] and converted_unit:
                    merged[code]['unit'] = converted_unit

    # 正确顺序: [Code, Qty, Unit] - 对应 A(代码), B(数量), C(单位)
    result = [[k, v['total_qty'], v['unit']] for k, v in merged.items()]
    log_msg(f"Merge Complete: {len(result)} unique codes", "SUCCESS")
    return result


# =========================
# Excel Processing with Advanced Logic
# =========================
def process_excel(output_file, data):
    log_msg("Starting Excel automation...")
    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False

    wb = None
    try:
        wb = excel.Workbooks.Open(os.path.abspath(raw_path.get()), ReadOnly=False)
        wb.SaveAs(os.path.abspath(output_file))
        xlErrNA = -2146826246

        # Step 1: 写入原始数据
        ws1 = wb.Worksheets("Step 1 SAP Export")
        last_row = ws1.UsedRange.Rows.Count
        if last_row > 1:
            ws1.Range(f"A2:C{last_row + 500}").ClearContents()
        if data:
            ws1.Range(f"A2:C{len(data) + 1}").Value = data
            log_msg("Data written to Step 1", "SUCCESS")

        # Step 2: 修复 Step 2 G列 N/A
        ws2 = wb.Worksheets("Step 2 New Formula")
        used_rows_s2 = ws2.UsedRange.Rows.Count
        if used_rows_s2 > 1:
            check_range_s2 = ws2.Range(f"G1:G{used_rows_s2}")
            for cell in check_range_s2:
                if cell.Value == xlErrNA:
                    cell.Value = 0

        # Step 3: 刷新透视表
        log_msg("Refreshing Step 3 Results Pivot Tables...")
        try:
            ws3 = wb.Worksheets("Step 3 Results")
            for pt in ws3.PivotTables():
                try:
                    pt.RefreshTable()
                except Exception as pt_error:
                    log_msg(f"Warning: Could not refresh pivot table: {pt.Name}", "WARN")

            wb.RefreshAll()
            excel.CalculateUntilAsyncQueriesDone()
            log_msg("Step 3 Results refreshed", "SUCCESS")
        except Exception as e:
            log_msg(f"Warning: Step 3 pivot refresh skipped: {str(e)}", "WARN")
            log_msg("Continuing with remaining steps...", "INFO")

        # ==========================================
        # 新增：高级聚合逻辑 - Step 4 处理
        # ==========================================
        log_msg("Starting Step 4 advanced aggregation...")
        ws4 = wb.Worksheets("Step 4 raw material")

        # 读取 Step 1 数据并按前7位分组
        log_msg("Grouping Step 1 data by material prefix...")
        step1_grouped = {}  # {前缀: [{qty, unit}, ...]}

        for i in range(2, len(data) + 2):  # 从第2行开始
            code = ws1.Cells(i, 1).Value  # A列 = 代码
            qty = ws1.Cells(i, 2).Value  # B列 = 数量
            unit = ws1.Cells(i, 3).Value  # C列 = 单位

            if code and qty is not None:
                code_str = str(code).strip()
                # 确保 qty 是数字
                try:
                    qty_float = float(qty)
                except (ValueError, TypeError):
                    continue  # 跳过无法转换的数量

                if len(code_str) >= 7:
                    prefix = code_str[:7].upper()  # A100793
                    if prefix not in step1_grouped:
                        step1_grouped[prefix] = []
                    step1_grouped[prefix].append({'qty': qty_float, 'unit': str(unit) if unit else ''})

        log_msg(f"Grouped into {len(step1_grouped)} material prefixes", "SUCCESS")

        # 遍历 Step 4 的每一行
        log_msg("Processing Step 4 rows...")
        used_rows_s4 = ws4.UsedRange.Rows.Count
        processed_count = 0

        for row_idx in range(2, used_rows_s4 + 1):  # 从第2行开始
            # 读取 B, C, D 列的物料代码
            b_val = ws4.Cells(row_idx, 2).Value  # B列
            c_val = ws4.Cells(row_idx, 3).Value  # C列
            d_val = ws4.Cells(row_idx, 4).Value  # D列
            h_val = ws4.Cells(row_idx, 8).Value  # H列 (目标单位)

            target_unit = str(h_val).strip() if h_val else ""

            total_qty = 0
            found_any = False

            # 处理 B, C, D 三列
            for col_val in [b_val, c_val, d_val]:
                if not col_val or pd.isna(col_val):
                    continue

                material_code = str(col_val).strip().upper()

                # 验证格式: 字母+6位数字 (A123456) 或 纯7位数字 (1000569)
                if not re.match(r'^([A-Z]\d{6}|\d{7})', material_code):
                    continue

                prefix = material_code[:7]

                # 如果在 Step 1 中找到该前缀
                if prefix in step1_grouped:
                    found_any = True
                    # 转换所有相关数量到目标单位并求和
                    for item in step1_grouped[prefix]:
                        converted_qty = convert_quantity(item['qty'], item['unit'], target_unit, prefix=prefix)
                        total_qty += converted_qty

            # 写入 I列 (第9列)
            if found_any:
                ws4.Cells(row_idx, 9).Value = total_qty
                processed_count += 1
            else:
                # 如果没有找到任何匹配，保持原值或设为0（取决于原来是否有公式）
                current_val = ws4.Cells(row_idx, 9).Value
                if current_val == xlErrNA:
                    ws4.Cells(row_idx, 9).Value = 0

        log_msg(f"Processed {processed_count} rows in Step 4", "SUCCESS")

        # 最后再次修复 I列的 #N/A 错误
        log_msg("Final scan for Step 4 Column I errors...")
        err_count = 0
        for row_idx in range(1, used_rows_s4 + 1):
            cell_val = ws4.Cells(row_idx, 9).Value
            if cell_val == xlErrNA:
                ws4.Cells(row_idx, 9).Value = 0
                err_count += 1
        log_msg(f"Fixed {err_count} #N/A errors in Step 4", "SUCCESS")

        wb.Save()
        log_msg("Workbook saved successfully!", "SUCCESS")

    except Exception as e:
        log_msg(f"Excel Processing Error: {e}", "ERROR")
        raise
    finally:
        if wb:
            wb.Close()
        excel.Quit()


def start():
    if not location1_path.get() or not raw_path.get():
        messagebox.showerror("Error", "Location 1 and Template file are required!")
        return
    log.delete(1.0, "end")
    log_msg("=" * 50)
    log_msg("STARTING INVENTORY AGGREGATION")
    log_msg("=" * 50)
    try:
        paths = []
        if location1_path.get():
            paths.append((location1_path.get(), "Loc 1"))
        if location2_path.get():
            paths.append((location2_path.get(), "Loc 2"))
        if location3_path.get():
            paths.append((location3_path.get(), "Loc 3"))
        if location4_path.get():
            paths.append((location4_path.get(), "Loc 4"))

        all_data = []
        for p, name in paths:
            all_data.append(read_location_data(p, name))

        final_merged = merge_locations(all_data)

        if not final_merged:
            messagebox.showwarning("Warning", "No valid data found to process")
            return

        folder = os.path.dirname(raw_path.get())
        base = os.path.basename(raw_path.get())
        name, ext = os.path.splitext(base)
        output_name = f"{name}_AGGREGATED_{datetime.now():%m%d_%H%M%S}{ext}"
        full_output_path = os.path.join(folder, output_name)

        process_excel(full_output_path, final_merged)

        log_msg("=" * 50)
        log_msg("PROCESS COMPLETED SUCCESSFULLY!", "SUCCESS")
        log_msg(f"Output: {full_output_path}")
        messagebox.showinfo("Success", f"Process Finished!\n\nSaved as:\n{output_name}")

    except Exception as e:
        log_msg(f"System Crash: {str(e)}", "ERROR")
        messagebox.showerror("Execution Failed", f"An error occurred:\n{e}")


btn_frame = tk.Frame(root)
btn_frame.pack(pady=20)

tk.Button(
    btn_frame,
    text="🚀 Run Aggregation Task",
    command=start,
    bg="#4CAF50",
    fg="white",
    font=("Arial", 12, "bold"),
    width=30,
    height=2
).pack()

log_msg("Ready. Select files and click 'Run Aggregation Task'.")
root.mainloop()