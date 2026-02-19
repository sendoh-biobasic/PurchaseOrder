import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox
from tkinter.scrolledtext import ScrolledText
import os
from datetime import datetime
import win32com.client as win32

# =========================
# UI Initialization
# =========================
root = tk.Tk()
root.title("SAP Multi-Location Inventory Aggregator V11.0")
root.geometry("1100x900")  # 此处已修正为正确的 "x" 格式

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


# UI Layout (Keep Original)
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
            if code not in merged:
                merged[code] = {'unit': item['unit'], 'total_qty': item['qty']}
            else:
                merged[code]['total_qty'] += item['qty']
                if not merged[code]['unit'] and item['unit']:
                    merged[code]['unit'] = item['unit']
    result = [[k, v['total_qty'], v['unit']] for k, v in merged.items()]
    log_msg(f"Merge Complete: {len(result)} unique codes", "SUCCESS")
    return result


# =========================
# Excel Processing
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

        # Step 1: 写入数据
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
                if cell.Value == xlErrNA: cell.Value = 0

        # Step 3: 刷新透视表
        log_msg("Refreshing Step 3 Results Pivot Tables...")
        ws3 = wb.Worksheets("Step 3 Results")
        for pt in ws3.PivotTables():
            pt.RefreshTable()

        wb.RefreshAll()
        excel.CalculateUntilAsyncQueriesDone()
        log_msg("Step 3 Results refreshed", "SUCCESS")

        # Step 4: 修复 I 列 N/A
        log_msg("Scanning Step 4 Column I for errors...")
        ws4 = wb.Worksheets("Step 4 raw material")
        used_rows_s4 = ws4.UsedRange.Rows.Count
        if used_rows_s4 > 1:
            # I列是第 9 列
            check_range_s4 = ws4.Range(ws4.Cells(1, 9), ws4.Cells(used_rows_s4, 9))
            err_count = 0
            for cell in check_range_s4:
                if cell.Value == xlErrNA:
                    cell.Value = 0
                    err_count += 1
            log_msg(f"Fixed {err_count} #N/A errors in Step 4", "SUCCESS")

        wb.Save()
        log_msg("Workbook saved successfully!", "SUCCESS")

    except Exception as e:
        log_msg(f"Excel Processing Error: {e}", "ERROR")
        raise
    finally:
        if wb: wb.Close()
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
        if location1_path.get(): paths.append((location1_path.get(), "Loc 1"))
        if location2_path.get(): paths.append((location2_path.get(), "Loc 2"))
        if location3_path.get(): paths.append((location3_path.get(), "Loc 3"))
        if location4_path.get(): paths.append((location4_path.get(), "Loc 4"))

        all_data = []
        for p, name in paths:
            all_data.append(read_location_data(p, name))

        final_merged = merge_locations(all_data)

        if not final_merged:
            messagebox.showwarning("Warning", "No valid data found")
            return

        folder = os.path.dirname(raw_path.get())
        base = os.path.basename(raw_path.get())
        name, ext = os.path.splitext(base)
        output_name = f"{name}_AGGREGATED_{datetime.now():%m%d_%H%M%S}{ext}"
        full_output_path = os.path.join(folder, output_name)

        process_excel(full_output_path, final_merged)

        log_msg("=" * 50)
        log_msg("PROCESS COMPLETED!", "SUCCESS")
        messagebox.showinfo("Success", f"Process Finished!\n\nSaved as:\n{output_name}")
    except Exception as e:
        log_msg(f"System Crash: {str(e)}", "ERROR")
        messagebox.showerror("Execution Failed", f"An error occurred:\n{e}")


# =========================
# Bottom Button
# =========================
btn_frame = tk.Frame(root)
btn_frame.pack(pady=20)
tk.Button(btn_frame, text="🚀 Run Aggregation Task", command=start, bg="#4CAF50", fg="white",
          font=("Arial", 12, "bold"), width=30, height=2).pack()

log_msg("Ready. Select files and click 'Run Aggregation Task'.")
root.mainloop()