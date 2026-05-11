import pandas as pd
from tkinter import Tk, filedialog, messagebox, Toplevel, ttk
import os
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font

# ---------------- GUI FILE PICKER ----------------
root = Tk()
root.withdraw()

file_paths = filedialog.askopenfilenames(
    title="Select processed Excel files",
    filetypes=[("Excel files", "*.xlsx")]
)

# ---------------- PROGRESS BAR WINDOW ----------------
progress_win = Toplevel()
progress_win.title("Processing Files")

progress = ttk.Progressbar(
    progress_win,
    orient="horizontal",
    length=300,
    mode="determinate"
)
progress.pack(padx=20, pady=20)

progress["maximum"] = len(file_paths)

# ---------------- OUTPUT WORKBOOK ----------------
compiled_wb = Workbook()
ws = compiled_wb.active

headers = [
    "Name",
    "R (Collagen Type I)",
    "R (Collagen Type III)",
    "Rounded R (Collagen Type I)",
    "Rounded R (Collagen Type III)"
]

ws.append(headers)

# ---------------- PROCESS FILES ----------------
for idx, file_path in enumerate(file_paths):

    wb = load_workbook(file_path, data_only=True)
    sheet = wb.active

    base_name = os.path.basename(file_path)
    name = base_name.replace("_objects_processed.xlsx", "")

    headers_row = [cell.value for cell in sheet[1]]

    def find_col(col_name):
        return headers_row.index(col_name) + 1

    r_i_col = find_col("R(collagen type I)")
    r_iii_col = find_col("R(collagen type III)")

    r_i = sheet.cell(row=3, column=r_i_col).value
    r_iii = sheet.cell(row=3, column=r_iii_col).value

    out_row = ws.max_row + 1

    ws.cell(row=out_row, column=1, value=name)
    ws.cell(row=out_row, column=2, value=r_i)
    ws.cell(row=out_row, column=3, value=r_iii)

    ws.cell(row=out_row, column=4, value=f"=ROUND(B{out_row},2)")
    ws.cell(row=out_row, column=5, value=f"=ROUND(C{out_row},2)")

    # update progress bar
    progress["value"] = idx + 1
    progress_win.update_idletasks()

# ---------------- FORMATTING ----------------

font = Font(name="Times New Roman")

center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
left_align = Alignment(horizontal="left", vertical="center", wrap_text=True)

for row in ws.iter_rows():
    for cell in row:
        cell.font = font
        cell.alignment = center_align

# Override Name column alignment
for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=1):
    for cell in row:
        cell.alignment = left_align

# Wrap text + adjust width
for col in ws.columns:
    max_len = 0
    col_letter = col[0].column_letter

    for cell in col:
        if cell.value:
            max_len = max(max_len, len(str(cell.value)))

    ws.column_dimensions[col_letter].width = max_len + 3

# ---------------- SAVE FILE ----------------
output_folder = os.path.dirname(file_paths[0])
output_path = os.path.join(output_folder, "Compiled Data.xlsx")

compiled_wb.save(output_path)

progress_win.destroy()

messagebox.showinfo("Done", "Data Compilation Complete")

print(f"Compiled file created at: {output_path}")