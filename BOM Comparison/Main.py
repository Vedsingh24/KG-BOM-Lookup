import pandas as pd
from tkinter import Tk, filedialog, Label, Button, messagebox, Frame
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Alignment, Font, Border, Side
from openpyxl.utils import get_column_letter
import ctypes

ctypes.windll.shcore.SetProcessDpiAwareness(1)


def process_files(master_file, factory_file, output_file="output.xlsx"):
    try:
        # Fixed column names (case insensitive)
        master_cols = ["Item code", "Item description", "BOM Qty"]
        factory_cols = ["Item code", "Item description", "BOM Qty"]

        # Load Excel files with support for .xlsb files
        def read_excel_file(file_path):
            if file_path.lower().endswith('.xlsb'):
                return pd.read_excel(file_path, skiprows=1, engine='pyxlsb')
            return pd.read_excel(file_path, skiprows=1)

        master_df = read_excel_file(master_file)
        factory_df = read_excel_file(factory_file)

        # Normalize column names to lowercase for case-insensitive matching
        master_df.columns = master_df.columns.str.lower()
        factory_df.columns = factory_df.columns.str.lower()
        master_cols = [col.lower() for col in master_cols]
        factory_cols = [col.lower() for col in factory_cols]

        # Validate the fixed columns
        for master_col in master_cols:
            if master_col not in master_df.columns:
                messagebox.showerror("Error", f"Master column '{master_col}' does not exist in the file.")
                return

        for factory_col in factory_cols:
            if factory_col not in factory_df.columns:
                messagebox.showerror("Error", f"Factory column '{factory_col}' does not exist in the file.")
                return

        # Filter out rows where any of the selected master columns is empty
        master_df = master_df.dropna(subset=master_cols)

        # Nested helper function to handle BOM Qty comparison logic
        def handle_bom_qty(master_data, factory_data):
            """
            Compares BOM Qty between master and factory data. Allows multiple matches and
            returns a comma-separated list of matches or 'No Match' if not found.

            :param master_data: Series of master BOM Qty values
            :param factory_data: Series of factory BOM Qty values
            :return: Series with comparison results
            """
            factory_data_str = factory_data.astype(str).str.strip()
            return master_data.apply(
                lambda qty: ", ".join(factory_data_str[factory_data_str == str(qty).strip()].tolist())
                if pd.notna(qty) and (factory_data_str == str(qty).strip()).any() else "No Match"
            )

        # Prepare the result DataFrame with comparison logic
        result_df = master_df.copy()
        for i, (master_col, factory_col) in enumerate(zip(master_cols, factory_cols)):
            factory_col_data = factory_df[factory_col].astype(str).str.strip()
            new_column_name = f"Factory Code {i+1}"

            # Insert a new column for Factory Code comparison
            master_col_index = result_df.columns.get_loc(master_col)
            result_df.insert(master_col_index + 1, new_column_name, None)

            # Use specific BOM Qty comparison logic for BOM Qty column
            if master_col == "bom qty":
                result_df[new_column_name] = handle_bom_qty(result_df[master_col], factory_col_data)
            else:
                # Standard one-to-one mapping for other columns (Item code, Item description)
                result_df[new_column_name] = result_df[master_col].apply(
                    lambda val: factory_col_data[factory_col_data == str(val).strip()].iloc[0]
                    if pd.notna(val) and (factory_col_data == str(val).strip()).any() else None
                )

        # Save to Excel and apply formatting
        result_df.to_excel(output_file, index=False, engine="openpyxl")
        wb = load_workbook(output_file)
        ws = wb.active

        thin_border = Border(
            left=Side(style="thin"),
            right=Side(style="thin"),
            top=Side(style="thin"),
            bottom=Side(style="thin")
        )
        header_fill = PatternFill(start_color="CCE5CC", end_color="CCE5CC", fill_type="solid")  # Light green

        for col in range(1, ws.max_column + 1):
            header_cell = ws.cell(row=1, column=col)
            header_cell.fill = header_fill
            header_cell.font = Font(bold=True)
            header_cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}1"

        for row in range(2, len(result_df) + 2):
            for i, (master_col, factory_col) in enumerate(zip(master_cols, factory_cols)):
                master_code = ws.cell(row=row, column=result_df.columns.get_loc(master_col) + 1).value
                factory_code_cell = ws.cell(row=row, column=result_df.columns.get_loc(f"Factory Code {i+1}") + 1)
                factory_code = factory_code_cell.value

                # Formatting for BOM Qty or mismatched data
                if master_col == "bom qty":
                    if factory_code == "No Match" or factory_code.strip() == "":
                        factory_code_cell.value = "No Match"
                        factory_code_cell.font = Font(color="FF0000", bold=True)
                    else:
                        matches = factory_code.split(", ")  # Split multiple matches
                        if len(matches) > 1:  # Highlight multiple matches
                            factory_code_cell.font = Font(color="FFA500", italic=True)  # Orange font for multiple matches
                else:
                    if factory_code is None or factory_code == "Wrong Code":
                        factory_code_cell.value = "Wrong Entry"
                        factory_code_cell.font = Font(color="FF0000", bold=True)

                for col in range(1, ws.max_column + 1):
                    cell = ws.cell(row=row, column=col)
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                    cell.border = thin_border

        for column_cells in ws.columns:
            max_length = 0
            col_letter = get_column_letter(column_cells[0].column)
            for cell in column_cells:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))
            ws.column_dimensions[col_letter].width = max_length + 2

        wb.save(output_file)
        messagebox.showinfo("Success", f"File processed and saved successfully at: {output_file}")

    except Exception as e:
        messagebox.showerror("Error", f"An error occurred: {str(e)}")

def select_master_file():
    global master_file
    master_file = filedialog.askopenfilename(
        title="Select Master Excel File",
        filetypes=[("Excel Files", "*.xlsx *.xls *.xlsb")]
    )
    if master_file:
        master_label.config(text=f"Master File: {master_file.split('/')[-1]}")


def select_factory_file():
    global factory_file
    factory_file = filedialog.askopenfilename(
        title="Select Factory Excel File",
        filetypes=[("Excel Files", "*.xlsx *.xls *.xlsb")]
    )
    if factory_file:
        factory_label.config(text=f"Factory File: {factory_file.split('/')[-1]}")


def process():
    if not master_file or not factory_file:
        messagebox.showerror("Error", "Please select both Master and Factory files!")
        return

    output_file = filedialog.asksaveasfilename(
        title="Save Output As",
        defaultextension=".xlsx",
        filetypes=[("Excel Files", "*.xlsx")]
    )
    if output_file:
        process_files(master_file, factory_file, output_file)


root = Tk()
root.title("Excel Comparator Tool")
root.geometry("800x400")
root.resizable(False, False)

TITLE_FONT = ("Helvetica", 16, "bold")
LABEL_FONT = ("Helvetica", 12)
BUTTON_FONT = ("Helvetica", 10, "bold")

Label(root, text="Excel Comparator Tool", font=TITLE_FONT).pack(pady=20)

master_frame = Frame(root)
master_frame.pack(pady=10, fill="x", padx=20)

Button(master_frame, text="Select Master File", command=select_master_file, font=BUTTON_FONT).pack(side="top", pady=5)
master_label = Label(master_frame, text="No Master File Selected", wraplength=450, font=LABEL_FONT, anchor="w")
master_label.pack(fill="x", pady=5)

factory_frame = Frame(root)
factory_frame.pack(pady=10, fill="x", padx=20)

Button(factory_frame, text="Select Factory File", command=select_factory_file, font=BUTTON_FONT).pack(side="top", pady=5)
factory_label = Label(factory_frame, text="No Factory File Selected", wraplength=450, font=LABEL_FONT, anchor="w")
factory_label.pack(fill="x", pady=5)

process_button = Button(root, text="Process Files", command=process, font=BUTTON_FONT, bg="green", fg="white")
process_button.pack(pady=20)

root.mainloop()