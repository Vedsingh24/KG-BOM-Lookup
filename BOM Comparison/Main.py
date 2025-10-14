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

        # Nested helper function to handle BOM Qty mapping logic
        def handle_bom_qty(master_df, factory_df):
            """
            Arranges the factory BOM Qty to match the order of master data based on Item Code. If an Item Code
            from the master is not found in the factory, assigns "No Match".

            :param master_df: DataFrame containing master data ("Item code", "BOM Qty")
            :param factory_df: DataFrame containing factory data ("Item code", "BOM Qty")
            :return: Series containing the matched Factory BOM Qty in the order of the master data.
            """
            # Create a mapping of factory Item Code to BOM Qty
            factory_mapping = dict(zip(factory_df["item code"].astype(str).str.strip(),
                                       factory_df["bom qty"]))
            # Apply the mapping to the master DataFrame
            def get_factory_bom(row):
                master_item_code = str(row["item code"]).strip()
                return factory_mapping.get(master_item_code, "No Match")  # Return Factory BOM Qty or "No Match" if not found

            return master_df.apply(get_factory_bom, axis=1)

        # Add the Factory Code 3 column by calling handle_bom_qty
        master_df["Factory Code 3"] = handle_bom_qty(master_df, factory_df)

        # Ensure both BOM Qty and Factory Code 3 are of the same datatype for proper comparison
        master_df["bom qty"] = pd.to_numeric(master_df["bom qty"], errors="coerce")
        master_df["Factory Code 3"] = pd.to_numeric(master_df["Factory Code 3"], errors="coerce")

        # Compare BOM Qty between master and Factory Code 3 and mark mismatches as "Wrong Value"
        def compare_bom_qty(master_bom, factory_bom):
            """
            Compares BOM Qty values from master and factory. Marks mismatches as "Wrong Value".
            """
            if pd.isna(factory_bom):
                return "No Match"
            elif master_bom != factory_bom:
                return "Wrong Value"
            else:
                return factory_bom

        # Apply the comparison function to adjust Factory Code 3 based on BOM Qty mismatches
        master_df["Factory Code 3"] = master_df.apply(
            lambda row: compare_bom_qty(row["bom qty"], row["Factory Code 3"]), axis=1
        )

        # Prepare the result DataFrame with comparison logic
        result_df = master_df.copy()
        for i, (master_col, factory_col) in enumerate(zip(master_cols, factory_cols)):
            factory_col_data = factory_df[factory_col].astype(str).str.strip()
            new_column_name = f"Factory Code {i+1}"

            # Insert a new column for Factory Code comparison (if it doesn't already exist)
            if new_column_name not in result_df.columns:
                master_col_index = result_df.columns.get_loc(master_col)
                result_df.insert(master_col_index + 1, new_column_name, None)

            # Use specific BOM Qty comparison logic for BOM Qty column
            if master_col == "bom qty" and new_column_name == "Factory Code 3":
                continue  # Skip inserting Factory Code 3 again, as it is already added
            else:
                # Standard one-to-one mapping for other columns (Item code, Item description)
                result_df[new_column_name] = result_df[master_col].apply(
                    lambda val: factory_col_data[factory_col_data == str(val).strip()].iloc[0]
                    if pd.notna(val) and (factory_col_data == str(val).strip()).any() else "Wrong Entry"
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
            factory_code_cell = ws.cell(row=row, column=result_df.columns.get_loc("Factory Code 3") + 1)
            if factory_code_cell.value == "No Match" or factory_code_cell.value == "Wrong Value":
                factory_code_cell.font = Font(color="FF0000", bold=True)

            for col in range(1, ws.max_column + 1):
                cell = ws.cell(row=row, column=col)
                # Highlight "Wrong Entry" in red and bold
                if cell.value == "Wrong Entry":
                    cell.font = Font(color="FF0000", bold=True)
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
root.geometry("800x500")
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