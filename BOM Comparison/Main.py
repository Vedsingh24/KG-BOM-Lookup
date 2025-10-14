import pandas as pd
from tkinter import Tk, filedialog, Label, Button, messagebox, StringVar, OptionMenu, Frame
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Alignment, Font, Border, Side
from openpyxl.utils import get_column_letter


def process_files(master_file, factory_file, master_cols, factory_cols, output_file="output.xlsx"):
    try:
        # Load Excel files, using the second row as headers (skip the first row)
        master_df = pd.read_excel(master_file, skiprows=1)
        factory_df = pd.read_excel(factory_file, skiprows=1)

        # Validate the selected columns
        for master_col in master_cols:
            if master_col not in master_df.columns:
                messagebox.showerror("Error", f"Master column '{master_col}' does not exist in the file.")
                return

        for factory_col in factory_cols:
            if factory_col not in factory_df.columns:
                messagebox.showerror("Error", f"Factory column '{factory_col}' does not exist in the file.")
                return

        # Filter out rows where any of the selected master columns is empty or null
        master_df = master_df.dropna(subset=master_cols)

        # Prepare the result DataFrame and add Factory Code columns for each comparison
        result_df = master_df.copy()
        for i, (master_col, factory_col) in enumerate(zip(master_cols, factory_cols)):
            factory_col_data = factory_df[factory_col].astype(str).str.strip()
            new_column_name = f"Factory Code {i+1}"

            # Insert a new column for Factory Code comparison
            master_col_index = result_df.columns.get_loc(master_col)
            result_df.insert(master_col_index + 1, new_column_name, None)

            # Map Factory Codes to the corresponding Master column
            result_df[new_column_name] = result_df[master_col].apply(
                lambda code: factory_col_data[factory_col_data == str(code).strip()].iloc[0]
                if pd.notna(code) and (factory_col_data == str(code).strip()).any() else None
            )

        # Save the result DataFrame to an Excel file
        result_df.to_excel(output_file, index=False, engine="openpyxl")
        wb = load_workbook(output_file)
        ws = wb.active

        # Apply formatting: Alignments, borders, filters, and header styles
        thin_border = Border(
            left=Side(style="thin"),
            right=Side(style="thin"),
            top=Side(style="thin"),
            bottom=Side(style="thin")
        )
        header_fill = PatternFill(start_color="CCE5CC", end_color="CCE5CC", fill_type="solid")  # Light green

        # Apply header styles and filters
        for col in range(1, ws.max_column + 1):
            header_cell = ws.cell(row=1, column=col)
            header_cell.fill = header_fill
            header_cell.font = Font(bold=True)
            header_cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}1"

        # Highlight mismatches and format cells
        for row in range(2, len(result_df) + 2):
            for i, (master_col, factory_col) in enumerate(zip(master_cols, factory_cols)):
                master_code = ws.cell(row=row, column=result_df.columns.get_loc(master_col) + 1).value
                factory_code_cell = ws.cell(row=row, column=result_df.columns.get_loc(f"Factory Code {i+1}") + 1)
                factory_code = factory_code_cell.value

                if factory_code is None or factory_code == "Wrong Code":
                    factory_code_cell.value = "Wrong Entry"
                    factory_code_cell.font = Font(color="FF0000", bold=True)

                # Apply alignment and borders
                for col in range(1, ws.max_column + 1):
                    cell = ws.cell(row=row, column=col)
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                    cell.border = thin_border

        # Auto-adjust column widths
        for column_cells in ws.columns:
            max_length = 0
            col_letter = get_column_letter(column_cells[0].column)
            for cell in column_cells:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))
            ws.column_dimensions[col_letter].width = max_length + 2

        # Save final workbook
        wb.save(output_file)
        messagebox.showinfo("Success", f"File processed and saved successfully at: {output_file}")

    except Exception as e:
        messagebox.showerror("Error", f"An error occurred: {str(e)}")


# GUI Functions
def select_master_file():
    global master_file, master_df
    master_file = filedialog.askopenfilename(
        title="Select Master Excel File",
        filetypes=[("Excel Files", "*.xlsx *.xls *.xlsb")]
    )
    if master_file:
        master_df = pd.read_excel(master_file, skiprows=1)  # Headers from second row
        master_label.config(text=f"Master File: {master_file.split('/')[-1]}")
        for var, menu in zip(master_col_vars, master_col_menus):
            var.set("")
            menu["menu"].delete(0, "end")
            for col in master_df.columns:
                menu["menu"].add_command(label=col, command=lambda value=col, v=var: v.set(value))


def select_factory_file():
    global factory_file, factory_df
    factory_file = filedialog.askopenfilename(
        title="Select Factory Excel File",
        filetypes=[("Excel Files", "*.xlsx *.xls *.xlsb")]
    )
    if factory_file:
        factory_df = pd.read_excel(factory_file, skiprows=1)  # Headers from second row
        factory_label.config(text=f"Factory File: {factory_file.split('/')[-1]}")
        for var, menu in zip(factory_col_vars, factory_col_menus):
            var.set("")
            menu["menu"].delete(0, "end")
            for col in factory_df.columns:
                menu["menu"].add_command(label=col, command=lambda value=col, v=var: v.set(value))


def process():
    if not master_file or not factory_file:
        messagebox.showerror("Error", "Please select both Master and Factory files!")
        return

    master_cols = [var.get() for var in master_col_vars if var.get()]
    factory_cols = [var.get() for var in factory_col_vars if var.get()]

    if len(master_cols) != 3 or len(factory_cols) != 3:
        messagebox.showerror("Error", "Please select exactly three columns for both Master and Factory files!")
        return

    output_file = filedialog.asksaveasfilename(
        title="Save Output As",
        defaultextension=".xlsx",
        filetypes=[("Excel Files", "*.xlsx")]
    )
    if output_file:
        process_files(master_file, factory_file, master_cols, factory_cols, output_file)


# Initialize GUI
root = Tk()
root.title("Excel Comparator Tool")
root.geometry("600x600")
root.resizable(False, False)

# Style configurations
TITLE_FONT = ("Helvetica", 16, "bold")
LABEL_FONT = ("Helvetica", 12)
BUTTON_FONT = ("Helvetica", 10, "bold")

# Title Label
Label(root, text="Excel Comparator Tool", font=TITLE_FONT).pack(pady=20)

# Master File Selection Section
master_frame = Frame(root)
master_frame.pack(pady=10, fill="x", padx=20)

Button(master_frame, text="Select Master File", command=select_master_file, font=BUTTON_FONT).pack(side="top", pady=5)
master_label = Label(master_frame, text="No Master File Selected", wraplength=450, font=LABEL_FONT, anchor="w")
master_label.pack(fill="x", pady=5)

master_col_vars = [StringVar() for _ in range(3)]
master_col_menus = []

for i in range(3):
    menu = OptionMenu(master_frame, master_col_vars[i], ())
    menu.config(font=LABEL_FONT)
    master_col_menus.append(menu)
    menu.pack(fill="x", pady=5)

# Factory File Selection Section
factory_frame = Frame(root)
factory_frame.pack(pady=10, fill="x", padx=20)

Button(factory_frame, text="Select Factory File", command=select_factory_file, font=BUTTON_FONT).pack(side="top", pady=5)
factory_label = Label(factory_frame, text="No Factory File Selected", wraplength=450, font=LABEL_FONT, anchor="w")
factory_label.pack(fill="x", pady=5)

factory_col_vars = [StringVar() for _ in range(3)]
factory_col_menus = []

for i in range(3):
    menu = OptionMenu(factory_frame, factory_col_vars[i], ())
    menu.config(font=LABEL_FONT)
    factory_col_menus.append(menu)
    menu.pack(fill="x", pady=5)

# Process Button
process_button = Button(root, text="Process Files", command=process, font=BUTTON_FONT, bg="green", fg="white")
process_button.pack(pady=20)

# Run the GUI
root.mainloop()