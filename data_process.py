import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox

def process_file(filepath, output_path):
    """
    Reads a CSV file, processes the data by grouping by employee,
    and saves the aggregated data to an Excel file.
    """
    # Determine file type and read accordingly
    if filepath.lower().endswith(('.xlsx', '.xls')):
        try:
            df = pd.read_excel(filepath)
        except ImportError as e:
            raise ImportError("Reading Excel files requires 'openpyxl' or 'xlrd'. Please install the required package.")
    else:
        try:
            df = pd.read_csv(filepath, encoding='utf-8', errors='ignore')
        except Exception:
            df = pd.read_csv(filepath, encoding='latin1', errors='ignore')

    # --- UPDATED LOGIC ---
    # Dynamically create an aggregation dictionary to handle all columns.
    agg_dict = {}
    for col in df.columns:
        if col == "ENT_PRIMARY_ID":
            # This is the column we group by, so we don't need to aggregate it.
            continue
        elif col == "REC_AMOUNT":
            # We want to sum the amounts for each employee.
            agg_dict[col] = "sum"
        else:
            # For all other columns, we'll take the first non-null value.
            agg_dict[col] = "first"

    # Group by the employee ID and apply the aggregation rules defined above.
    combined = df.groupby("ENT_PRIMARY_ID", as_index=False).agg(agg_dict)

    # The steps for renaming and reordering columns have been removed
    # to keep the original names and structure.

    # Save the processed data to a new Excel file.
    combined.to_excel(output_path, index=False)
    return output_path

def select_and_process():
    """
    Opens file dialogs for the user to select input and output files,
    then calls the processing function.
    """
    # Ask the user to select the input CSV or Excel file.
    filepath = filedialog.askopenfilename(
        title="Select CSV or Excel File",
        filetypes=[("CSV files", "*.csv"), ("Excel files", "*.xlsx *.xls")]
    )
    # If a file was selected, proceed.
    if filepath:
        # Ask the user where to save the new Excel file.
        output_path = filedialog.asksaveasfilename(
            title="Select Output Location",
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            initialfile="processed_payroll_full.xlsx"
        )
        # If an output path was chosen, proceed.
        if output_path:
            try:
                # Process the file and get the output path.
                output = process_file(filepath, output_path)
                messagebox.showinfo("Success", f"Processed file saved as '{output}'")
            except Exception as e:
                messagebox.showerror("Error", f"Failed to process file:\n{e}")

# --- User Interface Setup ---

# Create the main application window
root = tk.Tk()
root.title("File Processor")
root.geometry("450x220")
root.configure(bg="#f5f6fa")

# Create a frame to hold the widgets
frame = tk.Frame(root, bg="#f5f6fa")
frame.pack(expand=True, fill="both")

# Add a title label
title_label = tk.Label(frame, text="File Processor", font=("Segoe UI", 20, "bold"), bg="#f5f6fa", fg="#273c75")
title_label.pack(pady=(25, 10))

# Add an instructional label
label = tk.Label(frame, text="Select a CSV or Excel file to process:", font=("Segoe UI", 13), bg="#f5f6fa", fg="#353b48")
label.pack(pady=5)

# Add the main button to trigger the process
btn = tk.Button(frame, text="Browse & Process", command=select_and_process, font=("Segoe UI", 13, "bold"), bg="#00a8ff", fg="white", activebackground="#0097e6", activeforeground="white", relief="flat", padx=20, pady=8)
btn.pack(pady=18)

# Start the application's main loop
root.mainloop()