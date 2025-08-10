import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox

def process_file(filepath, output_path):
    df = pd.read_excel(filepath)
    combined = df.groupby("Employee ID", as_index=False).agg({
        "First Name": "first",
        "Last Name": "first",
        "Permit": "first",
        "Amount": "sum"
    })
    column_order = ["Last Name", "First Name", "Employee ID", "Permit", "Amount"]
    combined = combined[column_order]
    combined.to_excel(output_path, index=False)
    return output_path

def select_and_process():
    filepath = filedialog.askopenfilename(
        title="Select Excel File",
        filetypes=[("Excel files", "*.xlsx *.xls")]
    )
    if filepath:
        output_path = filedialog.asksaveasfilename(
            title="Select Output Location",
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            initialfile="processed.xlsx"
        )
        if output_path:
            try:
                output = process_file(filepath, output_path)
                messagebox.showinfo("Success", f"Processed file saved as '{output}'")
            except Exception as e:
                messagebox.showerror("Error", f"Failed to process file:\n{e}")


# Modern UI settings
root = tk.Tk()
root.title("Excel Processor")
root.geometry("450x220")
root.configure(bg="#f5f6fa")

frame = tk.Frame(root, bg="#f5f6fa")
frame.pack(expand=True, fill="both")

title_label = tk.Label(frame, text="Excel File Processor", font=("Segoe UI", 20, "bold"), bg="#f5f6fa", fg="#273c75")
title_label.pack(pady=(25, 10))

label = tk.Label(frame, text="Select an Excel file to process:", font=("Segoe UI", 13), bg="#f5f6fa", fg="#353b48")
label.pack(pady=5)

btn = tk.Button(frame, text="Browse & Process", command=select_and_process, font=("Segoe UI", 13, "bold"), bg="#00a8ff", fg="white", activebackground="#0097e6", activeforeground="white", relief="flat", padx=20, pady=8)
btn.pack(pady=18)

root.mainloop()