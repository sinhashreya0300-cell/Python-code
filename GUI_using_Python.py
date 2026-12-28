

import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox
import os


# ==========================================
# MAIN GUI WINDOW
# ==========================================

root = tk.Tk()
root.title("Dynamic Data Cleaning Automation")
root.geometry("650x650")
root.resizable(False, False)

root.configure(bg="#F2F4F7")


# ==========================================
# VARIABLES
# ==========================================

input_file = tk.StringVar()
output_folder = tk.StringVar()

remove_duplicates = tk.BooleanVar()
remove_blank_rows = tk.BooleanVar()
remove_spaces = tk.BooleanVar()
title_case = tk.BooleanVar()


# ==========================================
# SELECT INPUT EXCEL FILE
# ==========================================

def browse_input():

    file_path = filedialog.askopenfilename(
        title="Select Raw Excel File",
        filetypes=[
            ("Excel Files", "*.xlsx *.xls *.xlsm")
        ]
    )

    if file_path:
        input_file.set(file_path)


# ==========================================
# SELECT OUTPUT FOLDER
# ==========================================

def browse_output():

    folder_path = filedialog.askdirectory(
        title="Select Output Folder"
    )

    if folder_path:
        output_folder.set(folder_path)


# ==========================================
# DATA CLEANING FUNCTION
# ==========================================

def clean_data():

    file_path = input_file.get()
    save_folder = output_folder.get()

    # Check input file
    if not file_path or not os.path.isfile(file_path):
        messagebox.showerror(
            "Error",
            "Please select a valid Excel file!"
        )
        return

    # Check output folder
    if not save_folder or not os.path.isdir(save_folder):
        messagebox.showerror(
            "Error",
            "Please select an output folder!"
        )
        return

    try:

        # Read all sheets from Excel file
        sheets = pd.read_excel(
            file_path,
            sheet_name=None
        )

        cleaned_sheets = {}

        # Apply selected cleaning operations
        for sheet_name, df in sheets.items():

            # 1. Remove Duplicate Rows
            if remove_duplicates.get():

                df = df.drop_duplicates()

            # 2. Remove Completely Blank Rows
            if remove_blank_rows.get():

                df = df.dropna(how="all")

            # 3. Remove Leading and Trailing Spaces
            if remove_spaces.get():

                text_columns = df.select_dtypes(
                    include=["object", "string"]
                ).columns

                for col in text_columns:

                    df[col] = df[col].apply(
                        lambda x: x.strip()
                        if isinstance(x, str)
                        else x
                    )

            # 4. Convert Text into Title Case
            if title_case.get():

                text_columns = df.select_dtypes(
                    include=["object", "string"]
                ).columns

                for col in text_columns:

                    df[col] = df[col].apply(
                        lambda x: x.title()
                        if isinstance(x, str)
                        else x
                    )

            cleaned_sheets[sheet_name] = df

        # ==================================
        # EXPORT CLEANED EXCEL FILE
        # ==================================

        file_name = os.path.splitext(
            os.path.basename(file_path)
        )[0]

        output_file = os.path.join(
            save_folder,
            file_name + "_Cleaned.xlsx"
        )

        with pd.ExcelWriter(
            output_file,
            engine="openpyxl"
        ) as writer:

            for sheet_name, df in cleaned_sheets.items():

                df.to_excel(
                    writer,
                    sheet_name=sheet_name,
                    index=False
                )

        messagebox.showinfo(
            "Success",
            f"Data Cleaning Completed Successfully!\n\n"
            f"Cleaned file saved at:\n{output_file}"
        )

    except Exception as e:

        messagebox.showerror(
            "Cleaning Error",
            str(e)
        )


# ==========================================
# RESET PATHS
# ==========================================

def reset_paths():

    input_file.set("")
    output_folder.set("")


# ==========================================
# RESET CHECKBOXES
# ==========================================

def reset_checkboxes():

    remove_duplicates.set(False)
    remove_blank_rows.set(False)
    remove_spaces.set(False)
    title_case.set(False)


# ==========================================
# GUI DESIGN
# ==========================================

# Main Heading
heading = tk.Label(
    root,
    text="DATA CLEANING AUTOMATION",
    font=("Arial", 18, "bold"),
    bg="#F2F4F7",
    fg="#1F3A5F"
)

heading.pack(pady=25)


# Input File Section
input_frame = tk.LabelFrame(
    root,
    text=" Select Input Excel File ",
    font=("Arial", 11, "bold"),
    bg="white",
    padx=15,
    pady=15
)

input_frame.pack(fill="x", padx=35, pady=10)


tk.Entry(
    input_frame,
    textvariable=input_file,
    width=48,
    font=("Arial", 10)
).pack(side="left", padx=5)


tk.Button(
    input_frame,
    text="Browse",
    command=browse_input,
    bg="#2878B5",
    fg="white",
    width=10
).pack(side="left", padx=5)


# Output Folder Section
output_frame = tk.LabelFrame(
    root,
    text=" Select Output Folder ",
    font=("Arial", 11, "bold"),
    bg="white",
    padx=15,
    pady=15
)

output_frame.pack(fill="x", padx=35, pady=10)


tk.Entry(
    output_frame,
    textvariable=output_folder,
    width=48,
    font=("Arial", 10)
).pack(side="left", padx=5)


tk.Button(
    output_frame,
    text="Browse",
    command=browse_output,
    bg="#2878B5",
    fg="white",
    width=10
).pack(side="left", padx=5)


# Cleaning Options Section
options_frame = tk.LabelFrame(
    root,
    text=" Select Data Cleaning Operations ",
    font=("Arial", 11, "bold"),
    bg="white",
    padx=20,
    pady=15
)

options_frame.pack(fill="x", padx=35, pady=15)


tk.Checkbutton(
    options_frame,
    text="Remove Duplicate Rows",
    variable=remove_duplicates,
    bg="white",
    font=("Arial", 11)
).pack(anchor="w", pady=5)


tk.Checkbutton(
    options_frame,
    text="Remove Completely Blank Rows",
    variable=remove_blank_rows,
    bg="white",
    font=("Arial", 11)
).pack(anchor="w", pady=5)


tk.Checkbutton(
    options_frame,
    text="Remove Leading and Trailing Spaces",
    variable=remove_spaces,
    bg="white",
    font=("Arial", 11)
).pack(anchor="w", pady=5)


tk.Checkbutton(
    options_frame,
    text="Convert Text into Title Case",
    variable=title_case,
    bg="white",
    font=("Arial", 11)
).pack(anchor="w", pady=5)


# ==========================================
# ACTION BUTTONS
# ==========================================

button_frame = tk.Frame(
    root,
    bg="#F2F4F7"
)

button_frame.pack(pady=25)


tk.Button(
    button_frame,
    text="CLEAN DATA",
    command=clean_data,
    bg="#198754",
    fg="white",
    font=("Arial", 11, "bold"),
    width=17,
    height=2
).grid(row=0, column=0, padx=10)


tk.Button(
    button_frame,
    text="RESET PATHS",
    command=reset_paths,
    bg="#DC3545",
    fg="white",
    font=("Arial", 10, "bold"),
    width=15,
    height=2
).grid(row=0, column=1, padx=10)


tk.Button(
    button_frame,
    text="RESET CHECKBOXES",
    command=reset_checkboxes,
    bg="#6C757D",
    fg="white",
    font=("Arial", 10, "bold"),
    width=19,
    height=2
).grid(row=1, column=0, columnspan=2, pady=15)


# Footer
footer = tk.Label(
    root,
    text="Powered by Python | Pandas | Tkinter",
    font=("Arial", 9),
    bg="#F2F4F7",
    fg="gray"
)

footer.pack(side="bottom", pady=15)


# ==========================================
# RUN GUI APPLICATION
# ==========================================

root.mainloop()
