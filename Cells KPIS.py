import datetime
import pandas as pd
import customtkinter
from tkinter import filedialog, messagebox
import datetime
import os
import json
import numpy as np


columns_file = "kpis_columns.json"

# Default email lists
kpis_columns = {
    "columns": [
        "VS.MeanRTWP(dBm)",
        "VS.HSDPA.RAB.SuccEstab.Rate(%)"
        "HSDPA Total Traffic (M Bytes)(MB)"
    ],

}

# Ensure the email file exists and contains valid data
if not os.path.exists(columns_file):
    with open(columns_file, "w") as file:
        json.dump(kpis_columns, file)

# Load email data
with open(columns_file, "r") as file:
    kpis_columns = json.load(file)
    
    
def calculate_ratio(row, new_col, old_col):
    if pd.notna(row[new_col]) and pd.notna(row[old_col]) and row[new_col] != 0:
        ratio = abs((row[new_col] - row[old_col]) / row[new_col]) * 100
        return f"{ratio:.2f}%"
    else:
        return 'N/A'
    
    
    
def go():
    try:
        today_date = datetime.datetime.now().strftime("%Y-%m-%d")
        file_path_1 = file_entry_1.get()
       
        list_columns = kpis_columns.get("columns", [])
        added_columns = ['Date','RNC','Cell ID','Cell Name'	,'NodeB Name','Integrity']

        All_columns = added_columns + list_columns
        
        All_columns.append('VS.Cell.UnavailTime.Sys(s)')
        
        KPIS_df = pd.read_excel(file_path_1, usecols=All_columns)
        
        KPIS_df =  KPIS_df[~KPIS_df['VS.Cell.UnavailTime.Sys(s)'].isin([86400,'86400'])]
         
        KPIS_df['Integrity'] = (KPIS_df['Integrity'] * 100).astype(str) + '%'
        
        unique_dates = KPIS_df['Date'].unique()

        # Sort the dates to ensure chronological order (oldest first)
        unique_dates_sorted = sorted(unique_dates)

        # Assign to variables
        old_date = unique_dates_sorted[0]
        new_date = unique_dates_sorted[1]

        print(f"Old date: {old_date}")
        print(f"New date: {new_date}")

        # Now create the two DataFrames
        KPIS_df_old = KPIS_df[KPIS_df['Date'] == old_date].copy()
        KPIS_df_new = KPIS_df[KPIS_df['Date'] == new_date].copy()
        
    
        KPIS_df_old= KPIS_df_old[['Cell Name']+list_columns]
        
        compare_df = pd.merge(KPIS_df_new, KPIS_df_old, on=['Cell Name'], suffixes=('_new', '_old'),how = 'inner')
        

        status_columns = []  # To keep track of status columns for later removal
        
        for column in list_columns:
            new_col = column + '_new'
            old_col = column + '_old'
            status_col = column + '_status'
            ratio_col = column + '_degradation_ratio'
            
            status_columns.append(status_col)
            status_columns.append(ratio_col)
            
            # Calculate degradation ratio: (new - old) / new
            compare_df[ratio_col] = compare_df.apply(lambda row: calculate_ratio(row, new_col, old_col), axis=1)    
            # Check if column name contains 'db' (case insensitive)
            if 'db' in column.lower():
                # For columns containing 'db': match if new - old > 0
                compare_df[status_col] = np.where(
                    (compare_df[new_col].notna()) & (compare_df[old_col].notna()) & 
                    ((compare_df[new_col] - compare_df[old_col]) > 0),
                    'match', 'mismatch'
                )
            else:
                # For other columns: match if new - old < 0
                compare_df[status_col] = np.where(
                    (compare_df[new_col].notna()) & (compare_df[old_col].notna()) & 
                    ((compare_df[new_col] - compare_df[old_col]) < 0),
                    'match', 'mismatch'
                )
        
        # Remove rows that have ALL status columns as 'mismatch'
        # Create a condition to check if all status columns are 'mismatch' for each row
        mismatch_mask = (compare_df[status_columns] == 'mismatch').all(axis=1)
        compare_df = compare_df[~mismatch_mask]
        
        # Remove all status columns (keep degradation ratio columns)

        
          # First, get all non-KPI columns (base columns)
        base_columns = [col for col in compare_df.columns if not any(kpi in col for kpi in list_columns)]
        
        # Create the new column order
        new_column_order = base_columns.copy()
        
        for column in list_columns:
            # Add the three columns for this KPI in the desired order
            new_column_order.extend([
                column + '_new',
                column + '_old', 
                column + '_degradation_ratio',
                column + '_status'
            ])
        
        # Reorder the DataFrame columns
        compare_df = compare_df[new_column_order]
        
        ### split every column to multiple sheets
        kpis_list_df = []
        
        for column in list_columns:
            cols_to_include = base_columns + [column + '_new', column + '_old', column + '_degradation_ratio',column + '_status']
            target_df = compare_df[cols_to_include]
            target_df =target_df[target_df[column + '_status'] == 'match']
            target_df = target_df.drop(columns=[column + '_status'])
            
            kpis_list_df.append((column, target_df))
            

            
        output_dir = os.path.join(os.getcwd(), f"Output {today_date}")
        os.makedirs(output_dir, exist_ok=True)
        
        with pd.ExcelWriter(os.path.join(output_dir, f"Cells_KPIS_{today_date}.xlsx")) as writer:
            for sheet_name, df in kpis_list_df:
                # Limit sheet name to 31 characters
                safe_sheet_name = sheet_name[:31]
                df.to_excel(writer, sheet_name=safe_sheet_name, index=False)
        

        messagebox.showinfo("Success", "Processing completed successfully!")
        root.destroy()
    except Exception as e:
        messagebox.showerror("Error", str(e))

def start():
    try:
        go()
    except Exception as e:
        messagebox.showerror("Error", str(e))


def cancel():
    if messagebox.askokcancel("Quit", "Do you want to quit?"):
        root.destroy()




def browse_file(entry):
    # Open a file selection dialog
    file_path = filedialog.askopenfilename(title="Select File", filetypes=[("Excel files", "*.xlsx *.xls")])
    if file_path:
        entry.delete(0, customtkinter.END)  # Clear the current content in the entry
        entry.insert(0, file_path)           # Insert the selected file path
        

# Main window setup
customtkinter.set_appearance_mode("dark")
customtkinter.set_default_color_theme("dark-blue")

root = customtkinter.CTk()
root.geometry("570x300")
root.title("Cells KPIs")

# Title Frame
title_frame = customtkinter.CTkFrame(master=root, corner_radius=10)
title_frame.grid(row=0, column=0, columnspan=3, padx=10, pady=10, sticky="ew")
title_label = customtkinter.CTkLabel(
    master=title_frame,
    text="Cells KPIs",
    font=("Roboto", 24, "bold"),
    text_color="orange",
)
title_label.pack(pady=10)

# File Selection Frame
file_selection_frame = customtkinter.CTkFrame(master=root, corner_radius=10)
file_selection_frame.grid(row=1, column=0, columnspan=3, padx=10, pady=10, sticky="ew")
file_selection_frame.columnconfigure((0, 1, 2), weight=1)

# Old File Selection
file_label_1 = customtkinter.CTkLabel(
    file_selection_frame,
    text="Select Cells KPIs sheet:",
    anchor="w",
    font=("Roboto", 16, "bold"),
)
file_label_1.grid(row=0, column=0, padx=20, pady=10, sticky="w")

file_entry_1 = customtkinter.CTkEntry(file_selection_frame, width=400)
file_entry_1.grid(row=1, column=0, padx=10, pady=10, sticky="ew")

browse_button_1 = customtkinter.CTkButton(
    file_selection_frame,
    text="Browse",
    command=lambda: browse_file(file_entry_1),
    width=100,
)
browse_button_1.grid(row=1, column=1, padx=10, pady=10)



# Buttons Frame
button_frame = customtkinter.CTkFrame(master=root, corner_radius=10)
button_frame.grid(row=2, column=0, columnspan=3, padx=10, pady=10, sticky="ew")
button_frame.columnconfigure((0, 1, 2), weight=1)

start_button = customtkinter.CTkButton(
    master=button_frame,
    text="Start",
    command=start,
    corner_radius=8,
    hover_color="#FFC000",
    width=100,
    font=("Roboto", 14, "bold")
)
start_button.grid(row=0, column=0, padx=10, pady=10, sticky="e")

cancel_button = customtkinter.CTkButton(
    master=button_frame,
    text="Cancel",
    command=cancel,
    hover_color="#FF3030",
    width=100,
    font=("Roboto", 14, "bold"),
)
cancel_button.grid(row=0, column=2, padx=10, pady=10, sticky="w")

root.mainloop()