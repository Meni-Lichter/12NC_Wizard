import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog
import os
import re
from datetime import datetime
import sys
from collections import OrderedDict

# ---------- REGEX PATTERNS ----------
KEY_REGEX = r"^\d{4} \d{3} \d{5}$" # Matches "1234 567 89123"
VALUE_REGEX = r"^[A-Z]{3,4}\d+$" # Matches "ABC123", "ABCD4567", etc.
# -------------------------
# CONFIRM SELECTED FILES
# -------------------------
def confirm_files(dict_path, price_path):
    """
    Display a confirmation popup showing chosen files.
    """
    msg = f"You selected:\n\n"
    msg += f"Dictionary File:\n{os.path.basename(dict_path)}\n"
    if price_path:
        msg += f"Price File:\n{os.path.basename(price_path)}\n"
    else:
        msg += f"Price File: None (skipped)\n"

    return messagebox.askyesno("Confirm Files", msg)

# -------------------------
# POPUP FOR BULK KEY INPUT
# -------------------------
def get_bulk_keys():
    """
    Opens a topmost window where user pastes bulk key data.
    """
    root = tk.Tk()
    root.withdraw()
    user_input = simpledialog.askstring(
        "Paste Keys",
        "Paste your bulk keys below:",
        parent=root
    )
    if user_input is None:
        return None
    return user_input.strip()

# -------------------------
# PARSE USER BULK INPUT
# -------------------------
def split_bulk_keys(raw_input):
    """
    Parse pasted text into a list of formatted keys.
    Each line starts with a 12-digit number.
    """
    lines = raw_input.strip().splitlines() # Split by lines
    keys_list = []
    incomplete_lines = []

    for line in lines:
        line = line.strip()
        if line == "":
            continue

        # Extract first 12 digits on the line
        match = re.match(r"^(\d{12})", line)
        if match:
            digits_key = match.group(1) # 12 digits
            # Format it as "1234 567 89123"
            formatted_key = f"{digits_key[0:4]} {digits_key[4:7]} {digits_key[7:12]}"
            keys_list.append(formatted_key)
        else:
            incomplete_lines.append(line)

    return keys_list, incomplete_lines

# -------------------------
# CONFIRM PARSED KEYS
# -------------------------
def confirm_keys(keys_list, incomplete_lines):
    """
    Show popup to confirm extracted keys and warn about incomplete lines.
    """
    msg = f"Detected {len(keys_list)} keys:\n\n"
    msg += "\n".join(keys_list[:10])
    if len(keys_list) > 10:
        msg += f"\n... and {len(keys_list) - 10} more."

    if incomplete_lines:
        msg += "\n\n⚠️ Incomplete or invalid lines detected:\n"
        msg += "\n".join(incomplete_lines[:10])

    return messagebox.askyesno("Confirm Parsed Keys", msg)

# -------------------------
# LOAD DICTIONARY FILE
# -------------------------
def load_dictionary(dict_path):
    """
    Loads dictionary Excel from sheet named '12NC_Mapping' into a mapping:
        key → list of values
    Validates key and value formats.
    """
    try:
        # Read only the sheet named '12NC_Mapping'
        df_dict = pd.read_excel(dict_path, sheet_name="12NC_Mapping")
    except PermissionError as e:
        messagebox.showerror(
            "Permission Error",
            f"Could not open the dictionary file due to a permission error:\n\n{e}\n\n"
            "Please close the file if it is open in another program and try again."
        )
        return None
    except ValueError as e: # Sheet not found or file not readable
        messagebox.showerror(
            "Error",
            f"Could not read dictionary file:\n{e}\n\n"
            "Please ensure the file is a valid Excel file and contains a sheet named '12NC_Mapping'."
        )
        return None
    except Exception as e: # Any other read error
        messagebox.showerror(
            "Error",
            f"Could not read dictionary file:\n{e}"
        )
        return None
    
    required_columns = {"12NC", "Mapped Items"}
    if not required_columns.issubset(set(df_dict.columns)):
        messagebox.showerror(
            "Error",
            f"Sheet '12NC_Mapping' must contain columns: {required_columns}"
        )
        return None

    dict_mapping = {}
    invalid_keys = []
    invalid_values = []

    for _, row in df_dict.iterrows():
        key = str(row["12NC"]).strip()

        # validate key format
        if not re.match(KEY_REGEX, key):# Matches "1234 567 89123"
            invalid_keys.append(key)

        values_str = str(row["Mapped Items"]).strip() if not pd.isna(row["Mapped Items"]) else ""
        values_list = [v.strip() for v in values_str.split(",")] if values_str else [] # Split by commas

        for v in values_list:
            if not re.match(VALUE_REGEX, v):# Matches "ABC123", "ABCD4567", etc.
                invalid_values.append(v)

        dict_mapping[key] = values_list 

    errors = []
    if invalid_keys:
        errors.append(f"Invalid keys:\n" + "\n".join(invalid_keys[:10]))
    if invalid_values:
        errors.append(f"Invalid values:\n" + "\n".join(invalid_values[:10]))

    if errors:# If there are any validation errors
        messagebox.showerror("Validation Error", "\n\n".join(errors) + "\n\nPlease check the dictionary file.")
        return None

    return dict_mapping


# -------------------------
# LOAD PRICE FILE
# -------------------------
def load_price_table(price_path):
    """
    Loads optional price file and validates it.
    Returns a DataFrame or None on error.
    """
    if not price_path:
        return None

    try: # Read the price file
        df_price = pd.read_excel(price_path)

    except PermissionError as e: # If file is open in another program
        messagebox.showerror("Permission Error",
            f"Could not open the price file due to a permission error:\n\n{e}\n\n"
            "Please close the file if it is open in another program and try again.")
        return None
    
    except Exception as e: # Any other read error
        messagebox.showerror("Error",
            f"Could not read price file:\n{e}")
        return None
    
    if df_price.empty:
        messagebox.showerror("Error",
            "Price file is empty. Please provide a valid file.")
        return None

    required_columns = {"Commercial Number", "Price"}
    if not required_columns.issubset(df_price.columns):
        messagebox.showerror("Error",
            f"Price file must contain columns: {required_columns}")
        return None

    invalid_values = []
    invalid_prices = []

    for _, row in df_price.iterrows():
        val = str(row["Commercial Number"]).strip()
        if not re.match(VALUE_REGEX, val):# Matches "ABC123", "ABCD4567", etc.
            invalid_values.append(val)

        price = row["Price"]
        if not pd.api.types.is_number(price): # Check if price is a number
            invalid_prices.append(str(price))

    if invalid_values or invalid_prices:
        msg = []
        if invalid_values:
            msg.append("Invalid values:\n" + "\n".join(invalid_values[:10]))
        if invalid_prices:
            msg.append("Invalid prices:\n" + "\n".join(invalid_prices[:10]))
        messagebox.showerror("Validation Error", "\n\n".join(msg) + "\n\nplease check the price file.")
        return None

    return df_price

# -------------------------
# GENERATE FINAL REPORT
# -------------------------
def generate_report(dict_mapping, keys_list, price_df, use_price_file):
    """
    Generates a DataFrame in the format:
    
    Key         Value       Price
    key1
                val1        price1
                val2        price2
    key2
                NO MATCH FOUND
    """
    # Remove duplicates
    unique_keys = list(OrderedDict.fromkeys(keys_list))

    report_data = []
    
    for key in unique_keys:
        # Find matches in the dictionary mapping
        matches = dict_mapping.get(key, [])# If key not found, matches will be empty
        
        if matches:
            # Write key as a heading row
            report_data.append([key, "", ""])
            for val in matches:# Iterate through each value for the key
                # Check if we should use the price file
                if use_price_file:
                    price_row = price_df.loc[price_df['Commercial Number'] == val]
                    if not price_row.empty:
                        price = price_row.iloc[0]['Price']
                    else:
                        price = "NOT FOUND"
                else:
                    price = ""
                
                report_data.append(["", val, price])# Append value and price
        else:
            report_data.append([key, "NO MATCH FOUND", ""])
    
    df_report = pd.DataFrame(report_data, columns=["12NC", "Commercial Numbers", "Price"])
    return df_report


# -------------------------
# SAVE FINAL REPORT
# -------------------------
def save_report(df, output_path):
    """
    Writes the final report to Excel, then informs user
    the folder name and unique key count.
    """
    df.to_excel(output_path, index=False)

    folder_name = os.path.basename(os.path.dirname(output_path))

    messagebox.showinfo(
        "Report Saved",
        f"✅ Report saved in folder: {folder_name}\n\n"
        "File will now open automatically."
    )

# -------------------------
# MAIN PROGRAM
# -------------------------
def main():
    # Force tkinter dialogs on top
    root = tk.Tk()
    root.withdraw()
    root.attributes('-topmost', True)

    # STEP 1: Pick Dictionary File
    dict_path = filedialog.askopenfilename(
        title="Select Dictionary Excel File",
        filetypes=[("Excel files", "*.xlsx *.xls *.xlsm")]
    )
    if not dict_path:
        messagebox.showerror("Aborted", "No dictionary file selected. Exiting.")
        return

    # STEP 2: Pick Price File (Optional)
    price_path = filedialog.askopenfilename(
        title="Select Price Excel File (Optional)",
        filetypes=[("Excel files", "*.xlsx *.xls *.xlsm")]
    )
    if price_path == "":
        price_path = None

    # STEP 3: Confirm files
    confirmed = confirm_files(dict_path, price_path)
    if not confirmed:
        messagebox.showinfo("Aborted", "Process aborted by user.")
        return

    # STEP 4: Load dictionary
    dict_mapping = load_dictionary(dict_path)
    if dict_mapping is None:
        return

    # STEP 5: Load price table
    if price_path:
        price_df = load_price_table(price_path)
        if price_df is None:
            # user asked for a price file but it couldn't be loaded
            messagebox.showerror(
                "Aborted",
                "Price file was selected but could not be loaded or validated. Exiting."
            )
            return    
        use_price_file = True
    else:
        price_df = None
        use_price_file = False

    # STEP 5: Get bulk keys input
    raw_input = get_bulk_keys()
    if raw_input is None or raw_input == "":
        messagebox.showerror("Aborted", "No keys entered. Exiting.")
        return

    # STEP 6: Split and parse keys
    keys_list, incomplete_lines = split_bulk_keys(raw_input)

    if not keys_list:
        messagebox.showerror("Error", "No valid keys detected. Exiting.")
        return

    # STEP 7: Confirm extracted keys
    confirmed_keys = confirm_keys(keys_list, incomplete_lines)
    if not confirmed_keys:
        messagebox.showinfo("Aborted", "Process aborted by user.")
        return
    

    try:
        # Get folder of dictionary file
        folder = os.path.dirname(dict_path)

        # Create a timestamp
        timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M")

        # Build informative report name
        file_name = f"12NC_Wizard_Final_Report_{timestamp}.xlsx"

        # Full output path
        output_path = os.path.join(folder, file_name)

        # Generate report
        df_report = generate_report(dict_mapping, keys_list, price_df, use_price_file)

        # Save report
        save_report(df_report, output_path)

        # --- Open the file automatically ---
        try:
           os.startfile(output_path)
        except Exception as e:
            root = tk.Tk()
            root.withdraw()
            root.attributes("-topmost", True)
            messagebox.showerror(
                "Error Opening File",
                f"The report was saved successfully, but could not be opened automatically:\n\n{e}"
            )
            root.destroy()
            sys.exit(1)

    except Exception as e:
        # SHOW ERROR MESSAGE
        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        messagebox.showerror(
            "Error",
            f"❌ An error occurred:\n\n{str(e)}\n\nThe program is being closed due to this error."
        )
        root.destroy()
        sys.exit(1)

if __name__ == "__main__":
    main()
