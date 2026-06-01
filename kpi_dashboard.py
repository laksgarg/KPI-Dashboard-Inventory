import pandas as pd
import numpy as np
import os
import glob
from datetime import date, datetime
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter


# =========================================================
# BASE DIRECTORY
# =========================================================
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
print("base dir: ", BASE_DIR)

# =========================================================
# SOURCE FILES
# =========================================================
SOURCE_FILES = {
    "facc_india": os.path.join(BASE_DIR, "FACC", "BUP_Analysis_Nov to Apr 2026.xlsx"),
    "facc_all_india": os.path.join(BASE_DIR,"FACC","FACC formulated file.xlsx"),
    "freight_folder": os.path.join(BASE_DIR,"Freight_sales"),
    "freight_final_sales": glob.glob(os.path.join(BASE_DIR, "Freight_sales", "Final Sales*.xlsx"))[0],
    "fill_rate":   max(glob.glob(os.path.join(BASE_DIR, "Fill_rate", "WK*.xlsx")), key=os.path.getmtime),
    "fill_rate_chhl":   max(glob.glob(os.path.join(BASE_DIR, "Fill_rate", "Primary Mapping*.xls*")), key=os.path.getmtime),
    "o2d_tat":      max(glob.glob(os.path.join(BASE_DIR, "O2D TAT", "QC TAT*.xls*")), key=os.path.getmtime)
}

# =========================================================
# OUTPUT FILE
# =========================================================
OUTPUT_FILE = os.path.join(
    BASE_DIR,
    "Collated_KPI_Output.xlsx"
)

TODAY = pd.Timestamp(date.today())

print("files loaded and set!")

# =========================================================
# COLUMN MAPPINGS
# (Keep empty if all columns required)
# =========================================================
FACC_INDIA_COLS = {
    "SLT":        "SLT",
    "KAM":        "KAM",
    "Combo":      "Combo",
    "Month":      "Month",
    "Customer":   "Customer",
    "Model":      "Model",
    "BU":         "BU",
    "Channel":    "Channel",
    "MCSI Rs.":   "MCSI Rs.",
    "BUP QTY":    "BUP QTY",
    "ASP QTY":    "ASP QTY",
    "BUP Val":    "BUP Val",
    "ASP Val":    "ASP Val",
    "Billed QTY": "Billed QTY",
    "Billed Val": "Billed Val"
}

FACC_ALL_INDIA_COLS = {
    # "Old Column Name": "New Column Name"
    "Market":       "Market",
    "Year":       "Year",
    "Month":       "Month",
    "LAG":       "LAG",
    "BU":       "BU",
    "DmdUnit":       "SKU",
    "Bias Category(QTY)":       "Status",
    "Total USP Fcst":       "Forecast QTY",
    "Requested qty":        "Billed Qty",
    "AE USP Fcst RDD":      "Abs error",
    "FA USP Fcst RDD":      "Forecast Acc"
}

FREIGHT_WMS_COLS = {
    "Customer Reference" :    "Del No.",
    "Origin" :                "WH",
    "Destination" :           "Destination",
    "LR Number" :             "LR Num",
    "Invoice / STN" :         "STN",
    "Origin.1" :              "WH Name",
    "Channel Type" :          "Channel",
    "Consignee" :             "Customer Name",
    "FTL /LTL" :              "FTL/PTL",
    "Billing Amount" :        "DBS Charges", 
    "Month":                  "Month"
}

FINAL_SALES_COLS = {
    "Delivery":                 "Del No.",
    "Bill Value in Mn":         "Bill Value(mn)",
    "Document Currency":        "Currency",
    "Material":                 "SKU",
    "SAG":                      "SAG",
    "BG":                       "BG",
    "CTN":                      "CTN",
    "Description":              "SKU Desc",
    "Branch Name":              "Branch"      
}

FILL_RATE_COLS = {
    "Sales Order Number" :              "Sales_order_no",
    "Plant Name":                       "Plant",
    "Bucket New":                       "Bucket new",
    "Supply_Centre":                    "Supply_centre",
    "Material No":                      "SKU",
    "Material Desc":                    "SKU_Desc",
    "Bucket New":                       "Bucket new",
    "Material":                         "Material",
    "Price Reference Material":         "9NC",
    "Reason for Rejection":             "Reason for Rejection",
    "Reason for Rejection Change Log":  "Reason for Rejection Change Log",
    "Total Requested Quantity":         "Total Req qty",
    "Total Quantity in Pieces Delivered On Time":    "Qty delivered On Time",
    "Order Creation Date":               "Order creation Date",
    "Actual DD":                         "Actual DD",
    "New RDD (DEL03/Window)":            "New RDD (DEL03/Window)",
    "Philips Calendar - Year":           "Year",
    "Philips Calendar - Week":           "Week",
    "Philips Calendar - Month":          "Month",
    "Soldtoparty":                       "SoldToParty",
    "Business Group":                    "Business Group",
    "Business Unit":                     "BU",
    "Customer IKA Level 3 - Mapped":     "Customer Name",
    "R_OTIF":                            "R_OTIF",
    "StorageLocation":                   "SLoc",
}

SOLD_VS_CHHL_COLS = {
    "Customer Numbers":     "SoldToParty",
    "Chhl":                 "Channel",
}

WAREHOUSE_MAPPING = {
    "IN01": "Gurgaon",
    "IN02": "Mumbai",
    "IN03": "Chennai",
    "IN04": "Kolkata",
    "IN05": "Bangalore",
    "IN06": "Ahmedabad",
    "IN07": "Hyderabad",
    "IN08": "Cochin",
    "IN09": "Jaipur",
    "IN10": "Guwahati",
    "IN11": "Zirakpur",
    "IN12": "Lucknow",
    "IN13": "Patna",
    "IN14": "Indore",
}

# =========================================================
# GENERIC FILE READER
# =========================================================
def read_file(path, col_map=None, sheet=None, date_cols=None, header=0):

    if not os.path.exists(path):
        print(f"[WARN] File not found: {path}")
        return pd.DataFrame()

    ext = os.path.splitext(path)[1].lower()

    # Read file
    if ext == ".csv":
        df = pd.read_csv(path)

    else:
        if sheet:
            df = pd.read_excel(
                path,
                sheet_name=sheet,
                header=header,
                dtype=None
            )
        else:
            df = pd.read_excel(
                path,
                header=header,
                dtype=None
            )

    # Clean column names
    df.columns = df.columns.astype(str).str.strip()

    print(f"\nLoaded file: {os.path.basename(path)}")
    print(f"Rows: {len(df):,}")
    print("Columns:", list(df.columns))

    # Rename columns if mapping provided
    if col_map and len(col_map) > 0:

        available = {
            k: v for k, v in col_map.items()
            if k in df.columns
        }

        missing = [
            k for k in col_map
            if k not in df.columns
        ]

        if missing:
            print(f"[WARN] Missing columns: {missing}")

        df = df[list(available.keys())].rename(columns=available)

    # Parse date columns
    if date_cols:
        for col in date_cols:
            if col in df.columns:
                df[col] = pd.to_datetime(
                    df[col],
                    errors="coerce",
                    dayfirst=True
                )

    return df

# =========================================================
# STATUS FUNCTION
# =========================================================
def get_status(actual, forecast):

    if pd.isna(actual) or pd.isna(forecast):
        return "Unknown"

    if actual < forecast:
        return "OverForecast"

    elif actual == forecast:
        return "Exact"

    else:
        return "UnderForecast"

# =========================================================
# METRIC CALCULATION
# =========================================================
# def calculate_forecast_metrics(df):

    df["Channel"] = df["Channel"].apply(
        lambda x: "Quick commerce"
        if str(x).lower().startswith("quick")
        else x
        )

    # -----------------------------------------------------
    # Convert numeric columns
    # -----------------------------------------------------
    numeric_cols = [
        "BUP QTY",
        "ASP QTY",
        "Billed QTY"
    ]

    for col in numeric_cols:
        df[col] = pd.to_numeric(
            df[col],
            errors="coerce"
        ).fillna(0)

    # =====================================================
    # BUP CALCULATIONS
    # =====================================================
    df["Error Qty (BUP)"] = (
        df["Billed QTY"] - df["BUP QTY"]
    ).abs()

    df["Error Val (BUP)"] = (
        df["Billed Val"] - df["BUP Val"]
    ).abs()

    df["Error % (BUP)"] = (
        df["Error Qty (BUP)"] /
        df["Billed QTY"].replace(0, pd.NA)
    ).fillna(0) * 100

    df["Accuracy (BUP)"] = (
        1 - (df["Error % (BUP)"] / 100)
    ) * 100

    df["Shahid's/ GLobal Formula (BUP)"] = (
        df["Accuracy (BUP)"]
    ).clip(lower=0)

    df["Status (BUP)"] = df.apply(
        lambda row: get_status(
            row["Billed QTY"],
            row["BUP QTY"]
        ),
        axis=1
    )

    # =====================================================
    # ASP CALCULATIONS
    # =====================================================
    df["Error Qty (ASP)"] = (
        df["Billed QTY"] - df["ASP QTY"]
    ).abs()

    df["Error Val (ASP)"] = (
        df["Billed Val"] - df["ASP Val"]
    ).abs()

    df["Error % (ASP)"] = (
        df["Error Qty (ASP)"] /
        df["Billed QTY"].replace(0, pd.NA)
    ).fillna(0) * 100

    df["Accuracy (ASP)"] = (
        1 - (df["Error % (ASP)"] / 100)
    ) * 100

    df["Shahid's/ GLobal Formula (ASP)"] = (
        df["Accuracy (ASP)"]
    ).clip(lower=0)

    df["Status (ASP)"] = df.apply(
        lambda row: get_status(
            row["Billed QTY"],
            row["ASP QTY"]
        ),
        axis=1
    )

    return df

# =========================================================
# EXCEL FORMATTING
# =========================================================
def format_excel_sheet(ws):

    # -----------------------------------------------------
    # Header Styling
    # -----------------------------------------------------
    header_fill = PatternFill(
        start_color="000000",
        end_color="000000",
        fill_type="solid"
    )

    header_font = Font(
        color="FFFFFF",
        bold=True
    )

    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )

    # -----------------------------------------------------
    # Apply header formatting
    # -----------------------------------------------------
    for cell in ws[1]:

        cell.fill = header_fill
        cell.font = header_font
        cell.border = thin_border
        cell.alignment = Alignment(
            horizontal="center",
            vertical="center"
        )

    # -----------------------------------------------------
    # Format all cells
    # -----------------------------------------------------
    for row in ws.iter_rows():

        for cell in row:

            cell.border = thin_border

            # Right align numbers
            if isinstance(cell.value, (int, float)):
                cell.alignment = Alignment(
                    horizontal="right"
                )

    # -----------------------------------------------------
    # Auto column width
    # -----------------------------------------------------
    for column_cells in ws.columns:

        length = max(
            len(str(cell.value)) if cell.value else 0
            for cell in column_cells
        )

        adjusted_width = length + 3

        ws.column_dimensions[
            get_column_letter(column_cells[0].column)
        ].width = adjusted_width

    # -----------------------------------------------------
    # Freeze top row
    # -----------------------------------------------------
    ws.freeze_panes = "A2"

def collate_freight_wms_files(wh_folder_path, sheet_name = None, header=0):
        # Get all Excel files
    excel_files = glob.glob(os.path.join(wh_folder_path, "*.xls*"))

    # Empty list to store data
    all_data = []

    # Loop through files
    for file in excel_files:

        try:
            # Read only "Secondary-TPT" sheet
            df = pd.read_excel(file, sheet_name=sheet_name, header=header, usecols=list(FREIGHT_WMS_COLS.keys()), dtype={"Month": str})

            # Optional: add source filename
            df["Source_File"] = os.path.basename(file)
            # print(df.head)

            # Append to list
            all_data.append(df)

            print(f"Processed: {os.path.basename(file)}")

        except Exception as e:
            print(f"Skipped {os.path.basename(file)} : {e}")

    # Combine all data
    final_df = pd.concat(all_data, ignore_index=True)
    # final_df = final_df[final_df["Origin"].notna()]
    final_df = final_df[list(FREIGHT_WMS_COLS.keys())].rename(columns=FREIGHT_WMS_COLS)
    final_df = final_df[final_df["Del No."].notna() & 
            (final_df["Del No."].astype(str).str.strip() != "") & 
            (final_df["Del No."].astype(str).str.strip() != "0")]
    # final_df["Month"] = pd.to_datetime(final_df["Month"].astype(str).str.strip(), errors="coerce").dt.strftime("%#m/%#d/%Y")
    month_num = pd.to_numeric(final_df["Month"], errors="coerce")

    final_df["Month"] = np.where(
        month_num.notna(),
        pd.to_datetime(month_num, origin="1899-12-30", unit="D", errors="coerce"),
        pd.to_datetime(final_df["Month"], errors="coerce")
    )

    final_df["Month"] = pd.to_datetime(final_df["Month"]).dt.strftime("%#m/%#d/%Y")
    return final_df

def map_consignee_to_warehouse(consignee_value):
    
    if pd.isna(consignee_value):
        return "UNKNOWN"

    consignee_upper = str(consignee_value).upper()

    for code, city in WAREHOUSE_MAPPING.items():
        if city.upper() in consignee_upper:
            return f"{code}-{city}"

    return "UNKNOWN"   # No city matched

def convert_to_date(val):
    """Handle both raw yyyymmdd numbers and already-parsed Timestamps"""
    if pd.isna(val):
        return None
    if isinstance(val, pd.Timestamp):
        return val.strftime('%d-%m-%Y')
    try:
        return pd.to_datetime(str(int(float(val))), format='%Y%m%d').strftime('%d-%m-%Y')
    except:
        return val  # already a string like '10-04-2026', leave as is


# =========================================================
# MAIN FUNCTION
# =========================================================
def main():

    print("\n[1/2] Reading source files...")

    # -----------------------------------------------------
    # FACC INDIA
    # -----------------------------------------------------
    facc_india_df = read_file(SOURCE_FILES["facc_india"], FACC_INDIA_COLS, sheet="Data", header=1)
    # facc_india_df = calculate_forecast_metrics(facc_india_df)
    print(f"FACC India rows: {len(facc_india_df):,}")


    # -----------------------------------------------------
    # FACC ALL INDIA
    # -----------------------------------------------------
    facc_all_india_df = read_file(SOURCE_FILES["facc_all_india"], FACC_ALL_INDIA_COLS, header=2)

    print(f"FACC All India rows: {len(facc_all_india_df):,}")

    # -----------------------------------------------------
    # FREIGHT % SALES
    # -----------------------------------------------------

    wh_folder_path = os.path.join(SOURCE_FILES["freight_folder"],"WH")
    freight_wms_collated_df = collate_freight_wms_files(wh_folder_path, sheet_name="Secondary -TPT", header=5)
    print("freight cols: ", freight_wms_collated_df.columns)
    freight_wms_collated_df = freight_wms_collated_df[freight_wms_collated_df["WH"].notna()]
    
    freight_wms_collated_df = freight_wms_collated_df[freight_wms_collated_df["Channel"]!="Service"]

    freight_sales_df = read_file(SOURCE_FILES["freight_final_sales"], FINAL_SALES_COLS, header=1)
    freight_sales_df["SKU"] = freight_sales_df["SKU"].fillna(0).astype(int).astype("string")

    print("freight df: ", freight_wms_collated_df.columns)
    print("Sales df: ", freight_sales_df.columns)

    freight_wms_collated_df["Del No."] = freight_wms_collated_df["Del No."].fillna(0).astype(int).astype(str)
    freight_sales_df["Del No."] = freight_sales_df["Del No."].fillna(0).astype(int).astype(str)
    # freight_sales_df["LR Num"] = freight_sales_df["LR Num"].fillna(0).astype(int).astype(str)

    # Get values from sales_df into freight_df using Del No.
    freight_final_df = freight_wms_collated_df.merge(freight_sales_df, on="Del No.", how="left")
    print("freight and Sales df: ", freight_final_df.columns)
    freight_final_df["LR Num"] = freight_final_df["LR Num"].fillna(0).astype(str)
    freight_final_df["ChannelName"] = freight_final_df["Channel"].astype(str).str.split("|").str[-1]

    # -----------------------------------------------------
    # FILL RATE %
    # -----------------------------------------------------

    fill_rate_df = read_file(SOURCE_FILES["fill_rate"], FILL_RATE_COLS,sheet="Sheet1")
    fill_rate_df["SKU"] = fill_rate_df["SKU"].fillna(0).astype(int).astype("string")
    fill_rate_df["SoldToParty"] = fill_rate_df["SoldToParty"].fillna(0).astype(int).astype("string")

    fill_rate_chhl_df = read_file(SOURCE_FILES["fill_rate_chhl"], SOLD_VS_CHHL_COLS, sheet="CUS_DATA")
    fill_rate_chhl_df["SoldToParty"] = fill_rate_chhl_df["SoldToParty"].fillna(0).astype(int).astype("string")
    lookup_chhl = fill_rate_chhl_df.drop_duplicates("SoldToParty").set_index("SoldToParty")["Channel"]
    fill_rate_df["Channel"] = fill_rate_df["SoldToParty"].map(lookup_chhl).fillna(0)
    fill_rate_df = fill_rate_df[fill_rate_df["Month"].notna()]
    fill_rate_df["Plant"] = fill_rate_df["Plant"].apply(map_consignee_to_warehouse)

    # Step 1: Convert date columns properly
    date_cols = ['Order creation Date', 'Actual DD', 'New RDD (DEL03/Window)']

    for col in date_cols:
        fill_rate_df[col] = fill_rate_df[col].apply(convert_to_date)

    # Step 2: Calculate difference
    fill_rate_df['New Delivery Window (days)'] = (
        pd.to_datetime(fill_rate_df['New RDD (DEL03/Window)'], format='%d-%m-%Y', errors='coerce') -
        pd.to_datetime(fill_rate_df['Order creation Date'], format='%d-%m-%Y', errors='coerce')
    ).dt.days

    print(fill_rate_df[['Order creation Date', 'New RDD (DEL03/Window)', 'New Delivery Window (days)']].head())

    # -----------------------------------------------------
    # O2D TAT
    # -----------------------------------------------------

    o2d_tat_df = pd.read_excel(SOURCE_FILES["o2d_tat"],sheet="Data")


    # =====================================================
    # WRITE OUTPUT
    # =====================================================
    print(f"\n[2/2] Writing output file...")

    with pd.ExcelWriter(OUTPUT_FILE, engine="xlsxwriter",  datetime_format="dd-mm-yyyy") as writer:
        facc_india_df.to_excel(writer, sheet_name="FACCIndia", index=False),
        facc_all_india_df.to_excel(writer, sheet_name="FACCAllIndia", index=False),
        # freight_wms_collated_df.to_excel(writer, sheet_name="Freight_wms", index=False)
        # freight_sales_df.to_excel(writer, sheet_name="Final_sales", index=False)
        freight_final_df.to_excel(writer, sheet_name="Freight_sales_final", index=False),
        fill_rate_df.to_excel(writer, sheet_name="Fill_Rate", index=False)
        o2d_tat_df.to_excel(writer, sheet_name="O2D TAT", index=False)

    # Save workbook
    wb = load_workbook(OUTPUT_FILE)
    wb.save(OUTPUT_FILE)


    # =====================================================
    # APPLY FORMATTING
    # =====================================================
    wb = load_workbook(OUTPUT_FILE)

    for sheet in wb.sheetnames:
        ws = wb[sheet]
        format_excel_sheet(ws)

    wb.save(OUTPUT_FILE)

    # =====================================================
    # FINAL LOGS
    # =====================================================
    print("\n✅ Done!")
    print(f"Output saved at:\n{OUTPUT_FILE}")

    print("\nSheets created:")
    for sheet in wb.sheetnames:
        print(f"• {sheet}")

# =========================================================
# RUN
# =========================================================
if __name__ == "__main__":
    main()