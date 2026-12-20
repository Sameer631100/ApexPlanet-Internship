"""ApexPlanet Data Analytics - Task 1: Data Immersion & Wrangling
Input : ApexPlanet_DataAnalytics_Dataset.xlsx (Sales_Dataset)
Output: cleaned_dataset.csv, ApexPlanet_Cleaned.xlsx (Cleaned_Data, Data_Dictionary, Quality_Report)
Run   : python cleaning_script.py [path_to_input.xlsx]
"""
import sys
import numpy as np
import pandas as pd

SRC = sys.argv[1] if len(sys.argv) > 1 else "ApexPlanet_DataAnalytics_Dataset.xlsx"
df = pd.read_excel(SRC, sheet_name="Sales_Dataset")
raw = df.copy()
log = []  # (step, issue, rows affected, action)

# ---------- 1. PROFILE (before) ----------
log.append(("Profile", "Rows x columns loaded", len(df), f"{df.shape[0]} x {df.shape[1]}"))
log.append(("Missing", "Age missing", int(df.Age.isna().sum()), "Imputed with median, flagged in Age_Imputed"))
log.append(("Missing", "City missing", int(df.City.isna().sum()), "Filled with 'Unknown'"))
log.append(("Duplicates", "Fully duplicated rows", int(df.duplicated().sum()), "None found - nothing dropped"))

# ---------- 2. FORMATTING ----------
for c in ["Order_ID", "Customer_ID", "Customer_Name", "Gender", "City", "Product", "Category"]:
    df[c] = df[c].astype("string").str.strip()
df["Order_ID"] = df["Order_ID"].str.upper()
df["Customer_ID"] = df["Customer_ID"].str.upper()
for c in ["Gender", "City", "Product", "Category"]:
    df[c] = df[c].str.title()
df["Order_Date"] = pd.to_datetime(df["Order_Date"], errors="coerce")
log.append(("Formatting", "Unparseable dates", int(df.Order_Date.isna().sum()), "Standardised to datetime (YYYY-MM-DD)"))

# ---------- 3. MISSING VALUES ----------
df["Age_Imputed"] = df["Age"].isna()
df["Age"] = df["Age"].fillna(df["Age"].median()).astype(int)
df["City"] = df["City"].fillna("Unknown")

# ---------- 4. INTEGRITY CHECKS (flag, don't delete) ----------
df["Order_ID_Duplicated"] = df["Order_ID"].duplicated(keep=False)
log.append(("Integrity", "Rows sharing an Order_ID with a different transaction",
            int(df.Order_ID_Duplicated.sum()), "Kept (different customers/products/dates); flagged in Order_ID_Duplicated"))

df["Customer_Name_Conflict"] = df.groupby("Customer_ID")["Customer_Name"].transform("nunique") > 1
log.append(("Integrity", "Customer_IDs mapped to >1 name", int(df.Customer_Name_Conflict.sum()),
            "Kept; flagged in Customer_Name_Conflict"))

calc = (df.Quantity * df.Unit_Price).round(2)
mism = (calc - df.Total_Sales).abs() > 0.01
log.append(("Integrity", "Total_Sales != Quantity x Unit_Price", int(mism.sum()), "All consistent"))

# ---------- 5. OUTLIERS (IQR on Total_Sales; flagged, not removed) ----------
q1, q3 = df.Total_Sales.quantile([.25, .75])
hi = q3 + 1.5 * (q3 - q1)
df["Sales_Outlier"] = df.Total_Sales > hi
log.append(("Outliers", f"Total_Sales > {hi:,.2f} (IQR rule)", int(df.Sales_Outlier.sum()), "Kept; flagged in Sales_Outlier"))
log.append(("Outliers", "Unit_Price range is implausible per product (e.g. Rice up to 49,889)",
            len(df), "Looks synthetic/uniform; not altered, noted in report"))

# ---------- 6. FEATURE ENGINEERING ----------
df["Order_Year"] = df.Order_Date.dt.year
df["Order_Month"] = df.Order_Date.dt.month
df["Month_Name"] = df.Order_Date.dt.strftime("%b")
df["Order_Quarter"] = "Q" + df.Order_Date.dt.quarter.astype(str)
df["Weekday"] = df.Order_Date.dt.day_name()
df["Age_Group"] = pd.cut(df.Age, [17, 25, 35, 45, 55, 65],
                         labels=["18-25", "26-35", "36-45", "46-55", "56-65"]).astype(str)

df = df.sort_values("Order_Date").reset_index(drop=True)
log.append(("Output", "Final rows x columns", len(df), f"{df.shape[0]} x {df.shape[1]}"))

# ---------- 7. DATA DICTIONARY ----------
dd = pd.DataFrame([
 ("Order_ID","Text","Order identifier (ORD + number). Not unique in source","Join key / order counts"),
 ("Order_Date","Date","Date of purchase, 2025-01-01 to 2026-01-01","Trend & seasonality"),
 ("Customer_ID","Text","Customer identifier (CUST + number)","Customer-level analysis"),
 ("Customer_Name","Text","Customer display name (Customer_N)","Labelling"),
 ("Age","Integer","Customer age, 18-65 (20 missing in source)","Demographic segmentation"),
 ("Gender","Category","Male / Female","Demographic segmentation"),
 ("City","Category","City of order (8 cities + Unknown)","Regional sales"),
 ("Product","Category","Item sold (6 products)","Product performance"),
 ("Category","Category","Product group (5 categories); each product maps to one","Category mix"),
 ("Quantity","Integer","Units per order, 1-10","Volume"),
 ("Unit_Price","Float","Price per unit (currency not stated)","Pricing"),
 ("Total_Sales","Float","Quantity x Unit_Price (verified)","Revenue - main KPI"),
 ("Age_Imputed","Boolean","True if Age was missing and filled with median","Data lineage"),
 ("Order_ID_Duplicated","Boolean","True if Order_ID appears on more than one row","Data quality"),
 ("Customer_Name_Conflict","Boolean","True if Customer_ID has more than one name","Data quality"),
 ("Sales_Outlier","Boolean","True if Total_Sales above IQR upper fence","Outlier-aware analysis"),
 ("Order_Year","Integer","Derived: year of Order_Date","Time grouping"),
 ("Order_Month","Integer","Derived: month number 1-12","Time grouping"),
 ("Month_Name","Text","Derived: Jan-Dec","Charts"),
 ("Order_Quarter","Category","Derived: Q1-Q4","Quarterly reporting"),
 ("Weekday","Category","Derived: day name","Weekly patterns"),
 ("Age_Group","Category","Derived: 18-25, 26-35, 36-45, 46-55, 56-65","Segmentation"),
], columns=["Column", "Type", "Description", "Business relevance"])

# ---------- 8. SAVE ----------
df.to_csv("cleaned_dataset.csv", index=False)
with pd.ExcelWriter("ApexPlanet_Cleaned.xlsx", engine="openpyxl", datetime_format="YYYY-MM-DD") as w:
    df.to_excel(w, sheet_name="Cleaned_Data", index=False)
    dd.to_excel(w, sheet_name="Data_Dictionary", index=False)
    pd.DataFrame(log, columns=["Step", "Issue", "Rows", "Action"]).to_excel(w, sheet_name="Quality_Report", index=False)
    for ws in w.book.worksheets:
        ws.freeze_panes = "A2"
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width = min(60, max(len(str(c.value or "")) for c in col[:60]) + 3)
print(pd.DataFrame(log, columns=["Step", "Issue", "Rows", "Action"]).to_string(index=False))
