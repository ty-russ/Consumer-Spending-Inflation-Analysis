
"""
Wrangling pipeline for:
- CEX Table 1202 (Income before taxes) -> long tidy format
- CPI Excel export (BLS Data Series) -> annual average + YoY inflation
- Median Household Income -> clean Year + value
- Demo merge on a harmonized category
"""

import pandas as pd
import numpy as np
import re
import os

def clean_cex_table1202(xlsx_path: str) -> pd.DataFrame:
    xl = pd.ExcelFile(xlsx_path)
    candidate_sheet = xl.sheet_names[0]
    for s in xl.sheet_names:
        df_prev = xl.parse(s, nrows=50, header=None)
        text = " ".join(df_prev.fillna("").astype(str).values.ravel().tolist()).lower()
        if ("income before taxes" in text) or ("table" in text):
            candidate_sheet = s
            break

    raw = xl.parse(candidate_sheet, header=None)
    header_idx = None
    for i in range(min(30, len(raw))):
        row_str = " ".join(raw.iloc[i].fillna("").astype(str).tolist()).lower()
        if "income before taxes" in row_str:
            header_idx = i
            break
    if header_idx is None:
        header_idx = int(raw.notna().sum(axis=1).idxmax())

    df = xl.parse(candidate_sheet, header=header_idx)
    df = df.loc[:, ~df.columns.astype(str).str.contains("^Unnamed", case=False, na=False)]
    df.columns = [str(c).strip() for c in df.columns]

    if "Income before taxes" in df.columns:
        df = df[~df["Income before taxes"].isna()].copy()
        df = df.rename(columns={"Income before taxes": "Income_Group"})
    else:
        ig_col = [c for c in df.columns if "income" in str(c).lower() and "before" in str(c).lower()]
        if ig_col:
            df = df.rename(columns={ig_col[0]: "Income_Group"})

    df = df[~df["Income_Group"].astype(str).str.contains("Average|All consumer units|Reference|Note", case=False, na=False)]

    non_numeric_cols = ["Income_Group"]
    num_cols = [c for c in df.columns if c not in non_numeric_cols and pd.api.types.is_numeric_dtype(df[c])]
    tidy = df[["Income_Group"] + num_cols].copy().melt(id_vars="Income_Group", var_name="Category", value_name="Expenditure")

    # Year from filename
    m = re.search(r"(20\d{2})", os.path.basename(xlsx_path))
    year_val = int(m.group(1)) if m else None
    tidy["Year"] = year_val

    tidy = tidy.dropna(subset=["Expenditure"])
    tidy = tidy[tidy["Expenditure"] != 0]

    return tidy

def clean_cpi_bls_excel(xlsx_path: str, sheet="BLS Data Series", header_search_rows=100) -> pd.DataFrame:
    # find header row with "Year  Jan Feb ... Annual"
    raw = pd.read_excel(xlsx_path, sheet_name=sheet, header=None)
    header_idx = None
    for i in range(min(header_search_rows, len(raw))):
        row = raw.iloc[i].astype(str).str.lower().tolist()
        if ("year" in row) and any("jan" in c for c in row) and any("annual" in c for c in row):
            header_idx = i
            break
    if header_idx is None:
        raise ValueError("Could not detect header row in CPI file.")

    df = pd.read_excel(xlsx_path, sheet_name=sheet, header=header_idx)
    # Keep Year + months + Annual
    keep_cols = [c for c in df.columns if str(c).strip().lower() in 
                 ['year','jan','feb','mar','apr','may','jun','jul','aug','sep','oct','nov','dec','annual']]
    df = df[keep_cols].copy()

    df['Year'] = pd.to_numeric(df['Year'], errors='coerce')
    df = df.dropna(subset=['Year']).sort_values('Year')

    df['cpi_annual'] = pd.to_numeric(df['Annual'], errors='coerce')
    df = df.dropna(subset=['cpi_annual'])

    df['inflation_rate_pct'] = df['cpi_annual'].pct_change() * 100

    # Category from filename (after first underscore), fallback to basename
    base = os.path.basename(xlsx_path).replace(".xlsx","").strip()
    category = base.split("_", 1)[-1] if "_" in base else base
    df['Category'] = category

    return df[['Year','Category','cpi_annual','inflation_rate_pct']]

def clean_median_income(xlsx_path: str) -> pd.DataFrame:
    xl = pd.ExcelFile(xlsx_path)
    sheet = xl.sheet_names[0]
    raw = xl.parse(sheet)
    year_col = [c for c in raw.columns if 'year' in str(c).lower()]
    income_col = [c for c in raw.columns if 'median' in str(c).lower() and ('income' in str(c).lower() or 'household' in str(c).lower())]
    if not year_col:
        year_col = [raw.columns[0]]
    if not income_col:
        income_col = [raw.columns[1]]
    df = raw[[year_col[0], income_col[0]]].copy()
    df.columns = ['Year', 'Median_Household_Income']
    df['Year'] = pd.to_numeric(df['Year'], errors='coerce')
    df['Median_Household_Income'] = pd.to_numeric(df['Median_Household_Income'], errors='coerce')
    df = df.dropna().astype({'Year':int})
    return df

def harmonize_category(example: str) -> str:
    e = example.lower()
    if any(k in e for k in ['cereal','bakery','bread','baked']):
        return "Cereals and bakery products"
    return example

def demo_merge(cex_tidy: pd.DataFrame, cpi_annual: pd.DataFrame, mhi: pd.DataFrame) -> pd.DataFrame:
    cex_sub = cex_tidy.copy()
    cex_sub['Category_Harmonized'] = cex_sub['Category'].apply(harmonize_category)
    cpi_sub = cpi_annual.rename(columns={'Category':'Category_Harmonized'})
    merged = cex_sub.merge(cpi_sub, on=['Year','Category_Harmonized'], how='left')
    merged = merged.merge(mhi, on='Year', how='left')
    return merged

if __name__ == "__main__":
    cex = clean_cex_table1202("/mnt/data/cu-income-before-taxes-2023.xlsx")
    cex.to_csv("/mnt/data/cex_2023_table1202_long.csv", index=False)

    cpi = clean_cpi_bls_excel("/mnt/data/  CUUR0000SAF111_Cereals and bakery products.xlsx")
    cpi.to_csv("/mnt/data/cpi_cereals_bakery_annual_2015_2025.csv", index=False)

    mhi = clean_median_income("/mnt/data/median_household_income_2015_2024.xlsx")
    mhi.to_csv("/mnt/data/median_household_income_clean.csv", index=False)

    merged = demo_merge(cex, cpi, mhi)
    merged.to_csv("/mnt/data/demo_cex_cpi_merge_2023_cereals.csv", index=False)
    print("Saved cleaned files to /mnt/data")
