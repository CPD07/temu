import pandas as pd
import sqlite3
import os
import re

def parse_price(price_str):
    if pd.isna(price_str):
        return 0.0
    cleaned = str(price_str).replace("\xa0", "").replace(" ", "").replace(",", ".").replace("Ft", "").strip()
    try:
        return float(cleaned)
    except ValueError:
        return 0.0

def convert_csv_to_excel(csv_path, output_excel_path):
    df = pd.read_csv(csv_path)

    price_cols = [
        "retail price total",
        "shipping cost",
        "product tax total",
        "shipping tax total",
        "discount form TEMU"
    ]

    for col in price_cols:
        df[col] = df[col].apply(parse_price) if col in df.columns else 0.0

    df["成本"] = (
        df.get("retail price total", 0.0) +
        df.get("shipping cost", 0.0) +
        df.get("product tax total", 0.0) +
        df.get("shipping tax total", 0.0) -
        df.get("discount form TEMU", 0.0)
    ).fillna(0.0).round(2)

    address_columns = [
        "ship address 1",
        "ship address 2",
        "ship city",
        "ship state",
        "ship postal code (Must be shipped to the following zip code.)",
        "ship country "
    ]
    df["地址"] = df[address_columns].fillna("").astype(str).agg(", ".join, axis=1)

    df = df[~df.get("recipient name", "").astype(str).str.contains(r"\*", regex=True)]

    final_df = pd.DataFrame({
        "地址": df["地址"],
        "姓名": df.get("recipient name", ""),
        "电话": df.get("recipient phone number", ""),
        "邮箱": df.get("virtual email", ""),
        "单号": df.get("order id", ""),
        "产品": df.get("contribution sku", ""),
        "数量": df.get("quantity purchased", 1),
        "成本": df["成本"]
    })

    final_df.to_excel(output_excel_path, index=False)
    return final_df

def extract_base_code(s):
    if pd.isna(s):
        return ""
    s = str(s).strip()
    if not s:
        return ""
    s = s.upper()
    match = re.match(r'^([A-Z-]+?)(\d+)([A-Z]?)', s)
    if match:
        return f"{match.group(1)}{match.group(2)}{match.group(3)}"
    return s

temu_df = convert_csv_to_excel("导出订单.csv", "temu.xlsx")
temu_df['产品'] = temu_df['产品'].fillna("").astype(str).str.strip().str.upper()
temu_df['base_product'] = temu_df['产品'].apply(extract_base_code)

temu_base_df = pd.read_excel('temu_base.xlsx') if os.path.exists('temu_base.xlsx') else pd.DataFrame()
if not temu_base_df.empty:
    temu_base_df['产品'] = temu_base_df['产品'].fillna("").astype(str).str.strip().str.upper()
    temu_base_df['base_product'] = temu_base_df['产品'].apply(extract_base_code)
    temu_base_df["姓名"] = temu_base_df["姓名"].fillna("").str.strip()
    temu_base_df = temu_base_df[temu_base_df["姓名"] != ""]
    temu_base_df = temu_base_df[temu_base_df['单号'].notna() & temu_base_df['单号'].astype(str) != '']

temu_df = temu_df[temu_df['单号'].notna() & temu_df['单号'].astype(str) != '']
if not temu_base_df.empty:
    temu_df = temu_df[~temu_df['单号'].isin(temu_base_df['单号'])]

working_df = pd.DataFrame()
if os.path.exists('temp_working.xlsx'):
    working_df = pd.read_excel('temp_working.xlsx')
    working_df['产品'] = working_df['产品'].fillna("").astype(str).str.strip().str.upper()
    working_df['base_product'] = working_df['产品'].apply(extract_base_code)
else:
    working_df = temu_base_df.copy() if not temu_base_df.empty else pd.DataFrame()

combined_df = pd.concat([working_df, temu_df], ignore_index=True).drop_duplicates(keep='last')

if '标准产品' in combined_df.columns:
    combined_df['标准产品'] = combined_df['标准产品'].fillna("").astype(str).str.strip()
    combined_df['产品'] = combined_df.apply(
        lambda row: row['标准产品'] if row['标准产品'] else row['产品'], axis=1
    )
    combined_df['base_product'] = combined_df['产品'].apply(extract_base_code)

shimo_sheets = pd.read_excel('shimo.xlsx', sheet_name=None)
shimo_combined = pd.concat(shimo_sheets.values(), ignore_index=True)
shimo_combined['SKU'] = shimo_combined['SKU'].fillna("").astype(str).str.strip().str.upper()
shimo_combined['旺达货号'] = shimo_combined.get('旺达货号', '').fillna("").astype(str).str.strip().str.upper()
shimo_combined['base_SKU'] = shimo_combined['SKU'].apply(extract_base_code)
shimo_combined['base_旺达货号'] = shimo_combined['旺达货号'].apply(extract_base_code)

conn = sqlite3.connect(':memory:')
combined_df.to_sql('temu', conn, index=False, if_exists='replace')
shimo_combined.to_sql('shimo', conn, index=False, if_exists='replace')

full_query = '''
    SELECT 
        temu.地址, temu.姓名, temu.电话, temu.邮箱, temu.单号, temu.产品, temu.数量, 
        temu.成本 AS 原始成本, shimo.SKU, 
        shimo."成本价（福林）" AS 福林成本
    FROM temu
    LEFT JOIN shimo
    ON (temu.base_product = shimo.base_旺达货号 OR temu.base_product = shimo.base_SKU)
'''
full_df = pd.read_sql_query(full_query, conn)

full_df['产品'] = full_df.apply(
    lambda row: row['SKU'] if pd.notna(row['SKU']) and row['SKU'] else row['产品'],
    axis=1
)
full_df['成本'] = full_df.apply(
    lambda row: row['福林成本'] if pd.notna(row['福林成本']) else row['原始成本'],
    axis=1
)
full_df = full_df.drop(columns=['SKU', '原始成本', '福林成本', 'base_product'], errors='ignore')

full_df["姓名"] = full_df["姓名"].fillna("").str.strip()
full_df = full_df[full_df["姓名"] != ""]

sales_df = full_df.groupby('产品', as_index=False)['数量'].sum()
sales_df.rename(columns={'数量': '总销售量'}, inplace=True)

cost_df = shimo_combined[['SKU', '成本价（福林）']].dropna()
cost_df.rename(columns={'SKU': '产品', '成本价（福林）': '成本'}, inplace=True)
cost_df['产品'] = cost_df['产品'].fillna("").astype(str).str.strip().str.upper()

top_sellers_df = sales_df.merge(cost_df, on='产品', how='left')
top_sellers_df = top_sellers_df.sort_values(by='总销售量', ascending=False).head(5)

combined_df.to_excel('temp_working.xlsx', index=False)
with pd.ExcelWriter('temu_updated.xlsx', engine='xlsxwriter') as writer:
    full_df.to_excel(writer, sheet_name='全部订单', index=False)
    top_sellers_df.to_excel(writer, sheet_name='热销产品', index=False)

print("操作完成：")
print("1. 原始数据 temu_base.xlsx 未被修改")
print("2. 工作表格已保存为 temp_working.xlsx")
print("3. 最终结果已保存为 temu_updated.xlsx")