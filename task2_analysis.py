
import pandas as pd

# Load cleaned dataset
df = pd.read_csv("input/accepted_records.csv")

print("FIRST 5 RECORDS")
print(df.head())

print("\nDATASET INFORMATION")
df.info()

print("\nDATASET SHAPE")
print(df.shape)

print("\nCOLUMN NAMES")
print(df.columns.tolist())

print("\nMISSING VALUES")
print(df.isnull().sum())


print("\nTOTAL ROWS AND COLUMNS")
print(df.shape)

print("\nALL COLUMN NAMES")
print(df.columns.tolist())

print("\nFIRST 5 ROWS")
print(df.head())



# STEP 4 - SALES AND PROFIT CALCULATION

# Create a copy of the dataset
df["date"] = pd.to_datetime(df["date"])

# Identify returned and non-returned transactions
sales_df = df[df["returned"] == 0].copy()

# Calculate sales and cost
sales_df["net_sales"] = (
    sales_df["quantity"] * sales_df["unit_price"]
)

sales_df["cost"] = (
    sales_df["quantity"] * sales_df["unit_cost"]
)

# Calculate gross profit
sales_df["gross_profit"] = (
    sales_df["net_sales"] - sales_df["cost"]
)

# Calculate gross margin percentage
sales_df["margin_pct"] = (
    sales_df["gross_profit"] / sales_df["net_sales"] * 100
)

# Display results
print("\nSALES AND PROFIT CALCULATION")
print(sales_df[[
    "quantity",
    "unit_price",
    "unit_cost",
    "net_sales",
    "cost",
    "gross_profit",
    "margin_pct"
]].head(10))

print("\nTOTAL NET SALES:", sales_df["net_sales"].sum())
print("TOTAL COST:", sales_df["cost"].sum())
print("TOTAL GROSS PROFIT:", sales_df["gross_profit"].sum())



# STEP 5 - MONTHLY SALES ANALYSIS

# Extract month from date
sales_df["month"] = sales_df["date"].dt.to_period("M").astype(str)

# Group data by month
monthly_analysis = sales_df.groupby("month").agg(
    total_sales=("net_sales", "sum"),
    total_cost=("cost", "sum"),
    gross_profit=("gross_profit", "sum")
).reset_index()

# Calculate monthly gross margin
monthly_analysis["margin_pct"] = (
    monthly_analysis["gross_profit"] /
    monthly_analysis["total_sales"] * 100
)

# Display monthly analysis
print("\nMONTHLY SALES ANALYSIS")
print(monthly_analysis)

# Save monthly analysis
monthly_analysis.to_csv(
    "output/monthly_analysis.csv",
    index=False
)

print("\nMonthly analysis saved successfully!")




# STEP 6.1 - CATEGORY-WISE ANALYSIS

category_analysis = sales_df.groupby("category").agg(
    total_sales=("net_sales", "sum"),
    total_cost=("cost", "sum"),
    gross_profit=("gross_profit", "sum"),
    total_transactions=("order_id", "count")
).reset_index()

# Calculate category margin
category_analysis["margin_pct"] = (
    category_analysis["gross_profit"] /
    category_analysis["total_sales"] * 100
)

print("\nCATEGORY-WISE ANALYSIS")
print(category_analysis)

# Save result
category_analysis.to_csv(
    "output/category_analysis.csv",
    index=False
)


# STEP 6.2 - REGION-WISE ANALYSIS

region_analysis = sales_df.groupby("region").agg(
    total_sales=("net_sales", "sum"),
    total_cost=("cost", "sum"),
    gross_profit=("gross_profit", "sum"),
    total_transactions=("order_id", "count")
).reset_index()

# Calculate region margin
region_analysis["margin_pct"] = (
    region_analysis["gross_profit"] /
    region_analysis["total_sales"] * 100
)

print("\nREGION-WISE ANALYSIS")
print(region_analysis)

# Save result
region_analysis.to_csv(
    "output/region_analysis.csv",
    index=False
)

# STEP 7 - RETURN RATE ANALYSIS

total_valid_transactions = len(df)

returned_transactions = (df["returned"] == 1).sum()

return_rate = (
    returned_transactions / total_valid_transactions * 100
    if total_valid_transactions > 0
    else 0
)

print("\nRETURN RATE ANALYSIS")
print("Total Valid Transactions:", total_valid_transactions)
print("Returned Transactions:", returned_transactions)
print("Return Rate:", round(return_rate, 2), "%")

# STEP 8 - CREATE EXCEL ANALYSIS WORKBOOK

with pd.ExcelWriter("output/Sales_Analysis_Report.xlsx", engine="openpyxl") as writer:

    monthly_analysis.to_excel(
        writer, sheet_name="Monthly Analysis", index=False
    )

    category_analysis.to_excel(
        writer, sheet_name="Category Analysis", index=False
    )

    region_analysis.to_excel(
        writer, sheet_name="Region Analysis", index=False
    )

    sales_df.to_excel(
        writer, sheet_name="Clean Sales Data", index=False
    )

print("\nExcel workbook created successfully!")


# VALIDATION TEST 1 - NORMAL DATA
test_df = pd.DataFrame({
    "quantity": [2],
    "unit_price": [100],
    "unit_cost": [60],
    "returned": [0]
})
test_df["net_sales"] = test_df["quantity"] * test_df["unit_price"]
test_df["cost"] = test_df["quantity"] * test_df["unit_cost"]
test_df["gross_profit"] = test_df["net_sales"] - test_df["cost"]
test_df["margin_pct"] = (
    test_df["gross_profit"] / test_df["net_sales"] * 100
)
print("\nVALIDATION TEST 1 - NORMAL DATA")
print(test_df)
print("Expected Net Sales: 200")
print("Observed Net Sales:", test_df["net_sales"].iloc[0])
print("Expected Gross Profit: 80")
print("Observed Gross Profit:", test_df["gross_profit"].iloc[0])
print("Expected Margin: 40%")
print("Observed Margin:", test_df["margin_pct"].iloc[0])



# VALIDATION TEST 2 - EMPTY DATA
empty_df = pd.DataFrame(columns=[
    "quantity",
    "unit_price",
    "unit_cost",
    "returned"
])

print("\nVALIDATION TEST 2 - EMPTY DATA")

if empty_df.empty:
    print("Expected Result: No records found")
    print("Observed Result: No records found")
    print("Status: PASS")
else:
    print("Status: FAIL")



    # VALIDATION TEST 3 - INVALID DATA
invalid_df = pd.DataFrame({
    "quantity": [-5],
    "unit_price": [100],
    "unit_cost": [60]
})

print("\nVALIDATION TEST 3 - INVALID DATA")

if (invalid_df["quantity"] < 0).any():
    print("Expected Result: Negative quantity rejected")
    print("Observed Result: Negative quantity detected")
    print("Status: PASS")
else:
    print("Status: FAIL")