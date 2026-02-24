import pandas as pd

file_path = "C:/Users/PC/OneDrive/Desktop/Customer Wise Product Wise Report (3).xlsx"
df = pd.read_excel(file_path)

#ensure columns are numeric
df["Gross Quantity"] = pd.to_numeric(df["Gross Quantity"], errors="coerce")
df["Net Sales Amount -LCY"] = pd.to_numeric(df["Net Sales Amount -LCY"], errors="coerce")

#channels
consumer_channels = [
    "Wholesale - Consumer",
    "General Store",
    "Cosmetic Shop",
    "Modern Trade"
]

pharma_channels = [
    "Pharmacy",
    "Wholesale - Pharma"
    "Missionary / NGO"
]

#filter data, different report for consumer and pharma

consumer_df = df[df["Channel"].isin(consumer_channels)]
pharma_df = df[df["Channel"].isin(pharma_channels)]

#report function

def generate_summary(dataframe):
    summary = dataframe.groupby("Sales Person").agg(
        POB = ("Sales Person", "count"),
        Total_Quantity = ("Gross Quantity", "sum"),
        Total_Sales = ("Net Sales Amount -LCY", "sum")
    ).reset_index()

    total_row = pd.DataFrame({
        "Sales Person": ["TOTAL"],
        "POB": [summary["POB"].sum()],
        "Total_Quantity": [summary["Total_Quantity"].sum()],
        "Total_Sales": [summary["Total_Quantity"].sum()]
    })

    return pd.concat([summary, total_row], ignore_index=True)

#generate the two reports

consumer_report = generate_summary(consumer_df)
pharma_report = generate_summary(pharma_df)

#export

with pd.ExcelWriter("NPD_Report.xlsx") as writer:
    consumer_report.to_excel(writer, sheet_name="Consumer", index=False)
    pharma_report.to_excel(writer, sheet_name="Pharma", index=False)

print("Daily NPD Sales Report generated successfully!")



