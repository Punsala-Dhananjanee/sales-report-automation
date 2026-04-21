import pandas as pd


def summary_kpis(df: pd.DataFrame) -> dict:
    return {
        "Total Revenue": df["Revenue"].sum(),
        "Total Cost": df["Total_Cost"].sum(),
        "Total Profit": df["Profit"].sum(),
        "Overall Margin %": (df["Profit"].sum() / df["Revenue"].sum()) * 100,
        "Total Units Sold": df["Units_Sold"].sum(),
        "Total Transactions": len(df),
        "Avg Order Value": df["Revenue"].mean(),
    }


def by_region(df: pd.DataFrame) -> pd.DataFrame:
    grp = df.groupby("Region").agg(
        Revenue=("Revenue", "sum"),
        Total_Cost=("Total_Cost", "sum"),
        Profit=("Profit", "sum"),
        Units_Sold=("Units_Sold", "sum"),
        Transactions=("Revenue", "count"),
    ).reset_index()
    grp["Profit_Margin_%"] = (grp["Profit"] / grp["Revenue"]) * 100
    return grp.sort_values("Revenue", ascending=False)


def by_salesperson(df: pd.DataFrame) -> pd.DataFrame:
    grp = df.groupby("Salesperson").agg(
        Revenue=("Revenue", "sum"),
        Total_Cost=("Total_Cost", "sum"),
        Profit=("Profit", "sum"),
        Units_Sold=("Units_Sold", "sum"),
        Transactions=("Revenue", "count"),
    ).reset_index()
    grp["Profit_Margin_%"] = (grp["Profit"] / grp["Revenue"]) * 100
    return grp.sort_values("Revenue", ascending=False)


def by_product(df: pd.DataFrame) -> pd.DataFrame:
    grp = df.groupby(["Product", "Category"]).agg(
        Revenue=("Revenue", "sum"),
        Total_Cost=("Total_Cost", "sum"),
        Profit=("Profit", "sum"),
        Units_Sold=("Units_Sold", "sum"),
    ).reset_index()
    grp["Profit_Margin_%"] = (grp["Profit"] / grp["Revenue"]) * 100
    return grp.sort_values("Revenue", ascending=False)


def by_month(df: pd.DataFrame) -> pd.DataFrame:
    grp = df.groupby("Month").agg(
        Revenue=("Revenue", "sum"),
        Total_Cost=("Total_Cost", "sum"),
        Profit=("Profit", "sum"),
        Units_Sold=("Units_Sold", "sum"),
        Transactions=("Revenue", "count"),
    ).reset_index()
    grp["Profit_Margin_%"] = (grp["Profit"] / grp["Revenue"]) * 100
    grp["Revenue_Growth_%"] = grp["Revenue"].pct_change() * 100
    return grp


def top_performers(df: pd.DataFrame, n: int = 5) -> dict:
    return {
        "top_products": by_product(df).head(n),
        "top_salespersons": by_salesperson(df).head(n),
        "top_regions": by_region(df).head(n),
    }
