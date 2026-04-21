import pandas as pd
from pathlib import Path


def load_sales_data(filepath: str) -> pd.DataFrame:
    """Load and validate sales data from CSV or Excel."""
    path = Path(filepath)

    if not path.exists():
        raise FileNotFoundError(f"Data file not found: {filepath}")

    if path.suffix == ".csv":
        df = pd.read_csv(filepath, parse_dates=["Date"])
    elif path.suffix in (".xlsx", ".xls"):
        df = pd.read_excel(filepath, parse_dates=["Date"])
    else:
        raise ValueError(f"Unsupported file format: {path.suffix}")

    required_columns = [
        "Date", "Region", "Salesperson", "Product",
        "Category", "Units_Sold", "Unit_Price", "Cost_Per_Unit"
    ]
    missing = [col for col in required_columns if col not in df.columns]
    if missing:
        raise ValueError(f"Missing required columns: {missing}")

    df["Revenue"] = df["Units_Sold"] * df["Unit_Price"]
    df["Total_Cost"] = df["Units_Sold"] * df["Cost_Per_Unit"]
    df["Profit"] = df["Revenue"] - df["Total_Cost"]
    df["Profit_Margin_%"] = (df["Profit"] / df["Revenue"]) * 100
    df["Month"] = df["Date"].dt.to_period("M").astype(str)

    return df
