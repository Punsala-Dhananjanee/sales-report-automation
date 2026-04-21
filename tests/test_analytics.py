import pytest
import pandas as pd
from src.analytics import summary_kpis, by_region, by_product, by_salesperson, by_month


@pytest.fixture
def sample_df():
    return pd.DataFrame({
        "Date": pd.to_datetime(["2024-01-01", "2024-01-15", "2024-02-01"]),
        "Region": ["North", "South", "North"],
        "Salesperson": ["Alice", "Bob", "Alice"],
        "Product": ["Laptop", "Mouse", "Laptop"],
        "Category": ["Electronics", "Accessories", "Electronics"],
        "Units_Sold": [2, 10, 3],
        "Unit_Price": [1000.0, 25.0, 1000.0],
        "Cost_Per_Unit": [700.0, 10.0, 700.0],
        "Revenue": [2000.0, 250.0, 3000.0],
        "Total_Cost": [1400.0, 100.0, 2100.0],
        "Profit": [600.0, 150.0, 900.0],
        "Profit_Margin_%": [30.0, 60.0, 30.0],
        "Month": ["2024-01", "2024-01", "2024-02"],
    })


def test_summary_kpis(sample_df):
    kpis = summary_kpis(sample_df)
    assert kpis["Total Revenue"] == pytest.approx(5250.0)
    assert kpis["Total Profit"] == pytest.approx(1650.0)
    assert kpis["Total Transactions"] == 3
    assert kpis["Overall Margin %"] == pytest.approx(1650 / 5250 * 100)


def test_by_region(sample_df):
    result = by_region(sample_df)
    assert "Region" in result.columns
    assert "Revenue" in result.columns
    assert result.iloc[0]["Region"] == "North"   # North has more revenue


def test_by_salesperson(sample_df):
    result = by_salesperson(sample_df)
    assert result.iloc[0]["Salesperson"] == "Alice"


def test_by_product(sample_df):
    result = by_product(sample_df)
    assert result.iloc[0]["Product"] == "Laptop"


def test_by_month(sample_df):
    result = by_month(sample_df)
    assert len(result) == 2
    assert result.iloc[0]["Month"] == "2024-01"


def test_profit_margin_calculation(sample_df):
    result = by_region(sample_df)
    for _, row in result.iterrows():
        expected = (row["Profit"] / row["Revenue"]) * 100
        assert row["Profit_Margin_%"] == pytest.approx(expected)
