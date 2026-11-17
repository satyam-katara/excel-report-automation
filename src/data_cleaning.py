
import logging
import pandas as pd

logger = logging.getLogger("mis_report")


def clean_data(df):
    """
    Validate and transform Superstore data
    for monthly MIS reporting.
    """

    # Work on a copy to preserve original data
    df = df.copy()

    logger.info("Starting data validation...")

    # 1. Check missing values
    missing_values = df.isnull().sum().sum()

    # 2. Check duplicate records
    duplicate_rows = df.duplicated().sum()

    # 3. Check date validity
    invalid_order_dates = df["Order Date"].isna().sum()
    invalid_ship_dates = df["Ship Date"].isna().sum()

    # 4. Check business rules
    invalid_sales = (df["Sales"] <= 0).sum()
    invalid_quantity = (df["Quantity"] <= 0).sum()

    # Display validation results
    logger.info(
        "DATA QUALITY SUMMARY | missing: %s | duplicates: %s | "
        "invalid order dates: %s | invalid ship dates: %s | "
        "invalid sales: %s | invalid quantity: %s",
        missing_values, duplicate_rows, invalid_order_dates,
        invalid_ship_dates, invalid_sales, invalid_quantity,
    )
    if invalid_order_dates or invalid_ship_dates or invalid_sales:
        logger.warning(
            "Invalid rows — order dates: %s, ship dates: %s, sales: %s",
            invalid_order_dates, invalid_ship_dates, invalid_sales,
        )

    # Stop processing if critical issues exist
    if missing_values > 0:
        raise ValueError("Dataset contains missing values.")

    if duplicate_rows > 0:
        raise ValueError("Dataset contains duplicate rows.")

    if invalid_order_dates > 0 or invalid_ship_dates > 0:
        raise ValueError("Dataset contains invalid dates.")

    if invalid_sales > 0 or invalid_quantity > 0:
        raise ValueError("Invalid Sales or Quantity values found.")

    # 5. Create date-based columns
    df["Year"] = df["Order Date"].dt.year
    df["Month"] = df["Order Date"].dt.month
    df["Month Name"] = df["Order Date"].dt.month_name()
    df["Year-Month"] = df["Order Date"].dt.to_period("M")

    logger.info("Data validation completed successfully")
    logger.info("Data transformation completed successfully; final shape: %s", df.shape)

    return df
