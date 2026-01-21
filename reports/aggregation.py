import pandas as pd
from config.settings import CONTRACTOR_COL, PRODUCT_COL, COUNT_COL


def aggregate_products(df: pd.DataFrame) -> pd.DataFrame:
    return (
        df
        .groupby([CONTRACTOR_COL, PRODUCT_COL])
        .size()
        .reset_index(name=COUNT_COL)
        .sort_values([CONTRACTOR_COL, COUNT_COL], ascending=[True, False])
    )
