import pandas as pd
from config.settings import CONTRACTOR_COL, PRODUCT_COL


def prepare_data(df: pd.DataFrame) -> pd.DataFrame:
    df = df[[CONTRACTOR_COL, PRODUCT_COL]].copy()

    df.dropna(subset=[CONTRACTOR_COL, PRODUCT_COL], inplace=True)

    df[CONTRACTOR_COL] = df[CONTRACTOR_COL].str.strip()
    df[PRODUCT_COL] = df[PRODUCT_COL].str.strip()

    return df
