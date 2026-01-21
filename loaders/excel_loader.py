import pandas as pd
from pathlib import Path


def load_excel(file_path: Path) -> pd.DataFrame:
    if not file_path.exists():
        raise FileNotFoundError(f"Файл не найден: {file_path}")

    return pd.read_excel(file_path)
