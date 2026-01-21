import pandas as pd
from pathlib import Path
import re
from openpyxl.utils import get_column_letter

# --------------------
# Конфигурация
# --------------------
INPUT_FILE = Path("data/source.xlsx")
OUTPUT_FILE = Path("data/result.xlsx")

CONTRACTOR_COL = "Контрагент"
PRODUCT_NAME_COL = "Наименование товара"
ARTICLE_COL = "Артикул"
QTY_COL = "Кол-во"
SUM_COL = "Сумма"

# --------------------
# Функция очистки имени листа
# --------------------
def clean_sheet_name(name) -> str:
    name = str(name)
    cleaned = re.sub(r'[\\/*?:\[\]]', '_', name)
    return cleaned[:31]  # Excel ограничение

# --------------------
# Функция автоширины колонок
# --------------------
def autofit_columns(ws):
    for column_cells in ws.columns:
        max_length = 0
        column = get_column_letter(column_cells[0].column)
        for cell in column_cells:
            try:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))
            except:
                pass
        ws.column_dimensions[column].width = max_length + 2

# --------------------
# Загрузка данных
# --------------------
df = pd.read_excel(INPUT_FILE)

# --------------------
# Очистка и нормализация
# --------------------
df[CONTRACTOR_COL] = df[CONTRACTOR_COL].fillna("неизвестный").astype(str).str.strip().str.lower()
df[PRODUCT_NAME_COL] = df[PRODUCT_NAME_COL].fillna("неизвестный").astype(str).str.strip().str.lower()
df[ARTICLE_COL] = df[ARTICLE_COL].fillna("неизвестный").astype(str).str.strip()

# Убираем полные дубликаты
df = df.drop_duplicates(subset=[CONTRACTOR_COL, PRODUCT_NAME_COL, ARTICLE_COL, QTY_COL, SUM_COL])
df = df.sort_values(by=[CONTRACTOR_COL, PRODUCT_NAME_COL])

# --------------------
# Создание отчёта
# --------------------
OUTPUT_FILE.parent.mkdir(parents=True, exist_ok=True)
with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:

    # 1️⃣ Итоги по контрагентам
    df_summary = (
        df.groupby(CONTRACTOR_COL, as_index=False)
        .agg({SUM_COL: "sum"})
        .sort_values(SUM_COL, ascending=False)
    )
    df_summary.to_excel(writer, sheet_name="Итоги по контрагентам", index=False)
    autofit_columns(writer.sheets["Итоги по контрагентам"])

    # 2️⃣ Топ 15 товаров по количеству и сумме
    df_top = (
        df.groupby([PRODUCT_NAME_COL, ARTICLE_COL], as_index=False)
        .agg({QTY_COL: "sum", SUM_COL: "sum"})
        .sort_values([SUM_COL, QTY_COL], ascending=[False, False])
        .head(15)
    )
    df_top.to_excel(writer, sheet_name="Топ товаров", index=False)
    autofit_columns(writer.sheets["Топ товаров"])

    # 3️⃣ Листы по каждому контрагенту
    contractors = df[CONTRACTOR_COL].unique()
    for contractor in contractors:
        df_contr = df[df[CONTRACTOR_COL] == contractor]
        df_agg = (
            df_contr
            .groupby([PRODUCT_NAME_COL, ARTICLE_COL], as_index=False)
            .agg({QTY_COL: "sum", SUM_COL: "sum"})
            .sort_values(QTY_COL, ascending=False)
        )
        sheet_name = clean_sheet_name(contractor)
        df_agg.to_excel(writer, sheet_name=sheet_name, index=False)
        autofit_columns(writer.sheets[sheet_name])

print("Готово! Сначала Итоги по контрагентам и Топ товаров, затем листы по всем контрагентам.")
