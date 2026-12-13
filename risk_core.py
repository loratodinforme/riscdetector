"""Ядро RiskDetector: расчёт коэффициентов и классификация.

Логика полностью повторяет исходный проект (Модуль 2):
  Высокий риск : Прибыль/Активы < 0  или  Обязательства/Активы > 0.8
  В зоне риска : 0.5 < Обязательства/Активы <= 0.8
  Стабильно    : остальные случаи
"""
from io import BytesIO

import pandas as pd
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

REQUIRED_COLUMNS = ["Компания", "Активы", "Прибыль", "Обязательства"]
NUMERIC_COLUMNS = ["Оборотный_капитал", "Активы", "Прибыль", "Обязательства", "Выручка"]

STATUS_HIGH = "Высокий риск"
STATUS_MID = "В зоне риска"
STATUS_OK = "Стабильно"
STATUS_BAD_DATA = "Нет данных"
STATUS_ORDER = [STATUS_OK, STATUS_MID, STATUS_HIGH, STATUS_BAD_DATA]

STATUS_COLORS = {  # для Excel (заливка) — совпадают с веб-интерфейсом
    STATUS_OK: "C6EFCE",
    STATUS_MID: "FFEB9C",
    STATUS_HIGH: "FFC7CE",
    STATUS_BAD_DATA: "D9D9D9",
}


class DataError(ValueError):
    """Ошибка во входных данных (понятное пользователю сообщение)."""


def assess_risk(row) -> str:
    """Классификация одной строки (как в исходном проекте)."""
    assets = row["Активы"]
    if pd.isna(assets) or assets <= 0 or pd.isna(row["Обязательства"]) or pd.isna(row["Прибыль"]):
        return STATUS_BAD_DATA

    debt_ratio = row["Обязательства"] / assets
    profitability = row["Прибыль"] / assets

    if profitability < 0 or debt_ratio > 0.8:
        return STATUS_HIGH
    elif debt_ratio > 0.5:
        return STATUS_MID
    else:
        return STATUS_OK


def prepare_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    """Проверяет столбцы, приводит числа к float, считает коэффициенты и статус."""
    df = df.copy()
    df.columns = [str(c).strip().replace(" ", "_") for c in df.columns]
    df = df.rename(columns={"Оборотный_капитал": "Оборотный_капитал"})

    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        raise DataError(
            "В файле не хватает столбцов: " + ", ".join(missing)
            + ". Нужны минимум: " + ", ".join(REQUIRED_COLUMNS) + "."
        )

    df = df.dropna(how="all")
    if df.empty:
        raise DataError("Файл не содержит строк с данными.")

    for col in NUMERIC_COLUMNS:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")

    valid = df["Активы"].notna() & (df["Активы"] > 0)
    df["Закредитованность"] = (df["Обязательства"] / df["Активы"]).where(valid)
    df["ROA"] = (df["Прибыль"] / df["Активы"]).where(valid)
    df["Статус_здоровья"] = df.apply(assess_risk, axis=1)
    return df


def read_table(file_obj, filename: str) -> pd.DataFrame:
    name = (filename or "").lower()
    try:
        if name.endswith(".csv"):
            return pd.read_csv(file_obj, sep=None, engine="python")
        if name.endswith((".xlsx", ".xlsm")):
            return pd.read_excel(file_obj, engine="openpyxl")
    except Exception as exc:  # битый файл
        raise DataError("Не удалось прочитать файл: он повреждён или имеет неверный формат.") from exc
    raise DataError("Поддерживаются файлы .xlsx и .csv.")


def summarize(df: pd.DataFrame) -> dict:
    counts = df["Статус_здоровья"].value_counts().to_dict()
    total = len(df)
    summary = {s: int(counts.get(s, 0)) for s in STATUS_ORDER}
    return {
        "total": total,
        "counts": summary,
        "shares": {s: (summary[s] / total * 100 if total else 0) for s in STATUS_ORDER},
        "avg_debt": float(df["Закредитованность"].mean()) if df["Закредитованность"].notna().any() else None,
        "avg_roa": float(df["ROA"].mean()) if df["ROA"].notna().any() else None,
    }


def build_excel(df: pd.DataFrame) -> bytes:
    """final_report.xlsx с цветной подсветкой статуса."""
    out = df.copy()
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        out.to_excel(writer, index=False, sheet_name="Отчёт")
        ws = writer.sheets["Отчёт"]
        headers = [c.value for c in ws[1]]

        for cell in ws[1]:
            cell.font = Font(bold=True)
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                # защита от формул: текст вида "=1+1" остаётся текстом
                if isinstance(cell.value, str):
                    cell.data_type = "s"
        status_idx = headers.index("Статус_здоровья") + 1
        for r in range(2, ws.max_row + 1):
            cell = ws.cell(row=r, column=status_idx)
            color = STATUS_COLORS.get(cell.value)
            if color:
                cell.fill = PatternFill("solid", start_color=color, end_color=color)
        for name in ("Закредитованность", "ROA"):
            if name in headers:
                idx = headers.index(name) + 1
                for r in range(2, ws.max_row + 1):
                    ws.cell(row=r, column=idx).number_format = "0.0%"
        for i, h in enumerate(headers, start=1):
            longest = max([len(str(h))] + [len(str(c.value)) for c in ws[get_column_letter(i)][1:]])
            ws.column_dimensions[get_column_letter(i)].width = min(longest + 3, 40)
        ws.freeze_panes = "A2"
    return buf.getvalue()


def demo_dataframe() -> pd.DataFrame:
    """Те же данные, что в Модуле 1 исходного проекта."""
    return pd.DataFrame({
        "Компания": ["ООО Вектор", "АО ТехноПром", "ИП Иванов", "ООО Альфа", "ЗАО СтройИнвест"],
        "Оборотный_капитал": [300000, 50000, 120000, 800000, 10000],
        "Активы": [2000000, 1500000, 300000, 3000000, 500000],
        "Прибыль": [200000, -100000, 40000, 450000, -80000],
        "Обязательства": [800000, 1200000, 100000, 900000, 450000],
        "Выручка": [2500000, 400000, 600000, 4000000, 200000],
    })
