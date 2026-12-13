"""Модуль 2 (консольный режим). Читает companies.xlsx -> final_report.xlsx.

Работает как и раньше, без веба: python analyze.py
"""
import pandas as pd

from risk_core import build_excel, prepare_dataframe

df = prepare_dataframe(pd.read_excel("companies.xlsx"))

with open("final_report.xlsx", "wb") as f:
    f.write(build_excel(df))

print("Успех! Анализ завершён. Итоговый отчёт сохранён в 'final_report.xlsx'")
