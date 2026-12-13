"""Модуль 1. Генерация исходной базы данных companies.xlsx."""
from risk_core import demo_dataframe

df = demo_dataframe()
df.to_excel("companies.xlsx", index=False)
print("Файл companies.xlsx успешно создан!")
