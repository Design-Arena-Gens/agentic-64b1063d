import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
import os

# Данные о 5 американских машинах
cars_data = {
    'Марка': ['Ford', 'Chevrolet', 'Tesla', 'Dodge', 'Jeep'],
    'Модель': ['Mustang', 'Corvette', 'Model S', 'Challenger', 'Wrangler'],
    'Год': [2023, 2024, 2023, 2024, 2023],
    'Цена ($)': [45000, 65000, 95000, 52000, 48000],
    'Мощность (л.с.)': [450, 495, 670, 485, 285],
    'Тип двигателя': ['V8', 'V8', 'Электро', 'V8', 'V6']
}

# Создание DataFrame
df = pd.DataFrame(cars_data)

# Расчет средней цены и мощности
df['Средняя цена'] = df['Цена ($)'].mean()
df['Средняя мощность'] = df['Мощность (л.с.)'].mean()

# Сохранение в Excel
output_file = 'usa_cars.xlsx'
df.to_excel(output_file, index=False, sheet_name='Машины США')

# Форматирование Excel файла
wb = load_workbook(output_file)
ws = wb['Машины США']

# Стиль заголовков
header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
header_font = Font(bold=True, color='FFFFFF', size=12)

for cell in ws[1]:
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal='center', vertical='center')

# Автоматическая ширина столбцов
for column in ws.columns:
    max_length = 0
    column_letter = column[0].column_letter
    for cell in column:
        try:
            if len(str(cell.value)) > max_length:
                max_length = len(str(cell.value))
        except:
            pass
    adjusted_width = max_length + 2
    ws.column_dimensions[column_letter].width = adjusted_width

wb.save(output_file)

# Вывод результата
print("=" * 80)
print("РЕЗУЛЬТАТ СКРИПТА - 5 АМЕРИКАНСКИХ МАШИН")
print("=" * 80)
print(df.to_string(index=False))
print("=" * 80)
print(f"\nФайл сохранён: {output_file}")
print(f"Размер файла: {os.path.getsize(output_file)} байт")
print(f"\nСтатистика:")
print(f"  • Средняя цена: ${df['Цена ($)'].mean():,.0f}")
print(f"  • Средняя мощность: {df['Мощность (л.с.)'].mean():.0f} л.с.")
print(f"  • Самая дорогая: {df.loc[df['Цена ($)'].idxmax(), 'Марка']} {df.loc[df['Цена ($)'].idxmax(), 'Модель']}")
print(f"  • Самая мощная: {df.loc[df['Мощность (л.с.)'].idxmax(), 'Марка']} {df.loc[df['Мощность (л.с.)'].idxmax(), 'Модель']}")
print("=" * 80)
