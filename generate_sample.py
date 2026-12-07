#!/usr/bin/env python3
"""Генерирует тестовые XLSX и CSV таблицы карточек WB/Ozon для демонстрации валидатора."""

from __future__ import annotations

import csv
from pathlib import Path

from openpyxl import Workbook
from openpyxl.utils import get_column_letter

HEADERS = [
    'Артикул продавца',
    'Наименование',
    'Баркод',
    'Цена',
    'Цена до скидки',
    'Длина, см',
    'Ширина, см',
    'Высота, см',
    'Вес, кг',
]

ERROR_SAMPLE_ROWS = [
    ['ORG-CASE-01', 'Органайзер настольный', '4607001234562', 1490, 2100, 24, 16, 12, 0.45],
    # Ошибка 1: экспоненциальная запись Excel (E+)
    ['THERMO-02', 'Термокружка 450 мл', '4.60E+12', 990, 1450, 21, 9, 9, 0.35],
    # Ошибка 2: дубликат баркода из первой строки + нулевая высота + старая цена меньше текущей
    ['ORG-CASE-DUP', 'Органайзер дубль баркода', '4607001234562', 1650, 1500, 24, 16, 0, 0.45],
    # Предупреждение: габарит 450 в столбце см (похоже на мм) + неверная контрольная цифра EAN-13
    ['STAND-04', 'Подставка для ноутбука', '4607001234560', 2200, 2900, 450, 26, 5, 0.9],
]

CLEAN_CSV_ROWS = [
    ['ORG-CASE-01', 'Органайзер настольный', '4607001234562', 1490, 2100, 24, 16, 12, 0.45],
    ['MUG-BOX-05', 'Кружка керамическая в коробке', '4607001234579', 790, 1190, 14, 12, 12, 0.38],
]


def build_samples(examples_dir: Path) -> None:
    examples_dir.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = 'Карточки'
    ws.append(HEADERS)
    for row in ERROR_SAMPLE_ROWS:
        ws.append(row)
    ws.freeze_panes = 'A2'
    for col_idx in range(1, len(HEADERS) + 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = 22
    wb.save(examples_dir / 'sample_cards_with_errors.xlsx')

    csv_path = examples_dir / 'sample_cards_clean.csv'
    with csv_path.open('w', encoding='utf-8-sig', newline='') as f:
        writer = csv.writer(f, delimiter=';')
        writer.writerow(HEADERS)
        writer.writerows(CLEAN_CSV_ROWS)


if __name__ == '__main__':
    tool_dir = Path(__file__).resolve().parent
    build_samples(tool_dir / 'examples')
    print('Generated sample_cards_with_errors.xlsx and sample_cards_clean.csv')
