#!/usr/bin/env python3
"""Предзагрузочный валидатор XLSX/CSV таблиц карточек, штрихкодов, габаритов и цен для Wildberries и Ozon."""

from __future__ import annotations

import argparse
import csv
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

COLUMN_ALIASES: dict[str, tuple[str, ...]] = {
    'sku': (
        'артикул продавца',
        'артикул поставщика',
        'артикул',
        'offer_id',
        'offerid',
        'vendorcode',
        'vendor_code',
        'sa_name',
    ),
    'barcode': ('баркод', 'штрихкод', 'штрих-код', 'barcode'),
    'title': ('наименование', 'название', 'title', 'name'),
    'price': ('цена', 'цена, ₽', 'розничная цена', 'price'),
    'old_price': ('цена до скидки', 'старая цена', 'old_price', 'oldprice'),
    'length': ('длина, см', 'длина упаковки, см', 'длина', 'length'),
    'width': ('ширина, см', 'ширина упаковки, см', 'ширина', 'width'),
    'height': ('высота, см', 'высота упаковки, см', 'высота', 'height'),
    'weight': ('вес с упаковкой, кг', 'вес, кг', 'вес, г', 'вес', 'weight'),
}


@dataclass(frozen=True)
class Issue:
    row_number: int
    sku: str
    field: str
    level: str  # 'ERROR' | 'WARNING'
    message: str


def normalize_header(value: object) -> str:
    if value is None:
        return ''
    return re.sub(r'\s+', ' ', str(value).strip().lower())


def to_str(value: object) -> str:
    if value is None:
        return ''
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return str(value).strip()
    return str(value).strip()


def parse_number(value: object) -> tuple[float | None, bool]:
    """Возвращает (число, is_present)."""
    raw = to_str(value)
    if not raw:
        return None, False
    cleaned = raw.replace('\u00a0', '').replace(' ', '').replace(',', '.')
    try:
        return float(cleaned), True
    except ValueError:
        return None, True


def is_valid_ean13(code: str) -> bool:
    if len(code) != 13 or not code.isdigit():
        return False
    total = sum((3 if idx % 2 else 1) * int(ch) for idx, ch in enumerate(code[:12]))
    check = (10 - (total % 10)) % 10
    return check == int(code[12])


def map_headers(raw_headers: Iterable[object]) -> dict[str, int]:
    normalized = [normalize_header(item) for item in raw_headers]
    mapping: dict[str, int] = {}
    for canonical, aliases in COLUMN_ALIASES.items():
        for alias in aliases:
            if alias in normalized:
                mapping[canonical] = normalized.index(alias)
                break
    return mapping


def read_table(path: Path, sheet_name: str | None = None) -> tuple[dict[str, int], list[tuple[int, tuple[object, ...]]]]:
    suffix = path.suffix.lower()
    if suffix in ('.xlsx', '.xlsm'):
        wb = load_workbook(path, data_only=True, read_only=True)
        try:
            ws = wb[sheet_name] if sheet_name else wb.active
            rows_iter = enumerate(ws.iter_rows(values_only=True), start=1)
            for row_idx, row in rows_iter:
                header_map = map_headers(row)
                if 'sku' in header_map or 'barcode' in header_map:
                    data_rows = [
                        (idx, r)
                        for idx, r in rows_iter
                        if any(to_str(cell) != '' for cell in r)
                    ]
                    return header_map, data_rows
            raise ValueError(f'Не удалось найти строку заголовков таблицы в файле: {path}')
        finally:
            wb.close()

    if suffix == '.csv':
        raw_text = None
        for encoding in ('utf-8-sig', 'cp1251'):
            try:
                raw_text = path.read_text(encoding=encoding)
                break
            except UnicodeDecodeError:
                continue
        if raw_text is None:
            raise ValueError(f'Не удалось прочитать кодировку CSV-файла: {path}')
        first_line = raw_text.splitlines()[0] if raw_text.splitlines() else ''
        delimiter = ';' if first_line.count(';') > first_line.count(',') else ','
        reader = csv.reader(raw_text.splitlines(), delimiter=delimiter)
        rows = list(reader)
        for row_idx, row in enumerate(rows, start=1):
            header_map = map_headers(row)
            if 'sku' in header_map or 'barcode' in header_map:
                data_rows = [
                    (idx, tuple(r))
                    for idx, r in enumerate(rows[row_idx:], start=row_idx + 1)
                    if any(to_str(cell) != '' for cell in r)
                ]
                return header_map, data_rows
        raise ValueError(f'Не удалось найти строку заголовков CSV в файле: {path}')

    raise ValueError(f'Поддерживаются только .xlsx и .csv файлы (получено: {path.suffix})')


def validate_rows(
    header_map: dict[str, int],
    rows: list[tuple[int, tuple[object, ...]]],
    *,
    min_price: float | None = None,
    max_discount_pct: float | None = None,
) -> tuple[list[Issue], dict]:
    issues: list[Issue] = []
    seen_skus: dict[str, int] = {}
    seen_barcodes: dict[str, int] = {}

    def cell(row: tuple[object, ...], field: str) -> object:
        idx = header_map.get(field)
        if idx is None or idx >= len(row):
            return None
        return row[idx]

    for row_num, row in rows:
        sku = to_str(cell(row, 'sku'))
        sku_label = sku or f'строка {row_num}'

        # 1. SKU
        if not sku:
            issues.append(Issue(row_num, sku_label, 'sku', 'ERROR', 'Не заполнен артикул продавца (SKU / offer_id).'))
        else:
            if sku != str(cell(row, 'sku') or ''):
                issues.append(Issue(row_num, sku, 'sku', 'WARNING', 'Есть лишние пробелы в начале или конце артикула.'))
            if sku in seen_skus:
                issues.append(Issue(row_num, sku, 'sku', 'ERROR', f'Дубликат артикула (впервые встречен в строке {seen_skus[sku]}).'))
            else:
                seen_skus[sku] = row_num

        # 2. Barcode
        if 'barcode' in header_map:
            raw_bc = cell(row, 'barcode')
            bc = to_str(raw_bc)
            if not bc:
                issues.append(Issue(row_num, sku_label, 'barcode', 'ERROR', 'Не заполнен баркод / штрихкод.'))
            elif re.search(r'[eE][+-]?\d+', bc):
                issues.append(Issue(row_num, sku_label, 'barcode', 'ERROR', f'Штрихкод «{bc}» сохранён в экспоненциальной записи Excel (E+). Переформатируйте столбец в текст.'))
            elif not bc.isdigit():
                issues.append(Issue(row_num, sku_label, 'barcode', 'ERROR', f'Штрихкод «{bc}» содержит пробелы или посторонние символы.'))
            else:
                if len(bc) < 8 or len(bc) > 14:
                    issues.append(Issue(row_num, sku_label, 'barcode', 'ERROR', f'Нестандартная длина штрихкода ({len(bc)} цифр, ожидается 8–14).'))
                elif len(bc) == 13 and not is_valid_ean13(bc):
                    issues.append(Issue(row_num, sku_label, 'barcode', 'ERROR', f'Неверная контрольная цифра EAN-13 в штрихкоде «{bc}».'))
                if bc in seen_barcodes:
                    issues.append(Issue(row_num, sku_label, 'barcode', 'ERROR', f'Дубликат штрихкода «{bc}» (впервые в строке {seen_barcodes[bc]}).'))
                else:
                    seen_barcodes[bc] = row_num

        # 3. Price & old_price
        price_val = None
        if 'price' in header_map:
            price_val, price_present = parse_number(cell(row, 'price'))
            if not price_present:
                issues.append(Issue(row_num, sku_label, 'price', 'ERROR', 'Не заполнена цена товара.'))
            elif price_val is None or price_val <= 0:
                issues.append(Issue(row_num, sku_label, 'price', 'ERROR', 'Цена должна быть положительным числом.'))
            elif min_price is not None and price_val < min_price:
                issues.append(Issue(row_num, sku_label, 'price', 'ERROR', f'Цена {price_val:.2f} меньше минимального порога {min_price:.2f}.'))

        if 'old_price' in header_map:
            old_val, old_present = parse_number(cell(row, 'old_price'))
            if old_present and old_val is None:
                issues.append(Issue(row_num, sku_label, 'old_price', 'ERROR', 'Старая цена не является числом.'))
            elif old_val is not None and price_val is not None and price_val > 0:
                if old_val <= price_val:
                    issues.append(Issue(row_num, sku_label, 'old_price', 'WARNING', f'Цена до скидки ({old_val:.2f}) меньше или равна текущей цене ({price_val:.2f}).'))
                elif max_discount_pct is not None and old_val > 0:
                    discount_pct = ((old_val - price_val) / old_val) * 100.0
                    if discount_pct > max_discount_pct:
                        issues.append(Issue(row_num, sku_label, 'old_price', 'WARNING', f'Скидка от старой цены составляет {discount_pct:.1f}% (выше порога {max_discount_pct:.1f}%).'))

        # 4. Dimensions (length, width, height) & weight
        dim_fields = [f for f in ('length', 'width', 'height') if f in header_map]
        if dim_fields:
            present_dims = []
            for f in dim_fields:
                val, present = parse_number(cell(row, f))
                if present:
                    present_dims.append((f, val))
                    if val is None or val <= 0:
                        issues.append(Issue(row_num, sku_label, f, 'ERROR', f'Габарит «{f}» должен быть положительным числом.'))
                    elif val > 300:
                        issues.append(Issue(row_num, sku_label, f, 'WARNING', f'Значение «{f}» = {val:g} подозрительно велико для см (возможно, введены миллиметры).'))
            if 0 < len(present_dims) < len(dim_fields):
                issues.append(Issue(row_num, sku_label, 'dimensions', 'ERROR', 'Заполнены не все габариты (длина / ширина / высота).'))

        if 'weight' in header_map:
            w_val, w_present = parse_number(cell(row, 'weight'))
            if w_present and (w_val is None or w_val <= 0):
                issues.append(Issue(row_num, sku_label, 'weight', 'ERROR', 'Вес должен быть положительным числом.'))

    errors = sum(1 for item in issues if item.level == 'ERROR')
    warnings = sum(1 for item in issues if item.level == 'WARNING')
    summary = {
        'rows_checked': len(rows),
        'columns_detected': sorted(header_map.keys()),
        'errors': errors,
        'warnings': warnings,
    }
    return issues, summary


def write_report_xlsx(issues: list[Issue], summary: dict, output_path: Path) -> None:
    wb = Workbook()
    wb.properties.creator = 'Unitka (rasputaem.ru)'
    header_fill = PatternFill(start_color='EFE7F1', end_color='EFE7F1', fill_type='solid')
    header_font = Font(bold=True, color='351737')

    ws = wb.active
    ws.title = 'Ошибки_и_предупреждения'
    ws.append(['Строка', 'Артикул (SKU)', 'Поле', 'Уровень', 'Описание'])
    for item in issues:
        ws.append([item.row_number, item.sku, item.field, item.level, item.message])
    ws.freeze_panes = 'A2'
    for col_idx in range(1, 6):
        c = ws.cell(row=1, column=col_idx)
        c.fill = header_fill
        c.font = header_font
        max_len = max((len(str(ws.cell(row=r, column=col_idx).value or '')) for r in range(1, ws.max_row + 1)), default=10)
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 4, 12), 72)

    ws_sum = wb.create_sheet('Сводка')
    ws_sum.append(['Показатель', 'Значение'])
    ws_sum.append(['Проверено строк', summary['rows_checked']])
    ws_sum.append(['Распознано полей', ', '.join(summary['columns_detected'])])
    ws_sum.append(['Критических ошибок (ERROR)', summary['errors']])
    ws_sum.append(['Предупреждений (WARNING)', summary['warnings']])
    for col_idx in (1, 2):
        c = ws_sum.cell(row=1, column=col_idx)
        c.fill = header_fill
        c.font = header_font
    ws_sum.column_dimensions['A'].width = 32
    ws_sum.column_dimensions['B'].width = 64
    for r in range(1, ws_sum.max_row + 1):
        ws_sum.cell(row=r, column=2).alignment = Alignment(wrap_text=True)

    brand_cell = ws_sum.cell(
        row=ws_sum.max_row + 2,
        column=1,
        value='Проверено валидатором Unitka — бесплатные инструменты для селлеров: rasputaem.ru/tools/',
    )
    brand_cell.hyperlink = 'https://rasputaem.ru/tools/?utm_source=python_report&utm_medium=tool&utm_campaign=table_validator'
    brand_cell.font = Font(size=10, italic=True, color='5038A6', underline='single')

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description='Валидатор XLSX/CSV таблиц карточек, баркодов, габаритов и цен для Wildberries и Ozon.'
    )
    parser.add_argument('input', type=Path, help='Путь к .xlsx или .csv файлу')
    parser.add_argument('--sheet', type=str, default=None, help='Имя листа для .xlsx')
    parser.add_argument('--min-price', type=float, default=None, help='Минимально допустимая цена (ERROR ниже порога)')
    parser.add_argument('--max-discount-pct', type=float, default=None, help='Максимальная скидка от старой цены, % (WARNING выше порога)')
    parser.add_argument('--report', type=Path, default=None, help='Путь для выгрузки XLSX-отчёта об ошибках')
    args = parser.parse_args(argv)

    header_map, rows = read_table(args.input, sheet_name=args.sheet)
    issues, summary = validate_rows(
        header_map,
        rows,
        min_price=args.min_price,
        max_discount_pct=args.max_discount_pct,
    )

    if args.report:
        write_report_xlsx(issues, summary, args.report)

    print(
        f"Проверено строк: {summary['rows_checked']} | "
        f"ERROR: {summary['errors']} | WARNING: {summary['warnings']}"
    )
    for item in issues[:25]:
        print(f"[{item.level}] строка {item.row_number} ({item.sku}, {item.field}): {item.message}")
    if len(issues) > 25:
        print(f"... и ещё {len(issues) - 25} замечаний (выгрузите через --report)")
    print('Бесплатные калькуляторы и настройка под ваш кабинет: https://rasputaem.ru/tools/')

    return 1 if summary['errors'] > 0 else 0


if __name__ == '__main__':
    raise SystemExit(main())
