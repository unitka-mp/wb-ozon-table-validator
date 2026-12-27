# wb-ozon-table-validator

Лёгкий Python-валидатор от **Unitka** ([rasputaem.ru](https://rasputaem.ru/)) для проверки XLSX- и CSV-таблиц карточек, штрихкодов, габаритов и цен **до загрузки** в кабинеты Wildberries и Ozon.

Подробный разбор частых ошибок и границ между автопроверками через API и ручным контролем:
- Бесплатные браузерные калькуляторы: [rasputaem.ru/tools/](https://rasputaem.ru/tools/)
- Статья: [Проверка таблиц карточек и контроль цен на Wildberries и Ozon: что проверить до загрузки и через API](https://rasputaem.ru/articles/proverka-tablic-kartochek-i-cen-wb-ozon/)
- Раздел автоматизации: [Прикладные инструменты Unitka для селлеров](https://rasputaem.ru/automation/)
- Telegram-канал: [@unitka_mp](https://t.me/unitka_mp)
- Канал в MAX: [Unitka в MAX](https://max.ru/join/EYiGZskiJbJiX0YQHtldMSw6V9BsBHj5U02cz152ueg)

## Что проверяет скрипт

- **Артикулы (SKU / `offer_id` / `vendorCode`):** пустые значения, дубликаты внутри файла, лишние пробелы по краям.
- **Штрихкоды (баркоды):** случайная экспоненциальная запись Excel (`4.60E+12`), пробелы/нецифровые символы, нестандартная длина, контроль дубликатов и проверка контрольной цифры **EAN-13**.
- **Габариты и вес:** нулевые или отрицательные значения, неполная тройка `длина / ширина / высота`, подозрительно большие числа в столбце сантиметров (`> 300`, когда по ошибке вводят миллиметры).
- **Цены и скидки:** нулевые/отрицательные цены, `старая цена <= текущая цена`, опциональные пороги `--min-price` и `--max-discount-pct`.

## Быстрый старт

Требуется Python 3.10+ и `openpyxl`:

```bash
pip install -r requirements.txt
python generate_sample.py
python validate_table.py examples/sample_cards_clean.csv
python validate_table.py examples/sample_cards_with_errors.xlsx --report examples/errors-report.xlsx
```

С контролем минимальной цены и максимальной скидки:

```bash
python validate_table.py cards.xlsx --min-price 450 --max-discount-pct 65 --report report.xlsx
```

## Коды возврата

- `0` — критических ошибок (`ERROR`) не найдено (возможны предупреждения `WARNING`).
- `1` — найдена хотя бы одна критическая ошибка. Удобно использовать как предзагрузочную проверку или шаг в CI/скрипте сборки прайса.

## Тесты

```bash
python -m unittest discover -v
```

Лицензия: [MIT](LICENSE).
