# LSR2P6

Turn a Russian local construction estimate (ЛСР) into an Excel activity list for planning in Primavera P6. Run locally with Python 3.10+ and Excel files. No server, macros or Primavera installation required.

**Scope** — this is a review workbook. Map approved rows to your own P6 export template before import. It does not generate XER files, calendar dates, dependencies or a P6 database. IDs follow input order and can change after edits.

## Try it with fictional data

```sh
python -m pip install -r requirements.txt
python lsr2p6.py --demo example.xlsx
python lsr2p6.py example.xlsx plan.xlsx
python -m unittest -v
```

Open **Plan** to review activities. **Audit** links each decision to its original Excel row and rate reference. Existing outputs are never overwritten. Run **python desktop.py** for a local file picker with Tkinter.

| Example activity | Normalized quantity | Crew hours | Operator hours |
|---|---:|---:|---:|
| Разметка дорожки | 25 м | 2.5 | 0 |
| Установка стоек | 4 шт | 4 | 0.8 |

The materials row remains in Audit. The section subtotal and grand total add no activities. The expected total is **7.3 person-hours**.

## Input contract

Use a trusted, recalculated XLSX. Select the active sheet or pass `--sheet "ЛСР"`. Use one estimate per sheet. Put these headings on one row within the first 150 rows, in any order. Additional price and per-unit columns are ignored.

| Heading | Meaning |
|---|---|
| № п/п | Numeric item number, including dotted numbers |
| Обоснование | Rate or item reference |
| Наименование | Activity description |
| Ед. изм. | Unit |
| Кол-во | Quantity, also Кол. or Количество |
| Т/з осн. Всего | Crew hours for the entire row |
| Т/з мех. Всего | Operator hours for the entire row |

A section starts with «Раздел». Text headings between activities without quantities or hours become subgroups. Review these inferred WBS labels. Each numbered row stays separate, including repeated numbers. Blank hours or dashes mean zero. Pass `--include-zero` to keep materials and other zero-hour items in Plan. A numeric unit prefix of 10, 100, 1000 or 10000 scales quantity only. Kilometres become metres. Decimal commas and spaces are accepted. Only the first line of a multiline number is read.

The last «Всего по смете» or «Итого по смете» row with both hour totals supplies the comparison. Exit 2 means the file was saved with a discrepancy, often due to line rounding. Exit 1 signals conversion failure. Exit 0 can also mean no comparison was available, so read the message. Recalculate formulas in Excel before use. Verify quantities and totals before scheduling.

## Быстрый старт

Установите Python 3.10 или новее. В папке проекта выполните первую команду из блока выше, затем `python desktop.py`. В Windows можно заменить `python` на `py`. Выберите смету и новое имя файла. Обрабатывается активный лист. Для выбора листа по имени используйте команду ниже.

```sh
python lsr2p6.py input.xlsx output.xlsx --sheet "ЛСР" --include-zero
```

На листе **Plan** показаны разделы, операции, объёмы и часы. На листе **Audit** проверьте исходные номера строк, пропуски и разницу с итогами. Пустые трудозатраты считаются нулевыми. Без флага `--include-zero` такие позиции остаются только в сверке. Проверьте разбиение на разделы и перенесите согласованные операции в шаблон своего проекта P6. При повторном запуске укажите новое имя файла.

## Contributing

Run the tests and include a minimal synthetic example with any bug report. Never upload real estimates, client information or proprietary rate databases. This independent implementation was developed with AI assistance. MIT license.
