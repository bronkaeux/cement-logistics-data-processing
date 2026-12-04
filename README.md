# Cement Logistics Data Processing

Two small Python tools that remove manual copy-paste from the daily work of a cement-delivery dispatcher.

They were originally written as a freelance automation for a construction-materials logistics workflow.
**All data in this repository is synthetic**: company names, addresses, phone numbers and car plates are invented.

*Русская версия: [README.ru.md](README.ru.md)*

## The problem

- Managers send delivery requests as free-form chat messages. Every manager writes them differently,
  with typos, in different orders, with or without field names.
- Warehouses send shipment reports in Excel every day or two, and every warehouse uses its own format.
- The dispatcher copied all of this by hand into one table. Manual copying means mistakes.

## Part 1: request parser (`part1-application-parser`)

Takes the text of one delivery request, finds the fields in it, checks them against reference tables
and adds rows to an Excel register. Anything that cannot be recognized goes to an error log.

**Input** (a typical messy request):

```text
Менеджер А:
Заявка на доставку
1. Дата отгрузки на 26.04
2. Марка цемента ЦЕМ I 42,5н
Сертификаты!
3. Количество 35 тонн
4. Продажа от ООО "Цемент-1"
5. С Вены
6. Покупатель ООО "Бетон-2»
...
Дебет оплата 250
А002АА000 MAN
А003АА000 КАМАЗ
```

**Output** (one row of the register, shortened):

| Field | Value |
|---|---|
| Manager | Менеджер 1 (found by login in the `managers` table) |
| Date | 26.04.2026 (no year in the text, so the current year is used) |
| Delivery type | доставка |
| Product | ЦЕМ I 42.5Н (matched with the `products` table) |
| Quantity / unit | 35 / т (unit matched with the `units` table) |
| Cars | А002АА000 MAN, А003АА000 КАМАЗ |
| Unload address | Север 1А (found by buyer + place in the `unload_addresses` table) |
| Other note | оплата 250 |

What the parser handles:

- fields found by keywords in different spellings (`Количество`, `Кол-во`, `Кол-во машин/ тонн`, ...);
- one row per truck: 120 t of crushed stone gives 3 rows (35 or 40 t per truck);
- dates with or without a year, date ranges, daily volume lists (first day goes to the row, the rest to a note);
- products written without the word "Марка", with a slash (`Цем I 42,5Н/ Кричев`) or with several plants;
- a broken message ("Сергей сделает заявку потом завтра") is **not** added to the register:
  one record with all reasons goes to the `ошибки` sheet.

## Part 2: warehouse reports (`part2-warehouse-reports`)

Reads shipment reports of four warehouses (four different Excel layouts), keeps only trucks leaving the warehouse
(incoming wagons are ignored), converts everything to the 23 columns of the common `Total` table,
adds the old `Total`, removes duplicates and writes the result into an Excel template.

- one small reader function per warehouse, columns are read by Excel letters (`usecols`);
- constant values of each warehouse (seller, contract, ...) are kept in one dictionary per warehouse;
- a duplicate is the same warehouse + same car + same waybill number;
- sorting uses real dates (sorting text like `01.05.2023` gives a wrong order across months);
- the sample data gives 11 old rows + 44 rows from reports, 5 duplicates removed, 50 rows in total.

## How to run

```bash
pip install -r requirements.txt

# Part 1: tests, then manual run (paste a request, finish with an empty line)
cd part1-application-parser
python test_samples.py
python application_processing.py

# Part 2: tests, then build total.xlsx from the sample reports
cd ../part2-warehouse-reports
python test_warehouse_reports.py
python warehouse_reports.py
```

Close the Excel files before running: Excel locks an open file and Python cannot write to it.
Part 1 writes into `appl_register.xlsx`, so work on a copy of the folder if you want to keep the register empty.

## Project structure

```text
cement-logistics-data-processing/
├── requirements.txt
├── part1-application-parser/
│   ├── application_processing.py   # the parser
│   ├── test_samples.py             # checks on sample_applications.txt
│   ├── sample_applications.txt     # 20 synthetic requests in different formats
│   ├── dictionary.xlsx             # reference tables: managers, units, unload addresses, products
│   └── appl_register.xlsx          # empty register + error log sheet
└── part2-warehouse-reports/
    ├── warehouse_reports.py        # merges reports into the Total table
    ├── test_warehouse_reports.py   # checks on the sample files
    ├── warehouse_1.xlsx ... warehouse_4.xlsx   # synthetic reports of four warehouses
    ├── register.xlsx               # synthetic "old Total"
    └── total_clear.xlsx            # empty Total template
```

## Tech

Python, pandas, openpyxl, regular expressions.

## Known limitations

- Part 1 only recognizes the text. It is not connected to a Telegram bot; it was meant to sit behind one.
- Recognition is rule-based (regular expressions): a new way of writing a field needs a new rule.
- Part 2 reads columns by letters, so a changed report layout means a small change in that warehouse's function.
- Weight per truck (35 or 40 t) is fixed in the settings at the top of the file.

## License

MIT, see [LICENSE](LICENSE).
