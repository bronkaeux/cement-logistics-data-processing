"""
Прогон примеров заявок (sample_applications.txt) через парсер.
Запуск: python test_samples.py
Заявки в файле разделены строкой =====
"""

import application_processing as ap

text = open("sample_applications.txt", encoding="utf-8").read()
SAMPLES = [block.strip("\n") for block in text.strip().split("\n=====\n")]

# Проверки: (номер заявки в файле, поле, ожидаемое значение). None = поле должно быть пустым
CHECKS = [
    (0, "Дата", "28.04.2024"),
    (0, "Товар", "Цем I 42.5Н Кричев"),
    (1, "Ед.изм.", None),  # опечатка "тю." - единицы нет
    (2, "Менеджер", "Менеджер 2"),
    (2, "Примечание к Товару", "Обязательно актуальный паспорт!"),
    (3, "Откуда", "Вены"),
    (3, "Адрес пункта разгрузки", "Север 1А"),
    (3, "Контакт гп", "+70000000000, +71111111111"),
    (3, "Примечание Иное", "оплата 250"),
    (5, "Вид доставки", "самовывоз"),
    (6, "Откуда", "Лима"),
    (12, "Кол-во", 40),
    (12, "Ед.изм.", "куб"),
    (13, "Примечание Иное", "Диапазон дат в заявке: 26.04-27.04"),
    (14, "Товар", "Цем I 42.5Н Кричев / ЦЕМ I 42.5Н Костюковичи"),
    (17, "Товар", "Цем I 42.5Н Кричев"),  # слэш вместо пробела
    (18, "Товар", "Цем I 42.5Н Кричев"),  # нет слова "Марка" - находим по справочнику
    (19, "Дата", "29.04."),
]

# Сколько строк в реестре должно получиться из заявки
ROWS_COUNT = {0: 1, 2: 3, 12: 5, 13: 3, 14: 4, 19: 4}

# Сколько ошибок должно попасть в журнал
ERRORS_COUNT = {0: 0, 1: 1, 18: 0}  # на одну заявку - одна запись в журнале


def is_empty(value):
    return value is None or value != value  # NaN != NaN


managers, units, addresses, products = ap.load_dictionaries("dictionary.xlsx")
results = {}
for number, sample in enumerate(SAMPLES):
    results[number] = ap.process_application(sample, managers, units, addresses, products)

problems = 0
for number, field, expected in CHECKS:
    value = results[number][0].iloc[0][field]
    if field == "Дата" and expected.endswith("."):
        ok = value.startswith(expected)  # года в заявке нет - берётся текущий
    elif expected is None:
        ok = is_empty(value)
    else:
        ok = value == expected
    if not ok:
        problems += 1
        print(f"НЕ СОВПАЛО: заявка {number}, {field}: ждали {expected!r}, получили {value!r}")

for number, expected in ROWS_COUNT.items():
    got = len(results[number][0])
    if got != expected:
        problems += 1
        print(f"НЕ СОВПАЛО: заявка {number}, строк {got}, ждали {expected}")

for number, expected in ERRORS_COUNT.items():
    got = len(results[number][1])
    if got != expected:
        problems += 1
        print(f"НЕ СОВПАЛО: заявка {number}, ошибок {got}, ждали {expected}")

# Сломанная заявка: в реестр ничего, в журнал - одна запись
broken_rows, broken_errors = ap.process_application(
    "Сергей сделает заявку потом завтра", managers, units, addresses, products
)
if len(broken_rows) != 0 or len(broken_errors) != 1:
    problems += 1
    print(f"НЕ СОВПАЛО: сломанная заявка, строк {len(broken_rows)}, ошибок {len(broken_errors)}")

print("Все проверки прошли" if problems == 0 else f"Проблем: {problems}")
