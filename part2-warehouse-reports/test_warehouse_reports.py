"""
Проверка на учебных (анонимизированных) файлах из этой папки.
Запуск: python test_warehouse_reports.py
Файл total.xlsx эта проверка не создаёт.
"""

import warehouse_reports as w

problems = 0


def check(name, got, expected):
    global problems
    if got != expected:
        problems += 1
        print(f"НЕ СОВПАЛО: {name}: ждали {expected}, получили {got}")


warehouse_1 = w.read_warehouse_1()
warehouse_2 = w.read_warehouse_2()
warehouse_3 = w.read_warehouse_3()
warehouse_4 = w.read_warehouse_4()
old = w.read_old_total()

# Сколько машин берём из каждого отчёта (приход вагонов не считается)
check("Склад 1, строк", len(warehouse_1), 9)
check("Склад 2, строк", len(warehouse_2), 8)
check("Склад 3, строк", len(warehouse_3), 7)
check("Склад 4, строк", len(warehouse_4), 20)
check("Старый Total, строк", len(old), 11)

# Ставка склада 3 берётся из отчёта (не всегда 300)
check("Склад 3: есть ставка 480", 480.0 in warehouse_3["Ставка перевозки, руб/тн с НДС"].tolist(), True)

# Объединение: 5 строк старого Total повторяются в новых отчётах -> должны стать одной
import pandas as pd

total = w.remove_duplicates(pd.concat([old, warehouse_1, warehouse_2, warehouse_3, warehouse_4]))
check("Всего после удаления дублей", len(total), 50)

# Сортировка по настоящей дате: даты идут по возрастанию
total = total.sort_values("Дата", kind="stable")
check("Даты по возрастанию", total["Дата"].is_monotonic_increasing, True)

print("Все проверки прошли" if problems == 0 else f"Проблем: {problems}")
