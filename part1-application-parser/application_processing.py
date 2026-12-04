"""
Разбор заявок на отгрузку.

Что делает программа:
1. Берёт текст заявки (в боте это сообщение менеджера, здесь - ввод в консоли).
2. Находит в тексте нужные поля: дату, товар, количество, машины и т.д.
3. Сверяет товар, единицу измерения и адрес со справочниками из dictionary.xlsx.
4. Добавляет строки в реестр appl_register.xlsx (лист "data").
5. Всё, что не получилось распознать или не нашлось в справочнике,
   записывает на лист "ошибки".

Если поле не нашлось - в ячейке остаётся пусто (NaN).
"""

import re
from datetime import datetime

import numpy as np
import pandas as pd

# ---------------------------------------------------------------
# Настройки
# ---------------------------------------------------------------
REGISTER_FILE = "appl_register.xlsx"
DICTIONARY_FILE = "dictionary.xlsx"

# Сколько тонн едет в одной машине (по ним считаем число машин / строк)
TONS_PER_TRUCK_CEMENT = 35  # цемент и всё, что в тоннах
TONS_PER_TRUCK_OTHER = 40  # остальное

# Пробел или табуляция (без переноса строки).
# Нужен, чтобы поиск не "перепрыгивал" на следующую строку.
SP = r"[ \t]*"


# ---------------------------------------------------------------
# Вспомогательные функции
# ---------------------------------------------------------------
def prepare_text(text):
    """Приводим текст к одному виду: настоящие переносы строк, без лишнего."""
    text = str(text)
    text = text.replace("\\n", "\n")  # если пришло буквально \n
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    return text.strip()


def simplify(text):
    """
    Упрощаем строку для сравнения со справочником:
    маленькие буквы, запятая -> точка, без пробелов и кавычек.
    """
    text = str(text).lower()
    text = text.replace(",", ".")
    for symbol in [" ", '"', "'", "«", "»", "“", "”"]:
        text = text.replace(symbol, "")
    return text


def find_line_value(pattern, text):
    """
    Ищет строку по шаблону и возвращает то, что стоит в скобках (группа 1).
    Если не нашли - NaN.
    """
    match = re.search(pattern, text, re.IGNORECASE | re.MULTILINE)
    if match:
        value = match.group(1).strip()
        if value:
            return value
    return np.nan


# ---------------------------------------------------------------
# Функции поиска полей
# ---------------------------------------------------------------
def find_manager(text, managers_df):
    """Менеджер: ищем его login из справочника в тексте."""
    for _, row in managers_df.iterrows():
        login = str(row["login"]).strip()
        # login должен стоять как отдельное слово, чтобы "ИГО" не нашлось внутри другого слова
        pattern = r"(?<!\w)" + re.escape(login) + r"(?!\w)"
        if re.search(pattern, text, re.IGNORECASE):
            return row["manager"]
    return np.nan


def find_date(text):
    """
    Дата: ищем 26.04 или 26.04.24 или 26.04.2024.
    Если года нет - берём текущий. Результат: 26.04.2024.
    """
    pattern = r"(?<!\d)(\d{1,2})\.(\d{2})(?:\.(\d{4}|\d{2}))?(?!\d)"
    for day, month, year in re.findall(pattern, text):
        day = int(day)
        month = int(month)
        if not (1 <= day <= 31 and 1 <= month <= 12):
            continue  # это не дата (например время 20.00)

        if year == "":
            year = datetime.now().year
        else:
            year = int(year)
            if year < 100:
                year = 2000 + year

        try:
            return datetime(year, month, day).strftime("%d.%m.%Y")
        except ValueError:
            continue  # например 31.02 - такой даты нет
    return np.nan


def find_date_note(text):
    """Если дата указана диапазоном (26.04-27.04), запишем это в примечание."""
    pattern = r"(?<!\d)\d{1,2}\.\d{2}(?:\.\d{2,4})?[ \t]*[-–][ \t]*\d{1,2}\.\d{2}(?:\.\d{2,4})?(?!\d)"
    match = re.search(pattern, text)
    if match:
        return "Диапазон дат в заявке: " + match.group(0)
    return np.nan


def find_daily_list(text):
    """
    Список объёмов по дням: строки вида "29.04-140".
    Возвращает список (дата, число). Если такого списка нет - пустой список.
    """
    pattern = r"^[ \t]*(\d{1,2}\.\d{2})[ \t]*[-–:][ \t]*(\d+)[ \t]*[a-zа-яё.]*[ \t]*$"
    return re.findall(pattern, text, re.IGNORECASE | re.MULTILINE)


def find_unit_before_colon(text):
    """Для списка по дням: единица стоит в заголовке, например "Кол-во тонн:"."""
    match = re.search(r"кол(?:ичество|-во)?\.?[ \t]*([a-zа-яё.]+)[ \t]*:", text, re.IGNORECASE)
    if match:
        return match.group(1)
    return np.nan


def join_notes(*notes):
    """Склеиваем примечания через "; ", пустые пропускаем."""
    parts = [str(note) for note in notes if not pd.isna(note)]
    if parts:
        return "; ".join(parts)
    return np.nan


def find_delivery_type(text):
    """Вид доставки."""
    low = text.lower()
    if "самовывоз" in low:
        return "самовывоз"
    if "автономка" in low:
        return "автономка доставка"
    return "доставка"


def find_product(text, products_df):
    """
    Товар. Сначала ищем после слова "Марка".
    Если слова "Марка" нет, смотрим строки по очереди: товаром считаем строку,
    которая есть в справочнике products или начинается с "Цем"
    (например "Цем I 42,5Н/ Кричев").
    """
    pattern = r"^" + SP + r"(?:\d+\." + SP + r")?марка(?:[ \t]+цемента)?" + SP + r":?" + SP + r"(.+)$"
    product = find_line_value(pattern, text)
    if not pd.isna(product):
        return product

    for line in text.split("\n"):
        line = re.sub(r"^\s*\d+\.\s*", "", line).strip()  # убираем номер пункта "2."
        if line == "":
            continue
        if re.match(r"цем(?![а-яё])", line, re.IGNORECASE):
            return line
        if not pd.isna(check_product(line, products_df)):
            return line
    return np.nan


def find_product_note(text):
    """
    Примечание к товару: строки сразу после строки "Марка ...",
    пока не начнётся следующий пункт (строка с цифры) или телефон.
    Например: "Сертификаты!" или "Обязательно актуальный паспорт!"
    """
    lines = text.split("\n")
    note_lines = []
    found_product = False

    for line in lines:
        line = line.strip()
        if not found_product:
            if re.match(r"(?:\d+\.\s*)?марка", line, re.IGNORECASE):
                found_product = True
            continue

        if line == "":
            continue
        if line[0].isdigit() or line[0] == "+":
            break
        note_lines.append(line)

    if note_lines:
        return " ".join(note_lines)
    return np.nan


def find_quantity_and_unit(text):
    """
    Количество и единица измерения: "Количество: 40т.", "Кол-во 35 тонн", "120т".
    Возвращает (число, текст_единицы). Если не нашли - (NaN, NaN).
    """
    # между словом "Кол-во" и числом может стоять текст: "Кол-во машин/ тонн: 100т"
    pattern = r"кол(?:ичество|-во)?\.?[^\d\n]*?(\d+(?:[.,]\d+)?)" + SP + r"([a-zа-яё.]*)"
    match = re.search(pattern, text, re.IGNORECASE)
    if not match:
        return np.nan, np.nan

    number = float(match.group(1).replace(",", "."))
    if number == int(number):
        number = int(number)

    unit_text = match.group(2).strip()
    if unit_text == "":
        unit_text = np.nan
    return number, unit_text


def check_unit(unit_text, units_df):
    """Сверяем единицу измерения со справочником units. Нет в справочнике - NaN."""
    if unit_text is np.nan or pd.isna(unit_text):
        return np.nan

    unit_simple = simplify(unit_text)
    for _, row in units_df.iterrows():
        if simplify(row["data"]) == unit_simple:
            return row["unit"]
    return np.nan


def search_product(text, products_df):
    """Ищем один товар в справочнике products. Возвращаем название из справочника или NaN."""
    text_simple = simplify(text)
    for name in products_df["product"]:
        if simplify(name) == text_simple:
            return name
    return np.nan


def check_product(product, products_df):
    """
    Сверяем товар со справочником products.
    Нашли - возвращаем название как в справочнике. Не нашли - NaN.

    Слэш считаем пробелом: "Цем I 42,5Н/ Кричев" = "Цем I 42.5Н Кричев".
    Если менеджер разрешил несколько заводов ("ЦЕМ I 42,5Н Кричев/Костюковичи"),
    проверяем каждый завод отдельно, а в отчёт пишем их через " / ".
    """
    if pd.isna(product):
        return np.nan

    # 1) обычный случай
    found = search_product(product.replace("/", " "), products_df)
    if not pd.isna(found):
        return found

    # 2) несколько заводов через слэш
    if "/" in product:
        parts = [part.strip() for part in product.split("/")]
        first_words = parts[0].split()
        beginning = " ".join(first_words[:-1])  # всё, кроме названия завода: "ЦЕМ I 42,5 Н"

        names = []
        for number, part in enumerate(parts):
            if number == 0:
                variant = part
            else:
                variant = beginning + " " + part
            name = search_product(variant, products_df)
            if pd.isna(name):
                return np.nan  # какой-то из вариантов не нашёлся в справочнике
            names.append(name)
        return " / ".join(names)

    return np.nan


def find_cars(text):
    """
    Номера машин: буква, 3 цифры, 2 буквы, 2-3 цифры региона.
    После номера может идти слово (марка машины или фамилия) - берём его тоже.
    """
    pattern = r"[А-Яа-яA-Za-z]\d{3}[А-Яа-яA-Za-z]{2}\d{2,3}[ \t]*\w*"
    cars = re.findall(pattern, text)
    if cars:
        return ", ".join(car.strip() for car in cars)
    return np.nan


def find_seller(text):
    """Продавец: "Продажа от ...", "От ...", "от клиента ..."."""
    pattern = (r"^" + SP + r"(?:\d+\." + SP + r")?(?:продажа[ \t]+)?от(?=[ \t:])"
               + SP + r"(?:клиента)?" + SP + r":?" + SP + r"(.+)$")
    return find_line_value(pattern, text)


def find_origin(text):
    """Откуда: "С перевалки ...", "С ...", "Завод: ...", "Перевалка: ..."."""
    pattern = (r"^" + SP + r"\d+\." + SP +
               r"(?:с[ \t]+(?:перевалки[ \t]*)?|завод(?:[ \t]+отгрузки)?" + SP + r":?" + SP +
               r"|перевалка" + SP + r":?" + SP + r")(.+)$")
    return find_line_value(pattern, text)


def find_buyer(text):
    """Покупатель."""
    pattern = r"^" + SP + r"\d+\." + SP + r"покупатель(?:[ \t]+груза)?" + SP + r":?" + SP + r"(.+)$"
    return find_line_value(pattern, text)


def find_consignee(text):
    """Грузополучатель."""
    pattern = (r"^" + SP + r"\d+\." + SP + r"грузопол\w*(?:" + SP + r"\(при[ \t]*оформ\w*[ \t]*ттн\))?"
               + SP + r":?" + SP + r"(.+)$")
    return find_line_value(pattern, text)


def find_consignee_legal_address(text):
    """Юридический адрес грузополучателя."""
    pattern = (r"^" + SP + r"\d+\." + SP +
               r"(?:юр\w*\.?" + SP + r"адрес" + SP + r"грузополучателя"
               r"|адрес" + SP + r"грузополучателя" + SP + r"\(юр\w*\.?\))"
               + SP + r":?" + SP + r"(.+)$")
    return find_line_value(pattern, text)


def find_unload_address(text, addresses_df):
    """
    Адрес разгрузки: ищем в тексте и название компании, и место (оба сразу)
    из справочника unload_addresses.
    """
    text_simple = simplify(text)
    for _, row in addresses_df.iterrows():
        name = simplify(row["name"])
        place = simplify(row["place"])
        if name in text_simple and place in text_simple:
            return row["address"]
    return np.nan


def find_phones(text):
    """Телефоны."""
    pattern = r"(?<!\d)\+?\d{1,3}[\s-]?\(?\d{3}\)?[\s-]?\d{2,3}[\s-]?\d{2}[\s-]?\d{2}(?!\d)"
    phones = re.findall(pattern, text)
    if phones:
        return ", ".join(p.strip() for p in phones)
    return np.nan


def find_accept_time(text):
    """Время приёмки."""
    pattern = r"(?:время[ \t]*)?при[её]мк[аи]" + SP + r":?" + SP + r"(.+)$"
    return find_line_value(pattern, text)


def find_other_note(text):
    """Примечание иное: строка со словом "оплата"."""
    match = re.search(r"(оплата)" + SP + r":?" + SP + r"(.*)$", text, re.IGNORECASE | re.MULTILINE)
    if match:
        return (match.group(1) + " " + match.group(2)).strip()
    return np.nan


def count_trucks(quantity, unit, product):
    """
    Сколько машин (строк в реестре) нужно под заявку.
    Тонны или цемент: количество / 35, иначе количество / 40.
    Округляем как раньше (round), но минимум 1 машина.
    """
    if pd.isna(quantity):
        return 1, np.nan

    product_text = "" if pd.isna(product) else str(product).lower()
    if unit == "т" or "цем" in product_text:
        per_truck = TONS_PER_TRUCK_CEMENT
    else:
        per_truck = TONS_PER_TRUCK_OTHER

    trucks = max(1, round(quantity / per_truck))
    return trucks, per_truck


# ---------------------------------------------------------------
# Главная функция разбора одной заявки
# ---------------------------------------------------------------
def process_application(raw_text, managers_df, units_df, addresses_df, products_df):
    """
    Разбирает одну заявку.
    Возвращает: (таблица новых строк, список ошибок).
    На одну заявку - не больше одной записи в журнале ошибок:
    {"Ошибка": "причина 1; причина 2", "Заявка": текст}.
    """
    text = prepare_text(raw_text)
    messages = []  # сюда собираем причины ошибок по этой заявке

    def add_error(message):
        messages.append(message)

    def make_errors():
        if not messages:
            return []
        return [{"Ошибка": "; ".join(messages), "Заявка": text.replace("\n", " ")}]

    manager = find_manager(text, managers_df)
    date = find_date(text)
    delivery = find_delivery_type(text)
    product_raw = find_product(text, products_df)
    product_note = find_product_note(text)
    quantity, unit_text = find_quantity_and_unit(text)
    date_note = find_date_note(text)

    # Заявка с объёмами на несколько дней: берём первый день, остальное - в примечание
    daily_list = find_daily_list(text)
    daily_note = np.nan
    if len(daily_list) >= 2:
        daily_note = "Объёмы по дням: " + ", ".join(f"{day}-{number}" for day, number in daily_list)
        if pd.isna(quantity):
            quantity = int(daily_list[0][1])
            unit_text = find_unit_before_colon(text)

    seller = find_seller(text)
    origin = find_origin(text)
    buyer = find_buyer(text)
    consignee = find_consignee(text)
    consignee_address = find_consignee_legal_address(text)
    unload_address = find_unload_address(text, addresses_df)
    phones = find_phones(text)
    accept_time = find_accept_time(text)
    other_note = join_notes(find_other_note(text), date_note, daily_note)
    cars = find_cars(text)

    # --- Сверка со справочниками ---
    unit = check_unit(unit_text, units_df)
    if not pd.isna(unit_text) and pd.isna(unit):
        add_error(f"Единица измерения '{unit_text}' не найдена в справочнике units")

    product = product_raw
    if not pd.isna(product_raw):
        product_from_dict = check_product(product_raw, products_df)
        if pd.isna(product_from_dict):
            add_error(f"Товар '{product_raw}' не найден в справочнике products")
        else:
            product = product_from_dict

    # --- Обязательные поля: если не нашли, пишем в журнал ---
    if pd.isna(date):
        add_error("Не найдена дата")
    if pd.isna(product_raw):
        add_error("Не найден товар")
    if pd.isna(quantity):
        add_error("Не найдено количество")

    # Нет ни даты, ни товара, ни количества - это не заявка.
    # В реестр ничего не пишем, только в журнал ошибок.
    if pd.isna(date) and pd.isna(product_raw) and pd.isna(quantity):
        return pd.DataFrame(), make_errors()

    # --- Сколько строк делаем ---
    trucks, quantity_per_truck = count_trucks(quantity, unit, product)
    if pd.isna(quantity):
        quantity_to_write = np.nan
    else:
        quantity_to_write = quantity_per_truck  # как в старой версии: 35 или 40 на строку

    one_row = {
        "Менеджер": manager,
        "Вид доставки": delivery,
        "Дата": date,
        "Товар": product,
        "Примечание к Товару": product_note,
        "Кол-во": quantity_to_write,
        "Ед.изм.": unit,
        "Машина/Водитель": cars,
        "Продавец": seller,
        "Откуда": origin,
        "Покупатель": buyer,
        "Грузополучатель": consignee,
        "Юр. адрес грузополучателя": consignee_address,
        "Адрес пункта разгрузки": unload_address,
        "Контакт гп": phones,
        "Время приемки": accept_time,
        "Примечание Иное": other_note,
        "Текст заявки": text.replace("\n", " "),
    }

    new_rows = pd.DataFrame([one_row] * trucks)
    return new_rows, make_errors()


# ---------------------------------------------------------------
# Работа с Excel
# ---------------------------------------------------------------
def load_dictionaries(dictionary_file=DICTIONARY_FILE):
    managers = pd.read_excel(dictionary_file, sheet_name="managers")
    units = pd.read_excel(dictionary_file, sheet_name="units")
    addresses = pd.read_excel(dictionary_file, sheet_name="unload_addresses")
    products = pd.read_excel(dictionary_file, sheet_name="products")
    return managers, units, addresses, products


def save_to_register(new_rows, errors, register_file=REGISTER_FILE):
    """Добавляем новые строки в реестр и ошибки в журнал, сохраняем файл."""
    register = pd.read_excel(register_file, sheet_name="data")
    error_log = pd.read_excel(register_file, sheet_name="ошибки")

    register = pd.concat([register, new_rows], ignore_index=True)
    register["№ Заявки"] = register.index + 1

    if errors:
        error_log = pd.concat([error_log, pd.DataFrame(errors)], ignore_index=True)

    with pd.ExcelWriter(register_file) as writer:
        register.to_excel(writer, sheet_name="data", index=False)
        error_log.to_excel(writer, sheet_name="ошибки", index=False)


def read_application_from_console():
    """Читаем заявку из консоли: несколько строк, конец - пустая строка."""
    print("Введите заявку (закончите пустой строкой):")
    lines = []
    while True:
        line = input()
        if line.strip() == "":
            break
        lines.append(line)
    return "\n".join(lines)


if __name__ == "__main__":
    managers_df, units_df, addresses_df, products_df = load_dictionaries()

    application_text = read_application_from_console()

    rows, found_errors = process_application(
        application_text, managers_df, units_df, addresses_df, products_df
    )
    save_to_register(rows, found_errors)

    if len(rows) == 0:
        print("Заявка не распознана: в реестр ничего не добавлено, причина записана в журнал ошибок")
    else:
        print(f"Добавлено строк: {len(rows)}, записей в журнале ошибок: {len(found_errors)}")
