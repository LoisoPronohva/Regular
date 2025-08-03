import csv
import re
from collections import defaultdict
from openpyxl import Workbook
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter


def process_names(contacts_list):
    #Обработка ФИО
    for contact in contacts_list[1:]:  # Пропускаем заголовок
        name_parts = ' '.join(contact[:3]).split()
        contact[0] = name_parts[0] if len(name_parts) > 0 else ''
        contact[1] = name_parts[1] if len(name_parts) > 1 else ''
        contact[2] = name_parts[2] if len(name_parts) > 2 else ''
    return contacts_list


def format_phones(contacts_list):
    #Форматирование номеров
    pattern = re.compile(
        r'(\+7|8)[\s\(]*(\d{3})[\)\s-]*(\d{3})[\s-]*(\d{2})[\s-]*(\d{2})'
        r'[\s\(]*(доб\.?)?[\s]*(\d+)?[\)]*'
    )

    for contact in contacts_list[1:]:
        if contact[5]:  # phone field
            contact[5] = pattern.sub(
                lambda m: f"+7({m.group(2)}){m.group(3)}-{m.group(4)}-{m.group(5)}"
                          + (f" доб.{m.group(7)}" if m.group(6) else ""),
                contact[5]
            )
    return contacts_list


def merge_contacts(contacts_list):
    #Объединение дубликатов
    merged = {}
    header = contacts_list[0]

    for contact in contacts_list[1:]:
        key = (contact[0], contact[1])
        if key in merged:
            # Объединяем информацию
            for i in range(len(contact)):
                if contact[i] and not merged[key][i]:
                    merged[key][i] = contact[i]
        else:
            merged[key] = contact.copy()

    return [header] + list(merged.values())


def save_to_excel(filename, data):
    #Сохранение в Excel
    wb = Workbook()
    ws = wb.active

    # Записываем данные
    for row in data:
        ws.append(row)

    # Настраиваем форматирование
    for col in range(1, ws.max_column + 1):
        column_letter = get_column_letter(col)
        max_length = 0

        # Длина содержимого
        for cell in ws[column_letter]:
            try:
                cell_length = len(str(cell.value)) if cell.value else 0
                if cell_length > max_length:
                    max_length = cell_length
            except:
                pass

        # Ширина столбца
        adjusted_width = (max_length + 2) * 1.2
        ws.column_dimensions[column_letter].width = adjusted_width

    # Заголовки жирным
    for cell in ws[1]:
        cell.font = cell.font.copy(bold=True)

    wb.save(filename)


def main():
    # Чтение файла phonebook_raw
    encodings = ['utf-8-sig', 'cp1251', 'utf-8']
    contacts = []

    for encoding in encodings:
        try:
            with open('phonebook_raw.csv', encoding=encoding) as f:
                contacts = list(csv.reader(f))
            print(f"Файл прочитан в кодировке {encoding}")
            break
        except (UnicodeDecodeError, FileNotFoundError):
            continue
    # Неудача прочтения
    if not contacts:
        print("Ошибка: не удалось прочитать файл")
        return

    # Обработка
    contacts = process_names(contacts)
    contacts = format_phones(contacts)
    contacts = merge_contacts(contacts)

    # Сохранение
    save_to_excel('phonebook.xlsx', contacts)
    print("Готово! Результат сохранён в phonebook.xlsx")


if __name__ == '__main__':
    main()