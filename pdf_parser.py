import datetime
import re

import pandas as pd
import pdfplumber
from datetime import datetime


def parse_transaction_data(raw_row):
    """
    Парсит сырую строку транзакции в структурированные данные
    :param raw_row:
    :return:
    """
    try:
        date, time = raw_row[0].split(sep='\n')
    except ValueError:
        date = raw_row[0]
        time = "00:00:00"

    processing_date = raw_row[1]

    def parse_money_value(money_str):
        if not money_str:
            return 0.0

        cleaned = money_str.replace('\n', '').replace(' ', '').replace(',', '')

        cleaned = re.sub(r'[A-Z]{3}', '', cleaned)

        if re.match(r'^-?\d+\.?\d*$', cleaned):
            return float(cleaned)
        else:
            return 0.0

    amount = parse_money_value(raw_row[2])
    income = parse_money_value(raw_row[3])
    outcome = parse_money_value(raw_row[4])
    commission = parse_money_value(raw_row[5])

    description = raw_row[6].replace('\n', ' ') if raw_row[6] else ""

    try:
        operation_date = datetime.strptime(date, '%d.%m.%Y')
    except ValueError:
        operation_date = None

    try:
        operation_time = datetime.strptime(time, '%H:%M:%S')
    except ValueError:
        operation_time = None

    try:
        processing_date_obj = datetime.strptime(processing_date, '%d.%m.%Y')
    except ValueError:
        processing_date_obj = None

    return {
        'operation_date': operation_date,
        'operation_time': operation_time,
        'processing_date': processing_date_obj,
        'amount': amount,
        'income': income,
        'outcome': outcome,
        'commission': commission,
        'description': description,
    }


def extract_raw_transactions(pdf_path):
    raw_transactions = []

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            tables = page.extract_tables()

            for table in tables:
                for row in table:
                    # Пропускаем заголовки и служебные строки
                    if is_data_row(row):
                        raw_transactions.append(row)

    return raw_transactions

def is_data_row(row):
    """
    Проверяет, является ли строка строкой с данными (а не заголовком)
    """
    if not row or len(row) < 7:
        return False

    # Проверяем, что первая ячейка содержит дату в формате ДД.ММ.ГГГГ
    first_cell = str(row[0]) if row[0] else ""
    if 'дата' in first_cell.lower() or 'операции' in first_cell.lower():
        return False

    # Проверяем формат даты в первой ячейке
    if contains_date_format(first_cell):
        return True

    return False


def contains_date_format(text):
    """Проверяет, содержит ли текст дату в формате ДД.ММ.ГГГГ"""
    date_pattern = r'\d{2}\.\d{2}\.\d{4}'
    return bool(re.search(date_pattern, text))


def save_to_excel(pdf_path, excel_path="transactions.xlsx"):
    """
    Сохраняет все транзакции в Excel файл
    """
    # Извлекаем сырые данные
    raw_data = extract_raw_transactions(pdf_path)

    # Парсим в структурированный формат
    transactions = []
    for i, row in enumerate(raw_data):
        try:
            transaction = parse_transaction_data(row)
            transactions.append(transaction)
        except Exception as e:
            print(f"Ошибка при парсинге строки {i}: {row}")
            print(f"Ошибка: {e}")
            continue

    # Создаем DataFrame
    df = pd.DataFrame(transactions)

    # Проверяем, что DataFrame не пустой
    if df.empty:
        print("Нет данных для сохранения!")
        return None

    print(f"Колонки в DataFrame: {df.columns.tolist()}")

    # Форматируем даты для лучшего отображения в Excel
    if 'operation_date' in df.columns:
        df['operation_date'] = pd.to_datetime(df['operation_date']).dt.strftime('%d.%m.%Y')

    if 'operation_time' in df.columns:
        df['operation_time'] = pd.to_datetime(df['operation_time']).dt.strftime('%H:%M:%S')

    if 'processing_date' in df.columns:  # ИЗМЕНЕНО: было processing_date_obj
        df['processing_date'] = pd.to_datetime(df['processing_date']).dt.strftime('%d.%m.%Y')

    # Сохраняем в Excel
    df.to_excel(excel_path, index=False, sheet_name='Транзакции')
    print(f"Данные сохранены в файл: {excel_path}")
    print(f"Обработано транзакций: {len(transactions)}")

    return df, len(transactions)

if __name__ == "__main__":
    df = save_to_excel("vipiska1.pdf", "мои_транзакции.xlsx")

    # Дополнительно: выводим первые 5 строк для проверки
    print("\nПервые 5 транзакций:")
    print(df.head())
