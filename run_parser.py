import sys
import os
from pdf_parser import save_to_excel

def main():
    if len(sys.argv) < 2:
        print("Использование: python run_parser.py <путь_к_pdf>")
        print("Пример: python run_parser.py vipiska1.pdf")
        sys.exit(1)
    
    pdf_path = sys.argv[1]
    
    if not os.path.exists(pdf_path):
        print(f"Ошибка: файл {pdf_path} не найден")
        sys.exit(1)
    
    print(f"Обработка файла: {pdf_path}")
    df, count = save_to_excel(pdf_path)
    
    if df is not None:
        print(f"Готово! Обработано {count} транзакций")
    else:
        print("Ошибка при обработке")

if __name__ == "__main__":
    main()