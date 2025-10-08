import zipfile
import sys
import argparse

def inspect_xlsx_structure(file_path: str):
    """
    Открывает .xlsx файл как ZIP-архив и печатает список всех внутренних файлов.
    """
    print(f"--- Структура файла: {file_path} ---")
    try:
        with zipfile.ZipFile(file_path, 'r') as z:
            # Получаем и сортируем список файлов для удобства чтения
            file_list = sorted(z.namelist())
            if not file_list:
                print("Архив пуст.")
                return

            for filename in file_list:
                print(filename)
            
            print("\n--- Поиск потенциальных файлов с Power Query ---")
            found = False
            for filename in file_list:
                if 'customXml' in filename or 'connections' in filename:
                    print(f"Найдено совпадение: {filename}")
                    found = True
            
            if not found:
                print("Потенциальных файлов с Power Query не найдено.")

    except zipfile.BadZipFile:
        print(f"Ошибка: Файл '{file_path}' не является корректным ZIP-архивом (возможно, это старый .xls формат?).")
    except FileNotFoundError:
        print(f"Ошибка: Файл не найден по пути '{file_path}'.")
    except Exception as e:
        print(f"Произошла непредвиденная ошибка: {e}")
    finally:
        print("\n--- Диагностика завершена ---")

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description='Диагностика внутренней структуры .xlsx файла.')
    parser.add_argument('excel_file', help='Путь к входному .xlsx файлу для анализа.')
    args = parser.parse_args()
    
    inspect_xlsx_structure(args.excel_file)