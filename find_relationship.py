import zipfile
import argparse
import xml.etree.ElementTree as ET

def find_powerquery_relationship(file_path: str):
    """
    Ищет путь к Power Query через файл связей xl/_rels/workbook.xml.rels.
    Это самый низкоуровневый и надежный способ.
    """
    rels_file_path = 'xl/_rels/workbook.xml.rels'
    print(f"--- Чтение файла связей: {rels_file_path} ---")
    
    try:
        with zipfile.ZipFile(file_path, 'r') as z:
            if rels_file_path not in z.namelist():
                print(f"Критическая ошибка: Файл связей '{rels_file_path}' не найден.")
                return

            with z.open(rels_file_path) as f:
                content = f.read()
                root = ET.fromstring(content)
                
                print("\n--- Поиск связи с Power Query ---")
                found = False
                # Ищем тег Relationship в неймспейсе по умолчанию
                for rel in root.iterfind('{http://schemas.openxmlformats.org/package/2006/relationships}Relationship'):
                    rel_type = rel.attrib.get('Type', '')
                    # Тип связи для Power Query
                    if 'schemas.microsoft.com/office/2011/relationships/query' in rel_type:
                        target = rel.attrib.get('Target')
                        print("\n!!! НАЙДЕНО !!!")
                        print(f"  Тип связи: {rel_type}")
                        print(f"  Целевой файл (Target): {target}")
                        found = True
                        break # Нашли, дальше не ищем
                
                if not found:
                    print("Связь с Power Query в главном файле отношений не найдена.")

    except Exception as e:
        print(f"Произошла ошибка: {e}")
    finally:
        print("\n--- Диагностика завершена ---")

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description='Ищет связь с Power Query в xl/_rels/workbook.xml.rels.')
    parser.add_argument('excel_file', help='Путь к входному .xlsx файлу.')
    args = parser.parse_args()
    find_powerquery_relationship(args.excel_file)