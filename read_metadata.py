import zipfile
import argparse
import xml.dom.minidom

def read_metadata_xml(file_path: str):
    """
    Открывает .xlsx файл и красиво печатает содержимое xl/metadata.xml.
    """
    metadata_file_path = 'xl/metadata.xml'
    print(f"--- Поиск и чтение файла: {metadata_file_path} ---")
    try:
        with zipfile.ZipFile(file_path, 'r') as z:
            if metadata_file_path in z.namelist():
                with z.open(metadata_file_path) as f:
                    content = f.read().decode('utf-8')
                    print(f"\n--- Содержимое файла {metadata_file_path}: ---")
                    
                    try:
                        dom = xml.dom.minidom.parseString(content)
                        pretty_xml = dom.toprettyxml(indent="  ")
                        print(pretty_xml)
                    except Exception as e:
                        print(f"\n[Не удалось отформатировать XML, вывожу как есть. Ошибка: {e}]\n")
                        print(content)

                print("\n--- ПОИСК КЛЮЧА ВНУТРИ ФАЙЛА ---")
                # Ищем ключ из connections.xml
                search_key = "bf2627e3-f2d3-4e11-81bd-10923a9e4463"
                if search_key in content:
                    print(f"!!! КЛЮЧ '{search_key}' НАЙДЕН ВНУТРИ METADATA.XML !!!")
                else:
                    print(f"Ключ '{search_key}' не найден.")

            else:
                print(f"Файл '{metadata_file_path}' не найден в архиве.")
    except Exception as e:
        print(f"Произошла ошибка: {e}")
    finally:
        print("\n--- Диагностика завершена ---")

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description='Читает xl/metadata.xml из .xlsx файла.')
    parser.add_argument('excel_file', help='Путь к входному .xlsx файлу.')
    args = parser.parse_args()
    read_metadata_xml(args.excel_file)