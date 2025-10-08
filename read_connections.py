import zipfile
import argparse
import xml.dom.minidom

def read_connections_xml(file_path: str):
    """
    Открывает .xlsx файл и красиво печатает содержимое xl/connections.xml.
    """
    connections_file_path = 'xl/connections.xml'
    print(f"--- Поиск и чтение файла: {connections_file_path} ---")
    try:
        with zipfile.ZipFile(file_path, 'r') as z:
            if connections_file_path in z.namelist():
                with z.open(connections_file_path) as f:
                    content = f.read().decode('utf-8')
                    print(f"\n--- Содержимое файла {connections_file_path}: ---")
                    
                    # Используем minidom для красивого вывода XML
                    try:
                        dom = xml.dom.minidom.parseString(content)
                        pretty_xml = dom.toprettyxml(indent="  ")
                        print(pretty_xml)
                    except Exception as e:
                        print(f"\n[Не удалось отформатировать XML, вывожу как есть. Ошибка: {e}]\n")
                        print(content)
            else:
                print(f"Файл '{connections_file_path}' не найден в архиве.")
    except Exception as e:
        print(f"Произошла ошибка: {e}")
    finally:
        print("\n--- Диагностика завершена ---")

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description='Читает xl/connections.xml из .xlsx файла.')
    parser.add_argument('excel_file', help='Путь к входному .xlsx файлу.')
    args = parser.parse_args()
    read_connections_xml(args.excel_file)