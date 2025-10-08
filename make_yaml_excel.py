# -*- coding: utf-8 -*-
"""
Генератор YAML для OpenMetadata из Excel (.xlsx) c Power Query (DataMashup) и/или табличной схемой.

Новый вывод включает подробные строки подключений excel_connections с полями:
- fileName, filePath, dbName, dbIp, dbPort, dbSchema, dbTable
а также базовые source_tables/target_tables/tasks для коннектора Excel.

YAML использует сервис Excel и коннектор connector.excel_connector.ExcelConnector.
"""

import argparse
import base64
import json
import re
import uuid
import zipfile
from io import BytesIO
from pathlib import Path
from xml.etree import ElementTree as ET

# Namespaces
NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
NS_DM = 'http://schemas.microsoft.com/DataMashup'

# Regex для Power Query M
RE_PG_DB = re.compile(r'PostgreSQL\.Database\(\s*"([^"]+)"\s*,\s*"([^"]+)"\s*\)', re.IGNORECASE)
RE_NATIVE_QUERY = re.compile(r'Value\.NativeQuery\([^,]+,\s*"((?:[^"\\]|\\.)*)"', re.IGNORECASE | re.DOTALL)
# Таблицы в SQL (from/join schema.table или просто table)
RE_SQL_TABLE_QUAL = re.compile(r'(?i)(?:from|join)\s+([a-zA-Z0-9_\"]+)\.([a-zA-Z0-9_\"]+)', re.DOTALL)
RE_SQL_TABLE_SIMPLE = re.compile(r'(?i)(?:from|join)\s+([a-zA-Z0-9_\"]+)', re.DOTALL)

EXPECTED_HEADERS = [
    'Название файла', 'Путь к файлу', 'БД (название)', 'IP БД', 'Порт БД', 'Схема БД', 'Таблица в этой БД'
]
HEADER_NORMALIZE = {h.lower(): h for h in EXPECTED_HEADERS}


def read_zip_member(zf: zipfile.ZipFile, name: str) -> bytes:
    try:
        return zf.read(name)
    except KeyError:
        return b''


def list_customxml_items(zf: zipfile.ZipFile):
    return [n for n in zf.namelist() if n.startswith('customXml/') and n.endswith('.xml')]


def extract_datamashup_bytes(zf: zipfile.ZipFile) -> bytes:
    for name in list_customxml_items(zf):
        data = read_zip_member(zf, name)
        if not data:
            continue
        try:
            root = ET.fromstring(data)
        except ET.ParseError:
            continue
        tag = root.tag
        if tag.endswith('DataMashup') and (root.tag.startswith('{'+NS_DM+'}') or 'DataMashup' in tag):
            text = ''.join(root.itertext()).strip()
            if not text:
                continue
            try:
                b64 = re.sub(r'\s+', '', text)
                return base64.b64decode(b64)
            except Exception:
                continue
    return b''


def decode_text_coarse(raw: bytes) -> str:
    try:
        return raw.decode('utf-8')
    except Exception:
        return raw.decode('latin-1', errors='ignore')


def parse_connections_locations(zf: zipfile.ZipFile):
    locations = []
    data = read_zip_member(zf, 'xl/connections.xml')
    if not data:
        return locations
    try:
        root = ET.fromstring(data)
    except ET.ParseError:
        return locations
    for conn in root.findall(f'{{{NS_MAIN}}}connection'):
        dbpr = conn.find(f'{{{NS_MAIN}}}dbPr')
        if dbpr is not None:
            conn_str = dbpr.get('connection') or ''
            m = re.search(r'Location=([^;]+)', conn_str)
            if m:
                name = m.group(1)
                locations.append(name)
    return locations


def extract_pg_params_from_text(text: str):
    params = []  # [(host, port, db)]
    for m in RE_PG_DB.finditer(text):
        hostport, db = m.groups()
        host, port = hostport, ''
        if ':' in hostport:
            host, port = hostport.split(':', 1)
        params.append((host.strip(), port.strip(), db.strip()))
    return params


def extract_tables_from_sql(sql: str):
    tables = set()  # {(schema, table)}
    for t in RE_SQL_TABLE_QUAL.finditer(sql):
        schema = t.group(1).strip('"')
        table = t.group(2).strip('"')
        tables.add((schema, table))
    for t in RE_SQL_TABLE_SIMPLE.finditer(sql):
        token = t.group(1)
        if '.' in token:
            continue
        table = token.strip('"')
        if re.match(r'^[a-zA-Z_][a-zA-Z0-9_]*$', table):
            tables.add(('public', table))
    return tables


def extract_connections_from_mashup(mbytes: bytes, xlsx: Path):
    """Парсит DataMashup: если это ZIP, открываем и читаем Formulas/*.m для извлечения M‑кода.
    Далее в M‑коде ищем PostgreSQL.Database и Value.NativeQuery.
    Возвращает список подробных подключений для YAML.
    """
    texts = []
    # Попытка: DataMashup как внутренний ZIP
    try:
        with zipfile.ZipFile(BytesIO(mbytes), 'r') as mz:
            for name in mz.namelist():
                low = name.lower()
                if low.startswith('formulas/') and low.endswith('.m'):
                    try:
                        data = mz.read(name)
                        txt = decode_text_coarse(data)
                        texts.append(txt)
                    except Exception:
                        continue
    except zipfile.BadZipFile:
        # Fallback: пробуем как есть
        texts.append(decode_text_coarse(mbytes))

    full_text = '\n\n'.join(texts)

    # Извлекаем параметры подключения PG и SQL запросы
    pg_params = extract_pg_params_from_text(full_text)
    sqls = [m.group(1) for m in RE_NATIVE_QUERY.finditer(full_text)]
    sqls = [s.encode('utf-8', 'ignore').decode('unicode_escape') for s in sqls]

    connections = []
    tables_all = set()
    for sql in sqls:
        tables_all |= extract_tables_from_sql(sql)

    # Комбинация параметров и таблиц
    if not pg_params:
        pg_params = [("", "", "")]  # если не нашли PG, но нашли таблицы — сохраним хотя бы их
    for (ip, port, db) in pg_params:
        for (schema, table) in sorted(tables_all):
            connections.append({
                'fileName': xlsx.name,
                'filePath': str(xlsx),
                'dbName': db,
                'dbIp': ip,
                'dbPort': port,
                'dbSchema': schema,
                'dbTable': table,
            })
    return connections


# ================= Табличная схема (fallback) =================

def read_shared_strings(zf: zipfile.ZipFile):
    try:
        root = ET.fromstring(read_zip_member(zf, 'xl/sharedStrings.xml'))
    except ET.ParseError:
        return []
    ss = []
    for si in root.findall(f'{{{NS_MAIN}}}si'):
        txt = ''.join(t.text or '' for t in si.findall(f'.//{{{NS_MAIN}}}t'))
        ss.append(txt)
    return ss


def col_letters_to_index(col_letters: str) -> int:
    result = 0
    for ch in col_letters:
        if 'A' <= ch <= 'Z':
            result = result * 26 + (ord(ch) - ord('A') + 1)
        elif 'a' <= ch <= 'z':
            result = result * 26 + (ord(ch) - ord('a') + 1)
    return result - 1


def iter_sheet_rows(zf: zipfile.ZipFile, sheet_path: str, shared_strings):
    root = ET.fromstring(read_zip_member(zf, sheet_path) or b'<empty/>')
    for row in root.findall(f'{{{NS_MAIN}}}row'):
        values = {}
        for c in row.findall(f'{{{NS_MAIN}}}c'):
            r = c.get('r') or ''
            col_letters = ''.join(ch for ch in r if ch.isalpha())
            if not col_letters:
                continue
            idx = col_letters_to_index(col_letters)
            cell_type = c.get('t')
            v_node = c.find(f'{{{NS_MAIN}}}v')
            text_value = ''
            if cell_type == 's' and v_node is not None and v_node.text is not None:
                try:
                    text_value = shared_strings[int(v_node.text)]
                except Exception:
                    text_value = ''
            elif cell_type == 'inlineStr':
                is_node = c.find(f'{{{NS_MAIN}}}is')
                if is_node is not None:
                    t_node = is_node.find(f'{{{NS_MAIN}}}t')
                    text_value = t_node.text if t_node is not None and t_node.text else ''
            else:
                if v_node is not None and v_node.text is not None:
                    text_value = v_node.text
            values[idx] = text_value
        if not values:
            yield []
            continue
        max_idx = max(values.keys())
        yield [values.get(i, '') for i in range(max_idx + 1)]


def parse_tabular_sources(xlsx: Path):
    sources, targets, tasks, connections = set(), set(), [], []
    with zipfile.ZipFile(xlsx, 'r') as zf:
        ss = read_shared_strings(zf)
        sheet_files = [n for n in zf.namelist() if n.lower().startswith('xl/worksheets/sheet') and n.lower().endswith('.xml')]
        for sheet in sheet_files:
            header_idx = {}
            header_found = False
            for row in iter_sheet_rows(zf, sheet, ss):
                if not row:
                    continue
                normalized = [(v or '').strip().lower() for v in row]
                matches = {HEADER_NORMALIZE.get(n): idx for idx, n in enumerate(normalized) if n in HEADER_NORMALIZE}
                if matches and len(matches) >= len(EXPECTED_HEADERS) // 2 and not header_found:
                    for h in EXPECTED_HEADERS:
                        if h in matches:
                            header_idx[h] = matches[h]
                    if header_idx:
                        header_found = True
                        continue
                if header_found:
                    def gv(h):
                        i = header_idx.get(h)
                        return row[i] if i is not None and i < len(row) else ''
                    file_name = gv('Название файла') or xlsx.name
                    file_path = gv('Путь к файлу') or str(xlsx)
                    db_name = gv('БД (название)')
                    db_ip = gv('IP БД')
                    db_port = gv('Порт БД')
                    db_schema = gv('Схема БД')
                    db_table = gv('Таблица в этой БД')
                    if any([db_name, db_schema, db_table, db_ip, db_port]):
                        connections.append({
                            'fileName': file_name,
                            'filePath': file_path,
                            'dbName': db_name,
                            'dbIp': db_ip,
                            'dbPort': db_port,
                            'dbSchema': db_schema,
                            'dbTable': db_table,
                        })
                        if db_name and db_schema and db_table:
                            sources.add(f'{db_name}.{db_schema}.{db_table}')
                        targets.add(f'file://{file_path}')
            if connections:
                break
    return sources, targets, tasks, connections


# ================= Генерация YAML =================

def generate_yaml_for_excel(xlsx_path: str, output_path: str):
    xlsx = Path(xlsx_path)
    if not xlsx.exists():
        print(f'Ошибка: Excel файл не найден: {xlsx}')
        return

    print(f'Читаю Excel: {xlsx.name}')

    all_sources = set()
    tasks_list = []
    excel_connections = []
    all_targets = set()

    with zipfile.ZipFile(xlsx, 'r') as zf:
        dm = extract_datamashup_bytes(zf)
        if dm:
            conns = extract_connections_from_mashup(dm, xlsx)
            excel_connections.extend(conns)
            # source_tables по FQN формировать не будем без знания service, оставим пустым
            # tasks — по Location из connections.xml
            locations = parse_connections_locations(zf)
            for name in locations:
                tasks_list.append({
                    'name': name,
                    'type': 'PowerQuery',
                    'description': '',
                    'guid': str(uuid.uuid5(uuid.NAMESPACE_DNS, name)),
                    'downstreamTasks': []
                })
            all_targets.add(f'file://{str(xlsx)}')
            print(f'DataMashup: connections={len(conns)}, tasks={len(locations)}')
        else:
            print('DataMashup не найден/не прочитан')

    if not excel_connections:
        sources, targets_fb, tasks_fb, conns_fb = parse_tabular_sources(xlsx)
        all_sources.update(sources)
        tasks_list = tasks_list or tasks_fb
        excel_connections.extend(conns_fb)
        all_targets |= (targets_fb or {f'file://{str(xlsx)}'})

    # Домены
    domains = ['excel']

    # GUID стабилен по пути файла
    guid = str(uuid.uuid5(uuid.NAMESPACE_URL, str(xlsx.resolve()).lower()))

    # Форматирование tasks для коннектора (строковый JSON)
    tasks_parts = []
    for i, task in enumerate(tasks_list):
        indent = '' if i == 0 else '                '
        task_str = f"""{indent}{{
                  \"name\": {json.dumps(task['name'], ensure_ascii=False)},
                  \"type\": {json.dumps(task['type'], ensure_ascii=False)},
                  \"description\": {json.dumps(task['description'], ensure_ascii=False)},
                  \"guid\": {json.dumps(task['guid'], ensure_ascii=False)},
                  \"downstreamTasks\": {json.dumps(task['downstreamTasks'], ensure_ascii=False)}
                }}"""
        tasks_parts.append(task_str)
    tasks_content = ",\n".join(tasks_parts)
    tasks_json = f"'[{tasks_content}]'" if tasks_content else "'[]'"

    yaml_content = f"""source:
  type: customPipeline
  serviceName: Excel
  serviceConnection:
    config:
      type: CustomPipeline
      sourcePythonClass: connector.excel_connector.ExcelConnector
      connectionOptions:
        excel_file_name: \"{xlsx.name}\"
        excel_guid: \"{guid}\"
        description: \"Excel import for {xlsx.name}\"
        excel_connections: {json.dumps(excel_connections, ensure_ascii=False)}
        source_tables: '{json.dumps(sorted(list(all_sources)), ensure_ascii=False)}'
        target_tables: '{json.dumps(sorted(list(all_targets)), ensure_ascii=False)}'
        domains: '{json.dumps(domains, ensure_ascii=False)}'
        tasks: {tasks_json}

  sourceConfig:
    config:
      type: PipelineMetadata
      markDeletedPipelines: false
      overrideMetadata: true

sink:
  type: metadata-rest
  config: {{}}

workflowConfig:
  loggerLevel: INFO
  openMetadataServerConfig:
    hostPort: http://192.168.137.101:8585/api
    authProvider: openmetadata
    securityConfig:
      jwtToken: \"eyJraWQiOiJHYjM4OWEtOWY3Ni1nZGpzLWE5MmotMDI0MmJrOTQzNTYiLCJhbGciOiJSUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJvcGVuLW1ldGFkYXRhLm9yZyIsInN1YiI6ImluZ2VzdGlvbi1ib3QiLCJyb2xlcyI6WyJJbmdlc3Rpb25Cb3RSb2xlIl0sImVtYWlsIjoiaW5nZXN0aW9uLWJvdEBvcGVuLW1ldGFkYXRhLm9yZyIsImlzQm90Ijp0cnVlLCJ0b2tlblR5cGUiOiJCT1QiLCJpYXQiOjE3NDI1NTU5MDEsImV4cCI6bnVsbH0.12pNhGDdAC3uRy5X_TvoflFNmkYeKf8wnrLWFcSBr1hmNAU1crrXAZVZeBBaqF_VjxfapzjdR-wcGlg4nwGMqjprMK7UfOTycZANCVH3hXH_pjc_XKxzYT8yDpTTh9cgpG_pLACNQmXbrWPwGCe0a0J40bAiL5Dx_thZhT_uhZxaM8-COxAIwfE6qq0UvZNMQvqvoAdEOS0alvw2tvKE2SHH0dgvyy1NlJqgLBatGRZKPLSi62iEP-5F72K_Z4ErJhYeNtELfjb8I0PZwE_A6PuNBLCPKjR3nP1cxnGGBg2W_Es4czNbGROnafzwvTmy-MSjDMlFcfMco-JltE2PZg\"
"""

    out = Path(output_path) if output_path else xlsx.with_suffix('.yaml')
    out.parent.mkdir(parents=True, exist_ok=True)
    with open(out, 'w', encoding='utf-8', newline='\n') as f:
        f.write(yaml_content)

    print(f'[+] YAML сгенерирован: {out}')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description='Генератор YAML из Excel (DataMashup Power Query или табличная схема) для OpenMetadata')
    parser.add_argument('excel_file', help='Путь к входному .xlsx файлу')
    parser.add_argument('-o', '--output', help='Путь к выходному .yaml файлу')
    args = parser.parse_args()

    generate_yaml_for_excel(args.excel_file, args.output or '')
