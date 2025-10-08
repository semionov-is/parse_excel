# -*- coding: utf-8 -*-
"""
Парсер Excel-файла (без COM/win32): извлекает Power Query M-код из DataMashup и парсит подключения.

Шаги:
- Открыть .xlsx как ZIP
- Найти customXml/* с узлом <DataMashup xmlns="http://schemas.microsoft.com/DataMashup"> (base64)
- Декодировать base64 в байты
- Найти встроенный ZIP по сигнатуре PK\x03\x04 (часто Mashup содержит внутренний архив с Formulas/*.m)
  - Если нашли — вытащить *.m, агрегировать M-код
  - Если нет — попытаться декодировать бинарь как текст и найти M-подстроки
- В M-коде искать конструкции:
  Value.NativeQuery(PostgreSQL.Database("ip:port", "dbname"), "select ...")
- Извлекать dbIp, dbPort, dbName, а также (schema, table) из SQL (FROM/JOIN)
- Выводит JSON-массив объектов с полями:
  Название файла, Путь к файлу, БД (название), IP БД, Порт БД, Схема БД, Таблица в этой БД
"""

import argparse
import base64
import json
import re
import zipfile
import zlib
from io import BytesIO
from pathlib import Path
from xml.etree import ElementTree as ET

NS_DM = 'http://schemas.microsoft.com/DataMashup'

# Регулярки для M/SQL
RE_NATIVEQUERY_WITH_PG = re.compile(
    r"Value\.NativeQuery\(\s*PostgreSQL\.Database\(\s*\"([^\"]+)\"\s*,\s*\"([^\"]+)\"\s*\)\s*,\s*\"((?:[^\"]|\"\")*)\"",
    re.IGNORECASE | re.DOTALL,
)
RE_SQL_FROMJOIN_QUAL = re.compile(r"(?i)\b(from|join)\s+((?:\"[^\"]+\"|[a-zA-Z_][\w$]*)(?:\.(?:\"[^\"]+\"|[a-zA-Z_][\w$]*))?)")
RE_SQL_FROMJOIN_SIMPLE = re.compile(r"(?i)\b(from|join)\s+((?:\"[^\"]+\"|[a-zA-Z_][\w$]*))(?!\.)")


def read_datamashup_bytes(xlsx_path: Path) -> bytes:
    with zipfile.ZipFile(xlsx_path, 'r') as zf:
        for name in zf.namelist():
            if not (name.startswith('customXml/') and name.endswith('.xml')):
                continue
            data = zf.read(name)
            try:
                root = ET.fromstring(data)
            except ET.ParseError:
                continue
            if root.tag.endswith('DataMashup') and (root.tag.startswith('{'+NS_DM+'}') or 'DataMashup' in root.tag):
                text = ''.join(root.itertext()).strip()
                if not text:
                    continue
                try:
                    b64 = ''.join(text.split())
                    return base64.b64decode(b64)
                except Exception:
                    continue
    return b''


def find_embedded_zips(blob: bytes):
    """Ищет все подпоследовательности ZIP по сигнатуре PK\x03\x04 и возвращает список ZipFile (BytesIO)"""
    zips = []
    i = 0
    sig = b'PK\x03\x04'
    while True:
        idx = blob.find(sig, i)
        if idx == -1:
            break
        # Пытаемся открыть как Zip, начиная с этого смещения
        try:
            mz = zipfile.ZipFile(BytesIO(blob[idx:]))
            # Проверочный вызов
            mz.namelist()
            zips.append(mz)
        except Exception:
            pass
        i = idx + 4
    return zips


def decode_text(blob: bytes) -> str:
    try:
        return blob.decode('utf-8')
    except Exception:
        return blob.decode('latin-1', errors='ignore')


def unescape_m_string(s: str) -> str:
    return s.replace('""', '"')


def strip_quotes(identifier: str) -> str:
    if identifier.startswith('"') and identifier.endswith('"') and len(identifier) >= 2:
        return identifier[1:-1]
    return identifier


def extract_tables(sql: str):
    tables = set()
    for m in RE_SQL_FROMJOIN_QUAL.finditer(sql):
        full = m.group(2)
        if '.' in full:
            schema, table = full.split('.', 1)
            schema = strip_quotes(schema)
            table = strip_quotes(table)
            tables.add((schema, table))
    for m in RE_SQL_FROMJOIN_SIMPLE.finditer(sql):
        name = m.group(2)
        if '.' in name:
            continue
        table = strip_quotes(name)
        if re.match(r'^[a-zA-Z_][\w$]*$', table):
            tables.add(("public", table))
    return tables


def parse_m_text(m_text: str, file_name: str, file_path: str):
    results = []
    for m in RE_NATIVEQUERY_WITH_PG.finditer(m_text):
        hostport = m.group(1).strip()
        dbname = m.group(2).strip()
        sql_raw = m.group(3)
        sql = unescape_m_string(sql_raw)

        ip = hostport
        port = ""
        if ':' in hostport:
            ip, port = hostport.split(':', 1)
            ip = ip.strip()
            port = port.strip()

        for (schema, table) in sorted(extract_tables(sql)):
            results.append({
                "fileName": file_name,
                "filePath": file_path,
                "dbName": dbname,
                "dbIp": ip,
                "dbPort": port,
                "dbSchema": schema,
                "dbTable": table,
            })
    return results


def extract_connections_from_excel(xlsx_path: Path):
    dm = read_datamashup_bytes(xlsx_path)
    if not dm:
        return []

    # 1) Пробуем найти встроенные ZIP в DataMashup
    texts = []
    for mz in find_embedded_zips(dm):
        for name in mz.namelist():
            low = name.lower()
            if low.endswith('.m') or low.endswith('.pq'):  # возможные расширения M-кода
                try:
                    data = mz.read(name)
                    txt = decode_text(data)
                    texts.append(txt)
                except Exception:
                    continue

    # 2) Если ничего не нашли — пробуем распаковать возможные zlib/gzip-потоки и искать в них
    if not texts:
        candidates = []
        data = dm
        # поиск zlib (0x78 0x01/0x5E/0x9C/0xDA)
        zheads = {b"\x78\x01", b"\x78\x5e", b"\x78\x9c", b"\x78\xda"}
        i = 0
        L = len(data)
        while i < L - 2:
            chunk = data[i:i+2]
            if chunk in zheads:
                try:
                    txt = zlib.decompress(data[i:])
                    candidates.append(decode_text(txt))
                    # продвигаем дальше чтобы избежать повторов
                    i += 2
                    continue
                except Exception:
                    pass
            # gzip header
            if data[i:i+2] == b"\x1f\x8b":
                try:
                    txt = zlib.decompress(data[i:], zlib.MAX_WBITS | 16)
                    candidates.append(decode_text(txt))
                    i += 2
                    continue
                except Exception:
                    pass
            i += 1
        # также добавим прямую попытку декодирования всего бинаря
        candidates.append(decode_text(dm))
        for c in candidates:
            if ('PostgreSQL.Database' in c) or ('Value.NativeQuery' in c):
                texts.append(c)
                # не прерываем, чтобы собрать максимум текстов

    results = []
    for t in texts:
        results.extend(parse_m_text(t, file_name=xlsx_path.name, file_path=str(xlsx_path)))
    return results


def main():
    ap = argparse.ArgumentParser(description="Парсер Excel DataMashup (без COM) для извлечения подключений из Power Query")
    ap.add_argument("excel", help="Путь к .xlsx")
    args = ap.parse_args()

    xlsx_path = Path(args.excel)
    if not xlsx_path.exists():
        print(f"Ошибка: файл не найден: {xlsx_path}")
        return

    connections = extract_connections_from_excel(xlsx_path)

    print(json.dumps(connections, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
