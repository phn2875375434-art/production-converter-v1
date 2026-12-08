"""Persistent BOM order number allocation for one workspace."""

from contextlib import closing
from datetime import date
from pathlib import Path
import re
import sqlite3

from converter import ConversionError


def reserve_bom_order_numbers(database: Path, day: date, skus: list[str]) -> dict[str, str]:
    for sku in skus:
        if re.search(r'[<>:"/\\|?*\x00-\x1f]', sku):
            raise ConversionError(f'货号 {sku} 包含不能用于生产单文件名的字符。')

    numbers = {}
    with closing(sqlite3.connect(database)) as connection, connection:
        connection.execute(
            'CREATE TABLE IF NOT EXISTS bom_sequences ('
            'day TEXT NOT NULL, sku TEXT COLLATE NOCASE NOT NULL, last_number INTEGER NOT NULL, '
            'PRIMARY KEY (day, sku))'
        )
        connection.execute('BEGIN IMMEDIATE')
        for sku in skus:
            key = (day.isoformat(), sku)
            connection.execute(
                'INSERT INTO bom_sequences VALUES (?, ?, 1) '
                'ON CONFLICT(day, sku) DO UPDATE SET last_number = last_number + 1',
                key,
            )
            serial, = connection.execute(
                'SELECT last_number FROM bom_sequences WHERE day = ? AND sku = ?', key,
            ).fetchone()
            numbers[sku] = f'{sku}-{day:%m%d}-{serial:02d}'
    return numbers
