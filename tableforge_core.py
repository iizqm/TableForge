"""Data processing independent of the desktop interface."""

from __future__ import annotations

from dataclasses import dataclass
from contextlib import suppress
from pathlib import Path
from tempfile import NamedTemporaryFile
from datetime import datetime, date, time, timedelta
import csv
import math
import os

import pandas as pd


@dataclass
class Source:
    name: str
    path: Path
    frame: pd.DataFrame


@dataclass
class Comparison:
    frame: pd.DataFrame
    changed_cells: set[tuple[int, int]]
    counts: dict[str, int]
    key: str


def normalize_headers(frame: pd.DataFrame) -> pd.DataFrame:
    frame.columns = [str(column) for column in frame.columns]
    if not frame.columns.is_unique:
        raise ValueError('Названия столбцов должны быть уникальными.')
    return frame


def read_sources(paths, progress=lambda *_: None) -> list[Source]:
    sources = []
    paths = list(map(Path, paths))
    for index, path in enumerate(paths):
        progress(10 + int(index / max(len(paths), 1) * 80), f'Чтение {path.name}…')
        try:
            suffix = path.suffix.lower()
            if suffix in ('.xlsx', '.xlsm'):
                sheets = pd.read_excel(path, sheet_name=None, engine='openpyxl')
                for sheet, frame in sheets.items():
                    name = path.name if len(sheets) == 1 else f'{path.name} · {sheet}'
                    sources.append(Source(name, path, normalize_headers(frame)))
            elif suffix == '.csv':
                for encoding in ('utf-8-sig', 'cp1251'):
                    try:
                        with path.open(encoding=encoding, newline='') as stream:
                            sample = stream.read(65536)
                        if len(sample) == 65536 and '\n' in sample:
                            sample = sample.rsplit('\n', 1)[0]
                        try:
                            delimiter = csv.Sniffer().sniff(sample, delimiters=';,\t|').delimiter
                        except csv.Error:
                            delimiter = ','
                        frame = pd.read_csv(path, sep=delimiter, encoding=encoding)
                        break
                    except UnicodeDecodeError:
                        if encoding == 'cp1251':
                            raise
                sources.append(Source(path.name, path, normalize_headers(frame)))
            else:
                raise ValueError('Поддерживаются файлы XLSX, XLSM и CSV.')
        except Exception as error:
            raise ValueError(f'{path.name}: {error}') from error
    progress(100, 'Файлы загружены')
    return sources


def merge_frames(frames: list[pd.DataFrame]) -> pd.DataFrame:
    if not frames:
        raise ValueError('Выберите хотя бы одну таблицу для объединения.')
    return pd.concat(frames, ignore_index=True, sort=False)


def deduplicate(frame: pd.DataFrame, column: str | None = None):
    return frame.drop_duplicates(subset=[column] if column else None, keep='first').reset_index(drop=True)


FILTER_OPERATORS = ('Содержит', 'Равно', 'Не равно', 'Больше', 'Меньше', 'Пусто', 'Не пусто')


def filter_frame(frame: pd.DataFrame, column: str, operator: str, value: str) -> pd.DataFrame:
    series = frame[column]
    if operator == 'Пусто':
        mask = series.isna() | series.astype('string').str.strip().eq('').fillna(False)
    elif operator == 'Не пусто':
        mask = ~(series.isna() | series.astype('string').str.strip().eq('').fillna(False))
    elif operator in ('Больше', 'Меньше'):
        try:
            number = float(value.replace(',', '.'))
        except ValueError as error:
            raise ValueError('Введите число для выбранного условия.') from error
        numeric = pd.to_numeric(series, errors='coerce')
        if len(series) and numeric.notna().sum() == 0:
            raise ValueError('В выбранном столбце нет числовых значений.')
        mask = numeric.gt(number) if operator == 'Больше' else numeric.lt(number)
    elif operator in ('Равно', 'Не равно'):
        if pd.api.types.is_numeric_dtype(series):
            try:
                equal = series.eq(float(value.replace(',', '.')))
            except ValueError as error:
                raise ValueError('Введите число для числового столбца.') from error
        else:
            equal = series.astype('string').str.casefold().eq(value.casefold())
        mask = equal if operator == 'Равно' else ~equal
        mask = mask & series.notna()
    elif operator == 'Содержит':
        mask = series.astype('string').str.contains(value, case=False, regex=False, na=False)
    else:
        raise ValueError('Неизвестное условие фильтрации.')
    return frame.loc[mask.fillna(False)].reset_index(drop=True)


def sort_frame(frame: pd.DataFrame, column: str, ascending=True) -> pd.DataFrame:
    try:
        result = frame.sort_values(column, ascending=ascending, kind='stable', na_position='last')
    except TypeError:
        result = frame.sort_values(column, ascending=ascending, kind='stable', na_position='last',
                                   key=lambda series: series.astype('string'))
    return result.reset_index(drop=True)


def display_value(value) -> str:
    if pd.isna(value):
        return ''
    if isinstance(value, pd.Timestamp):
        return value.strftime('%d.%m.%Y') if value == value.normalize() else str(value)
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


def key_index(frame, key, label):
    series = frame[key]
    keys = series.map(display_value).astype('string')
    if keys.str.strip().eq('').any():
        raise ValueError(f'В таблице «{label}» обнаружены пустые ключи.')
    if keys.duplicated().any():
        raise ValueError(f'Ключ «{key}» повторяется в таблице «{label}». Выберите уникальный столбец.')
    return {value: index for index, value in enumerate(keys)}


def compare_frames(left: pd.DataFrame, right: pd.DataFrame, key: str,
                   progress=lambda *_: None) -> Comparison:
    if key not in left or key not in right:
        raise ValueError('Выбранный ключ должен присутствовать в обеих таблицах.')
    a = key_index(left, key, 'Исходная')
    b = key_index(right, key, 'Новая')
    columns = list(dict.fromkeys([*left.columns, *right.columns]))
    columns.remove(key)
    status_column = 'Статус сравнения'
    while status_column in columns or status_column == key:
        status_column += ' (результат)'
    statuses = {'Добавлено': 0, 'Удалено': 0, 'Изменено': 0, 'Совпадает': 0}
    changed_cells = set()
    rows = []
    keys = list(dict.fromkeys([*a, *b]))
    left_values = left.to_dict('records')
    right_values = right.to_dict('records')
    for row_index, key_value in enumerate(keys):
        if row_index % 200 == 0:
            progress(10 + int(row_index / max(len(keys), 1) * 85), 'Сопоставление строк…')
        old = left_values[a[key_value]] if key_value in a else None
        new = right_values[b[key_value]] if key_value in b else None
        status = 'Совпадает'
        values = []
        if old is None or new is None:
            status = 'Добавлено' if old is None else 'Удалено'
            values = [(new or old).get(column) for column in columns]
        else:
            for col_index, column in enumerate(columns, 2):
                old_value = display_value(old.get(column))
                new_value = display_value(new.get(column))
                if old_value != new_value or (column in old) != (column in new):
                    status = 'Изменено'
                    values.append(f'{old_value or "∅"} → {new_value or "∅"}')
                    changed_cells.add((row_index, col_index))
                else:
                    values.append(new.get(column))
        statuses[status] += 1
        rows.append([status, key_value, *values])
    progress(100, 'Сравнение завершено')
    result = pd.DataFrame(rows, columns=[status_column, key, *columns])
    return Comparison(result, changed_cells, statuses, key)


def excel_value(value):
    if not pd.api.types.is_scalar(value):
        return str(value)
    if pd.isna(value):
        return None
    if isinstance(value, pd.Timestamp):
        return value.to_pydatetime(warn=False)
    if isinstance(value, timedelta):
        return value.total_seconds() / 86400
    if hasattr(value, 'item'):
        value = value.item()
    if isinstance(value, float) and not math.isfinite(value):
        return str(value)
    if isinstance(value, (str, bool, int, float, datetime, date, time)):
        return value
    return str(value)


def write_excel_sheet(book, frame, name, on_row):
    from openpyxl.cell import WriteOnlyCell
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter

    if len(frame) + 1 > 1_048_576 or len(frame.columns) > 16_384:
        raise ValueError('Таблица превышает размер листа Excel. Используйте экспорт в CSV.')
    sheet = book.create_sheet(name)
    if not len(frame.columns):
        return
    sheet.freeze_panes = 'A2'
    last_column = get_column_letter(len(frame.columns))
    sheet.auto_filter.ref = f'A1:{last_column}{len(frame) + 1}'
    sheet.sheet_view.showGridLines = False
    sheet.row_dimensions[1].height = 23
    for i, column in enumerate(frame.columns, 1):
        lengths = frame[column].head(200).map(lambda value: len(display_value(value)))
        sheet.column_dimensions[get_column_letter(i)].width = min(75, max(13, len(str(column)) + 3, int(lengths.max()) + 3 if len(lengths) else 0))

    def literal_cell(value):
        cell = WriteOnlyCell(sheet, value=value)
        if isinstance(value, str):
            cell.data_type = 's'
        return cell

    header_fill = PatternFill('solid', fgColor='174F69')
    header_font = Font(color='FFFFFF', bold=True)
    headers = []
    for column in frame.columns:
        cell = literal_cell(str(column))
        cell.fill = header_fill
        cell.font = header_font
        headers.append(cell)
    sheet.append(headers)
    stripe = PatternFill('solid', fgColor='F0F5F6')
    section_fill = PatternFill('solid', fgColor='DCEFED')
    section_font = Font(color='087F80', bold=True)
    previous_section = None
    if name != 'Итоги' and len(frame):
        sheet.conditional_formatting.add(f'A2:{last_column}{len(frame) + 1}',
                                         FormulaRule(formula=['MOD(ROW(),2)=0'], fill=stripe))
    for row_number, raw in enumerate(frame.itertuples(index=False, name=None), 2):
        row = [excel_value(value) for value in raw]
        if name == 'Итоги':
            new_section = row[0] != previous_section
            previous_section = row[0]
            cells = [literal_cell(value) for value in row]
            for cell in cells:
                if new_section or row_number % 2 == 0:
                    cell.fill = section_fill if new_section else stripe
            if new_section:
                cells[0].font = section_font
            sheet.append(cells)
        else:
            sheet.append([literal_cell(value) if isinstance(value, str) and
                          (value.startswith('=') or value in ('#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A'))
                          else value for value in row])
        if (row_number - 1) % 5000 == 0:
            on_row(row_number - 1)
    on_row(len(frame))


def export_frames(sheets: dict[str, pd.DataFrame], csv_frame: pd.DataFrame, destination: str | Path,
                  progress=lambda *_: None):
    destination = Path(destination)
    ext = destination.suffix.lower()
    if ext not in ('.xlsx', '.csv'):
        raise ValueError('Укажите расширение XLSX или CSV.')
    with NamedTemporaryFile(dir=destination.parent, suffix=ext, delete=False) as handle:
        temporary = Path(handle.name)
    try:
        if ext == '.xlsx':
            from openpyxl import Workbook
            book = Workbook(write_only=True)
            total = max(1, sum(len(frame) for frame in sheets.values()))
            completed = 0
            try:
                for name, frame in sheets.items():
                    write_excel_sheet(book, frame, name,
                                      lambda rows: progress(10 + int((completed + rows) / total * 80), 'Запись Excel…'))
                    completed += len(frame)
                progress(95, 'Сохранение Excel…')
                book.save(temporary)
            except BaseException:
                # The write-only worksheet XML lives in temporary files until book.save().
                for sheet in book.worksheets:
                    writer = sheet._writer
                    if writer is not None and Path(writer.out).exists():
                        with suppress(Exception):
                            if not sheet.closed:
                                sheet.close()
                        with suppress(Exception):
                            writer.close()
                        with suppress(OSError, ValueError):
                            writer.cleanup()
                raise
            finally:
                book.close()
        else:
            csv_frame.to_csv(temporary, index=False, encoding='utf-8-sig', sep=';')
        os.replace(temporary, destination)
    finally:
        temporary.unlink(missing_ok=True)


def export_frame(frame: pd.DataFrame, destination: str | Path, progress=lambda *_: None):
    export_frames({'Результат': frame}, frame, destination, progress)


def export_report(summary: pd.DataFrame, journal: pd.DataFrame, destination: str | Path, progress=lambda *_: None):
    rows = journal.rename(columns={'Операция': 'Показатель', 'Время': 'Значение'}).copy()
    rows.insert(0, 'Раздел', 'Журнал')
    csv_report = pd.concat([summary, rows], ignore_index=True, sort=False)
    export_frames({'Итоги': summary, 'Журнал': journal}, csv_report, destination, progress)
