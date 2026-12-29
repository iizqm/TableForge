"""Exercise the real desktop workflow using two 100,000-row registers."""

import argparse
import json
import platform
import sys
import tempfile
import ctypes
from ctypes import wintypes
from pathlib import Path
from time import perf_counter, sleep

import numpy as np
import pandas as pd
from openpyxl import Workbook
from PySide6.QtCore import QSettings, QTimer

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from tableforge import create_app, MainWindow
from tableforge_core import read_sources


def orders(start):
    ids = np.arange(start, start + 100_000)
    cities = np.array(['Москва', 'Казань', 'Пермь', 'Омск', 'Тула'])
    return pd.DataFrame({
        '№ заказа': [f'TF-{i:06}' for i in ids],
        'Дата': '2026-05-01',
        'Клиент': [f'Клиент {i % 500:03}' for i in ids],
        'Город': cities[ids % len(cities)],
        'Товар': np.array(['Кабель', 'Розетка', 'Щит', 'Шина'])[ids % 4],
        'Кол-во': ids % 24 + 1,
        'Сумма, ₽': (ids * 137 + 500) % 100_000 + 100,
        'Статус': np.array(['Оплачен', 'В работе', 'Отгружен'])[ids % 3],
    })


def prepare_inputs(directory):
    original = orders(0)
    revised = orders(1_000)
    revised.loc[:4_999, 'Сумма, ₽'] += 500
    csv_path = directory / 'original.csv'
    xlsx_path = directory / 'revised.xlsx'
    original.to_csv(csv_path, index=False, sep=';', encoding='utf-8-sig')
    book = Workbook(write_only=True)
    sheet = book.create_sheet('Заказы')
    sheet.append(list(revised.columns))
    for row in revised.itertuples(index=False, name=None):
        sheet.append(row)
    book.save(xlsx_path)
    return csv_path, xlsx_path


def peak_working_set_mib():
    if sys.platform != 'win32':
        return None

    class ProcessMemory(ctypes.Structure):
        _fields_ = [('cb', wintypes.DWORD), ('page_faults', wintypes.DWORD)] + [
            (name, ctypes.c_size_t) for name in ('peak_working_set', 'working_set', 'quota_peak_paged',
                                                'quota_paged', 'quota_peak_nonpaged', 'quota_nonpaged',
                                                'pagefile', 'peak_pagefile')]

    counters = ProcessMemory()
    counters.cb = ctypes.sizeof(counters)
    current_process = ctypes.windll.kernel32.GetCurrentProcess
    current_process.restype = wintypes.HANDLE
    get_memory = ctypes.windll.psapi.GetProcessMemoryInfo
    get_memory.argtypes = [wintypes.HANDLE, ctypes.POINTER(ProcessMemory), wintypes.DWORD]
    get_memory.restype = wintypes.BOOL
    if get_memory(current_process(), ctypes.byref(counters), counters.cb):
        return round(counters.peak_working_set / 1024**2, 1)
    return None


def benchmark(directory):
    csv_path, xlsx_path = prepare_inputs(directory)
    settings = QSettings(str(directory / 'test.ini'), QSettings.Format.IniFormat)
    app = create_app()
    window = MainWindow(auto_demo=False, settings=settings)
    window.resize(1360, 800)
    window.show()
    errors = []
    window.error = errors.append
    measurements = []
    ticks = []
    timer = QTimer()
    timer.setInterval(50)
    timer.timeout.connect(lambda: ticks.append(perf_counter()))
    timer.start()

    def measure(name, operation):
        ticks.clear()
        started = perf_counter()
        operation()
        deadline = started + 180
        while window.busy:
            app.processEvents()
            if perf_counter() > deadline:
                raise TimeoutError(name)
            sleep(0.01)
        app.processEvents()
        finished = perf_counter()
        if errors:
            raise RuntimeError(f'{name}: {errors[-1]}')
        points = [started, *ticks, finished]
        max_gap = max(b - a for a, b in zip(points, points[1:]))
        measurements.append({'operation': name, 'seconds': round(finished - started, 3),
                             'max_ui_gap_ms': round(max_gap * 1000)})
        print(f'{name}: {finished - started:.3f} s', flush=True)

    measure('Import CSV (100,000)', lambda: window.load_files([csv_path]))
    assert len(window.sources[0].frame) == 100_000
    measure('Import XLSX (100,000)', lambda: window.load_files([xlsx_path]))
    assert len(window.sources[1].frame) == 100_000
    assert window.source_table.model().rowCount() == 100_000

    window.goto(1)
    measure('Merge (200,000)', window.merge_button.click)
    assert len(window.result) == 200_000
    window.dedup_column.setCurrentText('№ заказа')
    measure('Deduplicate by ID (200,000)', window.dedup_button.click)
    assert len(window.result) == 101_000 and window.removed_duplicates == 99_000
    for ext in ('csv', 'xlsx'):
        export_path = directory / f'result.{ext}'
        measure(f'Export {ext.upper()} (101,000)', lambda: window.export_to('result', export_path))
        assert export_path.is_file()
        imported = read_sources([export_path])[0].frame
        pd.testing.assert_frame_equal(imported, window.result, check_dtype=False)
        del imported

    window.filter_column.setCurrentText('Город')
    window.filter_operator.setCurrentText('Равно')
    window.filter_value.setText('Москва')
    measure('Filter (101,000)', window.filter_button.click)
    assert len(window.result) == 20_200 and window.filtered_rows == 80_800
    window.sort_column.setCurrentText('Сумма, ₽')
    window.sort_order.setCurrentIndex(1)
    measure('Sort (20,200)', window.sort_button.click)
    assert window.result['Сумма, ₽'].is_monotonic_decreasing
    measure('Undo sorting', window.undo_button.click)
    measure('Undo filtering', window.undo_button.click)
    assert len(window.result) == 101_000 and not window.filtered_rows
    measure('Undo deduplication', window.undo_button.click)
    assert len(window.result) == 200_000 and not window.removed_duplicates
    assert window.result_table.model().rowCount() == 200_000
    measure('Preview final row (200,000)', window.result_table.scrollToBottom)
    last = window.result_table.model().index(199_999, 0)
    assert last.data() == 'TF-100999'

    window.goto(2)
    window.compare_left.setCurrentIndex(0)
    window.compare_right.setCurrentIndex(1)
    window.compare_key.setCurrentText('№ заказа')
    measure('Compare (100,000 + 100,000)', window.compare_button.click)
    expected = {'Добавлено': 1_000, 'Удалено': 1_000, 'Изменено': 5_000, 'Совпадает': 94_000}
    assert window.comparison.counts == expected
    assert len(window.comparison.changed_cells) == 5_000
    window.comparison_filter.setCurrentText('Только различия')
    assert window.comparison_table.model().rowCount() == 7_000
    window.goto(3)
    measure('Export report', lambda: window.export_to('report', directory / 'report.xlsx'))
    assert (directory / 'report.xlsx').is_file()
    timer.stop()
    window.close()
    return {'platform': platform.platform(), 'python': platform.python_version(), 'pandas': pd.__version__,
            'peak_working_set_mib': peak_working_set_mib(),
            'input_rows': [100_000, 100_000], 'columns': 8, 'merged_rows': 200_000,
            'unique_rows': 101_000, 'filtered_rows': 20_200, 'comparison_counts': expected,
            'measurements': measurements}


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--output', type=Path, help='Save the measured results as JSON')
    args = parser.parse_args()
    with tempfile.TemporaryDirectory() as temporary:
        report = benchmark(Path(temporary))
    if args.output:
        args.output.write_text(json.dumps(report, indent=2, ensure_ascii=False) + '\n', encoding='utf-8')
    print('All benchmark assertions passed.')


if __name__ == '__main__':
    main()
