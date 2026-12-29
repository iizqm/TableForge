import os
import sys
import tempfile
import time
import unittest
from pathlib import Path
from unittest.mock import patch

import pandas as pd
from pandas.testing import assert_frame_equal

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from tableforge_core import (read_sources, merge_frames, deduplicate, filter_frame, sort_frame,
                             compare_frames, export_frame)
from tableforge import create_app, MainWindow
from PySide6.QtCore import Qt, QSettings, QTimer
from PySide6.QtWidgets import QCheckBox, QComboBox, QDialogButtonBox
from PySide6.QtTest import QTest


DEMO = Path(__file__).resolve().parents[1] / 'demo_data'
DEMO_PATHS = [DEMO / 'Заказы_май.xlsx', DEMO / 'Заказы_июнь.csv', DEMO / 'Заказы_май_сверка.xlsx']


class CoreTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.a, cls.b, cls.c = read_sources(DEMO_PATHS)

    def test_import_multi_and_delimiter(self):
        self.assertEqual([source.frame.shape for source in (self.a, self.b, self.c)], [(48, 8), (48, 8), (49, 8)])
        self.assertEqual(list(self.a.frame.columns), list(self.b.frame.columns))
        with tempfile.TemporaryDirectory() as d:
            path = Path(d) / 'legacy.csv'
            path.write_text('Код;Имя\n1;Москва\n', encoding='cp1251')
            self.assertEqual(read_sources([path])[0].frame.iloc[0, 1], 'Москва')
            with pd.ExcelWriter(Path(d) / 'sheets.xlsx', engine='openpyxl') as writer:
                self.a.frame.head(1).to_excel(writer, sheet_name='Один', index=False)
                self.b.frame.head(2).to_excel(writer, sheet_name='Два', index=False)
            self.assertEqual([len(s.frame) for s in read_sources([Path(d) / 'sheets.xlsx'])], [1, 2])

    def test_merge_and_dedup(self):
        merged = merge_frames([self.a.frame, self.b.frame])
        self.assertEqual(len(merged), 96)
        self.assertEqual(len(deduplicate(merged)), 90)
        self.assertEqual(len(deduplicate(merged, '№ заказа')), 90)
        heterogeneous = merge_frames([pd.DataFrame({'a': [1]}), pd.DataFrame({'b': [2]})])
        self.assertEqual(heterogeneous.shape, (2, 2))
        self.assertTrue(pd.isna(heterogeneous.loc[0, 'b']))
        with self.assertRaises(ValueError):
            merge_frames([])

    def test_filters_and_sort(self):
        frame = pd.DataFrame({'name': ['Москва', 'Казань', None, 'МОСКВА', ''], 'price': [200, 30, None, 100, 10]})
        ids = filter_frame(frame, 'name', 'Равно', 'москва').index.tolist()
        self.assertEqual(ids, [0, 1])
        self.assertEqual(len(filter_frame(frame, 'name', 'Содержит', 'скв')), 2)
        self.assertEqual(len(filter_frame(frame, 'name', 'Не равно', 'Москва')), 2)
        self.assertEqual(len(filter_frame(frame, 'name', 'Пусто', '')), 2)
        self.assertEqual(len(filter_frame(frame, 'name', 'Не пусто', '')), 3)
        self.assertEqual(len(filter_frame(frame, 'price', 'Больше', '50')), 2)
        self.assertEqual(len(filter_frame(frame, 'price', 'Меньше', '100')), 2)
        self.assertEqual(len(filter_frame(frame, 'price', 'Равно', '100')), 1)
        self.assertEqual(sort_frame(frame, 'price', False).price.head(4).tolist(), [200, 100, 30, 10])
        self.assertEqual(sort_frame(frame, 'price').price.head(4).tolist(), [10, 30, 100, 200])
        with self.assertRaises(ValueError):
            filter_frame(frame, 'price', 'Больше', 'abc')

    def test_comparison(self):
        compared = compare_frames(self.a.frame, self.c.frame, '№ заказа')
        self.assertEqual(compared.counts, {'Добавлено': 4, 'Удалено': 3, 'Изменено': 4, 'Совпадает': 41})
        self.assertEqual(len(compared.changed_cells), 5)
        self.assertEqual(len(compared.frame), 52)
        self.assertTrue(any('→' in str(compared.frame.iat[row, col]) for row, col in compared.changed_cells))
        with self.assertRaises(ValueError):
            compare_frames(self.a.frame, self.b.frame, '№ заказа')
        with self.assertRaises(ValueError):
            compare_frames(pd.DataFrame({'id': [None]}), pd.DataFrame({'id': [1]}), 'id')
        with self.assertRaises(ValueError):
            compare_frames(self.a.frame, self.c.frame, 'Несуществующий ключ')
        empty = self.a.frame.iloc[:0]
        self.assertEqual(compare_frames(empty, self.a.frame, '№ заказа').counts['Добавлено'], 48)
        self.assertEqual(compare_frames(empty, empty, '№ заказа').frame.shape, (0, 9))

    def test_export_and_errors(self):
        with tempfile.TemporaryDirectory() as d:
            for extension in ('xlsx', 'csv'):
                path = Path(d) / f'export.{extension}'
                export_frame(self.a.frame, path)
                assert_frame_equal(self.a.frame, read_sources([path])[0].frame, check_dtype=False)
            path = Path(d) / 'wrong.xlsx'
            path.write_text('broken')
            with self.assertRaises(ValueError):
                read_sources([path])
            with self.assertRaises(ValueError):
                export_frame(self.a.frame, Path(d) / 'wrong.txt')
            self.assertEqual(len(list(Path(d).iterdir())), 3)

    def test_streaming_excel_preserves_values_and_layout(self):
        from openpyxl import load_workbook
        frame = pd.DataFrame({'Код': [1, 2], 'Текст': ['=1+1', '#VALUE!'],
                              'Дата': [pd.Timestamp('2026-01-15'), pd.NaT]})
        with tempfile.TemporaryDirectory() as d:
            path = Path(d) / 'formatted.xlsx'
            progress = []
            export_frame(frame, path, lambda value, _: progress.append(value))
            workbook = load_workbook(path)
            sheet = workbook.active
            self.assertEqual(sheet['B2'].value, '=1+1')
            self.assertEqual(sheet['B2'].data_type, 's')
            self.assertEqual(sheet['B3'].value, '#VALUE!')
            self.assertEqual(sheet['C2'].value, frame['Дата'].iloc[0].to_pydatetime())
            self.assertIsNone(sheet['C3'].value)
            self.assertEqual(sheet.freeze_panes, 'A2')
            self.assertEqual(sheet.auto_filter.ref, 'A1:C3')
            self.assertEqual(len(sheet.conditional_formatting), 1)
            self.assertEqual(progress, [90, 95])
            workbook.close()


def wait_job(app, window):
    deadline = time.monotonic() + 15
    while window.busy and time.monotonic() < deadline:
        app.processEvents()
        time.sleep(0.02)
    app.processEvents()
    if window.busy:
        raise AssertionError('Background job exceeded timeout')


class DesktopTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = create_app()

    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.settings_path = Path(directory.name) / 'settings.ini'
        self.settings = QSettings(str(self.settings_path), QSettings.Format.IniFormat)

    def test_end_to_end_ui(self):
        window = MainWindow(auto_demo=False, settings=self.settings)
        window.show()
        self.addCleanup(window.close)
        with patch.object(window, 'error') as error, tempfile.TemporaryDirectory() as d:
            with patch('tableforge.QFileDialog.getOpenFileNames', return_value=([str(p) for p in DEMO_PATHS], '')):
                window.add_files_button.click()
                self.assertTrue(window.busy)
                self.assertFalse(window.progress.isHidden())
                wait_job(self.app, window)
            self.assertEqual(window.source_count.value.text(), '3')
            self.assertEqual(window.source_table.model().rowCount(), 48)
            window.source_list.setCurrentRow(1)
            self.assertEqual(window.source_table.model().columnCount(), 8)
            window.goto(1)
            window.merge_button.click()
            wait_job(self.app, window)
            self.assertEqual(len(window.result), 96)
            window.dedup_column.setCurrentIndex(0)
            window.dedup_button.click()
            wait_job(self.app, window)
            self.assertEqual(len(window.result), 90)
            self.assertEqual(window.removed_duplicates, 6)
            window.filter_column.setCurrentText('Город')
            window.filter_operator.setCurrentText('Равно')
            window.filter_value.setText('Москва')
            window.filter_button.click()
            wait_job(self.app, window)
            self.assertGreater(len(window.result), 0)
            self.assertTrue(window.result['Город'].eq('Москва').all())
            window.sort_column.setCurrentText('Сумма, ₽')
            window.sort_order.setCurrentIndex(1)
            window.sort_button.click()
            wait_job(self.app, window)
            self.assertTrue(window.result['Сумма, ₽'].is_monotonic_decreasing)
            for ext in ('xlsx', 'csv'):
                destination = Path(d) / f'ui-result.{ext}'
                with patch('tableforge.QFileDialog.getSaveFileName', return_value=(str(destination), '')):
                    window.export_result_button.click()
                    wait_job(self.app, window)
                self.assertTrue(destination.is_file())
            window.goto(2)
            window.compare_left.setCurrentIndex(0)
            window.compare_right.setCurrentIndex(2)
            window.compare_key.setCurrentText('№ заказа')
            window.compare_button.click()
            wait_job(self.app, window)
            self.assertEqual(window.comparison.counts['Изменено'], 4)
            window.comparison_filter.setCurrentText('Только различия')
            self.assertEqual(window.comparison_table.model().rowCount(), 11)
            window.export_to('comparison', Path(d) / 'compare.xlsx')
            wait_job(self.app, window)
            self.assertTrue((Path(d) / 'compare.xlsx').is_file())
            window.goto(3)
            self.assertEqual(window.history_table.model().rowCount(), len(window.history))
            summary = window.report_summary_frame()
            self.assertEqual(summary.loc[summary['Показатель'] == 'Строк в результате', 'Значение'].iloc[0], 19)
            self.assertEqual(summary.loc[summary['Показатель'] == 'Всего различий', 'Значение'].iloc[0], 11)
            window.export_to('report', Path(d) / 'report.xlsx')
            wait_job(self.app, window)
            sheets = pd.read_excel(Path(d) / 'report.xlsx', sheet_name=None, engine='openpyxl')
            self.assertEqual(set(sheets), {'Итоги', 'Журнал'})
            self.assertIn('Длительность, мс', sheets['Журнал'].columns)
            self.assertIn('Сокращение, %', sheets['Итоги']['Показатель'].tolist())
            window.export_to('report', Path(d) / 'report.csv')
            wait_job(self.app, window)
            csv_report = pd.read_csv(Path(d) / 'report.csv', sep=';', encoding='utf-8-sig')
            self.assertIn('Журнал', csv_report['Раздел'].tolist())
            self.assertIn('Обработка', csv_report['Раздел'].tolist())
            error.assert_not_called()
            window.goto(1)
            window.filter_column.setCurrentText('Сумма, ₽')
            window.filter_operator.setCurrentText('Больше')
            window.filter_value.setText('abc')
            old_result = window.result.copy()
            window.filter_button.click()
            wait_job(self.app, window)
            error.assert_called_once()
            assert_frame_equal(window.result, old_result)
            window.reset_button.click()
            self.assertEqual(len(window.result), 96)
            self.assertEqual(window.removed_duplicates, 0)
            window.goto(0)
            window.source_list.setCurrentRow(2)
            window.remove_button.click()
            self.assertEqual(len(window.sources), 2)

    def test_undo_processing(self):
        window = MainWindow(auto_demo=False, settings=self.settings)
        window.show()
        self.addCleanup(window.close)
        with patch.object(window, 'error') as error:
            window.load_files(DEMO_PATHS)
            wait_job(self.app, window)
            window.goto(1)
            self.assertFalse(window.undo_button.isEnabled())
            window.merge_button.click()
            wait_job(self.app, window)
            merged = window.result.copy()
            window.dedup_button.click()
            wait_job(self.app, window)
            cleaned = window.result.copy()
            window.filter_column.setCurrentText('Город')
            window.filter_operator.setCurrentText('Равно')
            window.filter_value.setText('Москва')
            window.filter_button.click()
            wait_job(self.app, window)
            filtered = window.result.copy()
            window.sort_column.setCurrentText('Сумма, ₽')
            window.sort_order.setCurrentIndex(1)
            window.sort_button.click()
            wait_job(self.app, window)
            window.activateWindow()
            window.result_table.setFocus()
            QTest.keyClick(window.result_table, Qt.Key.Key_Z, Qt.KeyboardModifier.ControlModifier)
            self.app.processEvents()
            assert_frame_equal(window.result, filtered)
            self.assertEqual(window.filtered_rows, 71)
            window.undo_button.click()
            assert_frame_equal(window.result, cleaned)
            self.assertEqual((window.removed_duplicates, window.filtered_rows), (6, 0))
            window.undo_button.click()
            assert_frame_equal(window.result, merged)
            self.assertEqual(window.removed_duplicates, 0)
            self.assertEqual(window.history[-1]['Операция'], 'Отмена')
            window.undo_button.click()
            self.assertIsNone(window.result)
            self.assertEqual(window.history[-1]['Параметры'], 'Объединение')
            self.assertFalse(window.undo_button.isEnabled())
            self.assertFalse(window.export_result_button.isEnabled())

            window.merge_button.click()
            wait_job(self.app, window)
            window.dedup_button.click()
            wait_job(self.app, window)
            window.reset_button.click()
            self.assertEqual(len(window.result), 96)
            window.undo_button.click()
            assert_frame_equal(window.result, cleaned)
            self.assertEqual(window.removed_duplicates, 6)
            # A second merge replaces the working state; undo restores its base and counters.
            window.merge_list.item(1).setCheckState(Qt.CheckState.Unchecked)
            window.merge_button.click()
            wait_job(self.app, window)
            self.assertEqual(len(window.result), 48)
            window.undo_button.click()
            assert_frame_equal(window.result, cleaned)
            assert_frame_equal(window.base, merged)
            self.assertEqual(window.removed_duplicates, 6)
            count = len(window.undo_history)
            window.filter_column.setCurrentText('Сумма, ₽')
            window.filter_operator.setCurrentText('Больше')
            window.filter_value.setText('wrong')
            window.filter_button.click()
            wait_job(self.app, window)
            error.assert_called_once()
            self.assertEqual(len(window.undo_history), count)
            assert_frame_equal(window.result, cleaned)
            for _ in range(6):
                window.sort_button.click()
                wait_job(self.app, window)
            self.assertEqual(len(window.undo_history), 5)

    def test_preferences_persist(self):
        window = MainWindow(auto_demo=False, settings=self.settings)
        screen = self.app.primaryScreen().availableGeometry()
        # Leave space for window decorations on small or virtual CI displays.
        window.resize(max(window.minimumWidth(), min(1240, screen.width() - 50)),
                      max(window.minimumHeight(), min(780, screen.height() - 50)))
        window.show()
        self.app.processEvents()
        window.sources_splitter.setSizes([380, 800])
        desired_width = window.sources_splitter.sizes()[0]

        def change_preferences():
            dialog = self.app.activeModalWidget()
            dialog.findChild(QCheckBox).setChecked(False)
            combo = dialog.findChild(QComboBox)
            combo.setCurrentIndex(combo.findData('csv'))
            buttons = dialog.findChild(QDialogButtonBox)
            buttons.button(QDialogButtonBox.StandardButton.Save).click()

        QTimer.singleShot(100, change_preferences)
        window.settings_button.click()
        with patch('tableforge.QFileDialog.getOpenFileNames', return_value=([str(DEMO_PATHS[0])], '')):
            window.choose_files()
            wait_job(self.app, window)
        with patch('tableforge.QFileDialog.getSaveFileName', return_value=('', '')) as dialog:
            window.choose_export('result')
            self.assertEqual(dialog.call_args.args[-1], 'CSV (*.csv)')
        window.goto(1)
        window.merge_button.click()
        wait_job(self.app, window)
        destination = self.settings_path.parent / 'exported'
        with patch('tableforge.QFileDialog.getSaveFileName', return_value=(str(destination), 'CSV (*.csv)')):
            window.export_result_button.click()
            wait_job(self.app, window)
        self.assertTrue(destination.with_suffix('.csv').is_file())
        window.close()

        restored_settings = QSettings(str(self.settings_path), QSettings.Format.IniFormat)
        restored = MainWindow(settings=restored_settings)
        self.addCleanup(restored.close)
        restored.show()
        deadline = time.monotonic() + 0.3
        while time.monotonic() < deadline:
            self.app.processEvents()
            time.sleep(0.01)
        self.assertFalse(restored.sources)
        self.assertEqual(restored.preferred_export_format(), 'csv')
        # Windows can address the same directory through an 8.3 alias.
        self.assertTrue(restored.preferred_directory('files/open_dir').samefile(DEMO))
        self.assertTrue(restored.preferred_directory('files/export_dir').samefile(destination.parent))
        self.assertEqual(restored.size(), window.size())
        self.assertLessEqual(abs(restored.sources_splitter.sizes()[0] - desired_width), 5)


if __name__ == '__main__':
    unittest.main(verbosity=2)
