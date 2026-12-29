"""Capture the actual running application and record a reproducible UI walkthrough.

Run with the project's Python environment and FFmpeg on PATH.
Only file-dialog destinations are supplied programmatically.
"""

import argparse
from pathlib import Path
import shutil
import subprocess
import tempfile
import time
from unittest.mock import patch

from PySide6.QtCore import QPoint, QPointF, QRect, Qt, QSettings
from PySide6.QtGui import QColor, QFont, QImage, QPainter, QPen, QPolygonF

from tableforge import create_app, MainWindow


ROOT = Path(__file__).resolve().parent
PORTFOLIO = ROOT / 'portfolio'
SHOTS = PORTFOLIO / 'screenshots'
FPS = 15
DURATION = 48
WIDTH, HEIGHT = 1500, 900
BAND = 86


def wait_job(app, window):
    deadline = time.monotonic() + 20
    while window.busy and time.monotonic() < deadline:
        app.processEvents()
        time.sleep(0.012)
    app.processEvents()
    if window.busy:
        raise RuntimeError('Operation failed to finish in time')


def capture(window, name):
    SHOTS.mkdir(parents=True, exist_ok=True)
    if not window.grab().save(str(SHOTS / name)):
        raise RuntimeError('Could not save screenshot')


def save_via_button(widget, path):
    with patch('tableforge.QFileDialog.getSaveFileName', return_value=(str(path), '')):
        widget.click()


class Walkthrough:
    def __init__(self, app, window, directory):
        self.app = app
        self.window = window
        self.directory = directory
        self.caption = 'Три реестра заказов Excel и CSV.'
        self.stage = 'ИСТОЧНИКИ'
        self.cursor = QPointF(1320, 75)
        self.target = QPointF(1320, 75)
        self.last_click = -10.0
        self.pending_shot = None

    def point(self, widget):
        point = widget.mapTo(self.window, widget.rect().center())
        self.target = QPointF(point)

    def click(self, widget, at):
        self.point(widget)
        widget.click()
        self.last_click = at

    def take_shot(self, filename):
        self.pending_shot = filename

    def step(self, at):
        w = self.window
        if at == 0:
            self.take_shot('01_Источники.png')
        elif at == 3:
            w.source_list.setCurrentRow(1)
            self.point(w.source_list)
            self.caption = 'Предпросмотр CSV.'
        elif at == 6:
            self.click(w.nav_buttons[1], at)
            self.stage = 'ОБРАБОТКА'
            self.caption = 'Выбор двух месячных реестров.'
        elif at == 9:
            self.click(w.merge_button, at)
            self.caption = 'Объединено 96 строк.'
        elif at == 13:
            self.click(w.dedup_button, at)
            self.caption = 'Удалено 6 дубликатов.'
            self.take_shot('02_Объединение_и_дубликаты.png')
        elif at == 17:
            w.filter_column.setCurrentText('Город')
            w.filter_operator.setCurrentText('Равно')
            w.filter_value.setText('Москва')
            self.point(w.filter_value)
            self.caption = 'Фильтр по городу.'
        elif at == 19:
            self.click(w.filter_button, at)
        elif at == 22:
            w.sort_column.setCurrentText('Сумма, ₽')
            w.sort_order.setCurrentIndex(1)
            self.point(w.sort_order)
            self.caption = 'Сортировка по сумме заказа.'
        elif at == 24:
            self.click(w.sort_button, at)
            self.take_shot('03_Фильтрация_и_сортировка.png')
        elif at == 27:
            save_via_button(w.export_result_button, self.directory / 'Заказы_Москва.xlsx')
            self.point(w.export_result_button)
            self.last_click = at
            self.caption = '19 заказов сохранено в Excel.'
        elif at == 29:
            save_via_button(w.export_result_button, self.directory / 'Заказы_Москва.csv')
            self.caption = 'Экспорт в CSV.'
        elif at == 32:
            self.click(w.nav_buttons[2], at)
            self.stage = 'СРАВНЕНИЕ'
            self.caption = 'Сверка реестров по номеру заказа.'
        elif at == 34:
            self.click(w.compare_button, at)
            self.caption = '4 добавлено, 3 удалено, 4 изменено.'
        elif at == 37:
            w.comparison_filter.setCurrentText('Только различия')
            self.point(w.comparison_filter)
            self.caption = '11 различий с выделением изменённых ячеек.'
            self.take_shot('04_Сравнение.png')
        elif at == 41:
            self.click(w.nav_buttons[3], at)
            self.stage = 'ОТЧЁТ'
            self.caption = 'Итоги обработки, сверки и журнал операций.'
            self.take_shot('05_Отчёт.png')
        elif at == 45:
            save_via_button(w.export_report_button, self.directory / 'Отчёт_обработки.xlsx')
            self.point(w.export_report_button)
            self.last_click = at
            self.caption = 'Отчёт сохранён в Excel.'

    def frame(self, at):
        w = self.window
        self.cursor += (self.target - self.cursor) * 0.28
        canvas = QImage(WIDTH, HEIGHT + BAND, QImage.Format.Format_RGB888)
        canvas.fill(QColor('#142c3b'))
        painter = QPainter(canvas)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.drawPixmap(QRect(0, 0, WIDTH, HEIGHT), w.grab())
        painter.fillRect(0, HEIGHT, WIDTH, 3, QColor('#38b8a9'))
        painter.setPen(QColor('#7fe1d1'))
        painter.setFont(QFont('Segoe UI', 11, QFont.Weight.DemiBold))
        painter.drawText(QRect(26, HEIGHT + 9, WIDTH - 50, 23), self.stage)
        painter.setPen(QColor('#f2f8fc'))
        painter.setFont(QFont('Segoe UI', 17, QFont.Weight.DemiBold))
        painter.drawText(QRect(26, HEIGHT + 32, WIDTH - 55, 42), self.caption)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QColor('#b7c8d3'))
        painter.drawRoundedRect(WIDTH - 170, HEIGHT + 18, 140, 3, 1, 1)
        painter.setBrush(QColor('#46c4b8'))
        painter.drawRoundedRect(WIDTH - 170, HEIGHT + 18, int(140 * at / DURATION), 3, 1, 1)
        x, y = self.cursor.x(), self.cursor.y()
        age = at - self.last_click
        if 0 <= age < 0.65:
            painter.setBrush(Qt.BrushStyle.NoBrush)
            painter.setPen(QPen(QColor('#18bab0'), 3))
            painter.drawEllipse(QPointF(x, y), 13 + 19 * age, 13 + 19 * age)
        painter.setPen(QPen(QColor('#ffffff'), 2))
        painter.setBrush(QColor('#142c3b'))
        painter.drawPolygon(QPolygonF([QPointF(x, y), QPointF(x + 1, y + 23), QPointF(x + 7, y + 15),
                                      QPointF(x + 12, y + 25), QPointF(x + 16, y + 23), QPointF(x + 11, y + 13),
                                      QPointF(x + 20, y + 12)]))
        painter.end()
        return canvas.bits().tobytes()

    def maybe_capture(self):
        if self.pending_shot and not self.window.busy:
            self.app.processEvents()
            capture(self.window, self.pending_shot)
            self.pending_shot = None


TIMELINE = (0, 3, 6, 9, 13, 17, 19, 22, 24, 27, 29, 32, 34, 37, 41, 45)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--screenshots-only', action='store_true')
    args = parser.parse_args()
    app = create_app()
    with tempfile.TemporaryDirectory() as temporary:
        settings = QSettings(str(Path(temporary) / 'settings.ini'), QSettings.Format.IniFormat)
        window = MainWindow(auto_demo=False, settings=settings)
        window.resize(WIDTH, HEIGHT)
        window.show()
        app.processEvents()
        window.load_demo()
        wait_job(app, window)
        if len(window.sources) != 3:
            raise RuntimeError('Demo data did not load')
        walkthrough = Walkthrough(app, window, Path(temporary))
        if args.screenshots_only:
            for at in TIMELINE:
                walkthrough.step(at)
                wait_job(app, window)
                walkthrough.maybe_capture()
            shutil.copyfile(Path(temporary) / 'Отчёт_обработки.xlsx', PORTFOLIO / 'TableForge_report.xlsx')
            window.close()
            return
        PORTFOLIO.mkdir(exist_ok=True)
        video = PORTFOLIO / 'TableForge_demo.mp4'
        command = ['ffmpeg', '-hide_banner', '-loglevel', 'error', '-y', '-f', 'rawvideo',
                   '-pixel_format', 'rgb24', '-video_size', f'{WIDTH}x{HEIGHT + BAND}', '-framerate', str(FPS),
                   '-i', 'pipe:0', '-c:v', 'libx264', '-preset', 'veryfast', '-crf', '19',
                   '-pix_fmt', 'yuv420p', '-movflags', '+faststart', str(video)]
        with subprocess.Popen(command, stdin=subprocess.PIPE) as encoder:
            start = time.monotonic()
            try:
                for frame in range(FPS * DURATION):
                    at = frame / FPS
                    app.processEvents()
                    if frame % FPS == 0 and int(at) in TIMELINE:
                        wait_job(app, window)
                        walkthrough.step(int(at))
                    app.processEvents()
                    walkthrough.maybe_capture()
                    encoder.stdin.write(walkthrough.frame(at))
                    time.sleep(max(0.001, start + (frame + 1) / FPS - time.monotonic()))
            finally:
                encoder.stdin.close()
            if encoder.wait() != 0:
                raise RuntimeError('FFmpeg encoding failed')
        if not (Path(temporary) / 'Заказы_Москва.xlsx').is_file():
            raise RuntimeError('Walkthrough export failed')
        shutil.copyfile(Path(temporary) / 'Отчёт_обработки.xlsx', PORTFOLIO / 'TableForge_report.xlsx')
        print(f'Video saved: {video}')
        window.close()


if __name__ == '__main__':
    main()
