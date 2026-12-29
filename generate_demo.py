"""Reproducible sample order register for the portfolio demonstration."""

from pathlib import Path
from random import Random
from datetime import date
import argparse

import pandas as pd

DEMO_FILES = ('Заказы_май.xlsx', 'Заказы_июнь.csv', 'Заказы_май_сверка.xlsx')


def generate(directory: Path):
    directory.mkdir(parents=True, exist_ok=True)
    random = Random(621)
    products = [('Крепёж М8', 380), ('Кабель VVG', 2450), ('LED-панель', 3200),
                ('Автомат 16А', 870), ('Розетка IP44', 690), ('Шина DIN', 410),
                ('Светильник Line', 4850), ('Щит 24М', 7200)]
    cities = ['Москва', 'Казань', 'Екатеринбург', 'Санкт-Петербург', 'Новосибирск']
    companies = ['ООО Вектор', 'СтройКомплект', 'ПромСнаб', 'ЭлектроМир',
                 'СеверТех', 'АО Гранит', 'ТД Меридиан', 'Группа Альта']

    def make_rows(m, start, count):
        rows = []
        for i in range(count):
            product, price = random.choice(products)
            quantity = random.randint(1, 24)
            rows.append({'№ заказа': f'TF-{start + i:04}',
                         'Дата': date(2026, m, i % 28 + 1).isoformat(),
                         'Клиент': companies[i % len(companies)],
                         'Город': cities[i % len(cities)], 'Товар': product,
                         'Кол-во': quantity, 'Сумма, ₽': quantity * price,
                         'Статус': random.choice(['Оплачен', 'Оплачен', 'В работе', 'Отгружен'])})
        return rows

    may = make_rows(5, 1001, 48)
    june = make_rows(6, 1049, 42)
    revised = [dict(row) for i, row in enumerate(may) if i not in (2, 9, 21)]
    revised[0]['Статус'] = 'Отгружен' if revised[0]['Статус'] != 'Отгружен' else 'Оплачен'
    revised[1]['Сумма, ₽'] += 3500
    revised[3]['Город'] = 'Пермь'
    revised[4]['Кол-во'] += 2
    revised[4]['Сумма, ₽'] += revised[4]['Сумма, ₽'] // (revised[4]['Кол-во'] - 2) * 2
    revised.extend(make_rows(5, 1101, 4))
    pd.DataFrame(may).to_excel(directory / 'Заказы_май.xlsx', index=False)
    pd.DataFrame(june + [june[i] for i in (0, 3, 5, 9)] + may[:2]).to_csv(
        directory / 'Заказы_июнь.csv', index=False, sep=';', encoding='utf-8-sig')
    pd.DataFrame(revised).to_excel(directory / 'Заказы_май_сверка.xlsx', index=False)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description='Generate synthetic order registers')
    parser.add_argument('--ensure', action='store_true', help='Generate only if a demo file is missing')
    args = parser.parse_args()
    directory = Path(__file__).parent / 'demo_data'
    if not args.ensure or any(not (directory / name).is_file() for name in DEMO_FILES):
        generate(directory)
