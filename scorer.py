import re
import sqlite3
from collections import defaultdict
from pathlib import Path
from statistics import median

from openpyxl import load_workbook

BASE_DIR = Path(__file__).resolve().parent
DB_PATH = BASE_DIR / 'catalog.db'
CATEGORY_ORDER = ['Аксессуары', 'Аудио', 'Часы', 'Samsung', 'MacBook', 'iPad', 'iPhone', 'Прочее']
LOOKALIKES = str.maketrans({
    'А': 'A', 'В': 'B', 'С': 'C', 'Е': 'E', 'Н': 'H', 'К': 'K', 'М': 'M',
    'О': 'O', 'Р': 'P', 'Т': 'T', 'У': 'Y', 'Х': 'X', 'а': 'a', 'в': 'b',
    'с': 'c', 'е': 'e', 'н': 'h', 'к': 'k', 'м': 'm', 'о': 'o', 'р': 'p',
    'т': 't', 'у': 'y', 'х': 'x', 'і': 'i', 'ј': 'j',
})


def classify(name):
    low = name.lower()
    if low.startswith(('🖱', '✒')) or any(k in low for k in ('cable', 'адаптер', 'pencil')):
        return 'Аксессуары'
    if '🎧' in low or 'airpods' in low:
        return 'Аудио'
    if any(k in low for k in ('samsung', 'fold', 'flip')):
        return 'Samsung'
    if 'macbook' in low or 'neo' in low or re.search(r'\bair\s+13\b|\bm[1-5]\b', low):
        return 'MacBook'
    if 'ipad' in low:
        return 'iPad'
    if re.search(r'\bse3\b|\bs\s*12\b|\bwatch\b|\bultra\b|\bgarmin\b|\bfenix\b', low):
        return 'Часы'
    if re.search(r'\b1[4-8]\b', low):
        return 'iPhone'
    return 'Прочее'


ACCESSORY_EMOJIS = ('🖱', '✒')
ACCESSORY_KEYWORDS = (
    'cable', 'кабел', 'adapter', 'адаптер', 'pencil', 'stylus', 'стилус',
    'блок питани', 'зарядн',
)


def is_accessory(name):
    low = name.lower()
    if any(mark in name for mark in ACCESSORY_EMOJIS):
        return True
    if any(keyword in low for keyword in ACCESSORY_KEYWORDS):
        return True
    return classify(name) == 'Аксессуары'


def parse_model(name, category):
    low = latinize(name).lower()
    original_low = name.lower()
    if category == 'Аксессуары':
        if 'pencil' in low:
            return 'Apple Pencil Pro' if 'pro' in low else ('Apple Pencil USB-C' if 'usb-c' in low else 'Apple Pencil')
        if 'cable' in low:
            size = re.search(r'\((\d+\s*[mм])\)', original_low)
            return f'USB-C Cable {size.group(1)}' if size else 'USB-C Cable'
        if 'adapter' in original_low or 'адаптер' in original_low:
            watt = re.search(r'(\d+)\s*w', original_low)
            return f'Adapter Apple {watt.group(1)}W' if watt else 'Adapter Apple'
    if category == 'Аудио':
        if 'max' in low:
            return 'AirPods Max 2026' if '2026' in low else 'AirPods Max'
        if 'pro' in low:
            gen = re.search(r'pro\s*(\d+)', low)
            return f'AirPods Pro {gen.group(1)}' if gen else 'AirPods Pro'
        gen = re.search(r'airpods\s*(\d+)', low)
        if gen:
            return f'AirPods {gen.group(1)} ANC' if gen.group(1) == '4' and 'anc' in low else f'AirPods {gen.group(1)}'
        return 'AirPods'
    if category == 'Samsung':
        if 'fold' in low:
            num = re.search(r'fold\s*(\d+)', low)
            model = f'Samsung Z Fold{num.group(1)}' if num else 'Samsung Z Fold'
        elif 'flip' in low:
            num = re.search(r'flip\s*(\d+)', low)
            model = f'Samsung Z Flip{num.group(1)}' if num else 'Samsung Z Flip'
        else:
            model = 'Samsung'
        return model + (' Ultra' if 'ultra' in low else '')
    if category == 'MacBook':
        if 'neo' in low:
            return 'MacBook Neo'
        chip = re.search(r'\bm([1-5])\b', low)
        line = 'Air' if 'air' in low else ('Pro' if 'pro' in low else '')
        return f"MacBook{(' ' + line) if line else ''}{(' M' + chip.group(1)) if chip else ''}"
    if category == 'iPad':
        num = re.search(r'ipad\s*(\d+)', low)
        if num:
            return f'iPad {num.group(1)}'
        return 'iPad Air' if 'air' in low else ('iPad Pro' if 'pro' in low else 'iPad')
    if category == 'Часы':
        if 'garmin' in low or 'fenix' in low:
            num = re.search(r'fenix\s*(\d+)', low)
            size = re.search(r'(\d+)\s*mm', low)
            return f"Garmin Fenix{(' ' + num.group(1)) if num else ''}{' Pro' if 'pro' in low else ''}{(' ' + size.group(1) + 'mm') if size else ''}"
        if 'se3' in low:
            size = re.search(r'\b(40|41|44|45)\b', low)
            return f"Watch SE3{(' ' + size.group(1) + 'mm') if size else ''}"
        if re.search(r'\bs\s*12\b', low):
            size = re.search(r'\b(42|46)\b', low)
            return f"Watch S12{(' ' + size.group(1) + 'mm') if size else ''}"
        num = re.search(r'ultra\s*(\d+)', low)
        return f"Watch Ultra {num.group(1)}" if num else 'Watch Ultra'
    if category == 'iPhone':
        gen = re.search(r'\b(1[4-8])\b', low)
        line = next((x.title() for x in ('pro max', 'pro', 'air', 'plus', 'mini') if x in low), '')
        return f"iPhone {gen.group(1) if gen else ''}{(' ' + line) if line else ''}".strip()
    return name


def latinize(value):
    return str(value).translate(LOOKALIKES)


def parse_price(value):
    if isinstance(value, (int, float)):
        return int(round(value))
    digits = re.sub(r'\D', '', str(value or ''))
    return int(digits) if digits else 0


def parse_memory(name, category):
    low = latinize(name).lower()
    ram = storage = None
    pair = re.search(r'(?<![\d/])(\d{1,2})\s*/\s*(\d{2,4})(?![\d/])', low)
    if pair:
        a, b = map(int, pair.groups())
        if a >= 64 > b:
            a, b = b, a
        ram, storage = a, b
    for num, unit in re.findall(r'(\d+)\s*(tb|gb)', low):
        size = int(num) * (1024 if unit == 'tb' else 1)
        if size >= 64:
            storage = size if storage is None else max(storage, size)
        else:
            ram = size if ram is None else max(ram, size)
    if storage is None and category in ('iPhone', 'iPad'):
        found = re.search(r'(?<!\d)(128|256|512|1024)(?!\d)', low)
        if found:
            storage = int(found.group(1))
    return ram, storage


def parse_sim(name):
    low = latinize(name).lower()
    if re.search(r'sim\s*\+\s*e-?sim', low):
        return 'Sim+E-Sim'
    if re.search(r'(?<!\+)e-?sim', low):
        return 'E-Sim'
    return 'Нет'


def parse_region(name):
    return ''.join(re.findall(r'[\U0001F1E6-\U0001F1FF]{2}', name))


def parse_status(raw):
    text = '' if raw is None else str(raw).strip()
    low = text.lower()
    if not low or not re.sub(r'[🔥\s]+', '', low):
        return 'Новый', 0, 'Новый (0)'
    if 'актив от' in low:
        return 'Активирован', -12, f'Активирован: {text} (-12)'
    if re.search(r'замен\w*\s+плат|вмятин|дефект\w*\s+корпус|корпус\w*.*дефект', low):
        return 'Сервис/Уценка', -35, f'Сервис/Уценка: {text} (-35)'
    if any(k in low for k in ('замена', 'замен', 'дефект', 'не актив', 'уценк', 'реф', 'rfb')):
        return 'Сервис/Уценка', -30, f'Сервис/Уценка: {text} (-30)'
    return 'Сервис/Уценка', -30, f'Сервис/Уценка: {text} (-30)'


def base_score(name, category, model, storage, ram, price):
    notes = []
    if category == 'iPhone':
        gen = int(re.search(r'iPhone (1[4-8])', model).group(1))
        base = {15: 60, 16: 68, 17: 77, 18: 86}.get(gen, 55)
        notes.append(f'iPhone {gen}')
        if 'Pro' in model:
            base += 8
            notes.append('Pro-архитектура (USB 3, телевик, ликвидность) +8')
        elif price > 70000:
            base -= 12
            notes.append('базовая линейка (порт USB 2.0, нет телевика, высокая потеря цены после вскрытия) (-12)')
        if storage == 128 and 'Pro' in model:
            base -= 8
            notes.append('128 ГБ на флагмане -8')
    elif category == 'MacBook':
        if 'Neo' in model:
            base = 54
            notes.extend(['Neo (база 54)', 'Neo -12'])
            base -= 12
        else:
            chip = re.search(r'M([1-5])', model)
            level = int(chip.group(1)) if chip else 0
            base = {5: 88, 4: 82, 3: 75, 2: 68, 1: 62}.get(level, 58)
            notes.append(f'M{level}' if level else 'MacBook')
            if 'Pro' in model:
                base += 4
                notes.append('Pro-чип +4')
        if ram is not None and ram <= 8:
            base -= 8
            notes.append('8 ГБ ОЗУ -8')
    elif category == 'iPad':
        base = 74
        notes.append('актуальный iPad')
        if 'Pro' in model:
            base += 6
            notes.append('Pro +6')
            if storage == 128:
                base -= 8
                notes.append('128 ГБ на флагмане -8')
    elif category == 'Samsung':
        base = 77
        notes.append('Fold-линейка')
        if 'Ultra' in model:
            base += 4
            notes.append('Ultra +4')
        if storage == 128:
            base -= 8
            notes.append('128 ГБ на флагмане -8')
    elif category == 'Часы':
        if 'Garmin' in model:
            base = 86
            notes.append('Garmin Fenix 9 Pro')
        elif 'Ultra' in model:
            base = 82
            notes.append('Ultra')
        elif 'S12' in model:
            base = 76
            notes.append('S 12')
        elif 'SE3' in model:
            base = 64
            notes.append('SE3')
        else:
            base = 68
            notes.append('часы')
    elif category == 'Аудио':
        if 'Max' in model:
            base = 80
            notes.append('AirPods Max')
        elif 'Pro' in model:
            base = 76
            notes.append('AirPods Pro')
        elif '5' in model:
            base = 70
            notes.append('AirPods 5')
        elif 'ANC' in model:
            base = 68
            notes.append('AirPods 4 ANC')
        elif '4' in model:
            base = 64
            notes.append('AirPods 4')
        else:
            base = 62
            notes.append('AirPods')
    elif category == 'Аксессуары':
        base = 78
        notes.append(f'оригинальный аксессуар: {model} (база 78)')
    else:
        base = 55
        notes.append('прочее')
    return max(0, min(100, base)), ', '.join(notes)


def get_verdict(score):
    if score >= 80:
        return 'Эталон'
    if score >= 60:
        return 'Рабочий вариант'
    return 'Невыгодно / Риск'


def money(value):
    return f"{int(round(value)):,}".replace(',', ' ') + ' ₽'


def main():
    candidates = [p for p in BASE_DIR.glob('*.xlsx') if not p.name.startswith('~$')]
    if not candidates:
        raise FileNotFoundError('В директории нет .xlsx файлов')
    xlsx = max(candidates, key=lambda p: p.stat().st_mtime)
    wb = load_workbook(xlsx, data_only=True, read_only=True)
    ws = wb['Цены']

    items = []
    skipped_accessories = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or row[0] is None or not str(row[0]).strip():
            continue
        name = str(row[0]).strip()
        if is_accessory(name):
            skipped_accessories.append(name)
            continue
        price = parse_price(row[1] if len(row) > 1 else None)
        raw_status = row[2] if len(row) > 2 else None
        category = classify(name)
        model = parse_model(name, category)
        ram, storage = parse_memory(name, category)
        condition, penalty, status_note = parse_status(raw_status)
        base, base_note = base_score(name, category, model, storage, ram, price)
        memory = f'{ram}/{storage}' if ram and storage else (('1TB' if storage == 1024 else str(storage)) if storage else None)
        items.append({
            'source_file': xlsx.name,
            'name': name,
            'price': price,
            'status': '' if raw_status is None else str(raw_status).strip(),
            'category': category,
            'model': model,
            'memory': memory,
            'storage_gb': storage,
            'ram_gb': ram,
            'sim_type': parse_sim(name),
            'region': parse_region(name),
            'condition': condition,
            'base_score': base,
            'base_note': base_note,
            'price_adjustment': 0.0,
            'status_penalty': penalty,
            'status_note': status_note,
        })
    wb.close()

    groups = defaultdict(list)
    for item in items:
        groups[(item['category'], item['model'], item['storage_gb'], item['sim_type'])].append(item['price'])

    for item in items:
        prices = groups[(item['category'], item['model'], item['storage_gb'], item['sim_type'])]
        med = float(median(prices))
        adjustment = max(-15.0, min(15.0, (med - item['price']) / med * 100)) if med else 0.0
        adjustment = round(adjustment, 1)
        score = max(0, min(100, round(item['base_score'] + adjustment + item['status_penalty'])))
        item['median_price'] = med
        item['price_adjustment'] = adjustment
        item['score'] = score
        item['verdict'] = get_verdict(score)

        if len(prices) == 1:
            price_note = f'цена {money(item["price"])}, медиана {money(med)} (n=1, SIM: {item["sim_type"]}), 0'
        elif adjustment > 0:
            diff = abs(item['price'] - med) / med * 100
            price_note = f'дешевле медианы {money(med)} на {diff:.1f}% (+{adjustment:.1f}) (n={len(prices)}, SIM: {item["sim_type"]})'
        elif adjustment < 0:
            diff = abs(item['price'] - med) / med * 100
            price_note = f'дороже медианы {money(med)} на {diff:.1f}% ({adjustment:.1f}) (n={len(prices)}, SIM: {item["sim_type"]})'
        else:
            price_note = f'цена на уровне медианы {money(med)}, 0 (n={len(prices)}, SIM: {item["sim_type"]})'
        item['reason'] = f'{item["base_note"]} = {item["base_score"]}; {price_note}; статус: {item["status_note"]}'

    conn = sqlite3.connect(DB_PATH)
    conn.execute('DROP TABLE IF EXISTS items')
    conn.execute('''
        CREATE TABLE items (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            source_file TEXT NOT NULL,
            name TEXT NOT NULL,
            price INTEGER NOT NULL,
            status TEXT,
            category TEXT NOT NULL,
            model TEXT,
            memory TEXT,
            storage_gb INTEGER,
            ram_gb INTEGER,
            sim_type TEXT,
            region TEXT,
            condition TEXT NOT NULL,
            base_score INTEGER NOT NULL,
            median_price REAL,
            price_adjustment REAL NOT NULL,
            status_penalty INTEGER NOT NULL,
            score INTEGER NOT NULL,
            verdict TEXT NOT NULL,
            reason TEXT NOT NULL
        )
    ''')
    conn.executemany('''
        INSERT INTO items (
            source_file, name, price, status, category, model, memory, storage_gb, ram_gb,
            sim_type, region, condition, base_score, median_price, price_adjustment,
            status_penalty, score, verdict, reason
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    ''', [(
        i['source_file'], i['name'], i['price'], i['status'], i['category'], i['model'],
        i['memory'], i['storage_gb'], i['ram_gb'], i['sim_type'], i['region'], i['condition'],
        i['base_score'], i['median_price'], i['price_adjustment'], i['status_penalty'],
        i['score'], i['verdict'], i['reason'],
    ) for i in items])
    conn.commit()
    conn.row_factory = sqlite3.Row

    print(f'Файл: {xlsx.name} | позиций: {len(items)} | исключено аксессуаров: {len(skipped_accessories)} | БД: {DB_PATH.name}')
    print('\nСтатистика по категориям:')
    print(f"{'Категория':<14} {'Кол-во':>6} {'Средний':>8} {'Мин':>4} {'Макс':>5} {'Эталон':>7} {'Рабочий':>8} {'Риск':>5}")
    stats = {
        r['category']: r for r in conn.execute('''
            SELECT category, COUNT(*) AS cnt, ROUND(AVG(score), 1) AS avg_score,
                   MIN(score) AS min_score, MAX(score) AS max_score,
                   SUM(verdict = 'Эталон') AS top_cnt,
                   SUM(verdict = 'Рабочий вариант') AS work_cnt,
                   SUM(verdict = 'Невыгодно / Риск') AS risk_cnt
            FROM items GROUP BY category
        ''')
    }
    for category in CATEGORY_ORDER:
        r = stats.get(category)
        if r:
            print(f"{category:<14} {r['cnt']:>6} {r['avg_score']:>8} {r['min_score']:>4} {r['max_score']:>5} {r['top_cnt']:>7} {r['work_cnt']:>8} {r['risk_cnt']:>5}")
    overall = conn.execute('SELECT COUNT(*), ROUND(AVG(score), 1), MIN(score), MAX(score) FROM items').fetchone()
    print(f"Итого: {overall[0]} позиций, средний балл {overall[1]}, min {overall[2]}, max {overall[3]}")

    def print_top(title, query):
        print(f'\n{title}')
        for n, r in enumerate(conn.execute(query), 1):
            print(f"{n:2}. {r['score']:3}/100 | {r['verdict']} | {money(r['price'])} | {r['condition']} | {r['category']} | {r['name']}")
            print(f"    Причина: {r['reason']}")

    print_top('Топ-10 лучших позиций:', '''
        SELECT * FROM items ORDER BY score DESC, price ASC, id ASC LIMIT 10
    ''')
    print_top('Топ-10 худших позиций:', '''
        SELECT * FROM items ORDER BY score ASC, price DESC, id ASC LIMIT 10
    ''')
    conn.close()


if __name__ == '__main__':
    main()
