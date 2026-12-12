# Кривая доходности - это график, который показывает, какую доходность дают облигации с разным сроком до погашения.

# Это ориентир безрисковой доходности — от него отталкиваются все остальные активы.
# Это отражение ожиданий по ставке — рынок сам показывает, что он думает о действиях ЦБ.
# Это барометр для фондового и долгового рынка. 
# Если доходность по безрисковой бумаге 14%, а акция даёт дивидендов на 6% — интерес к риску резко снижается.

# Виды кривой: от чего зависит форма?

# Нормальная — доходность растёт с увеличением срока.
# Так бывает, когда экономика растёт, ставки — низкие, но могут вырасти. 
# Инвесторы не спешат брать длинные бумаги, ждут роста доходности — и потому кривая идёт вверх.

# Инверсная — доходность по длинным бумагам ниже, чем по коротким.
# Это тревожный сигнал. Рынок ждёт снижения ставки — значит, боится рецессии или признаёт, что экономика тормозит. 
# Все бегут в длинные облигации, чтобы зафиксировать текущие высокие ставки, и потому их доходность падает.

# Плоская — доходность по коротким и длинным почти одинаковая.
# Это переходная фаза. Ставка уже на пике (или только начала снижаться), а рынок пока не понял, что дальше. 
# Такая кривая говорит о неопределённости и возможной смене тренда.

# https://www.cbr.ru/hd_base/zcyc_params/zcyc/ - Кривая доходности от ЦБ

import requests
from bs4 import BeautifulSoup
import matplotlib.pyplot as plt
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.drawing.image import Image

# Получаем данные с сайта: Начало
def parse_ofz_data():
    url = "https://smart-lab.ru/q/ofz/?ofz_type=default"
    headers = {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36'
    }
    
    try:
        response = requests.get(url, headers=headers, timeout=20)
        response.raise_for_status()  # Проверяем на ошибки HTTP
        soup = BeautifulSoup(response.text, 'html.parser')
        
        # Попробуем найти таблицу разными способами
        table = soup.find('table', {'class': 'simple-little-table'}) or \
                soup.find('table', {'id': 'issuers_table'}) or \
                soup.find('table')
        
        if not table:
            raise ValueError("Не удалось найти таблицу с данными ОФЗ")
        
        data = []
        for row in table.find_all('tr')[1:]:  # Пропускаем заголовок
            cols = row.find_all('td')
            if len(cols) >= 7:  # Проверяем, что есть все колонки
                name = cols[1].get_text(strip=True)
                let = cols[4].get_text(strip=True)  # 5-я колонка - лет до погашения
                yield_str = cols[5].get_text(strip=True)  # 6-я колонка - доходность
                kupon = cols[7].get_text(strip=True)  # 8-я колонка - купон от номинала
                price = cols[9].get_text(strip=True)  # 10-я колонка - цена
                kupon_rub = cols[12].get_text(strip=True)  # 13-я колонка - купон в рублях
                chastota = cols[13].get_text(strip=True)  # 14-я колонка - частота выплаты купона
                nkd = cols[14].get_text(strip=True)  # 15-я колонка - НКД
                date = cols[16].get_text(strip=True)  # 17-я колонка - дата выплаты купона
                duration = cols[15].get_text(strip=True)  # 16-я колонка - дюрация
                
                # Пропускаем выпуски с нулевой доходностью или пустые значения
                if not yield_str or yield_str == '0.0%' or yield_str == '-':
                    continue
                    
                try:
                    # Преобразуем в числа, заменяя запятые на точки
                    yield_val = float(yield_str.replace('%', '').replace(',', '.'))
                    let_val = float(let.replace(',', '.'))
                    kupon_val = float(kupon.replace('%', '').replace(',', '.'))
                    price_val = float(price.replace(',', '.'))
                    kupon_rub_val = float(kupon_rub.replace(',', '.'))
                    chastota_val = int(chastota.replace(',', '.'))
                    nkd_val = float(nkd.replace(',', '.'))
                    duration_val = float(duration.replace(',', '.'))
                    if let_val != 0:
                        data.append({
                            'name': name,
                            'yield': yield_val,
                            'let': let_val,
                            'kupon': kupon_val,
                            'price': price_val,
                            'kupon_rub': kupon_rub_val,
                            'chastota': chastota_val,
                            'nkd': nkd_val,
                            'date': date,
                            'duration': duration_val
                        })
                except ValueError as e:
                    print(f"Ошибка преобразования данных для {name}: {e}")
                    continue
        
        if not data:
            raise ValueError("Не удалось извлечь данные ОФЗ")
        
        return data
        
    except Exception as e:
        print(f"Произошла ошибка: {e}")
        return None
# Получаем данные с сайта: Конец

# Стороим график: Начало
def plot_ofz_curve(ofz_data):
    if not ofz_data:
        print("Нет данных для построения графика")
        return
    
    # Подготовка данных для графика
    durations = [item['duration'] for item in ofz_data]
    yields = [item['yield'] for item in ofz_data]
    
    # Сортируем данные по дюрации для правильного построения кривой
    sorted_data = sorted(zip(durations, yields), key=lambda x: x[0])
    durations_sorted = [x[0] for x in sorted_data]
    yields_sorted = [x[1] for x in sorted_data]
    
    # Создание графика
    plt.figure(figsize=(10, 5))
    
    # Построение кривой
    plt.plot(durations_sorted, yields_sorted, '-', color='blue', linewidth=2, label='Кривая доходности')
    # plt.bar(durations_sorted, yields_sorted, color='skyblue', edgecolor = 'black', width = 0.2, label='Доходности') # Бары доходностей
    
    # Настройка графика
    plt.title('Кривая доходности ОФЗ', fontsize=16)
    plt.xlabel('Дюрация', fontsize=12)
    plt.ylabel('Доходность (%)', fontsize=12)
    plt.grid(True, linestyle='--', alpha=0.7)
    # plt.legend()
    
    # Сохранение графика
    plt.savefig(
        'Кривая.png',         # Можно сохранить в PDF, SVG, EPS, PNG, JPG и др.
        dpi=300,              # Высокое разрешение
        bbox_inches='tight',  # Обрезать пустые поля
    )
    plt.show()
# Стороим график: Конец

# Основная работа программы: Начало
if __name__ == "__main__":
    ofz_data = parse_ofz_data()

    # Построение графика
    plot_ofz_curve(ofz_data)
    
    if ofz_data:
        # Таблица в Exel: Начало
        # Структура листа "Таблица ОФЗ"
        journal = Workbook() # Создание книги 
        wj = journal.active # Получение активного листа в книге
        wj.title = "Таблица ОФЗ" # Название листа в книги
        # Заголовки столбиков
        wj['A1'] = 'Выпуск'
        wj['B1'] = 'Доходность, %'
        wj['C1'] = 'Лет до погашения'
        wj['D1'] = 'Купон, %'
        wj['E1'] = 'Купон, rub'
        wj['F1'] = 'Цена, %'
        wj['G1'] = 'Частота выплаты купона'
        wj['H1'] = 'НКД , rub'
        wj['I1'] = 'Дата выплаты купона'
        wj['J1'] = 'Дюрация, лет'
        wj['K1'] = 'Модифицированная дюрация, %'
        wj.freeze_panes = 'A2' # Закрепляем шапку   
        i = 1 # Счётчик  
        for item in ofz_data:
            wj.cell(row=i+1, column=1, value=item['name'])
            wj.cell(row=i+1, column=2, value=item['yield'])
            wj.cell(row=i+1, column=3, value=item['let'])
            wj.cell(row=i+1, column=4, value=item['kupon'])
            wj.cell(row=i+1, column=5, value=item['kupon_rub'])
            wj.cell(row=i+1, column=6, value=item['price'])
            wj.cell(row=i+1, column=7, value=item['chastota'])
            wj.cell(row=i+1, column=8, value=item['nkd'])
            wj.cell(row=i+1, column=9, value=item['date'])
            wj.cell(row=i+1, column=10, value=item['duration'])
            wj.cell(row=i+1, column=11, value=item['duration']/(1-round((item['yield']/100)/item['chastota'])))
            i += 1
        
        # Форматирование
        border_style = Border(left=Side(style='thin'), 
                             right=Side(style='thin'),
                             top=Side(style='thin'),
                             bottom=Side(style='thin'))

        for row in wj.iter_rows():
            for cell in row:
                cell.alignment = Alignment(horizontal='center', vertical='center')
                cell.border = border_style

        # Автоподбор ширины столбцов
        for col in wj.columns:
            max_length = 0
            column = col[0].column_letter
            for cell in col:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = (max_length + 2)
            wj.column_dimensions[column].width = adjusted_width


        # Загружаем изображение
        img = Image("Кривая.png")  # Поддерживаются PNG, JPG, GIF

        # Уменьшаем размер
        img.width = 700 # Ширина в пикселях
        img.height = 450  # Высота в пикселях

        # Вставляем изображение в ячейку K2
        wj.add_image(img, "M2")

        # Сохраняем книгу "Таблица ОФЗ"
        journal.save("Таблица ОФЗ.xlsx")  
        # Таблица в Exel: Конец        
    else:
        raise SystemExit("Не удалось получить данные ОФЗ")
# Основная работа программы: Конец


    # Получаем дюрацию и соответствующую доходность офз для вычисления G-спреда: Начало
    dur = []
    y = []
    for item in ofz_data:
        dur.append(item['duration'])
        y.append(item['yield'])

    with open("dur.txt", "w") as file:
        file.write("\n".join(map(str, dur)))  # Преобразуем числа в строки

    with open("y.txt", "w") as file:
        file.write("\n".join(map(str, y)))  # Преобразуем числа в строки
    # Получаем дюрацию и соответствующую доходность офз для вычисления G-спреда: Конец
