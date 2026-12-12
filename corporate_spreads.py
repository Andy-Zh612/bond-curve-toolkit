import requests
from bs4 import BeautifulSoup
import numpy as np
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
import matplotlib.pyplot as plt
import openpyxl.utils
from openpyxl.drawing.image import Image
import os
import tempfile
import re
from matplotlib.ticker import MaxNLocator

# Получаем данные с сайта: Начало
def parse_bonds_data():
    data = []
    for i in range(1, 20):
        url = f"https://smart-lab.ru/q/bonds/order_by_val_to_day/desc/page{i}/"
        headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36'
        }

        response = requests.get(url, headers=headers, timeout=20)
        response.raise_for_status()  # Проверяем на ошибки HTTP
        soup = BeautifulSoup(response.text, 'html.parser')

        # Попробуем найти таблицу разными способами
        table = soup.find('table', {'class': 'simple-little-table'}) or \
                soup.find('table', {'id': 'issuers_table'}) or \
                soup.find('table')

        if not table:
            raise ValueError("Не удалось найти таблицу с данными")

        for row in table.find_all('tr')[1:]:  # Пропускаем заголовок
            cols = row.find_all('td')
            if len(cols) >= 7:  # Проверяем, что есть все колонки
                name = cols[1].get_text(strip=True) # 2-я колонка - имя
                yield_str = cols[4].get_text(strip=True)  # 5-я колонка - доходность
                kupon = cols[5].get_text(strip=True)  # 6-я колонка - купон от номинала
                rating = cols[7].get_text(strip=True)  # 8-я колонка - рейтинг 
                kupon_rub = cols[9].get_text(strip=True)  # 10-я колонка - купон в рублях
                chastota = cols[10].get_text(strip=True)  # 11-я колонка - частота выплаты купона
                nkd = cols[11].get_text(strip=True)  # 12-я колонка - НКД
                duration = cols[12].get_text(strip=True)  # 13-я колонка - дюрация
                price = cols[13].get_text(strip=True)  # 14-я колонка - цена
                date = cols[14].get_text(strip=True)  # 15-я колонка - дата выплаты купона

                # Пропускаем выпуски с нулевой доходностью или пустые значения
                if not duration or duration == '-':
                    continue

                try:
                    # Преобразуем в числа, заменяя запятые на точки
                    yield_val = float(yield_str.strip().replace(" ", "").replace('%', '').replace(',', '.'))
                    duration_val = float(duration.strip().replace(" ", "").replace(',', '.'))
                    kupon_val = float(kupon.strip().replace(" ", "").replace('%', '').replace(',', '.'))
                    price_val = float(price.strip().replace(" ", "").replace(',', '.'))
                    kupon_rub_val = float(kupon_rub.strip().replace(" ", "").replace(',', '.'))
                    chastota_val = float(chastota.strip().replace(" ", "").replace(',', '.'))
                    nkd_val = float(nkd.strip().replace(" ", "").replace(',', '.'))

                    data.append({
                        'name': name,
                        'yield': yield_val,
                        'duration': duration_val,
                        'kupon': kupon_val,
                        'price': price_val,
                        'kupon_rub': kupon_rub_val,
                        'chastota': chastota_val,
                        'nkd': nkd_val,
                        'date': date,
                        'rating': rating
                    })
                except ValueError as e:
                    print(f"Ошибка преобразования данных для {name}: {e}")
                    continue
    
    if not data:
        raise ValueError("Не удалось извлечь данные")
    
    return data
# Получаем данные с сайта: Конец

# Получаем дюрацию и соответствующую доходность офз для вычисления G-спреда: Начало
# Получаем дюрацию и соответствующую доходность офз для вычисления G-спреда: Конец

# G-спред (Government bond spread) — это разница между доходностью облигации и доходностью безрисковой государственной облигации
# с аналогичным сроком погашения. Он показывает, насколько дополнительную доходность инвестор получает за риск вложения
# в конкретную облигацию по сравнению с гособлигацией.

# G-спред = Y(облигации) − Y(гособлигации)

# Зачем нужен G-спред?
# 1. Оценка риска — чем выше спред, тем рискованнее облигация.
# 2. Сравнение облигаций — помогает выбрать бумаги с лучшей компенсацией за риск.
# 3. Анализ рыночных условий — рост спредов может указывать на стресс в секторе или экономике.

# Основная работа программы: Начало
if __name__ == "__main__":
    try:
        with open("dur.txt", encoding="utf-8") as file:
            dur = [float(line) for line in file if line.strip()]
        with open("y.txt", encoding="utf-8") as file:
            y = [float(line) for line in file if line.strip()]
    except (OSError, ValueError) as exc:
        raise SystemExit("Сначала запустите government_curve.py из той же папки.") from exc
    if not dur or len(dur) != len(y):
        raise SystemExit("Неверные данные для кривой: заново запустите government_curve.py.")

    bondsdata = parse_bonds_data()

    if bondsdata:
        # Сортируем данные по дюрации (столбец C1)
        bonds_data = sorted(bondsdata, key=lambda x: x['duration'])
        
        # Таблица в Exel: Начало
        # Структура листа "Таблица "Corporate bonds""
        journal = Workbook() # Создание книги 
        wj = journal.active # Получение активного листа в книге
        wj.title = "Corporate bonds" # Название листа в книги
        # Заголовки столбиков
        wj['A1'] = 'Выпуск'
        wj['B1'] = 'Доходность, %'
        wj['C1'] = 'Дюрация, лет'
        wj['D1'] = 'Купон, %'
        wj['E1'] = 'Купон, rub'
        wj['F1'] = 'Цена'
        wj['G1'] = 'Частота выплаты купона'
        wj['H1'] = 'НКД , rub'
        wj['I1'] = 'Дата выплаты купона'
        wj['J1'] = 'Рейтинг'
        wj['K1'] = 'G-спред, б.п.'
        wj.freeze_panes = 'A2' # Закрепляем шапку   
        i = 1 # Счётчик  
        for item in bonds_data:
            wj.cell(row=i+1, column=1, value=item['name'])
            wj.cell(row=i+1, column=2, value=item['yield'])
            wj.cell(row=i+1, column=3, value=item['duration'])
            wj.cell(row=i+1, column=4, value=item['kupon'])
            wj.cell(row=i+1, column=5, value=item['kupon_rub'])
            wj.cell(row=i+1, column=6, value=item['price'])
            wj.cell(row=i+1, column=7, value=item['chastota'])
            wj.cell(row=i+1, column=8, value=item['nkd'])
            wj.cell(row=i+1, column=9, value=item['date'])
            wj.cell(row=i+1, column=10, value=item['rating'])
            wj.cell(row=i+1, column=11, value=(item['yield'] - y[dur.index(min(dur, key=lambda x: abs(x - item['duration'])))])*100)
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

        # Карты облигаций: Начало
        # Создаем новый лист для карт
        charts_sheet = journal.create_sheet(title="Карты облигаций")

        # Группируем облигации по рейтингам
        # Фильтруем облигации с доходностью менее 40%
        filtered_bonds = [bond for bond in bonds_data if bond['yield'] < 40]
        
        # Дополнительный фильтр для исключения выбросов по дюрации
        if filtered_bonds:
            durations = [bond['duration'] for bond in filtered_bonds]
            q75_duration = np.percentile(durations, 75)
            q25_duration = np.percentile(durations, 25)
            iqr_duration = q75_duration - q25_duration
            max_duration_limit = q75_duration + 1.5 * iqr_duration
            
            # Фильтруем облигации с аномально высокой дюрацией
            filtered_bonds = [bond for bond in filtered_bonds if bond['duration'] <= max_duration_limit]
        
        rating_groups = {}
        for bond in filtered_bonds:
            rating = bond['rating']
            if rating:
                # Нормализуем рейтинг: убираем пробелы, приводим к верхнему регистру
                rating = rating.strip().upper()
                # Создаем ключ для группировки
                # Убираем знаки + и - в конце рейтинга
                rating_key = re.sub(r'[+\-]$', '', rating)
                
                # Если рейтинг пустой после обработки
                if not rating_key:
                    rating_key = 'Без рейтинга'
            else:
                rating_key = 'Без рейтинга'

            if rating_key not in rating_groups:
                rating_groups[rating_key] = []
            rating_groups[rating_key].append(bond)

        # Сортируем рейтинги по алфавиту и длине (сначала короткие, потом длинные)
        def rating_sort_key(r):
            if r == 'Без рейтинга':
                return ('z', 0)  # Без рейтинга в конец
            # Сначала по первой букве, потом по длине рейтинга
            return (r[0], len(r))

        sorted_ratings = sorted(rating_groups.keys(), key=rating_sort_key)

        # Определяем размеры таблицы графиков
        graphs_per_row = 2  # Уменьшили количество графиков в строке для лучшего размещения
        graph_width = 12  # Увеличили ширину графика в дюймах
        graph_height = 9   # Увеличили высоту графика в дюймах

        # Рассчитываем количество строк и столбцов
        num_charts = len(sorted_ratings)
        num_rows = (num_charts + graphs_per_row - 1) // graphs_per_row
        
        # Список для хранения путей к временным файлам
        temp_files = []

        # Создаем графики для каждой группы рейтингов
        for idx, rating in enumerate(sorted_ratings):
            bonds_in_group = rating_groups[rating]

            # Пропускаем пустые группы
            if len(bonds_in_group) == 0:
                continue

            # Создаем график
            plt.figure(figsize=(graph_width, graph_height))

            # Извлекаем данные для графика
            durations = [bond['duration'] for bond in bonds_in_group]
            yields = [bond['yield'] for bond in bonds_in_group]
            names = [bond['name'] for bond in bonds_in_group]

            # Создаем scatter plot с разными цветами в зависимости от доходности
            scatter = plt.scatter(durations, yields, 
                                 alpha=0.7, 
                                 s=100,  # Размер точек
                                 edgecolors='black', 
                                 linewidth=0.5)

            # Подписываем только некоторые точки, чтобы избежать наложения
            if len(bonds_in_group) > 0:
                # Сортируем по доходности (по убыванию)
                sorted_indices = sorted(range(len(bonds_in_group)), 
                                       key=lambda i: -yields[i])
                
                # Подписываем только первые N точек
                max_labels = min(10, len(bonds_in_group))  # Не более 10 подписей
                for j in range(max_labels):
                    idx_point = sorted_indices[j]
                    dur_point = durations[idx_point]
                    yld_point = yields[idx_point]
                    name_point = names[idx_point]
                    
                    # Сокращаем длинные названия
                    if len(name_point) > 25:
                        short_name = name_point[:22] + "..."
                    else:
                        short_name = name_point
                    
                    # Добавляем подпись с индивидуальным смещением
                    offset_x = 8 * (1 if j % 2 == 0 else -1)
                    offset_y = 8 * (1 if j % 3 == 0 else -1)
                    
                    plt.annotate(short_name, 
                                xy=(dur_point, yld_point), 
                                xytext=(offset_x, offset_y), 
                                textcoords='offset points',
                                fontsize=8,
                                alpha=0.8)

            # Настройка графика
            plt.title(f'Карта облигаций (Рейтинг: {rating})', fontsize=16, pad=20)
            plt.xlabel('Дюрация (лет)', fontsize=14)
            plt.ylabel('Доходность (%)', fontsize=14)
            
            # Улучшенная сетка
            plt.grid(True, alpha=0.2, linestyle='-', which='both')
            plt.gca().xaxis.set_major_locator(MaxNLocator(nbins=10))
            plt.gca().yaxis.set_major_locator(MaxNLocator(nbins=10))
            
            # Устанавливаем фиксированные границы для осей
            if durations and yields:
                # Используем 95-й перцентиль для устранения экстремальных значений
                max_duration = min(np.percentile(durations, 95) * 1.1, max(durations) * 1.05) if max(durations) > 0 else 10
                max_yield = min(np.percentile(yields, 95) * 1.1, max(yields) * 1.05, 25)  # Ограничиваем сверху 25%
                
                plt.xlim(0, max_duration)
                plt.ylim(0, max_yield)
            
            # Добавляем простую легенду без фона
            legend_text = f'Облигаций: {len(bonds_in_group)}'
            if durations and yields:
                legend_text += f'\nСр. доходность: {np.mean(yields):.1f}%'
            
            # Размещаем легенду в верхнем левом углу без фона
            plt.text(0.02, 0.98, legend_text, 
                     transform=plt.gca().transAxes, 
                     fontsize=10,
                     verticalalignment='top')

            # Рассчитываем положение графика на листе Excel
            # Увеличиваем расстояние между графиками по вертикали
            row_position = (idx // graphs_per_row) * 55 + 3  # Увеличили до 55 строк на график
            col_position = (idx % graphs_per_row) * 18 + 2   # 18 столбцов на график, отступ слева 2

            # Сохраняем график во временный файл с безопасным именем
            safe_rating = "".join(c for c in rating if c.isalnum())
            if not safe_rating:
                safe_rating = "NoRating"
            
            # Используем временный файл из tempfile
            with tempfile.NamedTemporaryFile(suffix='.png', delete=False, prefix=f'chart_{safe_rating}_') as tmp:
                temp_chart_path = tmp.name
                plt.tight_layout(pad=3.0)  # Увеличили отступы вокруг графика
                plt.savefig(temp_chart_path, dpi=150, bbox_inches='tight')
                temp_files.append(temp_chart_path)  # Сохраняем путь для последующего удаления
            
            plt.close()

            # Вставляем изображение в Excel
            try:
                img = Image(temp_chart_path)
                # Позиционируем изображение на листе
                img.anchor = f'{openpyxl.utils.get_column_letter(col_position)}{row_position}'
                charts_sheet.add_image(img)
                print(f"График для рейтинга '{rating}' успешно добавлен")
            except Exception as e:
                print(f"Ошибка при добавлении графика для рейтинга '{rating}': {e}")

            # Устанавливаем размеры ячеек для лучшего отображения
            for i in range(col_position, col_position + 16):  # Увеличили ширину области для графика
                col_letter = openpyxl.utils.get_column_letter(i)
                charts_sheet.column_dimensions[col_letter].width = 15

            for i in range(row_position, row_position + 52):  # Увеличили высоту области для графика
                charts_sheet.row_dimensions[i].height = 16

        # Добавляем заголовок на лист
        charts_sheet['A1'] = 'КАРТЫ ОБЛИГАЦИЙ ПО КРЕДИТНЫМ РЕЙТИНГАМ'
        charts_sheet['A1'].font = Font(size=18, bold=True, color='1F4E78')
        charts_sheet.merge_cells('A1:Z1')
        charts_sheet['A1'].alignment = Alignment(horizontal='center')

        # Добавляем описание
        charts_sheet['A2'] = 'Ось X - дюрация (лет), Ось Y - доходность (%). Показаны только облигации с доходностью < 40%.'
        charts_sheet['A2'].font = Font(size=11, italic=True)
        charts_sheet.merge_cells('A2:Z2')
        charts_sheet['A2'].alignment = Alignment(horizontal='center')
        
        # Устанавливаем фиксированную ширину для столбцов
        for col_letter in ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N', 'O', 'P', 'Q', 'R', 'S', 'T', 'U', 'V', 'W', 'X', 'Y', 'Z']:
            charts_sheet.column_dimensions[col_letter].width = 15

        # Сохраняем книгу с новым листом
        journal.save("Corporate bonds.xlsx")
        
        # Удаляем временные файлы после сохранения
        for temp_file in temp_files:
            try:
                if os.path.exists(temp_file):
                    os.remove(temp_file)
            except Exception as e:
                print(f"Не удалось удалить временный файл {temp_file}: {e}")
        
        print("Файл 'Corporate bonds.xlsx' успешно сохранен!")
        print(f"Создано графиков: {len(temp_files)}")
        # Таблица в Exel: Конец  

    else:
        print("Не удалось получить данные")
# Основная работа программы: Конец
