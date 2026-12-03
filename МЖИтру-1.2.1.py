import pandas as pd
from datetime import datetime, timedelta
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
import sys
import os
import traceback
import time

# ---------- Новая функция для создания текстового файла ----------
def create_summary_txt_file(districts_by_date, dates):
    """
    Создает текстовый файл с перечнем районов по дням
    """
    today = datetime.now()
    today_str = today.strftime('%d.%m.%Y')
    txt_filename = f"Срез_Монитор_МЖИ.txt"
    
    print(f"\n📄 Создаю текстовый файл: {txt_filename}")
    
    with open(txt_filename, 'w', encoding='utf-8') as f:
        # Заголовок
        f.write(f"Срез Монитор МЖИ от {today_str}\n\n")
        
        # Определяем порядок дней
        day_names = ['Сегодня', 'Завтра', 'Послезавтра']
        
        # Записываем данные по дням
        for i, date_str in enumerate(dates):
            if date_str in districts_by_date:
                districts = districts_by_date[date_str]
                
                if i == 0:
                    f.write(f"Задания, *Срок Сегодня* ({date_str})\n")
                elif i == 1:
                    f.write(f"\nЗадания, *Срок Завтра* ({date_str})\n")
                elif i == 2:
                    f.write(f"\nЗадания, Срок ({date_str})\n")
                
                # Записываем районы в столбик
                if districts:
                    for district in districts:
                        f.write(f"{district}\n")
                else:
                    f.write("Нет данных\n")
        
        # Записываем просрочки
        if 'Просрочки' in districts_by_date:
            districts = districts_by_date['Просрочки']
            f.write(f"\nПросрочки в работе\n")
            
            if districts:
                for district in districts:
                    f.write(f"{district}\n")
            else:
                f.write("Нет просрочек\n")
          
    print(f"✅ Текстовый файл создан: {txt_filename}")
    return txt_filename

def validate_input_file(file_path):
    """
    Проверяет корректность входного файла
    
    Args:
        file_path: путь к файлу
        
    Returns:
        bool: True если файл корректен, False в противном случае
    """
    # Проверяем существование файла
    if not os.path.exists(file_path):
        print(f"\n✗ КРИТИЧЕСКАЯ ОШИБКА: Файл '{file_path}' не найден!")
        print("="*70)
        print("ПРИЧИНЫ И РЕШЕНИЯ:")
        print("="*70)
        print("1. Файл не находится в той же папке, что и скрипт")
        print("   Решение: переместите файл 'МЖИ выгрузка.xlsx' в папку со скриптом")
        print()
        print("2. Файл имеет другое имя")
        print("   Решение: переименуйте файл в 'МЖИ выгрузка.xlsx'")
        print()
        print("3. Файл имеет другое расширение")
        print("   Решение: убедитесь, что файл имеет расширение .xlsx")
        print("="*70)
        print(f"\nТекущая папка: {os.getcwd()}")
        print(f"Содержимое папки:")
        for item in os.listdir('.'):
            if item.endswith('.xlsx'):
                print(f"  - {item}")
        print("="*70)
        return False
    
    # Проверяем расширение файла
    if not file_path.endswith('.xlsx'):
        print(f"\n✗ ОШИБКА: Файл должен быть в формате .xlsx!")
        print(f"  Ваш файл: {file_path}")
        print(f"  Решение: пересохраните файл в формате Excel (.xlsx)")
        return False
    
    try:
        # Пытаемся загрузить файл
        print(f"  Загружаю файл '{file_path}'...")
        df = pd.read_excel(file_path)
        
        # Список обязательных столбцов
        required_columns = [
            'Дата отображения на мониторе',
            'Район', 
            'Адрес',
            'Номер заявки'
        ]
        
        # Проверяем наличие обязательных столбцов
        missing_columns = []
        for col in required_columns:
            if col not in df.columns:
                missing_columns.append(col)
        
        if missing_columns:
            print("\n✗ ОШИБКА: В файле отсутствуют обязательные столбцы:")
            print("="*50)
            for col in missing_columns:
                print(f"  - {col}")
            print("\nСУЩЕСТВУЮЩИЕ СТОЛБЦЫ:")
            print("-"*30)
            for col in df.columns:
                print(f"  • {col}")
            print("="*50)
            print("\nПРИЧИНЫ И РЕШЕНИЯ:")
            print("="*50)
            print("1. Используется не та выгрузка")
            print("   Решение: скачайте выгрузку из системы МЖИ с правильными столбцами")
            print()
            print("2. Столбцы переименованы")
            print("   Решение: используйте оригинальную выгрузку без изменений")
            print("="*50)
            return False
        
        # Проверяем, что файл не пустой
        if len(df) == 0:
            print("\n✗ ОШИБКА: Файл не содержит данных!")
            print("  Решение: проверьте, что в выгрузке есть данные")
            return False
        
        # Проверяем формат даты в первом столбце
        sample_date = df['Дата отображения на мониторе'].iloc[0] if len(df) > 0 else None
        
        # Пытаемся распарсить дату в разных форматах
        date_formats = [
            '%d.%m.%Y %H:%M:%S',
            '%Y-%m-%d %H:%M:%S',
            '%d/%m/%Y %H:%M:%S',
            '%m/%d/%Y %H:%M:%S'
        ]
        
        date_valid = False
        if pd.notna(sample_date):
            for date_format in date_formats:
                try:
                    if isinstance(sample_date, str):
                        datetime.strptime(sample_date, date_format)
                        date_valid = True
                        break
                except (ValueError, TypeError):
                    continue
        
        if not date_valid and pd.notna(sample_date):
            print("\n⚠ ПРЕДУПРЕЖДЕНИЕ: Формат даты в столбце 'Дата отображения на мониторе' не распознан")
            print(f"  Пример значения: {sample_date}")
            print("  Попробуйте использовать оригинальную выгрузку без изменений")
            print("  Скрипт продолжит работу, но могут быть ошибки при обработке дат")
            time.sleep(2)  # Пауза для чтения предупреждения
        
        print("✓ Файл проверен и готов к обработке")
        return True
        
    except Exception as e:
        print(f"\n✗ КРИТИЧЕСКАЯ ОШИБКА при чтении файла: {e}")
        print("="*50)
        print("ВОЗМОЖНЫЕ ПРИЧИНЫ:")
        print("1. Файл поврежден или имеет неподдерживаемый формат")
        print("2. Файл защищен паролем")
        print("3. Файл открыт в другой программе (Excel)")
        print("="*50)
        print("\nРЕШЕНИЯ:")
        print("1. Закройте файл в Excel, если он открыт")
        print("2. Пересохраните файл как .xlsx")
        print("3. Используйте другую копию файла")
        print("="*50)
        return False

def prepare_data(df, target_date):
    """
    Подготавливает данные для указанной даты
    
    Args:
        df: DataFrame с данными
        target_date: дата в формате 'dd.mm.yyyy'
    
    Returns:
        filtered_df: отфильтрованные данные за дату
        unique_hours: уникальные часы в данных
    """
    # Преобразуем дату отображения на мониторе
    df['Дата отображения на мониторе'] = pd.to_datetime(
        df['Дата отображения на мониторе'], 
        format='%d.%m.%Y %H:%M:%S', 
        errors='coerce'
    )
    
    # Проверяем, что даты корректно преобразовались
    if df['Дата отображения на мониторе'].isna().all():
        print("✗ ОШИБКА: Не удалось распознать даты в столбце 'Дата отображения на мониторе'")
        print("  Убедитесь, что используется правильный формат даты")
        return None, []
    
    # Извлекаем дату
    df['Дата'] = df['Дата отображения на мониторе'].dt.date
    
    try:
        # Преобразуем целевую дату
        target_date_dt = datetime.strptime(target_date, '%d.%m.%Y').date()
    except ValueError:
        print(f"✗ ОШИБКА: Неправильный формат даты: {target_date}")
        print("  Используйте формат: день.месяц.год (например, 15.12.2023)")
        return None, []
    
    # Фильтруем данные по целевой дате
    filtered_df = df[df['Дата'] == target_date_dt].copy()
    
    if filtered_df.empty:
        # НЕ ВЫВОДИМ СООБЩЕНИЕ ОБ ОШИБКЕ, просто возвращаем None
        return None, []
    
    # Извлекаем час
    filtered_df['Час'] = filtered_df['Дата отображения на мониторе'].dt.hour
    
    # Определяем тип организации (ЧУК/ГБУ) - только если столбец существует
    if 'Ответственный ОИВ 1 уровня' in filtered_df.columns:
        def get_organization_type(org_name):
            if isinstance(org_name, str):
                if 'ГБУ' in org_name:
                    return 'ГБУ'
                else:
                    return 'ЧУК'
            return 'ЧУК'
        
        filtered_df['Тип УК'] = filtered_df['Ответственный ОИВ 1 уровня'].apply(get_organization_type)
    else:
        filtered_df['Тип УК'] = 'Н/Д'
    
    # Определяем уникальные часы
    unique_hours = sorted(filtered_df['Час'].dropna().unique().astype(int))
    
    return filtered_df, unique_hours

def create_main_table(filtered_df, unique_hours):
    """
    Создает основную таблицу с иерархией: район → адрес → номер заявки
    
    Returns:
        DataFrame основной таблицы
    """
    # Сортируем данные
    filtered_df = filtered_df.sort_values(['Район', 'Адрес', 'Номер заявки'])
    
    # Создаем структуру для хранения данных
    result_rows = []
    
    # Обрабатываем каждый район
    for district in filtered_df['Район'].unique():
        district_data = filtered_df[filtered_df['Район'] == district]
        
        # Счетчики для района
        district_hours = {hour: 0 for hour in unique_hours}
        district_total = 0
        
        # Добавляем строку района
        district_row = {'Районы': district, 'Тип УК': ''}
        result_rows.append(district_row)
        
        # Обрабатываем каждый адрес в районе
        for address in district_data['Адрес'].unique():
            address_data = district_data[district_data['Адрес'] == address]
            
            # Добавляем строку адреса
            address_row = {'Районы': address, 'Тип УК': ''}
            result_rows.append(address_row)
            
            # Счетчики для адреса
            address_hours = {hour: 0 for hour in unique_hours}
            address_total = 0
            
            # Обрабатываем каждую заявку по адресу
            for _, request in address_data.iterrows():
                hour = int(request['Час'])
                org_type = request['Тип УК']
                
                # Создаем строку заявки
                request_row = {'Районы': str(request['Номер заявки']), 'Тип УК': org_type}
                
                # Заполняем данные по часам
                for h in unique_hours:
                    request_row[str(h)] = 1 if h == hour else ''
                
                request_row['Итого'] = 1
                result_rows.append(request_row)
                
                # Обновляем счетчики
                address_hours[hour] += 1
                address_total += 1
                district_hours[hour] += 1
                district_total += 1
            
            # Обновляем строку адреса с итогами
            for h in unique_hours:
                if address_hours[h] > 0:
                    address_row[str(h)] = address_hours[h]
            if address_total > 0:
                address_row['Итого'] = address_total
        
        # Обновляем строку района с итогами
        for h in unique_hours:
            if district_hours[h] > 0:
                district_row[str(h)] = district_hours[h]
        if district_total > 0:
            district_row['Итого'] = district_total
    
    # Создаем DataFrame
    columns = ['Районы', 'Тип УК'] + [str(h) for h in unique_hours] + ['Итого']
    main_df = pd.DataFrame(result_rows)
    
    # Убедимся, что все колонки присутствуют
    for col in columns:
        if col not in main_df.columns:
            main_df[col] = ''
    
    # Переупорядочиваем колонки
    main_df = main_df[columns]
    
    return main_df

def create_summary_table(filtered_df, unique_hours):
    """
    Создает сводную таблицу по районам (справа от основной таблицы)
    
    Returns:
        DataFrame сводной таблицы
    """
    # Создаем сводную таблицу по районам
    summary_rows = []
    districts = filtered_df['Район'].unique()
    
    # Суммируем данные по районам
    for district in districts:
        district_data = filtered_df[filtered_df['Район'] == district]
        
        # Создаем строку для района
        district_row = {'Районы': district}
        district_total = 0
        
        # Считаем количество заявок по часам
        for hour in unique_hours:
            hour_data = district_data[district_data['Час'] == hour]
            count = len(hour_data)
            district_row[str(hour)] = count if count > 0 else ''
            district_total += count
        
        district_row['Общий итог'] = district_total if district_total > 0 else ''
        
        summary_rows.append(district_row)
    
    # Добавляем строку общего итога
    total_row = {'Районы': 'Общий итог'}
    total_by_hour = {hour: 0 for hour in unique_hours}
    grand_total = 0
    
    for district_row in summary_rows:
        for hour in unique_hours:
            hour_str = str(hour)
            if hour_str in district_row and district_row[hour_str] != '':
                total_by_hour[hour] += district_row[hour_str]
        if district_row['Общий итог'] != '':
            grand_total += district_row['Общий итог']
    
    for hour in unique_hours:
        total_row[str(hour)] = total_by_hour[hour] if total_by_hour[hour] > 0 else ''
    total_row['Общий итог'] = grand_total if grand_total > 0 else ''
    
    summary_rows.append(total_row)
    
    # Создаем DataFrame
    columns = ['Районы'] + [str(h) for h in unique_hours] + ['Общий итог']
    summary_df = pd.DataFrame(summary_rows, columns=columns)
    
    return summary_df

def create_overdue_table(df):
    """
    Создает таблицу просрочек со структурой: район → адрес → номер заявки
    В заголовках вместо часов - уникальные даты из столбца B
    
    Args:
        df: DataFrame с данными
        
    Returns:
        main_df: DataFrame основной таблицы просрочек
        summary_df: DataFrame сводной таблицы просрочек
    """
    # Проверяем наличие столбца с просрочками
    if 'Просрок Монитора' not in df.columns:
        return None, None
    
    # Фильтруем только просроченные заявки
    overdue_df = df[df['Просрок Монитора'] == 'Да'].copy()
    
    if overdue_df.empty:
        return None, None
    
    # Преобразуем дату отображения на мониторе
    overdue_df['Дата отображения на мониторе'] = pd.to_datetime(
        overdue_df['Дата отображения на мониторе'], 
        format='%d.%m.%Y %H:%M:%S', 
        errors='coerce'
    )
    
    # Определяем тип организации (ЧУК/ГБУ) - только если столбец существует
    if 'Ответственный ОИВ 1 уровня' in overdue_df.columns:
        def get_organization_type(org_name):
            if isinstance(org_name, str):
                if 'ГБУ' in org_name:
                    return 'ГБУ'
                else:
                    return 'ЧУК'
            return 'ЧУК'
        
        overdue_df['Тип УК'] = overdue_df['Ответственный ОИВ 1 уровня'].apply(get_organization_type)
    else:
        overdue_df['Тип УК'] = 'Н/Д'
    
    # Извлекаем дату в формате DD.MM.YYYY
    overdue_df['Дата_отображения'] = overdue_df['Дата отображения на мониторе'].dt.strftime('%d.%m.%Y')
    
    # Получаем уникальные даты и сортируем их
    unique_dates = sorted(overdue_df['Дата_отображения'].unique())
    
    # Сортируем данные
    overdue_df = overdue_df.sort_values(['Район', 'Адрес', 'Номер заявки'])
    
    # Создаем структуру для хранения данных
    result_rows = []
    
    # Обрабатываем каждый район
    for district in overdue_df['Район'].unique():
        district_data = overdue_df[overdue_df['Район'] == district]
        
        # Счетчики для района
        district_dates = {date: 0 for date in unique_dates}
        district_total = 0
        
        # Добавляем строку района
        district_row = {'Районы': district, 'Тип УК': ''}
        result_rows.append(district_row)
        
        # Обрабатываем каждый адрес в районе
        for address in district_data['Адрес'].unique():
            address_data = district_data[district_data['Адрес'] == address]
            
            # Добавляем строку адреса
            address_row = {'Районы': address, 'Тип УК': ''}
            result_rows.append(address_row)
            
            # Счетчики для адреса
            address_dates = {date: 0 for date in unique_dates}
            address_total = 0
            
            # Обрабатываем каждую заявку по адресу
            for _, request in address_data.iterrows():
                date = request['Дата_отображения']
                org_type = request['Тип УК']
                
                # Создаем строку заявки
                request_row = {'Районы': str(request['Номер заявки']), 'Тип УК': org_type}
                
                # Заполняем данные по датам
                for d in unique_dates:
                    request_row[d] = 1 if d == date else ''
                
                request_row['Итого'] = 1
                result_rows.append(request_row)
                
                # Обновляем счетчики
                address_dates[date] += 1
                address_total += 1
                district_dates[date] += 1
                district_total += 1
            
            # Обновляем строку адреса с итогами
            for d in unique_dates:
                if address_dates[d] > 0:
                    address_row[d] = address_dates[d]
            if address_total > 0:
                address_row['Итого'] = address_total
        
        # Обновляем строку района с итогами
        for d in unique_dates:
            if district_dates[d] > 0:
                district_row[d] = district_dates[d]
        if district_total > 0:
            district_row['Итого'] = district_total
    
    # Создаем DataFrame
    columns = ['Районы', 'Тип УК'] + unique_dates + ['Итого']
    main_df = pd.DataFrame(result_rows)
    
    # Убедимся, что все колонки присутствуют
    for col in columns:
        if col not in main_df.columns:
            main_df[col] = ''
    
    # Переупорядочиваем колонки
    main_df = main_df[columns]
    
    # Создаем сводную таблицу по районам для просрочек
    summary_rows = []
    
    for district in overdue_df['Район'].unique():
        district_data = overdue_df[overdue_df['Район'] == district]
        
        district_row = {'Районы': district}
        district_total = 0
        
        for date in unique_dates:
            date_data = district_data[district_data['Дата_отображения'] == date]
            count = len(date_data)
            district_row[date] = count if count > 0 else ''
            district_total += count
        
        district_row['Общий итог'] = district_total if district_total > 0 else ''
        summary_rows.append(district_row)
    
    # Добавляем строку общего итога
    total_row = {'Районы': 'Общий итог'}
    total_by_date = {date: 0 for date in unique_dates}
    grand_total = 0
    
    for district_row in summary_rows:
        for date in unique_dates:
            if date in district_row and district_row[date] != '':
                total_by_date[date] += district_row[date]
        if district_row['Общий итог'] != '':
            grand_total += district_row['Общий итог']
    
    for date in unique_dates:
        total_row[date] = total_by_date[date] if total_by_date[date] > 0 else ''
    total_row['Общий итог'] = grand_total if grand_total > 0 else ''
    
    summary_rows.append(total_row)
    
    summary_df = pd.DataFrame(summary_rows, columns=['Районы'] + unique_dates + ['Общий итог'])
    
    return main_df, summary_df

def calculate_column_widths(ws, start_row, end_row, start_col, end_col):
    """
    Вычисляет оптимальную ширину для колонок на основе содержимого ячеек
    
    Args:
        ws: объект листа Excel
        start_row: начальная строка
        end_row: конечная строка
        start_col: начальная колонка (номер)
        end_col: конечная колонка (номер)
    """
    # Словарь для хранения максимальной длины в каждой колонке
    max_lengths = {}
    
    # Проходим по всем ячейкам в указанном диапазоне
    for row in ws.iter_rows(min_row=start_row, max_row=end_row, 
                           min_col=start_col, max_col=end_col):
        for cell in row:
            if cell.value:
                # Получаем длину содержимого ячейки
                cell_length = len(str(cell.value))
                col = cell.column
                
                # Обновляем максимальную длину для этой колонки
                if col not in max_lengths or cell_length > max_lengths[col]:
                    max_lengths[col] = cell_length
    
    # Устанавливаем ширину колонок
    for col, max_len in max_lengths.items():
        # Добавляем немного места для комфортного отображения
        adjusted_width = min(max_len + 2, 50)  # Максимальная ширина 50 символов
        
        # Преобразуем номер колонки в букву
        column_letter = get_column_letter(col)
        ws.column_dimensions[column_letter].width = adjusted_width

def style_excel_sheet(ws, main_df, summary_df, date_str, is_overdue=False):
    """
    Применяет стили к листу Excel
    
    Args:
        ws: объект листа Excel
        main_df: DataFrame основной таблицы
        summary_df: DataFrame сводной таблицы
        date_str: строка с датой для заголовка
        is_overdue: флаг, указывающий, что это лист с просрочками
    """
    # Заголовок
    title = f'ОТЧЕТ ЗА {date_str}' if not is_overdue else 'ОТЧЕТ ПО ПРОСРОЧКАМ'
    ws.merge_cells('A1:E1')
    ws['A1'] = title
    ws['A1'].font = Font(size=14, bold=True)
    ws['A1'].alignment = Alignment(horizontal='center')
    
    # Основная таблица
    main_start_row = 3
    main_start_col = 1  # A
    
    # Заголовки основной таблица
    for col_idx, column in enumerate(main_df.columns, start=main_start_col):
        cell = ws.cell(row=main_start_row, column=col_idx, value=column)
        cell.font = Font(bold=True)
        if column == 'Тип УК':
            cell.fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
        else:
            cell.fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
    
    # Данные основной таблицы
    for row_idx, row in enumerate(main_df.values, start=main_start_row + 1):
        for col_idx, value in enumerate(row, start=main_start_col):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            
            # Определяем тип строки для стиля
            cell_value = str(value) if value is not None else ''
            column_name = main_df.columns[col_idx - main_start_col]
            
            # Определяем, является ли строка районом
            is_district_row = False
            if column_name == 'Районы':
                if (cell_value and 
                    not cell_value.isdigit() and 
                    any(c.isalpha() for c in cell_value) and 
                    not any(c.isdigit() for c in cell_value)):
                    is_district_row = True
            
            # Определяем, является ли строка адресом
            is_address_row = False
            if column_name == 'Районы' and cell_value:
                if not cell_value.isdigit() and not is_district_row:
                    is_address_row = True
            
            if column_name == 'Тип УК':
                if cell_value == 'ГБУ':
                    cell.font = Font(color="2F5597", bold=True)
                elif cell_value == 'ЧУК':
                    cell.font = Font(color="C00000", bold=True)
                elif cell_value == 'Н/Д':
                    cell.font = Font(color="808080", italic=True)
            elif cell_value.isdigit() and len(cell_value) >= 6:
                # Для просрочек используем красный цвет для номеров заявок
                if is_overdue:
                    cell.font = Font(color="FF0000", bold=True)
                else:
                    cell.font = Font(color="2F5597")
            elif column_name != 'Районы' and cell_value and any(char.isdigit() for char in cell_value):
                cell.font = Font(italic=True)
            else:
                if is_district_row:
                    cell.fill = PatternFill(start_color="FFA500", end_color="FFA500", fill_type="solid")
                elif is_address_row:
                    cell.fill = PatternFill(start_color="FFE699", end_color="FFE699", fill_type="solid")
                if cell_value:
                    cell.font = Font(bold=True)
            
            cell.alignment = Alignment(
                horizontal='center' if column_name not in ['Районы', 'Тип УК'] else 'left', 
                vertical='center'
            )
            cell.border = Border(
                left=Side(style='thin'),
                right=Side(style='thin'),
                top=Side(style='thin'),
                bottom=Side(style='thin')
            )
    
    # Определяем границы основной таблицы
    main_end_row = main_start_row + len(main_df)
    main_end_col = main_start_col + len(main_df.columns) - 1
    
    # Настраиваем ширину колонок для основной таблицы
    calculate_column_widths(ws, main_start_row, main_end_row, main_start_col, main_end_col)
    
    # Сводная таблица (справа от основной с отступом в 2 колонки)
    summary_start_row = main_start_row
    summary_start_col = main_start_col + len(main_df.columns) + 2
    
    # Заголовок сводной таблицы
    ws.cell(row=summary_start_row - 1, column=summary_start_col, value="Свод по районам").font = Font(bold=True, size=12)
    
    # Заголовки сводной таблицы
    for col_idx, column in enumerate(summary_df.columns, start=summary_start_col):
        cell = ws.cell(row=summary_start_row, column=col_idx, value=column)
        cell.font = Font(bold=True)
        # Для просрочек используем другой цвет
        if is_overdue:
            cell.fill = PatternFill(start_color="F4CCCC", end_color="F4CCCC", fill_type="solid")
        else:
            cell.fill = PatternFill(start_color="D9EAD3", end_color="D9EAD3", fill_type="solid")
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
    
    # Данные сводной таблицы
    for row_idx, row in enumerate(summary_df.values, start=summary_start_row + 1):
        for col_idx, value in enumerate(row, start=summary_start_col):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            column_name = summary_df.columns[col_idx - summary_start_col]
            
            if str(row[0]) == 'Общий итог':
                cell.font = Font(bold=True)
                if is_overdue:
                    cell.fill = PatternFill(start_color="FCE5CD", end_color="FCE5CD", fill_type="solid")
                else:
                    cell.fill = PatternFill(start_color="E6F0FF", end_color="E6F0FF", fill_type="solid")
            else:
                if is_overdue:
                    cell.fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
                else:
                    cell.fill = PatternFill(start_color="FFE5B4", end_color="FFE5B4", fill_type="solid")
                cell.font = Font(bold=True) if column_name == 'Районы' else Font()
            
            cell.alignment = Alignment(horizontal='center' if column_name != 'Районы' else 'left', 
                                      vertical='center')
            cell.border = Border(
                left=Side(style='thin'),
                right=Side(style='thin'),
                top=Side(style='thin'),
                bottom=Side(style='thin')
            )
    
    # Определяем границы сводной таблицы
    summary_end_row = summary_start_row + len(summary_df)
    summary_end_col = summary_start_col + len(summary_df.columns) - 1
    
    # Настраиваем ширину колонок для сводной таблицы
    calculate_column_widths(ws, summary_start_row, summary_end_row, summary_start_col, summary_end_col)
    
    # Настраиваем ширину для колонки "Районы" и "Тип УК" в основной таблице
    ws.column_dimensions['A'].width = max(
        ws.column_dimensions['A'].width if 'A' in ws.column_dimensions else 10,
        25  # Минимальная ширина для колонки с районами/адресами
    )
    ws.column_dimensions['B'].width = max(
        ws.column_dimensions['B'].width if 'B' in ws.column_dimensions else 10,
        10  # Минимальная ширина для колонки с типами
    )
    
    # Сводная таблица - первая колонка
    summary_first_col_letter = get_column_letter(summary_start_col)
    
    ws.column_dimensions[summary_first_col_letter].width = max(
        ws.column_dimensions[summary_first_col_letter].width if summary_first_col_letter in ws.column_dimensions else 10,
        25  # Минимальная ширина для колонки с районами
    )

def create_report_for_date(df, date_str, output_filename):
    """
    Создает отчет для конкретной даты
    
    Args:
        df: DataFrame с данными
        date_str: дата в формате 'dd.mm.yyyy'
        output_filename: имя файла для сохранения
    """
    # Подготавливаем данные
    filtered_df, unique_hours = prepare_data(df, date_str)
    
    if filtered_df is None:
        print(f"  ⓘ Нет данных за {date_str} - файл не создается")
        return
    
    # Создаем таблицы
    main_df = create_main_table(filtered_df, unique_hours)
    summary_df = create_summary_table(filtered_df, unique_hours)
    
    # Создаем Excel файл
    with pd.ExcelWriter(output_filename, engine='openpyxl') as writer:
        # Записываем данные
        main_df.to_excel(writer, sheet_name='Отчет', index=False, startrow=2)
        
        # Получаем объект листа
        ws = writer.sheets['Отчет']
        
        # Применяем стили
        style_excel_sheet(ws, main_df, summary_df, date_str)
    
    print(f"✓ Создан отчет: {output_filename}")
    print(f"  - Дата: {date_str}")
    print(f"  - Заявок: {len(filtered_df)}")
    print(f"  - Районов: {len(filtered_df['Район'].unique())}")
    print(f"  - Часы в отчете: {unique_hours}")

def create_combined_report(df, dates):
    """
    Создает объединенный отчет с листами (только для дат с данными + просрочки)
    """
    combined_filename = 'отчет_за_3_дня.xlsx'
    
    with pd.ExcelWriter(combined_filename, engine='openpyxl') as writer:
        # Счетчик созданных листов
        sheets_created = 0
        
        # Создаем листы для каждой даты (только если есть данные)
        for date_str in dates:
            # Подготавливаем данные
            filtered_df, unique_hours = prepare_data(df, date_str)
            
            if filtered_df is None:
                print(f"  ⓘ Нет данных за {date_str} - лист не создается")
                continue
            
            # Создаем таблицы
            main_df = create_main_table(filtered_df, unique_hours)
            summary_df = create_summary_table(filtered_df, unique_hours)
            
            # Создаем лист с названием даты
            sheet_name = date_str.replace('.', '_')
            if len(sheet_name) > 31:
                sheet_name = sheet_name[:31]
            
            # Записываем данные
            main_df.to_excel(writer, sheet_name=sheet_name, index=False, startrow=2)
            
            # Получаем объект листа
            ws = writer.sheets[sheet_name]
            
            # Применяем стили
            style_excel_sheet(ws, main_df, summary_df, date_str)
            
            print(f"  ✓ Добавлен лист: {sheet_name} (за {date_str})")
            sheets_created += 1
        
        # Создаем лист с просрочками (только если есть просрочки)
        print("\nПроверяю просроченные заявки...")
        overdue_main_df, overdue_summary_df = create_overdue_table(df)
        
        if overdue_main_df is not None and overdue_summary_df is not None:
            # Записываем данные просрочек
            overdue_main_df.to_excel(writer, sheet_name='Просрочки', index=False, startrow=2)
            
            # Получаем объект листа
            ws = writer.sheets['Просрочки']
            
            # Применяем стили
            style_excel_sheet(ws, overdue_main_df, overdue_summary_df, "ПРОСРОЧКИ", is_overdue=True)
            
            print(f"  ✓ Добавлен лист: Просрочки")
            sheets_created += 1
            print(f"    - Просроченных заявок: {len(overdue_main_df[overdue_main_df['Районы'].astype(str).str.isdigit()])}")
            print(f"    - Районов с просрочками: {len(overdue_summary_df) - 1}")
        else:
            print("  ⓘ Нет просроченных заявок для отображения")
        
        # Проверяем, созданы ли какие-либо листы
        if sheets_created == 0:
            print("\n⚠ ВНИМАНИЕ: Не создано ни одного листа в объединенном отчете!")
            print("  Возможно, на выбранные даты нет данных и нет просроченных заявок.")
            print("  Объединенный отчет будет содержать пустой файл.")
    
    print(f"\n✓ Объединенный отчет создан: {combined_filename}")
    print(f"  - Создано листов: {sheets_created}")

def print_welcome_message():
    """Выводит приветственное сообщение и инструкции"""
    print("="*70)
    print("ОТЧЕТ ПО ВЫГРУЗКЕ ИЗ СИСТЕМЫ МЖИ")
    print("="*70)
    print("ВАЖНО: Этот скрипт работает ТОЛЬКО с выгрузкой из системы МЖИ")
    print("="*70)
    print("ИНСТРУКЦИЯ:")
    print("1. Убедитесь, что файл выгрузки называется 'МЖИ выгрузка.xlsx'")
    print("2. Поместите файл в ту же папку, где находится этот скрипт")
    print("3. Не переименовывайте столбцы в исходном файле")
    print("4. Не меняйте формат дат в столбце 'Дата отображения на мониторе'")
    print("="*70)
    print("\nОБЯЗАТЕЛЬНЫЕ СТОЛБЦЫ В ФАЙЛЕ:")
    print("  - 'Дата отображения на мониторе' (формат: 15.12.2023 14:30:00)")
    print("  - 'Район'")
    print("  - 'Адрес' (полный адрес объекта)")
    print("  - 'Номер заявки' (уникальный номер)")
    print("="*70)
    print("\nВАЖНО:")
    print("- Листы создаются ТОЛЬКО если есть данные на указанную дату")
    print("- Если на дату нет мониторов, лист создаваться не будет")
    print("- Это НЕ ошибка, а нормальная ситуация")
    print("="*70)
    
    # Проверяем, есть ли файл с правильным именем
    if os.path.exists('МЖИ выгрузка.xlsx'):
        print("\n✓ Файл 'МЖИ выгрузка.xlsx' обнаружен в папке")
    else:
        print("\n✗ Файл 'МЖИ выгрузка.xlsx' НЕ найден в папке")
        print("  Текущая папка:", os.getcwd())
        print("\n  Содержимое папки:")
        excel_files = [f for f in os.listdir('.') if f.endswith('.xlsx')]
        if excel_files:
            print("  Найдены файлы Excel:")
            for file in excel_files:
                print(f"    - {file}")
        else:
            print("  Файлы Excel не найдены")
    print("="*70)

def wait_for_enter(message="Нажмите Enter для продолжения..."):
    """Ожидает нажатия Enter перед продолжением"""
    input(f"\n{message}")

def main():
    """
    Основная функция для запуска скрипта
    """
    # Выводим приветственное сообщение
    print_welcome_message()
    
    # Даем пользователю время прочитать инструкции
    wait_for_enter("Нажмите Enter для начала проверки файла...")
    
    # Путь к файлу
    excel_file_path = 'МЖИ выгрузка.xlsx'
    
    # Проверяем файл перед загрузкой
    print(f"\nПроверяю файл '{excel_file_path}'...")
    if not validate_input_file(excel_file_path):
        print("\n" + "="*70)
        print("ФАЙЛ НЕ ПРОШЕЛ ПРОВЕРКУ!")
        print("="*70)
        print("Скрипт не может продолжить работу.")
        print("Исправьте ошибки и запустите скрипт снова.")
        print("="*70)
        
        # Ждем нажатия Enter перед выходом
        wait_for_enter("Нажмите Enter для выхода...")
        sys.exit(1)
    
    # Загружаем данные
    try:
        print("\nЗагружаю данные...")
        df = pd.read_excel(excel_file_path)
        
        # Преобразуем дату для дальнейшего использования (для текстового файла)
        df['Дата отображения на мониторе'] = pd.to_datetime(
            df['Дата отображения на мониторе'], 
            format='%d.%m.%Y %H:%M:%S', 
            errors='coerce'
        )
        df['Дата'] = df['Дата отображения на мониторе'].dt.date
        
        print(f"✓ Данные успешно загружены")
        print(f"✓ Всего записей: {len(df):,}")
        
        # Показываем информацию о столбцах
        print(f"✓ Столбцов в данных: {len(df.columns)}")
        
        # Показываем первые 5 столбцов для проверки
        print("\nПервые 5 столбцов в данных:")
        for i, col in enumerate(df.columns[:5]):
            print(f"  {i+1}. {col}")
        if len(df.columns) > 5:
            print(f"  ... и еще {len(df.columns)-5} столбцов")
        
        # Проверяем наличие опциональных столбцов
        optional_columns = {
            'Просрок Монитора': 'лист с просрочками',
            'Ответственный ОИВ 1 уровня': 'определение типа УК (ГБУ/ЧУК)'
        }
        
        print("\nПроверка опциональных столбцов:")
        for col, description in optional_columns.items():
            if col in df.columns:
                print(f"  ✓ '{col}' - будет создан {description}")
            else:
                print(f"  ⓘ '{col}' не найден - {description} не будет доступен")
        
        # Показываем диапазон дат в данных
        try:
            min_date = df['Дата'].min()
            max_date = df['Дата'].max()
            if pd.notna(min_date) and pd.notna(max_date):
                print(f"\n✓ Диапазон дат в данных:")
                print(f"  С: {min_date.strftime('%d.%m.%Y')}")
                print(f"  По: {max_date.strftime('%d.%m.%Y')}")
        except:
            print("\n⚠ Не удалось определить диапазон дат в данных")
                
    except Exception as e:
        print(f"\n✗ КРИТИЧЕСКАЯ ОШИБКА при загрузке файла: {e}")
        print("\n" + "="*70)
        print("Попробуйте следующие действия:")
        print("1. Закройте файл в Excel")
        print("2. Пересохраните файл как .xlsx")
        print("3. Проверьте, что файл не поврежден")
        print("="*70)
        
        # Ждем нажатия Enter перед выходом
        wait_for_enter("Нажмите Enter для выхода...")
        sys.exit(1)
    
    # Определяем даты
    today = datetime.now()
    dates = [
        today.strftime('%d.%m.%Y'),
        (today + timedelta(days=1)).strftime('%d.%m.%Y'),
        (today + timedelta(days=2)).strftime('%d.%m.%Y')
    ]
    
    print("\n" + "="*70)
    print("ФОРМИРОВАНИЕ ОБЪЕДИНЕННОГО ОТЧЕТА ЗА 3 ДНЯ:")
    print("="*70)
    print(f"1. {dates[0]} (сегодня)")
    print(f"2. {dates[1]} (завтра)")
    print(f"3. {dates[2]} (послезавтра)")
    
    # Проверяем наличие столбца для просрочек
    if 'Просрок Монитора' in df.columns:
        print("4. Просрочки (все заявки со статусом 'Да' в столбце 'Просрок Монитора')")
    else:
        print("4. Просрочки - НЕДОСТУПНО (отсутствует столбец 'Просрок Монитора')")
    
    print("="*70)
    print("ВАЖНО:")
    print("- В левой таблице каждого листа добавлен столбец 'Тип УК'")
    print("- В левых таблицах НЕТ строки 'Общий итог'")
    print("- В правых таблицах СТРОКА 'Общий итог' СОХРАНЕНА")
    print("- Листы создаются ТОЛЬКО если есть данные на дату")
    print("="*70)
    
    # Подтверждение перед созданием отчета
    wait_for_enter("Нажмите Enter для начала создания отчета...")
    
    # Создаем объединенный отчет
    print("\n" + "="*70)
    print("СОЗДАНИЕ ОБЪЕДИНЕННОГО ОТЧЕТА:")
    print("="*70)
    
    create_combined_report(df, dates)
    
    # ---------- НОВЫЙ БЛОК: создание текстового файла ----------
    print("\n" + "="*70)
    print("СОЗДАНИЕ ТЕКСТОВОГО ФАЙЛА С ПЕРЕЧНЕМ РАЙОНОВ:")
    print("="*70)
    
    districts_by_date = {}
    
    # Для каждой даты получаем районы (используем уже преобразованные столбцы)
    for date_str in dates:
        try:
            target_date_dt = datetime.strptime(date_str, '%d.%m.%Y').date()
        except ValueError:
            continue
        
        filtered = df[df['Дата'] == target_date_dt]
        if not filtered.empty:
            districts = filtered['Район'].dropna().unique().tolist()
            districts_by_date[date_str] = districts
        # Если данных нет, ключ не добавляем – функция обработает это
    
    # Просрочки
    if 'Просрок Монитора' in df.columns:
        overdue_df = df[df['Просрок Монитора'] == 'Да']
        overdue_districts = overdue_df['Район'].dropna().unique().tolist() if not overdue_df.empty else []
        districts_by_date['Просрочки'] = overdue_districts
    
    # Создаём текстовый файл
    if districts_by_date:
        txt_file = create_summary_txt_file(districts_by_date, dates)
        print(f"✓ Текстовый файл создан: {txt_file}")
    else:
        print("ⓘ Нет данных для создания текстового файла")
    # -------------------------------------------------------------
    
    print("\n" + "="*70)
    print("ВСЕ ОТЧЕТЫ УСПЕШНО СОЗДАНЫ!")
    print("="*70)
    
    # Проверяем, что созданы файлы
    created_files = []
    if os.path.exists('отчет_за_3_дня.xlsx'):
        created_files.append('отчет_за_3_дня.xlsx')
    
    if os.path.exists('Срез_Монитор_МЖИ.txt'):
        created_files.append('Срез_Монитор_МЖИ.txt')
    
    if created_files:
        print("Созданы следующие файлы:")
        for file in created_files:
            size = os.path.getsize(file) / 1024  # Размер в КБ
            print(f"  ✓ {file} ({size:.1f} КБ)")
    else:
        print("⚠ Не создано ни одного файла!")
        print("  Возможно, на указанные даты нет данных.")
    
    # Показываем папку, где созданы файлы
    current_dir = os.getcwd()
    print(f"\nПапка с результатами: {current_dir}")
    
    # Ждем нажатия Enter перед выходом
    wait_for_enter("\nНажмите Enter для завершения...")

if __name__ == "__main__":
    # Добавляем обработку прерывания (Ctrl+C)
    try:
        main()
    except KeyboardInterrupt:
        print("\n\n✗ Программа прервана пользователем")
        wait_for_enter("Нажмите Enter для выхода...")
        sys.exit(0)
    except Exception as e:
        print(f"\n✗ Непредвиденная ошибка: {e}")
        print("\n" + "="*70)
        print("Пожалуйста, свяжитесь с разработчиком и сообщите об ошибке.")
        print("Сохраните текст из этого окна для отладки.")
        print("="*70)
        
        # Выводим детали ошибки
        print("\nДетали ошибки:")
        print("-"*50)
        print(f"Тип ошибки: {type(e).__name__}")
        print(f"Сообщение: {str(e)}")
        print("\nТрассировка:")
        traceback.print_exc()
        print("-"*50)
        
        wait_for_enter("Нажмите Enter для выхода...")
        sys.exit(1)
