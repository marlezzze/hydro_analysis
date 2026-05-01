import pandas as pd
import pyodbc
from datetime import datetime
import os
import re

# Настройки подключения
SERVER = 'DESKTOP-9RV3IL5\\SQLEXPRESS01'
DATABASE = 'HydroAnalysis'
CONNECTION_STRING = f'DRIVER={{ODBC Driver 17 for SQL Server}};SERVER={SERVER};DATABASE={DATABASE};Trusted_Connection=yes;'

excel_file = r'D:\VS code\hydro_analysis\данные.xlsx'

if not os.path.exists(excel_file):
    print(f"✗ Файл не найден: {excel_file}")
    exit()

print(f"✓ Найден файл: {excel_file}")

# Маппинг кодов станций
station_code_to_id = {
    19050: 1,
    19115: 2,
    19121: 3,
    19118: 4,
    19123: 5
}

YEARS_TO_PROCESS = list(range(2016, 2026))

def connect_to_database():
    try:
        conn = pyodbc.connect(CONNECTION_STRING)
        print("✓ Подключение к базе данных успешно")
        return conn
    except Exception as e:
        print(f"✗ Ошибка подключения: {e}")
        return None

def process_water_levels(conn):
    print("\n📊 Обработка уровней воды...")
    cursor = conn.cursor()
    total_inserted = 0
    
    xl_file = pd.ExcelFile(excel_file)
    
    for sheet_name in xl_file.sheet_names:
        if 'Приток' in sheet_name:
            continue
        
        # Извлекаем код станции
        try:
            match = re.search(r'\((\d+)\)', sheet_name)
            if match:
                station_code = int(match.group(1))
            else:
                print(f"  ⚠ Не удалось извлечь код из '{sheet_name}'")
                continue
        except Exception as e:
            print(f"  ⚠ Ошибка извлечения кода: {e}")
            continue
        
        station_id = station_code_to_id.get(station_code)
        if not station_id:
            print(f"  ⚠ Станция {station_code} не найдена в маппинге")
            continue
        
        # Читаем весь лист БЕЗ header - первая строка это годы!
        try:
            df = pd.read_excel(excel_file, sheet_name=sheet_name, header=None)
            
            # Первая строка (индекс 0) - это заголовки с годами
            years_row = df.iloc[0]
            # Первая ячейка пустая, остальные - годы
            years_headers = years_row[1:].tolist()
            
            # Данные начинаются со второй строки (индекс 1)
            data_df = df.iloc[1:].reset_index(drop=True)
            
            print(f"  📄 Лист '{sheet_name}': {len(data_df)} строк данных")
            print(f"  📅 Годы в файле: {years_headers[:3]}...{years_headers[-3:]}")
            
        except Exception as e:
            print(f"  ✗ Ошибка чтения листа '{sheet_name}': {e}")
            import traceback
            traceback.print_exc()
            continue
        
        # Создаем словарь: год -> индекс столбца (начиная с 1, т.к. 0-й столбец - даты)
        year_to_col_index = {}
        for idx, year_val in enumerate(years_headers, start=1):
            if pd.notna(year_val):
                try:
                    year = int(float(year_val))
                    year_to_col_index[year] = idx
                except:
                    pass
        
        # Фильтруем только нужные годы
        years_to_use = [y for y in YEARS_TO_PROCESS if y in year_to_col_index]
        print(f"  📅 Годы для обработки (2016-2025): {len(years_to_use)}")
        
        if not years_to_use:
            print(f"  ⚠ Нет данных за 2016-2025 годы")
            continue
        
        station_inserted = 0
        skipped_empty = 0
        
        # Проходим по каждой строке с данными
        for idx, row in data_df.iterrows():
            # Первый столбец - дата (например, "1.03")
            date_val = row.iloc[0]
            
            # Пропускаем пустые строки
            if pd.isna(date_val):
                continue
            
            date_str = str(date_val).strip()
            
            # Проверяем формат даты (должно быть число.число)
            if not re.match(r'^\d+\.\d+$', date_str):
                continue
            
            try:
                day, month = map(int, date_str.split('.'))
                if not (1 <= day <= 31 and 1 <= month <= 12):
                    continue
            except:
                continue
            
            # Проходим по каждому году
            for year in years_to_use:
                try:
                    col_idx = year_to_col_index[year]
                    
                    # Получаем значение из соответствующего столбца
                    if col_idx < len(row):
                        value = row.iloc[col_idx]
                    else:
                        continue
                    
                    # Пропускаем пустые значения
                    if pd.isna(value) or value == '':
                        skipped_empty += 1
                        continue
                    
                    # Преобразуем в float
                    value_float = float(value)
                    
                    # Создаем дату
                    reading_date = datetime(year, month, day)
                    
                    # Вставляем в базу
                    cursor.execute("""
                        INSERT INTO dbo.water_levels (StationID, ReadingDate, Value)
                        VALUES (?, ?, ?)
                    """, station_id, reading_date, value_float)
                    
                    station_inserted += 1
                    total_inserted += 1
                    
                except Exception as e:
                    # print(f"    ⚠ Ошибка вставки {date_str}.{year}: {e}")
                    continue
        
        print(f"  ✓ Станция {station_code} (ID={station_id}): {station_inserted} записей вставлено")
        if skipped_empty > 0 and station_inserted == 0:
            print(f"    ⚠ Все значения были пустыми! Пропущено: {skipped_empty}")
    
    conn.commit()
    print(f"✓ Всего уровней воды: {total_inserted}")
    return total_inserted

def process_reservoir_inflow(conn):
    print("\n💧 Обработка притока...")
    cursor = conn.cursor()
    total_inserted = 0
    
    xl_file = pd.ExcelFile(excel_file)
    
    if 'Приток' not in xl_file.sheet_names:
        print("  ⚠ Лист 'Приток' не найден")
        return 0
    
    try:
        # Читаем весь лист без header
        df = pd.read_excel(excel_file, sheet_name='Приток', header=None)
        
        # Первая строка - заголовки с годами
        years_row = df.iloc[0]
        years_headers = years_row[1:].tolist()
        
        # Данные со второй строки
        data_df = df.iloc[1:].reset_index(drop=True)
        
        print(f"  📄 Лист 'Приток': {len(data_df)} строк данных")
        
    except Exception as e:
        print(f"  ✗ Ошибка чтения: {e}")
        return 0
    
    # Создаем словарь год -> индекс столбца
    year_to_col_index = {}
    for idx, year_val in enumerate(years_headers, start=1):
        if pd.notna(year_val):
            try:
                year = int(float(year_val))
                year_to_col_index[year] = idx
            except:
                pass
    
    years_to_use = [y for y in YEARS_TO_PROCESS if y in year_to_col_index]
    print(f"  📅 Годы для обработки: {len(years_to_use)}")
    
    if not years_to_use:
        print(f"  ⚠ Нет данных за 2016-2025 годы")
        return 0
    
    skipped_empty = 0
    
    for idx, row in data_df.iterrows():
        date_val = row.iloc[0]
        
        if pd.isna(date_val):
            continue
        
        date_str = str(date_val).strip()
        
        if not re.match(r'^\d+\.\d+$', date_str):
            continue
        
        try:
            day, month = map(int, date_str.split('.'))
            if not (1 <= day <= 31 and 1 <= month <= 12):
                continue
        except:
            continue
        
        for year in years_to_use:
            try:
                col_idx = year_to_col_index[year]
                
                if col_idx < len(row):
                    value = row.iloc[col_idx]
                else:
                    continue
                
                if pd.isna(value) or value == '':
                    skipped_empty += 1
                    continue
                
                value_float = float(value)
                reading_date = datetime(year, month, day)
                
                cursor.execute("""
                    INSERT INTO dbo.reservoir_inflow (ReadingDate, Value)
                    VALUES (?, ?)
                """, reading_date, value_float)
                
                total_inserted += 1
                
            except Exception as e:
                continue
    
    conn.commit()
    print(f"✓ Всего записей о притоке: {total_inserted}")
    if skipped_empty > 0 and total_inserted == 0:
        print(f"  ⚠ Все значения были пустыми! Пропущено: {skipped_empty}")
    return total_inserted

def main():
    print("="*60)
    print("ЗАПОЛНЕНИЕ БАЗЫ ДАННЫХ (2016-2025)")
    print("="*60)
    
    conn = connect_to_database()
    if not conn:
        return
    
    try:
        water_levels_count = process_water_levels(conn)
        inflow_count = process_reservoir_inflow(conn)
        
        print("\n" + "="*60)
        print("✓ ГОТОВО!")
        print(f"  • water_levels: {water_levels_count} записей")
        print(f"  • reservoir_inflow: {inflow_count} записей")
        print("="*60)
        
    except Exception as e:
        print(f"✗ Ошибка: {e}")
        import traceback
        traceback.print_exc()
    finally:
        conn.close()
        print("\n✓ Соединение закрыто")

if __name__ == "__main__":
    main()