import pyodbc
import pandas as pd
import os

# ============================================================================
# НАСТРОЙКИ ПОДКЛЮЧЕНИЯ (как в вашем скриншоте)
# ============================================================================
SERVER = 'DESKTOP-9RV3IL5\\SQLEXPRESS01'
DATABASE = 'HydroAnalysis'
CONNECTION_STRING = f'DRIVER={{ODBC Driver 17 for SQL Server}};SERVER={SERVER};DATABASE={DATABASE};Trusted_Connection=yes;'

# ============================================================================
# СОЗДАНИЕ ПАПКИ ДЛЯ CSV ФАЙЛОВ
# ============================================================================
output_folder = "hydro_data_csv"
os.makedirs(output_folder, exist_ok=True)
print(f"📁 Папка для экспорта: {os.path.abspath(output_folder)}\n")

# ============================================================================
# ПОДКЛЮЧЕНИЕ К БАЗЕ ДАННЫХ
# ============================================================================
try:
    print("🔌 Подключение к SQL Server...")
    conn = pyodbc.connect(CONNECTION_STRING)
    print("✅ Подключение успешно!\n")
except Exception as e:
    print(f"❌ Ошибка подключения: {e}")
    exit()

# ============================================================================
# ФУНКЦИЯ ДЛЯ ЭКСПОРТА ТАБЛИЦЫ В CSV
# ============================================================================
def export_table_to_csv(query, filename, date_column=None, numeric_columns=None):
    """
    Экспортирует результат запроса в CSV с правильными настройками для русского Excel
    """
    try:
        print(f"📊 Экспорт: {filename}...")
        
        # Чтение данных из БД
        df = pd.read_sql(query, conn)
        
        # Конвертация даты, если указана
        if date_column and date_column in df.columns:
            df[date_column] = pd.to_datetime(df[date_column], errors='coerce')
        
        # Конвертация числовых колонок
        if numeric_columns:
            for col in numeric_columns:
                if col in df.columns:
                    # Заменяем запятые на точки и конвертируем в float
                    df[col] = pd.to_numeric(
                        df[col].astype(str).str.replace(',', '.', regex=False), 
                        errors='coerce'
                    )
        
        # Сохранение в CSV с разделителем ";" и десятичной запятой
        file_path = os.path.join(output_folder, filename)
        df.to_csv(
            file_path, 
            sep=';',              # Точка с запятой для русского Excel
            decimal=',',          # Запятая как десятичный разделитель
            index=False, 
            encoding='utf-8-sig'  # Кодировка с BOM для корректного отображения кириллицы
        )
        
        print(f"   ✅ {filename} сохранен ({len(df)} строк, {len(df.columns)} столбцов)")
        return df
        
    except Exception as e:
        print(f"   ❌ Ошибка экспорта {filename}: {e}")
        return None

# ============================================================================
# ЭКСПОРТ ТАБЛИЦ
# ============================================================================
print("="*70)
print("📤 НАЧАЛО ЭКСПОРТА ДАННЫХ")
print("="*70 + "\n")

# 1. hydro_stations
df_stations = export_table_to_csv(
    query="SELECT * FROM dbo.hydro_stations ORDER BY StationID",
    filename="hydro_stations.csv",
    numeric_columns=['StationCode', 'ZeroMark']
)

# 2. reservoir_inflow
df_inflow = export_table_to_csv(
    query="SELECT * FROM dbo.reservoir_inflow ORDER BY ReadingDate",
    filename="reservoir_inflow.csv",
    date_column='ReadingDate',
    numeric_columns=['Value']
)

# 3. water_levels
df_levels = export_table_to_csv(
    query="SELECT * FROM dbo.water_levels ORDER BY StationID, ReadingDate",
    filename="water_levels.csv",
    date_column='ReadingDate',
    numeric_columns=['Value']
)

# ============================================================================
# СОЗДАНИЕ ОБЪЕДИНЕННОГО ДАТАСЕТА
# ============================================================================
print("\n📊 Создание объединенного датасета...")

merged_query = """
SELECT 
    wl.StationID,
    hs.StationCode,
    hs.StationName,
    hs.RiverName,
    wl.ReadingDate,
    wl.Value as WaterLevel,
    ri.Value as ReservoirInflow,
    hs.Unit,
    hs.ZeroMark
FROM dbo.water_levels wl
LEFT JOIN dbo.hydro_stations hs ON wl.StationID = hs.StationID
LEFT JOIN dbo.reservoir_inflow ri ON wl.ReadingDate = ri.ReadingDate
ORDER BY wl.StationID, wl.ReadingDate
"""

df_merged = export_table_to_csv(
    query=merged_query,
    filename="hydro_data_merged.csv",
    date_column='ReadingDate',
    numeric_columns=['StationCode', 'WaterLevel', 'ReservoirInflow', 'ZeroMark']
)

# ============================================================================
# СТАТИСТИКА ПО ДАННЫМ
# ============================================================================
print("\n" + "="*70)
print("📈 СТАТИСТИКА ЭКСПОРТИРОВАННЫХ ДАННЫХ")
print("="*70)

if df_stations is not None:
    print(f"\n📍 Гидрологические станции:")
    print(f"   Всего станций: {len(df_stations)}")
    if 'StationName' in df_stations.columns and 'RiverName' in df_stations.columns:
        for idx, row in df_stations.iterrows():
            print(f"   • {row.get('StationName', 'N/A')} (р. {row.get('RiverName', 'N/A')})")

if df_levels is not None:
    print(f"\n💧 Уровни воды:")
    print(f"   Всего измерений: {len(df_levels)}")
    if 'ReadingDate' in df_levels.columns:
        print(f"   Период: {df_levels['ReadingDate'].min()} — {df_levels['ReadingDate'].max()}")
    if 'Value' in df_levels.columns:
        print(f"   Диапазон значений: {df_levels['Value'].min():.2f} — {df_levels['Value'].max():.2f} см")
        print(f"   Средний уровень: {df_levels['Value'].mean():.2f} см")

if df_inflow is not None:
    print(f"\n🌊 Приток водохранилища:")
    print(f"   Всего записей: {len(df_inflow)}")
    if 'ReadingDate' in df_inflow.columns:
        print(f"   Период: {df_inflow['ReadingDate'].min()} — {df_inflow['ReadingDate'].max()}")
    if 'Value' in df_inflow.columns:
        print(f"   Диапазон значений: {df_inflow['Value'].min():.2f} — {df_inflow['Value'].max():.2f}")
        print(f"   Средний приток: {df_inflow['Value'].mean():.2f}")

if df_merged is not None:
    print(f"\n🔗 Объединенный датасет:")
    print(f"   Всего записей: {len(df_merged)}")
    print(f"   Столбцов: {len(df_merged.columns)}")
    print(f"   Пропущенных значений: {df_merged.isna().sum().sum()}")

# ============================================================================
# ЗАКРЫТИЕ СОЕДИНЕНИЯ И ЗАВЕРШЕНИЕ
# ============================================================================
conn.close()

print("\n" + "="*70)
print("✅ ЭКСПОРТ ЗАВЕРШЕН УСПЕШНО!")
print("="*70)
print(f"\n📂 Файлы сохранены в папку: {os.path.abspath(output_folder)}")
print("\n📋 Созданные файлы:")
for file in os.listdir(output_folder):
    file_path = os.path.join(output_folder, file)
    file_size = os.path.getsize(file_path)
    print(f"   • {file} ({file_size / 1024:.1f} КБ)")

print("\n💡 Для работы в Google Colab:")
print("   1. Заархивируйте папку hydro_data_csv в ZIP")
print("   2. Загрузите в Colab через files.upload()")
print("   3. Используйте pd.read_csv('файл.csv', sep=';', decimal=',')")
print("="*70 + "\n")