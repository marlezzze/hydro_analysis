"""
Корреляционный анализ: связь уровней воды на гидропостах с притоком
Правильная тепловая карта парных корреляций (как в примере)
"""

import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import seaborn as sns
import tkinter as tk
from tkinter import filedialog
import sys
import warnings
warnings.filterwarnings('ignore')

# Настройка для корректного отображения
plt.rcParams['font.family'] = ['DejaVu Sans', 'Arial', 'sans-serif']
plt.rcParams['axes.unicode_minus'] = False

def select_file():
    """Открывает диалог выбора файла"""
    try:
        root = tk.Tk()
        root.withdraw()
        root.attributes('-topmost', True)
        
        file_path = filedialog.askopenfilename(
            title="Выберите Excel файл с данными гидропостов",
            filetypes=[("Excel files", "*.xls *.xlsx")]
        )
        
        root.destroy()
        
        if not file_path:
            print("Файл не выбран. Программа завершена.")
            sys.exit()
        
        return file_path
    except Exception as e:
        print(f"Ошибка при выборе файла: {e}")
        sys.exit()

def load_data(file_path):
    """Загрузка данных из Excel"""
    print(f"\nЗагрузка файла: {file_path}")
    
    try:
        xls = pd.ExcelFile(file_path)
        print(f"Найдено листов: {xls.sheet_names}")
    except Exception as e:
        print(f"Ошибка при открытии файла: {e}")
        return None, None
    
    all_posts = {}
    inflow_df = None
    
    # Загружаем гидропосты
    for sheet_name in xls.sheet_names:
        if sheet_name == 'Приток':
            continue
            
        print(f"\nОбработка: {sheet_name}")
        
        try:
            df = pd.read_excel(xls, sheet_name=sheet_name, header=None)
            
            # Ищем строку с годами
            years_row_idx = None
            for i in range(min(20, len(df))):
                row = df.iloc[i]
                for val in row.values:
                    if isinstance(val, (int, float)) and 1990 <= val <= 2026:
                        years_row_idx = i
                        break
                if years_row_idx is not None:
                    break
            
            if years_row_idx is None:
                print(f"  Не найдена строка с годами")
                continue
            
            years_row = df.iloc[years_row_idx]
            
            # Собираем годы 2016-2025
            year_columns = {}
            for col_idx, val in enumerate(years_row):
                if isinstance(val, (int, float)) and 2016 <= val <= 2025:
                    year_columns[col_idx] = int(val)
            
            if not year_columns:
                print(f"  Нет данных за 2016-2025")
                continue
            
            print(f"  Найдены годы: {sorted(year_columns.values())}")
            
            # Собираем данные по годам
            post_data = {}
            for col_idx, year in year_columns.items():
                values = []
                for row_idx in range(years_row_idx + 1, len(df)):
                    try:
                        val = df.iloc[row_idx, col_idx]
                        if pd.notna(val) and val != 0:
                            values.append(float(val))
                        else:
                            values.append(np.nan)
                    except:
                        values.append(np.nan)
                
                non_nan = sum(1 for v in values if not pd.isna(v))
                if non_nan > 10:
                    post_data[year] = values
                    print(f"    {year}: {non_nan} значений")
            
            if post_data:
                all_posts[sheet_name] = post_data
                print(f"  Загружено {len(post_data)} лет")
                
        except Exception as e:
            print(f"  Ошибка при обработке: {e}")
            continue
    
    # Загружаем приток
    if 'Приток' in xls.sheet_names:
        print(f"\nЗагрузка притока...")
        try:
            df_inflow = pd.read_excel(xls, sheet_name='Приток', header=None)
            
            years_row_idx = None
            for i in range(min(20, len(df_inflow))):
                row = df_inflow.iloc[i]
                for val in row.values:
                    if isinstance(val, (int, float)) and 2016 <= val <= 2025:
                        years_row_idx = i
                        break
                if years_row_idx is not None:
                    break
            
            if years_row_idx is not None:
                years_row = df_inflow.iloc[years_row_idx]
                
                year_columns = {}
                for col_idx, val in enumerate(years_row):
                    if isinstance(val, (int, float)) and 2016 <= val <= 2025:
                        year_columns[col_idx] = int(val)
                
                inflow_dict = {}
                for col_idx, year in year_columns.items():
                    values = []
                    for row_idx in range(years_row_idx + 1, len(df_inflow)):
                        try:
                            val = df_inflow.iloc[row_idx, col_idx]
                            if pd.notna(val):
                                values.append(float(val))
                            else:
                                values.append(np.nan)
                        except:
                            values.append(np.nan)
                    
                    non_nan = sum(1 for v in values if not pd.isna(v))
                    if non_nan > 10:
                        inflow_dict[year] = values
                        print(f"    Приток {year}: {non_nan} значений")
                
                if inflow_dict:
                    inflow_df = inflow_dict
                    print(f"  Загружено {len(inflow_dict)} лет притока")
                    
        except Exception as e:
            print(f"  Ошибка при загрузке притока: {e}")
    
    return all_posts, inflow_df

def calculate_correlations_by_year(posts_data, inflow_data):
    """
    Расчет корреляций для каждого года отдельно
    Возвращает словарь с корреляциями для каждого года
    """
    print("\nРасчет корреляций по годам...")
    
    # Находим общие годы
    all_years = sorted(set(inflow_data.keys()) & set().union(*[set(posts_data[p].keys()) for p in posts_data]))
    
    if not all_years:
        print("Нет общих годов для анализа!")
        return None, None
    
    print(f"Анализируемые годы: {all_years}")
    
    # Для хранения объединенных данных по всем годам
    all_inflow = []
    all_posts_data = {post: [] for post in posts_data.keys()}
    
    for year in all_years:
        print(f"\n  {year} год:")
        inflow_values = inflow_data[year]
        
        # Очищаем приток от NaN
        inflow_clean = [v for v in inflow_values if not pd.isna(v)]
        
        if len(inflow_clean) < 10:
            print(f"    Недостаточно данных притока: {len(inflow_clean)} точек")
            continue
        
        # Для каждого поста
        for post_name, post_values in posts_data.items():
            if year in post_values:
                post_clean = [v for v in post_values[year] if not pd.isna(v)]
                
                if len(post_clean) < 10:
                    continue
                
                # Берем минимальную длину
                min_len = min(len(inflow_clean), len(post_clean))
                
                # Добавляем данные в общий массив
                all_inflow.extend(inflow_clean[:min_len])
                all_posts_data[post_name].extend(post_clean[:min_len])
                
                print(f"    {post_name}: добавлено {min_len} точек")
    
    return all_inflow, all_posts_data

def calculate_pairwise_correlations(inflow_data, posts_data):
    """
    Расчет парных корреляций между всеми постами и притоком
    """
    print("\nРасчет парных корреляций...")
    
    # Создаем DataFrame для всех данных
    df_dict = {'Приток': inflow_data}
    
    for post_name, values in posts_data.items():
        if len(values) > 0:
            df_dict[post_name] = values
    
    df = pd.DataFrame(df_dict)
    
    # Удаляем строки с NaN
    df = df.dropna()
    
    print(f"Всего точек для анализа: {len(df)}")
    
    # Вычисляем корреляционную матрицу
    corr_matrix = df.corr()
    
    return corr_matrix

def plot_correlation_heatmap(corr_matrix, output_file='correlation_heatmap.png'):
    """
    Строит тепловую карту корреляций (как в примере)
    """
    plt.figure(figsize=(12, 10))
    
    # Создаем маску для верхней треугольной матрицы
    mask = np.triu(np.ones_like(corr_matrix, dtype=bool))
    
    # Рисуем тепловую карту
    sns.heatmap(
        corr_matrix,
        mask=mask,
        annot=True,
        fmt='.3f',
        cmap='RdBu_r',
        center=0,
        vmin=-1,
        vmax=1,
        square=True,
        linewidths=1,
        cbar_kws={'shrink': 0.8, 'label': 'Коэффициент корреляции'},
        annot_kws={'size': 10}
    )
    
    plt.title('Матрица парных корреляций\n(2016-2025, март-май, нормализованные данные)', 
              fontsize=14, pad=20, fontweight='bold')
    plt.xlabel('', fontsize=12)
    plt.ylabel('', fontsize=12)
    
    plt.tight_layout()
    plt.savefig(output_file, dpi=300, bbox_inches='tight')
    print(f"\nТепловая карта сохранена: {output_file}")
    plt.show()

def plot_inflow_correlations(corr_matrix, output_file='inflow_correlations.png'):
    """
    Строит график корреляций с притоком
    """
    if 'Приток' not in corr_matrix.columns:
        print("Нет данных о притоке для построения графика")
        return
    
    inflow_corr = corr_matrix['Приток'].drop('Приток').sort_values(ascending=False)
    
    plt.figure(figsize=(10, 6))
    
    colors = ['#2E86AB' if corr > 0.7 else '#A23B72' if corr > 0.5 else '#F18F01' for corr in inflow_corr.values]
    
    bars = plt.bar(range(len(inflow_corr)), inflow_corr.values, color=colors, alpha=0.8, edgecolor='black')
    plt.xticks(range(len(inflow_corr)), inflow_corr.index, rotation=45, ha='right')
    plt.ylabel('Коэффициент корреляции с притоком', fontsize=12)
    plt.xlabel('Гидропосты', fontsize=12)
    plt.title('Корреляция уровней воды с притоком\n(2016-2025 гг.)', fontsize=14, fontweight='bold')
    plt.axhline(y=0, color='black', linestyle='-', alpha=0.3)
    plt.axhline(y=0.5, color='gray', linestyle='--', alpha=0.5, label='Средняя корреляция (0.5)')
    plt.axhline(y=0.7, color='green', linestyle='--', alpha=0.5, label='Сильная корреляция (0.7)')
    plt.ylim(0, 1)
    plt.grid(True, alpha=0.3, axis='y')
    plt.legend()
    plt.tight_layout()
    plt.savefig(output_file, dpi=300, bbox_inches='tight')
    print(f"График корреляций с притоком сохранен: {output_file}")
    plt.show()
    
    return inflow_corr

def main():
    """Основная функция"""
    print("="*70)
    print("КОРРЕЛЯЦИОННЫЙ АНАЛИЗ: УРОВНИ ВОДЫ И ПРИТОК")
    print("(Парные корреляции, 2016-2025)")
    print("="*70)
    
    # Выбор файла
    file_path = select_file()
    
    # Загрузка данных
    print("\n" + "="*70)
    print("ЗАГРУЗКА ДАННЫХ")
    print("="*70)
    all_posts, inflow_data = load_data(file_path)
    
    if not all_posts:
        print("\nОШИБКА: Не удалось загрузить данные гидропостов!")
        input("\nНажмите Enter для выхода...")
        return
    
    if inflow_data is None:
        print("\nОШИБКА: Не удалось загрузить данные притока!")
        input("\nНажмите Enter для выхода...")
        return
    
    print(f"\nЗагружено {len(all_posts)} гидропостов:")
    for name in all_posts.keys():
        years_count = len(all_posts[name])
        print(f"  - {name}: {years_count} лет")
    
    # Расчет корреляций по годам (объединение данных)
    print("\n" + "="*70)
    print("ОБЪЕДИНЕНИЕ ДАННЫХ ПО ВСЕМ ГОДАМ")
    print("="*70)
    all_inflow, all_posts_data = calculate_correlations_by_year(all_posts, inflow_data)
    
    if not all_inflow or not all_posts_data:
        print("\nОШИБКА: Не удалось объединить данные!")
        input("\nНажмите Enter для выхода...")
        return
    
    # Расчет парных корреляций
    print("\n" + "="*70)
    print("РАСЧЕТ ПАРНЫХ КОРРЕЛЯЦИЙ")
    print("="*70)
    corr_matrix = calculate_pairwise_correlations(all_inflow, all_posts_data)
    
    # Вывод результатов
    print("\n" + "="*70)
    print("КОРРЕЛЯЦИОННАЯ МАТРИЦА")
    print("="*70)
    print(corr_matrix.round(3))
    
    print("\n" + "="*70)
    print("КОРРЕЛЯЦИИ С ПРИТОКОМ (по убыванию):")
    print("="*70)
    inflow_corr = corr_matrix['Приток'].drop('Приток').sort_values(ascending=False)
    for post, corr in inflow_corr.items():
        strength = ""
        if abs(corr) > 0.7:
            strength = " (сильная)"
        elif abs(corr) > 0.5:
            strength = " (средняя)"
        elif abs(corr) > 0.3:
            strength = " (слабая)"
        print(f"  {post}: {corr:.3f}{strength}")
    
    # Визуализация
    print("\n" + "="*70)
    print("ВИЗУАЛИЗАЦИЯ")
    print("="*70)
    
    # Тепловая карта (как в примере)
    plot_correlation_heatmap(corr_matrix)
    
    # График корреляций с притоком
    plot_inflow_correlations(corr_matrix)
    
    # Сохранение результатов
    corr_matrix.to_csv('correlation_matrix.csv')
    inflow_corr.to_csv('inflow_correlations.csv')
    
    print("\n" + "="*70)
    print("АНАЛИЗ ЗАВЕРШЕН УСПЕШНО!")
    print("\nСохраненные файлы:")
    print("  - correlation_matrix.csv - полная матрица корреляций")
    print("  - inflow_correlations.csv - корреляции с притоком")
    print("  - correlation_heatmap.png - тепловая карта (как в примере)")
    print("  - inflow_correlations.png - график корреляций с притоком")
    print("="*70)

if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\n\nПрограмма прервана пользователем.")
    except Exception as e:
        print(f"\nОШИБКА: {e}")
        import traceback
        traceback.print_exc()
    finally:
        input("\nНажмите Enter для выхода...")