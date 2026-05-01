import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
import numpy as np
import seaborn as sns
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
import matplotlib
matplotlib.use('TkAgg')  # ВАЖНО: Устанавливаем бэкенд до импорта pyplot
from sklearn.preprocessing import MinMaxScaler, PolynomialFeatures
from sklearn.linear_model import LinearRegression
from sklearn.metrics import mean_squared_error, r2_score, mean_absolute_error
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
import warnings
import os
import threading
from datetime import datetime

warnings.filterwarnings('ignore')
sns.set_style("whitegrid")

class HydroAnalysisApp:
    def __init__(self, root):
        self.root = root
        self.root.title("🌊 Гидрологический анализ данных")
        self.root.geometry("1400x900")
        
        self.file_path = None
        self.save_dir = None
        self.data_by_year = {}
        self.original_data_by_sheet = {}
        self.research_matrix = None
        self.normalized_df = None
        self.corr_matrix = None
        self.model = None
        self.poly_model = None
        self.forecast_data = {}
        self.all_years = []
        self.current_fig = None  # Для отслеживания текущей фигуры
        
        self.create_widgets()
    
    def create_widgets(self):
        # Заголовок
        title_frame = ttk.Frame(self.root)
        title_frame.pack(fill=tk.X, padx=20, pady=10)
        
        title = ttk.Label(title_frame, text="🌊 Гидрологический анализ данных", 
                         font=('Arial', 18, 'bold'))
        title.pack()
        
        # Панель управления
        control_frame = ttk.LabelFrame(self.root, text="Управление", padding=10)
        control_frame.pack(fill=tk.X, padx=20, pady=10)
        
        # Кнопка выбора файла
        file_frame = ttk.Frame(control_frame)
        file_frame.pack(fill=tk.X, pady=5)
        
        self.file_label = ttk.Label(file_frame, text="Файл не выбран", width=60)
        self.file_label.pack(side=tk.LEFT, padx=5)
        
        btn_load = ttk.Button(file_frame, text="📁 Выбрать файл", command=self.load_file)
        btn_load.pack(side=tk.LEFT, padx=5)
        
        # Кнопка выбора папки для сохранения
        save_frame = ttk.Frame(control_frame)
        save_frame.pack(fill=tk.X, pady=5)
        
        self.save_label = ttk.Label(save_frame, text="Папка сохранения: не выбрана", width=60)
        self.save_label.pack(side=tk.LEFT, padx=5)
        
        btn_save_dir = ttk.Button(save_frame, text="📂 Выбрать папку", command=self.select_save_dir)
        btn_save_dir.pack(side=tk.LEFT, padx=5)
        
        # Выбор диапазона лет
        years_frame = ttk.Frame(control_frame)
        years_frame.pack(fill=tk.X, pady=5)
        
        ttk.Label(years_frame, text="Диапазон лет:").pack(side=tk.LEFT, padx=5)
        
        ttk.Label(years_frame, text="С:").pack(side=tk.LEFT, padx=5)
        self.start_year = ttk.Combobox(years_frame, values=list(range(1990, 2027)), width=6)
        self.start_year.set(2016)
        self.start_year.pack(side=tk.LEFT, padx=5)
        
        ttk.Label(years_frame, text="По:").pack(side=tk.LEFT, padx=5)
        self.end_year = ttk.Combobox(years_frame, values=list(range(1990, 2027)), width=6)
        self.end_year.set(2025)
        self.end_year.pack(side=tk.LEFT, padx=5)
        
        # Выбор типа анализа
        analysis_frame = ttk.Frame(control_frame)
        analysis_frame.pack(fill=tk.X, pady=5)
        
        ttk.Label(analysis_frame, text="Тип анализа:").pack(side=tk.LEFT, padx=5)
        
        self.analysis_type = tk.StringVar(value="all")
        analyses = [
            ("Все анализы", "all"),
            ("Корреляционный анализ", "correlation"),
            ("PCA анализ", "pca"),
            ("Регрессионный анализ", "regression")
        ]
        
        for text, value in analyses:
            rb = ttk.Radiobutton(analysis_frame, text=text, variable=self.analysis_type, 
                                value=value)
            rb.pack(side=tk.LEFT, padx=10)
        
        # Кнопки управления
        btn_run_frame = ttk.Frame(control_frame)
        btn_run_frame.pack(pady=10)
        
        self.btn_run = ttk.Button(btn_run_frame, text="🚀 Запустить анализ", 
                                 command=self.run_analysis)
        self.btn_run.pack(side=tk.LEFT, padx=5)
        
        btn_clear = ttk.Button(btn_run_frame, text="🗑️ Очистить результаты", 
                              command=self.clear_results)
        btn_clear.pack(side=tk.LEFT, padx=5)
        
        self.status_label = ttk.Label(control_frame, text="Готов к работе", font=('Arial', 10))
        self.status_label.pack(pady=5)
        
        # Панель для графиков и текста
        content_frame = ttk.PanedWindow(self.root, orient=tk.HORIZONTAL)
        content_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=10)
        
        # Текстовая панель результатов
        text_frame = ttk.LabelFrame(content_frame, text="📝 Результаты", padding=10)
        self.results_text = tk.Text(text_frame, height=25, width=60, font=('Consolas', 9))
        scrollbar = ttk.Scrollbar(text_frame, command=self.results_text.yview)
        self.results_text.config(yscrollcommand=scrollbar.set)
        
        self.results_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        content_frame.add(text_frame, weight=1)
        
        # Панель для графиков
        self.plot_frame = ttk.LabelFrame(content_frame, text="📊 Графики", padding=10)
        content_frame.add(self.plot_frame, weight=2)
        
        self.log("✅ Приложение готово к работе!")
        self.log("📁 Выберите Excel файл для анализа")
        self.log("📂 Выберите папку для сохранения результатов")
    
    def log(self, message):
        self.results_text.insert(tk.END, message + "\n")
        self.results_text.see(tk.END)
        self.root.update_idletasks()
    
    def clear_results(self):
        """Очистка всех результатов"""
        self.results_text.delete(1.0, tk.END)
        
        # Очистка графической панели
        for widget in self.plot_frame.winfo_children():
            widget.destroy()
        
        # Закрытие текущей фигуры matplotlib
        if self.current_fig is not None:
            plt.close(self.current_fig)
            self.current_fig = None
        
        # Сброс данных
        self.data_by_year = {}
        self.original_data_by_sheet = {}
        self.research_matrix = None
        self.normalized_df = None
        self.corr_matrix = None
        self.model = None
        self.poly_model = None
        self.forecast_data = {}
        self.all_years = []
        
        self.log("🗑️ Результаты очищены")
        self.log("✅ Приложение готово к новому анализу")
        self.status_label.config(text="Результаты очищены")
    
    def select_save_dir(self):
        """Выбор папки для сохранения результатов"""
        directory = filedialog.askdirectory(title="Выберите папку для сохранения результатов")
        if directory:
            self.save_dir = directory
            self.save_label.config(text=f"Папка сохранения: {directory}")
            self.log(f"📂 Папка для сохранения: {directory}")
    
    def load_file(self):
        file_path = filedialog.askopenfilename(
            title="Выберите Excel файл",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        
        if file_path:
            self.file_path = file_path
            self.file_label.config(text=os.path.basename(file_path))
            self.log(f"\n✅ Файл загружен: {os.path.basename(file_path)}")
            
            # Если папка сохранения не выбрана, предложить выбрать
            if not self.save_dir:
                messagebox.showinfo("Информация", "Выберите папку для сохранения результатов")
                self.select_save_dir()
    
    def run_analysis(self):
        if not self.file_path:
            messagebox.showerror("Ошибка", "Сначала выберите файл!")
            return
        
        if not self.save_dir:
            messagebox.showerror("Ошибка", "Выберите папку для сохранения результатов!")
            return
        
        # Очистка старых результатов перед новым анализом
        self.clear_results()
        
        self.status_label.config(text="Выполняется анализ...")
        self.log("\n" + "="*60)
        self.log("🔄 НАЧАЛО АНАЛИЗА")
        self.log("="*60)
        
        # Запускаем анализ в отдельном потоке
        thread = threading.Thread(target=self.analysis_thread)
        thread.daemon = True
        thread.start()
    
    def analysis_thread(self):
        try:
            # Получаем диапазон лет
            start_yr = int(self.start_year.get())
            end_yr = int(self.end_year.get())
            
            if start_yr > end_yr:
                raise ValueError("Начальный год не может быть больше конечного!")
            
            self.log(f"\n📅 Диапазон анализа: {start_yr} - {end_yr}")
            
            # ЗАГРУЗКА ДАННЫХ
            self.log("\n📂 ЗАГРУЗКА ДАННЫХ")
            xl = pd.ExcelFile(self.file_path)
            sheets = xl.sheet_names
            
            self.log(f"📑 Найдено листов: {len(sheets)}")
            self.log(f"   {', '.join(str(s) for s in sheets)}")
            
            # Исключаем листы с пометкой "(изм)"
            main_sheets = [s for s in sheets if '(изм)' not in str(s).lower()]
            self.log(f"\n📊 Основные листы для анализа: {len(main_sheets)}")
            self.log(f"   {', '.join(str(s) for s in main_sheets)}")
            
            # Определяем все доступные годы из всех листов
            all_years_set = set()
            temp_dfs = {}
            
            for sheet in main_sheets:
                try:
                    df = pd.read_excel(self.file_path, sheet_name=sheet, header=1)
                    temp_dfs[sheet] = df
                    
                    # Извлекаем годы из заголовков столбцов
                    for col in df.columns[1:]:  # Пропускаем первый столбец (даты)
                        try:
                            year = int(float(col))
                            all_years_set.add(year)
                        except:
                            continue
                except Exception as e:
                    self.log(f"⚠️ Ошибка при чтении листа {sheet}: {e}")
            
            # Фильтруем годы по выбранному диапазону
            self.all_years = sorted([y for y in all_years_set if start_yr <= y <= end_yr])
            self.log(f"\n📅 Обнаружены годы в диапазоне: {self.all_years}")
            self.log(f"📊 Всего лет для анализа: {len(self.all_years)}")
            
            if len(self.all_years) < 2:
                raise ValueError("Недостаточно данных для анализа! Нужно минимум 2 года.")
            
            # Инициализируем структуру данных
            self.data_by_year = {year: {} for year in self.all_years}
            self.original_data_by_sheet = {}
            
            # Обрабатываем каждый лист
            for sheet in main_sheets:
                try:
                    df = temp_dfs[sheet]
                    date_col = df.columns[0]
                    
                    # Фильтр месяцев: март (03), апрель (04), май (05)
                    mask = df[date_col].astype(str).str.contains(r'\.(03|04|05)$', na=False, regex=True)
                    df_filtered = df[mask].copy()
                    
                    if df_filtered.empty:
                        self.log(f"⚠️ Лист '{sheet}': нет данных за март-май")
                        continue
                    
                    # Заменяем пустые значения на NaN
                    for year in self.all_years:
                        if year in df_filtered.columns:
                            df_filtered[year] = pd.to_numeric(df_filtered[year], errors='coerce')
                    
                    # Сохраняем даты и исходные данные
                    dates = df_filtered[date_col].values
                    self.original_data_by_sheet[sheet] = {
                        'dates': dates,
                        'df': df_filtered[self.all_years].copy()
                    }
                    
                    # Для каждого года считаем среднее значение за март-май
                    for year in self.all_years:
                        if year in df_filtered.columns:
                            values = df_filtered[year].dropna()
                            if len(values) > 0:
                                avg_value = values.mean()
                                self.data_by_year[year][sheet] = avg_value
                    
                    self.log(f"✓ Лист '{sheet}': загружено {len(df_filtered)} записей")
                
                except Exception as e:
                    self.log(f"✗ Ошибка при обработке листа {sheet}: {e}")
                    continue
            
            # ПРОВЕРКА ДАННЫХ
            total_values = sum(len(v) for v in self.data_by_year.values())
            self.log(f"\n📊 ВСЕГО ЗАГРУЖЕНО ЗНАЧЕНИЙ: {total_values}")
            
            if total_values == 0:
                raise ValueError("Не удалось загрузить данные! Проверьте файл.")
            
            # СОЗДАНИЕ МАТРИЦЫ ИССЛЕДОВАНИЙ
            self.research_matrix = pd.DataFrame(self.data_by_year).T
            self.research_matrix = self.research_matrix.dropna(axis=1, how='all')
            
            self.log(f"\n📐 Размер матрицы: {self.research_matrix.shape[0]} постов × {self.research_matrix.shape[1]} лет")
            self.log(f"📍 Гидропосты: {', '.join(str(s) for s in self.research_matrix.index)}")
            
            # НОРМАЛИЗАЦИЯ ДАННЫХ
            scaler = MinMaxScaler(feature_range=(-1, 1))
            normalized_data = scaler.fit_transform(self.research_matrix.fillna(0))
            self.normalized_df = pd.DataFrame(
                normalized_data,
                index=self.research_matrix.index,
                columns=self.research_matrix.columns
            )
            
            analysis_type = self.analysis_type.get()
            
            if analysis_type == "all" or analysis_type == "correlation":
                self.run_correlation_analysis()
            
            if analysis_type == "all" or analysis_type == "pca":
                self.run_pca_analysis()
            
            if analysis_type == "all" or analysis_type == "regression":
                self.run_regression_analysis()
            
            # Создание отчета Word
            self.create_word_report()
            
            # Сохранение прогнозов в Excel
            self.save_forecast_to_excel()
            
            self.log("\n" + "="*60)
            self.log("✅ АНАЛИЗ ЗАВЕРШЕН!")
            self.log(f"📁 Результаты сохранены в папке: {self.save_dir}")
            self.log("="*60)
            
            messagebox.showinfo("Готово!", f"Анализ завершен!\nРезультаты в папке: {self.save_dir}")
            
        except Exception as e:
            self.log(f"\n❌ ОШИБКА: {str(e)}")
            messagebox.showerror("Ошибка", str(e))
        
        finally:
            self.status_label.config(text="Готов к работе")
    
    def run_correlation_analysis(self):
        self.log("\n" + "="*60)
        self.log("📊 КОРРЕЛЯЦИОННЫЙ АНАЛИЗ")
        self.log("="*60)
        
        # КОРРЕЛЯЦИОННЫЙ АНАЛИЗ
        self.corr_matrix = self.normalized_df.corr(method='pearson')
        
        # Сохранение файлов
        self.normalized_df.to_csv(f'{self.save_dir}/Нормализованная матрица данных.csv', 
                                  encoding='utf-8', sep=';', decimal=',')
        self.research_matrix.to_csv(f'{self.save_dir}/Исходная матрица данных.csv', 
                                   encoding='utf-8', sep=';', decimal=',')
        self.corr_matrix.to_csv(f'{self.save_dir}/Матрица корреляций Пирсона.csv', 
                               encoding='utf-8', sep=';', decimal=',')
        
        # Тепловая карта
        if self.current_fig is not None:
            plt.close(self.current_fig)
        
        self.current_fig, ax = plt.subplots(figsize=(14, 12))
        sns.heatmap(self.corr_matrix, annot=True, cmap='coolwarm', center=0, square=False, 
                    linewidths=1, fmt='.3f', cbar_kws={'label': 'Коэффициент корреляции'},
                    annot_kws={'size': 8}, ax=ax)
        ax.set_title('Матрица парных корреляций\n(март-май, нормализованные данные)', 
                    fontsize=14, pad=20)
        plt.xticks(rotation=45, ha='right')
        plt.yticks(rotation=0)
        plt.tight_layout()
        plt.savefig(f'{self.save_dir}/Тепловая карта корреляций.png', dpi=300, bbox_inches='tight')
        
        self.show_plot(self.current_fig, "Тепловая карта корреляций")
        
        self.log("✓ Корреляционная матрица рассчитана")
        self.log(f"✓ Сохранено: Тепловая карта корреляций.png")
    
    def run_pca_analysis(self):
        self.log("\n" + "="*60)
        self.log("📈 PCA АНАЛИЗ")
        self.log("="*60)
        
        if 'Приток' not in self.normalized_df.columns:
            self.log("⚠ Нет колонки 'Приток' для PCA анализа")
            return
        
        independent_vars = [col for col in self.normalized_df.columns if col != 'Приток']
        X = self.normalized_df[independent_vars].values
        y = self.normalized_df['Приток'].values
        
        # Центрирование данных
        X_centered = X - X.mean(axis=0)
        
        # Ковариационная матрица
        cov_matrix = np.cov(X_centered, rowvar=False)
        
        # Собственные значения и векторы
        eigenvalues, eigenvectors = np.linalg.eigh(cov_matrix)
        
        # Сортировка
        idx = np.argsort(eigenvalues)[::-1]
        eigenvalues = eigenvalues[idx]
        eigenvectors = eigenvectors[:, idx]
        
        # Объясненная дисперсия
        explained_variance = eigenvalues / np.sum(eigenvalues)
        cumulative_variance = np.cumsum(explained_variance)
        
        self.log(f"\n📊 СОБСТВЕННЫЕ ЗНАЧЕНИЯ:")
        for i in range(len(eigenvalues)):
            self.log(f"  PC{i+1}: {eigenvalues[i]:.4f} ({explained_variance[i]*100:.1f}%)")
        
        # Веса PC1
        pc1_loadings = eigenvectors[:, 0]
        self.log(f"\n📈 ВЕСА PC1:")
        for i, var in enumerate(independent_vars):
            self.log(f"  {var}: {pc1_loadings[i]:.4f}")
        
        # Корреляция с Притоком
        self.log(f"\n📉 КОРРЕЛЯЦИЯ С ПРИТОКОМ:")
        for var in independent_vars:
            corr = np.corrcoef(self.normalized_df[var], self.normalized_df['Приток'])[0, 1]
            self.log(f"  {var}: {corr:.4f}")
        
        # Визуализация PCA - создаем отдельные графики
        X_pca = np.dot(X_centered, eigenvectors[:, :2])
        
        # График 1: Объясненная дисперсия
        if self.current_fig is not None:
            plt.close(self.current_fig)
        
        fig1, ax1 = plt.subplots(figsize=(10, 6))
        ax1.bar(range(1, len(eigenvalues)+1), explained_variance*100, alpha=0.7)
        ax1.plot(range(1, len(eigenvalues)+1), cumulative_variance*100, 'ro-', linewidth=2)
        ax1.set_xlabel('Главная компонента')
        ax1.set_ylabel('Объясненная дисперсия (%)')
        ax1.set_title('Объясненная дисперсия')
        ax1.grid(True, alpha=0.3)
        plt.tight_layout()
        plt.savefig(f'{self.save_dir}/PCA_объясненная_дисперсия.png', dpi=300, bbox_inches='tight')
        
        self.show_plot(fig1, "PCA: Объясненная дисперсия")
        self.current_fig = fig1
        plt.close(fig1)
        
        # График 2: Проекция на PC1 и PC2
        fig2, ax2 = plt.subplots(figsize=(10, 8))
        scatter = ax2.scatter(X_pca[:, 0], X_pca[:, 1], c=y, cmap='coolwarm', alpha=0.7, s=100)
        ax2.set_xlabel(f'PC1 ({explained_variance[0]*100:.1f}%)')
        ax2.set_ylabel(f'PC2 ({explained_variance[1]*100:.1f}%)')
        ax2.set_title('Проекция на PC1 и PC2')
        plt.colorbar(scatter, ax=ax2, label='Приток')
        ax2.grid(True, alpha=0.3)
        plt.tight_layout()
        plt.savefig(f'{self.save_dir}/PCA_проекция.png', dpi=300, bbox_inches='tight')
        
        self.show_plot(fig2, "PCA: Проекция на PC1 и PC2")
        self.current_fig = fig2
        plt.close(fig2)
        
        # График 3: Веса PC1
        fig3, ax3 = plt.subplots(figsize=(12, 6))
        colors = ['red' if w > 0 else 'blue' for w in pc1_loadings]
        ax3.bar(range(len(independent_vars)), np.abs(pc1_loadings), color=colors, alpha=0.7)
        ax3.set_xticks(range(len(independent_vars)))
        ax3.set_xticklabels(independent_vars, rotation=45, ha='right')
        ax3.set_ylabel('Абсолютное значение веса PC1')
        ax3.set_title('Влияние гидропостов на PC1')
        plt.tight_layout()
        plt.savefig(f'{self.save_dir}/PCA_веса_PC1.png', dpi=300, bbox_inches='tight')
        
        self.show_plot(fig3, "PCA: Веса PC1")
        self.current_fig = fig3
        
        self.log("\n✓ PCA анализ завершен")
    
    def run_regression_analysis(self):
        self.log("\n" + "="*60)
        self.log("📉 РЕГРЕССИОННЫЙ АНАЛИЗ: ПРОГНОЗ")
        self.log("="*60)
        
        if 'Приток' not in self.normalized_df.columns:
            self.log("⚠ Нет колонки 'Приток' для регрессионного анализа")
            return
        
        target_var = 'Приток'
        independent_vars_reg = [col for col in self.normalized_df.columns if col != target_var]
        
        # Используем все доступные годы кроме последнего для обучения
        all_years = sorted(self.normalized_df.columns.tolist())
        if len(all_years) < 2:
            self.log("⚠ Недостаточно данных для регрессионного анализа")
            return
        
        train_years = all_years[:-1]
        test_years = [all_years[-1]]
        
        # Проверяем, что все переменные есть в данных
        for var in independent_vars_reg:
            if var not in self.normalized_df.columns:
                self.log(f"⚠ Переменная '{var}' не найдена в данных")
                return
        
        try:
            train_data = self.normalized_df.loc[train_years]
            test_data = self.normalized_df.loc[test_years]
            
            X_train = train_data[independent_vars_reg].values
            y_train = train_data[target_var].values
            X_test = test_data[independent_vars_reg].values
            y_test = test_data[target_var].values
            
            # Проверяем наличие данных
            if len(X_train) == 0 or len(y_train) == 0:
                self.log("⚠ Нет данных для обучения модели")
                return
            
            # ЛИНЕЙНАЯ РЕГРЕССИЯ
            self.log("\n🔹 ЛИНЕЙНАЯ РЕГРЕССИЯ")
            self.model = LinearRegression()
            self.model.fit(X_train, y_train)
            
            y_pred_linear = self.model.predict(X_test)
            
            y_train_pred = self.model.predict(X_train)
            train_r2 = r2_score(y_train, y_train_pred)
            train_mse = mean_squared_error(y_train, y_train_pred)
            train_mae = mean_absolute_error(y_train, y_train_pred)
            
            self.log(f"   R² (обучение): {train_r2:.4f}")
            self.log(f"   MSE (обучение): {train_mse:.6f}")
            self.log(f"   MAE (обучение): {train_mae:.6f}")
            
            if len(y_test) > 0 and len(y_pred_linear) > 0:
                test_r2 = r2_score(y_test, y_pred_linear)
                self.log(f"\n   ПРОГНОЗ НА {int(float(test_years[0]))}:")
                self.log(f"   Фактическое: {y_test[0]:.4f}")
                self.log(f"   Прогноз (линейный): {y_pred_linear[0]:.4f}")
                self.log(f"   Ошибка: {abs(y_test[0] - y_pred_linear[0]):.4f}")
                self.log(f"   R² (тест): {test_r2:.4f}")
            
            # Сохраняем прогноз линейной регрессии
            self.forecast_data['Линейная регрессия'] = {
                'year': int(float(test_years[0])) if test_years else 2025,
                'actual': float(y_test[0]) if len(y_test) > 0 else None,
                'predicted': float(y_pred_linear[0]) if len(y_pred_linear) > 0 else None,
                'error': abs(float(y_test[0]) - float(y_pred_linear[0])) if len(y_test) > 0 and len(y_pred_linear) > 0 else None,
                'r2_test': float(test_r2) if len(y_test) > 0 and len(y_pred_linear) > 0 else None
            }
            
            # ПОЛИНОМИАЛЬНАЯ РЕГРЕССИЯ (степень 2)
            self.log("\n🔹 ПОЛИНОМИАЛЬНАЯ РЕГРЕССИЯ (степень 2)")
            
            # Создаем полиномиальные признаки
            poly = PolynomialFeatures(degree=2)
            X_train_poly = poly.fit_transform(X_train)
            X_test_poly = poly.transform(X_test)
            
            self.poly_model = LinearRegression()
            self.poly_model.fit(X_train_poly, y_train)
            
            y_pred_poly = self.poly_model.predict(X_test_poly)
            
            y_train_pred_poly = self.poly_model.predict(X_train_poly)
            poly_train_r2 = r2_score(y_train, y_train_pred_poly)
            poly_train_mse = mean_squared_error(y_train, y_train_pred_poly)
            poly_train_mae = mean_absolute_error(y_train, y_train_pred_poly)
            
            self.log(f"   R² (обучение): {poly_train_r2:.4f}")
            self.log(f"   MSE (обучение): {poly_train_mse:.6f}")
            self.log(f"   MAE (обучение): {poly_train_mae:.6f}")
            
            if len(y_test) > 0 and len(y_pred_poly) > 0:
                poly_test_r2 = r2_score(y_test, y_pred_poly)
                self.log(f"\n   ПРОГНОЗ НА {int(float(test_years[0]))}:")
                self.log(f"   Фактическое: {y_test[0]:.4f}")
                self.log(f"   Прогноз (полиномиальный): {y_pred_poly[0]:.4f}")
                self.log(f"   Ошибка: {abs(y_test[0] - y_pred_poly[0]):.4f}")
                self.log(f"   R² (тест): {poly_test_r2:.4f}")
            
            # Сохраняем прогноз полиномиальной регрессии
            self.forecast_data['Полиномиальная регрессия'] = {
                'year': int(float(test_years[0])) if test_years else 2025,
                'actual': float(y_test[0]) if len(y_test) > 0 else None,
                'predicted': float(y_pred_poly[0]) if len(y_pred_poly) > 0 else None,
                'error': abs(float(y_test[0]) - float(y_pred_poly[0])) if len(y_test) > 0 and len(y_pred_poly) > 0 else None,
                'r2_test': float(poly_test_r2) if len(y_test) > 0 and len(y_pred_poly) > 0 else None
            }
            
            # Визуализация
            if self.current_fig is not None:
                plt.close(self.current_fig)
            
            fig, axes = plt.subplots(1, 2, figsize=(16, 6))
            
            years_plot = [int(float(y)) for y in train_years] + [int(float(y)) for y in test_years]
            y_actual_all = np.concatenate([y_train, y_test])
            y_pred_all_linear = np.concatenate([y_train_pred, y_pred_linear])
            y_pred_all_poly = np.concatenate([y_train_pred_poly, y_pred_poly])
            
            axes[0].plot(years_plot, y_actual_all, 'o-', label='Фактические', color='blue', 
                        linewidth=2, markersize=8)
            axes[0].plot(years_plot, y_pred_all_linear, 's--', label='Линейный прогноз', 
                        color='green', linewidth=2, markersize=8)
            axes[0].plot(years_plot, y_pred_all_poly, '^-', label='Полиномиальный прогноз', 
                        color='red', linewidth=2, markersize=8)
            axes[0].axvline(x=len(train_years)-0.5, color='gray', linestyle='--', linewidth=2)
            axes[0].set_xlabel('Год')
            axes[0].set_ylabel('Приток (нормализованный)')
            axes[0].set_title('Фактические vs Прогноз')
            axes[0].legend()
            axes[0].grid(True, alpha=0.3)
            axes[0].set_xticks(years_plot)
            
            # Коэффициенты линейной модели
            coef_values = self.model.coef_
            colors_bar = ['red' if c > 0 else 'blue' for c in coef_values]
            axes[1].barh(range(len(independent_vars_reg)), coef_values, color=colors_bar, alpha=0.7)
            axes[1].set_yticks(range(len(independent_vars_reg)))
            axes[1].set_yticklabels(independent_vars_reg, fontsize=9)
            axes[1].set_xlabel('Коэффициент')
            axes[1].set_title('Влияние на Приток (линейная модель)')
            axes[1].axvline(x=0, color='black', linewidth=2)
            axes[1].grid(True, alpha=0.3, axis='x')
            
            plt.tight_layout()
            plt.savefig(f'{self.save_dir}/Визуализация регрессионной модели.png', 
                       dpi=300, bbox_inches='tight')
            
            self.show_plot(fig, "Регрессионная модель")
            self.current_fig = fig
            
            # Сохранение прогноза
            forecast_results = pd.DataFrame({
                'Год': [int(float(y)) for y in test_years],
                'Фактический_Приток': y_test,
                'Прогноз_Линейный': y_pred_linear,
                'Прогноз_Полиномиальный': y_pred_poly,
                'Ошибка_Линейный': np.abs(y_test - y_pred_linear),
                'Ошибка_Полиномиальный': np.abs(y_test - y_pred_poly)
            })
            forecast_results.to_csv(f'{self.save_dir}/Прогноз значений.csv', 
                                   encoding='utf-8', sep=';', decimal=',', index=False)
            
            # Сохранение коэффициентов
            coef_df = pd.DataFrame({
                'Гидропост': independent_vars_reg,
                'Коэффициент_Линейный': self.model.coef_,
                'Коэффициент_Полиномиальный': self.poly_model.coef_[:len(independent_vars_reg)]
            })
            coef_df.to_csv(f'{self.save_dir}/Коэффициенты регрессии.csv', 
                          encoding='utf-8', sep=';', decimal=',', index=False)
            
            self.log("\n✓ Регрессионный анализ завершен")
            self.log(f"✓ Сохранен прогноз")
            
        except Exception as e:
            self.log(f"\n❌ Ошибка в регрессионном анализе: {str(e)}")
            raise
    
    def create_word_report(self):
        """Создание отчета в формате Word"""
        self.log("\n📄 Создание отчета Word...")
        
        doc = Document()
        
        # Заголовок
        title = doc.add_heading('Отчет по гидрологическому анализу', 0)
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # Дата и информация
        doc.add_paragraph(f'Дата анализа: {datetime.now().strftime("%d.%m.%Y %H:%M")}')
        doc.add_paragraph(f'Файл: {os.path.basename(self.file_path)}')
        doc.add_paragraph(f'Диапазон лет: {self.start_year.get()} - {self.end_year.get()}')
        doc.add_paragraph('')
        
        # Общая информация
        doc.add_heading('1. Общая информация', level=1)
        doc.add_paragraph(f'Количество гидропостов: {len(self.research_matrix.index)}')
        doc.add_paragraph(f'Количество лет: {len(self.research_matrix.columns)}')
        doc.add_paragraph(f'Гидропосты: {", ".join(str(s) for s in self.research_matrix.index)}')
        doc.add_paragraph('')
        
        # Корреляционный анализ
        if self.corr_matrix is not None:
            doc.add_heading('2. Корреляционный анализ', level=1)
            doc.add_paragraph('Проведен корреляционный анализ Пирсона между гидропостами.')
            doc.add_paragraph('')
            
            # Таблица корреляций
            doc.add_heading('2.1 Матрица корреляций', level=2)
            table = doc.add_table(rows=len(self.corr_matrix.index)+1, cols=len(self.corr_matrix.columns)+1)
            table.style = 'Light Grid Accent 1'
            
            # Заголовки
            hdr_cells = table.rows[0].cells
            hdr_cells[0].text = 'Пост \\ Год'
            for i, col in enumerate(self.corr_matrix.columns):
                hdr_cells[i+1].text = str(col)
            
            # Данные
            for i, idx in enumerate(self.corr_matrix.index):
                row_cells = table.rows[i+1].cells
                row_cells[0].text = str(idx)
                for j, col in enumerate(self.corr_matrix.columns):
                    row_cells[j+1].text = f'{self.corr_matrix.loc[idx, col]:.3f}'
            
            doc.add_paragraph('')
        
        # PCA анализ
        doc.add_heading('3. PCA анализ', level=1)
        if 'Приток' in self.normalized_df.columns:
            doc.add_paragraph('Проведен анализ главных компонент для определения влияния гидропостов на приток.')
            doc.add_paragraph('')
        else:
            doc.add_paragraph('PCA анализ не проведен (отсутствует колонка "Приток")')
            doc.add_paragraph('')
        
        # Регрессионный анализ
        doc.add_heading('4. Регрессионный анализ и прогноз', level=1)
        doc.add_paragraph('Проведен прогноз с использованием:')
        doc.add_paragraph('• Линейной регрессии', style='List Bullet')
        doc.add_paragraph('• Полиномиальной регрессии (степень 2)', style='List Bullet')
        doc.add_paragraph('')
        
        if self.forecast_data:
            doc.add_heading('4.1 Результаты прогноза', level=2)
            
            for model_name, data in self.forecast_data.items():
                doc.add_paragraph(f'{model_name}:', style='Heading 3')
                if data['actual'] is not None:
                    doc.add_paragraph(f'  Фактическое значение: {data["actual"]:.4f}')
                doc.add_paragraph(f'  Прогноз: {data["predicted"]:.4f}' if data['predicted'] else '  Прогноз: N/A')
                if data['error'] is not None:
                    doc.add_paragraph(f'  Ошибка: {data["error"]:.4f}')
                if data['r2_test'] is not None:
                    doc.add_paragraph(f'  R² теста: {data["r2_test"]:.4f}')
                doc.add_paragraph('')
        
        # Выводы
        doc.add_heading('5. Выводы', level=1)
        doc.add_paragraph('На основе проведенного анализа можно сделать следующие выводы:')
        doc.add_paragraph('1. Проведен комплексный анализ гидрологических данных', style='List Number')
        doc.add_paragraph('2. Выявлены корреляционные связи между гидропостами', style='List Number')
        doc.add_paragraph('3. Построены прогнозные модели', style='List Number')
        doc.add_paragraph('')
        
        # Сохранение документа
        doc_path = f'{self.save_dir}/Отчет_по_анализу.docx'
        doc.save(doc_path)
        self.log(f"✓ Отчет сохранен: {doc_path}")
    
    def save_forecast_to_excel(self):
        """Сохранение прогнозов в Excel файл"""
        if not self.forecast_data:
            return
        
        self.log("\n📊 Сохранение прогнозов в Excel...")
        
        # Создаем Excel writer
        excel_path = f'{self.save_dir}/Прогнозы.xlsx'
        
        with pd.ExcelWriter(excel_path, engine='openpyxl') as writer:
            # Основная таблица с прогнозами
            forecast_df = pd.DataFrame([
                {
                    'Модель': model_name,
                    'Год': data['year'],
                    'Фактическое значение': data['actual'],
                    'Прогноз': data['predicted'],
                    'Ошибка': data['error'],
                    'R² теста': data['r2_test']
                }
                for model_name, data in self.forecast_data.items()
            ])
            
            forecast_df.to_excel(writer, sheet_name='Прогнозы', index=False)
            
            # Детальная информация
            if self.research_matrix is not None:
                details_df = pd.DataFrame({
                    'Гидропост': list(self.research_matrix.index),
                    'Среднее значение': [self.research_matrix.loc[post].mean() for post in self.research_matrix.index],
                    'Минимум': [self.research_matrix.loc[post].min() for post in self.research_matrix.index],
                    'Максимум': [self.research_matrix.loc[post].max() for post in self.research_matrix.index],
                    'Стандартное отклонение': [self.research_matrix.loc[post].std() for post in self.research_matrix.index]
                })
                details_df.to_excel(writer, sheet_name='Статистика', index=False)
            
            # Коэффициенты регрессии
            if self.model is not None and 'Приток' in self.normalized_df.columns:
                independent_vars = [col for col in self.normalized_df.columns if col != 'Приток']
                coef_df = pd.DataFrame({
                    'Гидропост': independent_vars,
                    'Линейная регрессия': self.model.coef_,
                    'Полиномиальная регрессия': self.poly_model.coef_[:len(independent_vars)] if self.poly_model is not None else None
                })
                coef_df.to_excel(writer, sheet_name='Коэффициенты', index=False)
        
        self.log(f"✓ Прогнозы сохранены: {excel_path}")
    
    def show_plot(self, fig, title):
        try:
            # Очищаем предыдущий график
            for widget in self.plot_frame.winfo_children():
                widget.destroy()
            
            # Создаем новый canvas
            canvas = FigureCanvasTkAgg(fig, master=self.plot_frame)
            canvas.draw()
            canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True)
            
            # Добавляем заголовок
            title_label = ttk.Label(self.plot_frame, text=title, font=('Arial', 12, 'bold'))
            title_label.pack(pady=5)
        except Exception as e:
            self.log(f"⚠️ Ошибка при отображении графика: {e}")

def main():
    root = tk.Tk()
    app = HydroAnalysisApp(root)
    try:
        root.mainloop()
    except KeyboardInterrupt:
        pass
    finally:
        # Закрываем все фигуры matplotlib
        plt.close('all')
        root.destroy()

if __name__ == "__main__":
    main()