import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import os
from datetime import datetime, time
import re
from openpyxl import load_workbook


class ExcelProcessorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Обработка данных отходов")
        self.root.geometry("700x600")

        # Переменные
        self.source_file_path = tk.StringVar()
        self.template_file_path = tk.StringVar()
        self.save_path = tk.StringVar(value=r"C:\Users\Kate\Desktop\Нормативы\Осень\Нижегородский")
        self.place_id = tk.StringVar(value="идентиф")
        self.use_remap = tk.BooleanVar(value=False)
        self.container_mapping = tk.StringVar(value="")

        self.create_widgets()

    def create_widgets(self):
        # Заголовок
        title_label = tk.Label(self.root, text="Обработка данных измерений отходов",
                               font=("Arial", 14, "bold"))
        title_label.pack(pady=10)

        # Поле для идентификатора места
        frame_place = tk.Frame(self.root)
        frame_place.pack(fill=tk.X, padx=20, pady=5)
        tk.Label(frame_place, text="Идентификатор места:").pack(side=tk.LEFT)

        # Поле ввода с возможностью вставки
        self.place_entry = tk.Entry(frame_place, textvariable=self.place_id, width=50)
        self.place_entry.pack(side=tk.LEFT, padx=10)

        # Разрешаем вставку в поле
        self.place_entry.bind("<Control-v>", self.paste_text)
        self.place_entry.bind("<Command-v>", self.paste_text)

        # Выбор исходного файла
        frame_source = tk.Frame(self.root)
        frame_source.pack(fill=tk.X, padx=20, pady=5)
        tk.Label(frame_source, text="Исходный файл:").pack(side=tk.LEFT)
        tk.Entry(frame_source, textvariable=self.source_file_path, width=40).pack(side=tk.LEFT, padx=10)
        tk.Button(frame_source, text="Обзор", command=self.browse_source_file).pack(side=tk.LEFT)

        # Выбор шаблонного файла
        frame_template = tk.Frame(self.root)
        frame_template.pack(fill=tk.X, padx=20, pady=5)
        tk.Label(frame_template, text="Шаблонный файл:").pack(side=tk.LEFT)
        tk.Entry(frame_template, textvariable=self.template_file_path, width=40).pack(side=tk.LEFT, padx=10)
        tk.Button(frame_template, text="Обзор", command=self.browse_template_file).pack(side=tk.LEFT)

        # Выбор пути сохранения
        frame_save = tk.Frame(self.root)
        frame_save.pack(fill=tk.X, padx=20, pady=5)
        tk.Label(frame_save, text="Путь сохранения:").pack(side=tk.LEFT)
        tk.Entry(frame_save, textvariable=self.save_path, width=40).pack(side=tk.LEFT, padx=10)
        tk.Button(frame_save, text="Обзор", command=self.browse_save_path).pack(side=tk.LEFT)

        # Чекбокс для переименования контейнеров
        frame_remap = tk.Frame(self.root)
        frame_remap.pack(fill=tk.X, padx=20, pady=5)
        tk.Checkbutton(frame_remap, text="Переименовать номера контейнеров",
                       variable=self.use_remap, command=self.toggle_remap).pack(side=tk.LEFT)

        # Поле для ввода соответствия контейнеров
        self.frame_mapping = tk.Frame(self.root)
        self.frame_mapping.pack(fill=tk.X, padx=20, pady=5)

        # Метка и поле ввода
        mapping_label_frame = tk.Frame(self.frame_mapping)
        mapping_label_frame.pack(fill=tk.X)
        tk.Label(mapping_label_frame, text="Соответствие контейнеров:").pack(side=tk.LEFT)

        mapping_entry_frame = tk.Frame(self.frame_mapping)
        mapping_entry_frame.pack(fill=tk.X, pady=2)
        tk.Entry(mapping_entry_frame, textvariable=self.container_mapping, width=60).pack(side=tk.LEFT, padx=5)

        # Подсказка
        help_frame = tk.Frame(self.frame_mapping)
        help_frame.pack(fill=tk.X)
        help_text = "Формат: исходный_номер=новый_номер (через запятую). Пример: 1=1,2=3,3=4,4=5"
        help_label = tk.Label(help_frame, text=help_text, fg="gray", font=("Arial", 8))
        help_label.pack(side=tk.LEFT)

        self.frame_mapping.pack_forget()  # Скрываем изначально

        # Кнопка обработки
        process_btn = tk.Button(self.root, text="Обработать данные",
                                command=self.process_data,
                                bg="lightblue", font=("Arial", 12), height=2)
        process_btn.pack(pady=20)

        # Прогресс бар
        self.progress = ttk.Progressbar(self.root, mode='indeterminate')
        self.progress.pack(fill=tk.X, padx=20, pady=5)

        # Статус
        self.status_label = tk.Label(self.root, text="Готов к работе", relief=tk.SUNKEN, anchor=tk.W)
        self.status_label.pack(fill=tk.X, side=tk.BOTTOM)

    def toggle_remap(self):
        """Показывает/скрывает поле для переименования контейнеров"""
        if self.use_remap.get():
            self.frame_mapping.pack(fill=tk.X, padx=20, pady=5)
        else:
            self.frame_mapping.pack_forget()

    def paste_text(self, event):
        """Обработчик вставки текста"""
        try:
            # Получаем текст из буфера обмена
            text = self.root.clipboard_get()
            if text:
                # Вставляем текст в текущую позицию курсора
                self.place_entry.insert(tk.INSERT, text)
            return "break"  # Предотвращаем стандартное поведение
        except:
            pass

    def browse_source_file(self):
        filename = filedialog.askopenfilename(
            title="Выберите исходный файл",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
        )
        if filename:
            self.source_file_path.set(filename)

    def browse_template_file(self):
        filename = filedialog.askopenfilename(
            title="Выберите шаблонный файл",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
        )
        if filename:
            self.template_file_path.set(filename)

    def browse_save_path(self):
        """Выбор папки для сохранения"""
        folder = filedialog.askdirectory(
            title="Выберите папку для сохранения файлов"
        )
        if folder:
            self.save_path.set(folder)

    def find_data_start_row(self, df):
        """Находит строку, с которой начинаются данные"""
        for i, row in df.iterrows():
            if pd.notna(row.iloc[0]) and isinstance(row.iloc[0], datetime):
                return i
        return 1

    def clean_column_names(self, columns):
        """Очищает названия столбцов от лишних символов"""
        cleaned = []
        for col in columns:
            if isinstance(col, str):
                col = re.sub(r'=.*', '', col)
                col = re.sub(r'\s+', ' ', col)
                col = col.strip()
            cleaned.append(col)
        return cleaned

    def format_date(self, date_obj):
        """Форматирует дату в формат DD.MM.YYYY"""
        if pd.isna(date_obj):
            return ''
        if isinstance(date_obj, datetime):
            return date_obj.strftime('%d.%m.%Y')
        return str(date_obj)

    def format_time(self, time_obj):
        """Форматирует время в формат HH:MM (без секунд)"""
        if pd.isna(time_obj):
            return ''

        # Если это объект datetime (с датой и временем)
        if isinstance(time_obj, datetime):
            return time_obj.strftime('%H:%M')

        # Если это объект time
        elif isinstance(time_obj, time):
            return time_obj.strftime('%H:%M')

        # Если это строка
        elif isinstance(time_obj, str):
            try:
                # Убираем секунды если они есть
                time_str = str(time_obj).strip()
                if ':' in time_str:
                    parts = time_str.split(':')
                    if len(parts) >= 2:
                        hours = parts[0].zfill(2)
                        minutes = parts[1].zfill(2)
                        # Берем только часы и минуты, игнорируем секунды
                        return f"{hours}:{minutes}"
            except:
                pass

        # Для любых других случаев
        return str(time_obj)

    def get_base_filename(self, filepath):
        """Получает базовое имя файла без расширения"""
        filename = os.path.basename(filepath)
        base_name = os.path.splitext(filename)[0]
        return base_name.strip()

    def parse_container_mapping(self, mapping_str):
        """Парсит строку с соответствием контейнеров в словарь"""
        mapping = {}
        if not mapping_str:
            return mapping

        try:
            # Разделяем по запятой
            pairs = mapping_str.split(',')
            for pair in pairs:
                pair = pair.strip()
                if '=' in pair:
                    old, new = pair.split('=', 1)
                    old = old.strip()
                    new = new.strip()
                    # Для числовых контейнеров
                    if old.isdigit():
                        old = int(old)
                    # Для текстовых контейнеров (например, "дополнительный")
                    else:
                        old = str(old)

                    if new.isdigit():
                        new = int(new)
                    else:
                        new = str(new)

                    mapping[old] = new
        except Exception as e:
            print(f"Ошибка парсинга соответствия: {e}")

        return mapping

    def format_notes(self, notes_obj):
        """Форматирует примечания - переносит все кроме 'нет'"""
        if pd.isna(notes_obj):
            return ''

        notes_str = str(notes_obj).strip()

        # Если примечание "нет" или пустое - не переносим
        if notes_str.lower() == 'нет' or notes_str == '':
            return ''

        # Все остальные примечания переносим как есть
        return notes_str

    def fill_template(self, template_path, output_path, data):
        """Заполняет шаблонный файл данными"""
        wb = load_workbook(template_path)
        ws = wb['ЗАМЕРЫ']

        # Очищаем старые данные (начиная с 4 строки)
        for row in range(4, ws.max_row + 1):
            for col in range(1, 13):
                ws.cell(row=row, column=col).value = None

        # Записываем новые данные
        for i, row_data in enumerate(data, start=4):
            ws[f'A{i}'] = row_data['Идентификатор места (площадки) накопления отходов']
            ws[f'B{i}'] = row_data['Идентификатор задания']
            ws[f'C{i}'] = row_data['Дата проведения измерения количества отходов']
            ws[f'D{i}'] = row_data['Время проведения измерений количества отходов']
            ws[f'E{i}'] = row_data['Примечания']
            ws[f'F{i}'] = row_data['Номер контейнера (бункера)']
            ws[f'G{i}'] = row_data['Дата последнего вывоза']
            ws[f'H{i}'] = row_data['Время вывоза']
            ws[f'I{i}'] = row_data['Объем отходов по категории потребителей, куб. метров в сутки']
            ws[f'J{i}'] = row_data['Масса порожнего контейнера (бункера), кг']
            ws[f'K{i}'] = row_data['Масса наполненного контейнера (бункера, пакета), кг']
            ws[f'L{i}'] = row_data['Условия, ведущие к искажению измерения']

        wb.save(output_path)

    def process_data(self):
        if not self.source_file_path.get() or not self.template_file_path.get():
            messagebox.showerror("Ошибка", "Пожалуйста, выберите оба файла")
            return

        if not self.save_path.get():
            messagebox.showerror("Ошибка", "Пожалуйста, выберите путь для сохранения")
            return

        try:
            self.progress.start()
            self.status_label.config(text="Чтение файлов...")
            self.root.update()

            # Получаем базовое имя исходного файла
            base_filename = self.get_base_filename(self.source_file_path.get())

            # Чтение исходного файла
            source_df = pd.read_excel(self.source_file_path.get(), sheet_name='Лист1', header=None)

            # Находим строку с заголовками
            header_row = None
            for i, row in source_df.iterrows():
                if row.iloc[0] == 1 and row.iloc[1] == 2:
                    header_row = i
                    break

            if header_row is None:
                for i, row in source_df.iterrows():
                    if 'Дата проведения измерений' in str(row.iloc[1]):
                        header_row = i
                        break

            if header_row is None:
                raise ValueError("Не удалось найти заголовки таблицы в файле")

            # Читаем данные с правильными заголовками
            source_df = pd.read_excel(
                self.source_file_path.get(),
                sheet_name='Лист1',
                header=header_row
            )

            # Очищаем названия столбцов
            source_df.columns = self.clean_column_names(source_df.columns)

            # Удаляем пустые строки и столбцы
            source_df = source_df.dropna(how='all').dropna(axis=1, how='all')

            # Находим строку, с которой начинаются реальные данные
            data_start_row = self.find_data_start_row(source_df)
            source_df = source_df.iloc[data_start_row:].reset_index(drop=True)

            # Переименовываем столбцы
            column_mapping = {}
            for i, col in enumerate(source_df.columns):
                if i == 0:
                    column_mapping[col] = 'Дата'
                elif i == 1:
                    column_mapping[col] = 'День недели'
                elif i == 2:
                    column_mapping[col] = 'Время измерения'
                elif i == 3:
                    column_mapping[col] = 'Дата вывоза'
                elif i == 4:
                    column_mapping[col] = 'Время вывоза'
                elif i == 5:
                    column_mapping[col] = 'Номер контейнера'
                elif i == 6:
                    column_mapping[col] = 'Вид отходов'
                elif i == 7:
                    column_mapping[col] = 'Объем контейнера'
                elif i == 8:
                    column_mapping[col] = 'Объем отходов'
                elif i == 9:
                    column_mapping[col] = 'Масса наполненного'
                elif i == 10:
                    column_mapping[col] = 'Масса порожнего'
                elif i == 11:
                    column_mapping[col] = 'Масса нетто'
                elif i == 12:
                    column_mapping[col] = 'Доля потребителей'
                elif i == 13:
                    column_mapping[col] = 'Объем по категории'
                elif i == 14:
                    column_mapping[col] = 'Масса по категории'
                elif i == 15:
                    column_mapping[col] = 'Условия искажения'
                elif i == 16:
                    column_mapping[col] = 'Примечания'

            source_df = source_df.rename(columns=column_mapping)

            # Фильтруем только строки с данными
            source_df = source_df[
                source_df['Дата'].notna() & source_df['Дата'].apply(lambda x: isinstance(x, datetime))]

            # Убираем дубликаты контейнеров - оставляем только первую запись для каждого контейнера
            source_df = source_df.drop_duplicates(subset=['Дата', 'Номер контейнера'], keep='first')

            # Применяем переименование контейнеров если включено
            container_mapping_dict = {}
            if self.use_remap.get():
                container_mapping_dict = self.parse_container_mapping(self.container_mapping.get())
                if container_mapping_dict:
                    # Создаем копию столбца с номерами контейнеров
                    original_containers = source_df['Номер контейнера'].copy()

                    # Применяем преобразование только к числовым контейнерам
                    for idx, container in original_containers.items():
                        if container in container_mapping_dict:
                            source_df.at[idx, 'Номер контейнера'] = container_mapping_dict[container]

                    self.status_label.config(text=f"Применено переименование контейнеров")
                    self.root.update()

            # Подготавливаем данные для заполнения
            output_data = []

            for _, row in source_df.iterrows():
                output_row = {
                    'Идентификатор места (площадки) накопления отходов': self.place_id.get(),
                    'Идентификатор задания': '',
                    'Дата проведения измерения количества отходов': self.format_date(row['Дата']),
                    'Время проведения измерений количества отходов': self.format_time(row['Время измерения']),
                    'Примечания': self.format_notes(row.get('Примечания', '')),
                    'Номер контейнера (бункера)': row['Номер контейнера'],
                    'Дата последнего вывоза': self.format_date(row['Дата вывоза']),
                    'Время вывоза': self.format_time(row['Время вывоза']),
                    'Объем отходов по категории потребителей, куб. метров в сутки': row['Объем отходов'],
                    'Масса порожнего контейнера (бункера), кг': row['Масса порожнего'],
                    'Масса наполненного контейнера (бункера, пакета), кг': row['Масса наполненного'],
                    'Условия, ведущие к искажению измерения': '' if str(
                        row.get('Условия искажения', '')).strip().lower() == 'нет' else row.get('Условия искажения', '')
                }
                output_data.append(output_row)

            # Формируем имя файла
            output_filename = f"{base_filename}_обработанный.xlsx"

            # Полный путь для сохранения
            full_output_path = os.path.join(self.save_path.get(), output_filename)

            # Создаем папку если не существует
            os.makedirs(self.save_path.get(), exist_ok=True)

            # Заполняем шаблон
            self.fill_template(self.template_file_path.get(), full_output_path, output_data)

            self.progress.stop()
            messagebox.showinfo("Успех", f"Обработка завершена успешно!\nФайл сохранен: {full_output_path}")
            self.status_label.config(text="Готов к работе")

        except Exception as e:
            self.progress.stop()
            messagebox.showerror("Ошибка", f"Произошла ошибка: {str(e)}")
            self.status_label.config(text=f"Ошибка: {str(e)}")


def main():
    root = tk.Tk()
    app = ExcelProcessorApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()