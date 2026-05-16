from openpyxl import load_workbook
from openpyxl.styles import Font
import pandas as pd
import os

def highlight_duplicate_surnames(input_file, surname_column, output_file=None):
    """
    Выделяет жирным строки с повторяющимися фамилиями в Excel-файле
    
    Параметры:
    input_file: путь к входному Excel-файлу
    output_file: путь для сохранения результата (если не указан, создается автоматически)
    surname_column: название столбца с фамилиями (по умолчанию 'фамилия')
    """
    if not surname_column:
        return
    
    try:
        # Если выходной файл не указан, создаем имя автоматически
        if output_file is None:
            base_name = os.path.splitext(input_file)[0]
            output_file = f"{base_name}_с_выделением.xlsx"
        
        # Читаем Excel-файл
        print(f"Чтение файла: {input_file}")
        df = pd.read_excel(input_file)
        # Проверяем, существует ли столбец с фамилиями
        if surname_column not in df.columns:
            # Пытаемся найти похожий столбец (без учета регистра)
            columns_lower = [col.lower() for col in df.columns]
            if 'фамилия' in columns_lower:
                surname_column = df.columns[columns_lower.index('фамилия')]
                print(f"Найден столбец с фамилиями: {surname_column}")
            else:
                print("Доступные столбцы в файле:")
                for col in df.columns:
                    print(f"  - {col}")
                raise ValueError(f"Столбец '{surname_column}' не найден в файле.")
        
        # Находим дубликаты фамилий
        duplicates = df[surname_column].duplicated(keep=False)
        duplicate_count = duplicates.sum()
        last_col_idx = df.shape[1] + 1

        print(f"Найдено {duplicate_count} строк с повторяющимися фамилиями")
        
        # Сохраняем данные обратно в Excel
        df.to_excel(output_file, index=False)
        
        # Открываем файл с помощью openpyxl для форматирования
        wb = load_workbook(output_file)
        ws = wb.active
        bold_font = Font(bold=True)

        ws.insert_cols(last_col_idx)
        bublicate_cell = ws.cell(1, last_col_idx)
        bublicate_cell.value = "Бубликат"
        bublicate_cell.font = bold_font
        
        # Находим индекс столбца с фамилиями
        surname_col_index = None
        for cell in ws[1]:  # Первая строка с заголовками
            if cell.value == surname_column:
                surname_col_index = cell.column
                break
        
        if surname_col_index is None:
            raise ValueError(f"Столбец '{surname_column}' не найден в Excel-файле.")
        
        # Применяем жирное начертание к строкам с дубликатами
        for i, is_duplicate in enumerate(duplicates, start=2):  # Начинаем со 2 строки (после заголовка)
            if is_duplicate:
                ws.cell(i, last_col_idx).value = "+"
                for cell in ws[i]:
                    cell.font = bold_font
            else:
                ws.cell(i, last_col_idx).value = "-"

        
        # Сохраняем изменения
        wb.save(output_file)
        
        print(f"Готово! Результат сохранен в файл: {output_file}")
        print(f"Строки с повторяющимися фамилиями выделены жирным шрифтом.")
        
        # Показываем примеры дубликатов
        if duplicate_count > 0:
            print("\nПримеры повторяющихся фамилий:")
            duplicate_surnames = df[surname_column][duplicates].unique()[:5]  # Показываем первые 5
            for surname in duplicate_surnames:
                print(f"  - {surname}")
        
    except FileNotFoundError:
        print(f"Ошибка: Файл '{input_file}' не найден.")
        print("Проверьте правильность пути к файлу.")
    except Exception as e:
        print(f"Произошла ошибка: {str(e)}")
        print("Пожалуйста, убедитесь что:")
        print("1. Файл имеет формат .xlsx или .xls")
        print("2. Файл не открыт в другой программе (например, в Excel)")
        print("3. В файле есть столбец с фамилиями")

def main():
    """Основная функция для запуска программы"""
    print("=" * 60)
    print("ПРОГРАММА ДЛЯ ВЫДЕЛЕНИЯ ПОВТОРЯЮЩИХСЯ ФАМИЛИЙ")
    print("=" * 60)
    
    # Запрашиваем путь к файлу у пользователя
    input_file_path = "Список работников учреждения.xlsx"
    
    # Запрашиваем название столбца с фамилиями
    surname_column = 'Фамилия Имя Отчество'
    
    # Запускаем обработку
    print("\n" + "=" * 60)
    highlight_duplicate_surnames(input_file_path, surname_column=surname_column)


if __name__ == "__main__":
    main()