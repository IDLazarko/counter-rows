import pandas as pd
from pathlib import Path
from datetime import datetime

def count_rows_in_excel_files(file_paths, sheet_name="бланк", has_headers=True):
    """
    Подсчет строк в указанном листе Excel-файлов
    
    Параметры:
    file_paths - список путей к файлам
    sheet_name - название листа для обработки (регистронезависимо)
    has_headers - есть ли заголовки (первая строка не учитывается)
    """
    total_rows_all_files = 0
    results = []

    for file_path in file_paths:
        try:
            xls = pd.ExcelFile(file_path)
            file_data = {
                "Имя файла": Path(file_path).name,
                # "Найден лист": False,
                # "Название листа": sheet_name,
                "Количество строк": 0,
                # y"Полный путь": str(file_path)
            }

            # Ищем нужный лист (регистронезависимо)
            target_sheet = None
            for sheet in xls.sheet_names:
                if sheet.lower() == sheet_name.lower():
                    target_sheet = sheet
                    break

            if target_sheet:
                # Читаем данные с учетом заголовков
                df = pd.read_excel(
                    file_path, 
                    sheet_name=target_sheet, 
                    header=0 if has_headers else None
                )
                
                rows_count = len(df)
                file_data.update({
                    # "Найден лист": True,
                    "Количество строк": rows_count,
                    # "Название листа": target_sheet  # Сохраняем оригинальное название
                })
                total_rows_all_files += rows_count

            results.append(file_data)

        except Exception as e:
            print(f"Ошибка при обработке файла {file_path}: {str(e)}")
            results.append({
                "Имя файла": Path(file_path).name,
                # Полный путь": str(file_path)
            })

    return results, total_rows_all_files

def save_results_to_excel(results, total_rows, has_headers, output_folder):
    """Сохранение результатов в Excel файл"""
    # Создаем DataFrame из результатов
    df_results = pd.DataFrame(results)
    
    # Добавляем итоговую строку
    total_df = pd.DataFrame([{
        "Имя файла": "ИТОГО",
        "Количество строк": total_rows
    }])
    
    # Создаем папку, если ее нет
    # Path.mkdir(output_folder, exist_ok=True)
    
    # Генерируем имя файла с меткой времени
    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    output_filename = f"count_rows_{timestamp}.xlsx"
    dist_file = Path(output_folder) / output_filename
    
    # Записываем в Excel с использованием xlsxwriter для форматирования
    with pd.ExcelWriter(dist_file, engine='xlsxwriter') as writer:
        df_results.to_excel(writer, sheet_name='Результаты', index=False)
        total_df.to_excel(writer, sheet_name='Результаты', 
                         startrow=len(df_results)+2, index=False, header=False)
        
        # Получаем workbook и worksheet для форматирования
        workbook = writer.book
        worksheet = writer.sheets['Результаты']
        
        # Форматирование заголовков
        header_fmt = workbook.add_format({
            'bold': True,
            'border': 1,
            'bg_color': '#D7E4BC',
            'align': 'center'
        })
        
        # Применяем форматирование к заголовкам
        for col_num, value in enumerate(df_results.columns.values):
            worksheet.write(0, col_num, value, header_fmt)
        
        # Авто-ширина колонок
        for idx, column in enumerate(df_results.columns):
            max_len = max(
                df_results[column].astype(str).map(len).max(),
                len(str(column))
            )
            worksheet.set_column(idx, idx, max_len + 2)
        
        # Форматирование итоговой строки
        total_fmt = workbook.add_format({
            'bold': True,
            'top': 2,
            'num_format': '#,##0'
        })
        
        # Применяем форматирование к итоговой строке
        worksheet.write(len(df_results)+2, 0, "ИТОГО", total_fmt)
        worksheet.write(len(df_results)+2, 1, total_rows, total_fmt)
    
    return dist_file


if __name__ == "__main__":
   
    path = Path(r"Y:\ТАБЛИЦЫ\Ястребов")
   
    # existing_files = [f for f in path.iterdir() if f.suffix=='.xlsx']
    # Проверяем существование файлов
    existing_files = [f for f in path.iterdir() if Path(f).exists()]
    if not existing_files:
        print("Нет существующих файлов для обработки.")
        exit()

    # Настройки обработки
    target_sheet = "бланк"
    header_choice = input("Есть ли заголовки в файлах? (y/n): ").strip().lower()
    has_headers = header_choice == 'y'

    # Папка для сохранения результатов
    output_folder_for_save_result = "Y:/yastrebov_count_rows"
    

    # Получаем результаты
    results, total = count_rows_in_excel_files(existing_files, target_sheet, has_headers)

    # Сохраняем в Excel
    output_path = save_results_to_excel(results, total, has_headers, output_folder_for_save_result)
    
    # Выводим информацию о выполнении
    print(f"\nОбработано файлов: {len(existing_files)}")
    # print(f"Найдено листов '{target_sheet}': {sum(1 for r in results if r.get('Найден лист', False))}")
    print(f"Общее количество строк: {total}")
    print(f"\nРезультаты сохранены в файл: {output_path}")