import pandas as pd
import os

def csv_to_multiple_excel(csv_file, xlsx_file, delimiter, max_rows_per_sheet=1000000, sheets_per_file=6, chunksize=10000):
    """
    Конвертирует CSV в несколько Excel-файлов с разбиением по листам
    """
    print("Начинаем обработку файла по частям...")

    sheet_counter = 1
    file_counter = 1
    current_sheet_in_file = 0
    df_buffer = pd.DataFrame()

    for chunk in pd.read_csv(csv_file, delimiter=delimiter, chunksize=chunksize):
        df_buffer = pd.concat([df_buffer, chunk], ignore_index=True)

        while len(df_buffer) >= max_rows_per_sheet:
            df_to_write = df_buffer[:max_rows_per_sheet]
            df_buffer = df_buffer[max_rows_per_sheet:]

            # Если начинаем новый файл
            if current_sheet_in_file == 0:
                output_file = f"{xlsx_file}_{file_counter}.xlsx"
                writer = pd.ExcelWriter(output_file, engine='openpyxl')

            # Записываем лист
            sheet_name = f"Лист_{sheet_counter}"
            df_to_write.to_excel(writer, sheet_name=sheet_name, index=False)
            print(f"Записан {sheet_name} в {output_file}")

            current_sheet_in_file += 1
            sheet_counter += 1

            # Если достигли максимума листов в файле
            if current_sheet_in_file >= sheets_per_file:
                writer.close()  # Закрываем файл
                print(f"Файл {output_file} закрыт.")
                current_sheet_in_file = 0  # Сброс счётчика листов
                file_counter += 1

    # Если остались строки в буфере
    if not df_buffer.empty:
        if current_sheet_in_file == 0:
            output_file = f"{xlsx_file}_{file_counter}.xlsx"
            writer = pd.ExcelWriter(output_file, engine='openpyxl')

        sheet_name = f"Лист_{sheet_counter}"
        df_buffer.to_excel(writer, sheet_name=sheet_name, index=False)
        print(f"Записан {sheet_name} в {output_file}")
        current_sheet_in_file += 1

    # Закрываем последний файл, если он был открыт
    if current_sheet_in_file > 0:
        writer.close()
        print(f"Файл {output_file} закрыт.")

    print("Обработка завершена.")

if __name__ == "__main__":
    input_file = input("Путь до исходного файла CSV: ")
    delimiter = input("Разделитель (по-умолчанию - ','): ")
    if not delimiter:
        delimiter = ","
    output_file = input("Путь до выходного файла XLSX: ").replace(".xlsx", "")
    csv_to_multiple_excel(input_file, output_file, delimiter, max_rows_per_sheet=1000000, sheets_per_file=6, chunksize=10000)
