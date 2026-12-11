"""
Скрипт для создания свода членов ГЭК
"""
import string

import pandas as pd
import openpyxl
import time
import os
from alora_support_functions import write_df_aligment_to_excel,del_sheet


def find_row_with_familiya(path, sheet_name=None, word='Фамилия', col=1):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb[sheet_name] if sheet_name else wb.active

    for r_idx, row in enumerate(ws.iter_rows(min_col=col, max_col=col, values_only=True), start=1):
        v = row[0]
        if v is not None and word.lower() in str(v).lower():
            wb.close()
            return r_idx

    wb.close()
    return None

def create_svod_gak(data_folder:str, end_folder:str):

    t = time.localtime()
    current_date = time.strftime('%d_%m', t)
    current_time = time.strftime('%H_%M_%S', t)

    check_cols = ['Фамилия','Имя',
                  'Отчество (обязательно при наличии)', 'Место работы',
                  'Должность', 'Email',
                  'Телефон'
                  ]

    main_cols = ['Название файла']
    main_cols.extend(check_cols)
    main_df = pd.DataFrame(columns=main_cols)

    error_df = error_df = pd.DataFrame(columns=['Файл', 'Ошибка'])


    for file in os.listdir(data_folder):
        if not file.startswith('~$') and file.endswith('.xlsx'):
            print(file)
            name_file = file.split('.xlsx')[0]
            # Находим строку, где находится значение Фамилия
            row_num = find_row_with_familiya(f'{data_folder}/{file}',word='Фамилия',col=1)
            if row_num is None:
                temp_error_df = pd.DataFrame(columns=['Файл', 'Ошибка'], data=[[file, f'Первая колонка должна называться Фамилия']])
                error_df = pd.concat([error_df, temp_error_df])
                continue

            if row_num == 1:
                temp_df = pd.read_excel(f'{data_folder}/{file}',dtype=str)
            else:
                temp_df = pd.read_excel(f'{data_folder}/{file}', dtype=str,skiprows=row_num-1)

            # Делаем заглавными
            temp_df.columns = [str(c)[:1].upper() + str(c)[1:] for c in temp_df.columns]
            temp_df.columns = [str(col).strip() for col in temp_df.columns] # очищаем от пробелов
            temp_df.rename(columns={'Отчество':'Отчество (обязательно при наличии)'},inplace=True)

            # Проверяем наличие колонок
            diff_cols = set(check_cols).difference(set(temp_df.columns))
            if len(diff_cols) != 0:
                temp_error_df = pd.DataFrame(columns=['Файл', 'Ошибка'], data=[[file, f'Не найдена колонка {diff_cols}']])
                error_df = pd.concat([error_df, temp_error_df])
                continue

            temp_df = temp_df[check_cols]


            temp_df.dropna(inplace=True,how='all')
            if len(temp_df) == 0:
                temp_error_df = pd.DataFrame(columns=['Файл', 'Ошибка'], data=[[file, f'Пустой файл']])
                error_df = pd.concat([error_df, temp_error_df])
                continue

            # очищаем от лишних пробелов
            # Колонки, которые нужно почистить
            cols_to_clean = ['Фамилия','Имя','Место работы', 'Должность', 'Email', 'Телефон']

            # Только для этих колонок, только для строковых ячеек
            for col in cols_to_clean:
                if col not in temp_df.columns:
                    continue
                temp_df[col] = (
                    temp_df[col]
                    .astype('string')  # pd.NA вместо NaN, не 'nan'
                    .str.replace(r'[\s\u200b\ufeff\xa0]+', ' ', regex=True)  # сжать пробелы до одного
                    .str.strip()  # срезать края
                )

            if 'Email' in temp_df.columns:
                temp_df['Email'] = (
                    temp_df['Email']
                    .astype('string')
                    .str.replace(r'\s+', '', regex=True)  # удалить ВСЕ пробелы внутри email
                    .str.strip()
                )

            # 1. Ищем все незаполненные ячейки в указанных колонках
            # Заменяем пробелы на пустоту только для проверки, чтобы не мутировать сам temp_df
            # .isna() ловит NaN/None, а .str.strip() == '' ловит пустые строки и пробелы
            empty_mask = temp_df[cols_to_clean].isna() | \
                         temp_df[cols_to_clean].astype(str).apply(lambda x: x.str.strip() == '')

            # 2. Проходимся по найденным проблемным ячейкам
            for row_idx, col_name in zip(*empty_mask.values.nonzero()):
                actual_col_name = cols_to_clean[col_name]

                # Получаем номер строки как в Excel (учитывая, что индексы в pandas начинаются с 0,
                # а +2 нужен, если в Excel есть строка-заголовок)
                if row_num == 1:
                    excel_row = row_idx + 2
                else:
                    excel_row = row_idx + row_num + 1

                # Формируем сообщение об ошибке
                error_msg = f'Незаполненная ячейка в строке {excel_row} (колонка "{actual_col_name}")'

                # 3. Добавляем в общий DataFrame ошибок (используя ваш стиль)
                temp_error_df = pd.DataFrame(columns=['Файл', 'Ошибка'], data=[[file, error_msg]])
                error_df = pd.concat([error_df, temp_error_df], ignore_index=True)


            temp_df.insert(0,'Название файла',name_file)
            main_df = pd.concat([main_df,temp_df])

    main_df.to_excel('data/res.xlsx')

    svod__wb = write_df_aligment_to_excel(
        {'Свод': main_df
         }, write_index=False)
    svod__wb = del_sheet(svod__wb, ['Sheet', 'Sheet1', 'Для подсчета'])
    svod__wb.save(f'{end_folder}/Свод Члены ГЭК_{current_time}.xlsx')


    svod_error_wb = write_df_aligment_to_excel(
        {'Ошибки': main_df
         }, write_index=False)
    svod_error_wb = del_sheet(svod_error_wb, ['Sheet', 'Sheet1', 'Для подсчета'])
    svod_error_wb.save(f'{end_folder}/Ошибки_{current_time}.xlsx')



    print(error_df)
























if __name__ == '__main__':
    main_data_folder= 'data/Члены гэк'
    main_end_folder = 'data/Результат ГЭК'

    create_svod_gak(main_data_folder,main_end_folder)