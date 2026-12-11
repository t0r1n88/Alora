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

def process_number(val):
    if pd.isna(val):
        return val  # Пустые ячейки пропускаем (если их надо ловить как ошибку, обрабатывайте отдельно)

    # 1. Оставляем только цифры
    digits = ''.join(filter(str.isdigit, str(val)))

    # 2. Проверяем длину
    # В РФ номера могут начинаться с 8 или +7 (11 цифр), либо с 9 (10 цифр)
    if len(digits) == 11:
        # Если начинается с 8 или 7, отрезаем первую цифру, оставляя 10
        if digits[0] in ('7', '8'):
            digits = digits[1:]
        else:
            return None  # Ошибка: 11 цифр, но первая не 7 и не 8

    else:
        return None  # Ошибка: не хватает цифр (или их слишком много)

    # 3. Форматируем
    return f"+7 ({digits[0:3]}) {digits[3:6]}-{digits[6:8]}-{digits[8:10]}"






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

            count_error = 0 # счетчик ошибок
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
                count_error += 1

                # 3. Добавляем в общий DataFrame ошибок (используя ваш стиль)
                temp_error_df = pd.DataFrame(columns=['Файл', 'Ошибка'], data=[[file, error_msg]])
                error_df = pd.concat([error_df, temp_error_df], ignore_index=True)

            if count_error != 0:
                continue

            # Приводим телефон к формату
            processed_series = temp_df['Телефон'].apply(process_number)

            # temp_df['Телефон'] = temp_df['Телефон'].apply(process_number)
            mask_errors = processed_series.isna() & temp_df['Телефон'].notna()

            for idx in temp_df.index[mask_errors]:
                bad_value = temp_df.loc[idx, 'Телефон']
                digits_count = len(''.join(filter(str.isdigit, str(bad_value))))

                # Формируем ошибку в вашем стиле
                if row_num == 1:
                    error_msg = f'Строка {idx + 2}: некорректный телефон "{bad_value}" (найдено {digits_count} цифр, должно быть 11 цифр и начинаться на 7 или 8)'
                else:
                    error_msg = f'Строка {idx + row_num + 1}: некорректный телефон "{bad_value}" (найдено {digits_count} цифр, должно быть 11 цифр и начинаться на 7 или 8)'
                count_error += 1
                temp_error_df = pd.DataFrame(columns=['Файл', 'Ошибка'], data=[[name_file, error_msg]])
                error_df = pd.concat([error_df, temp_error_df], ignore_index=True)

            if count_error != 0:
                continue

            temp_df['Телефон'] = temp_df['Телефон'].apply(process_number)





            temp_df.insert(0,'Название файла',name_file)
            main_df = pd.concat([main_df,temp_df])

    # приводим номера телефонов к типу

    svod_main_df = pd.pivot_table(main_df,index='Название файла',
                                  values='Фамилия',
                                  aggfunc='count',
                                  margins_name='Итого',margins=True)

    svod_main_df = svod_main_df.reset_index()


    svod__wb = write_df_aligment_to_excel(
        {'Общий список': main_df,'Свод по количеству':svod_main_df
         }, write_index=False)
    svod__wb = del_sheet(svod__wb, ['Sheet', 'Sheet1', 'Для подсчета'])
    svod__wb.save(f'{end_folder}/Свод Члены ГЭК_{current_time}.xlsx')


    svod_error_wb = write_df_aligment_to_excel(
        {'Ошибки': error_df
         }, write_index=False)
    svod_error_wb = del_sheet(svod_error_wb, ['Sheet', 'Sheet1', 'Для подсчета'])
    svod_error_wb.save(f'{end_folder}/Ошибки_{current_time}.xlsx')

    path_svod = f'{end_folder}/По отдельности'
    if not os.path.exists(path_svod):
        os.makedirs(path_svod)

    lst_org = main_df['Название файла'].unique()

    for org in lst_org:
        temp_otd_df = main_df[main_df['Название файла'] == org]

        svod_temp_wb = write_df_aligment_to_excel(
            {'Список': temp_otd_df}, write_index=False)
        svod_temp_wb = del_sheet(svod_temp_wb, ['Sheet', 'Sheet1', 'Для подсчета'])
        svod_temp_wb.save(f'{path_svod}/{org}.xlsx')





    print(error_df)
























if __name__ == '__main__':
    main_data_folder= 'data/Члены гэк'
    main_end_folder = 'data/Результат ГЭК'

    create_svod_gak(main_data_folder,main_end_folder)