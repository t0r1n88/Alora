"""
Скрипт для сведения отчетов о деятельности Базовых центров карьеры
"""

import pandas as pd

import xlsxwriter
import time
import re
import os


def merge_file(folder_data:str,error_df:pd.DataFrame):
    """
    Для слияния файлов
    :param folder_data:
    :param error_df
    :return:
    """
    etalon_cols = ['0','1','2','3',
                   '4','5','6','7','8',
                   '9','10','11','12','13',
                   '14','15','16','17','18','19',
                   '20','21','22','23','24','25','26'
                   ]
    main_cols = ['Название файла']
    main_cols.extend(etalon_cols)
    main_df = pd.DataFrame(columns=main_cols)


    for file in os.listdir(folder_data):
        if not file.startswith('~$') and file.endswith('.xlsx'):
            print(file)
            poo = file.split('.xlsx')[0]
            temp_df = pd.read_excel(f'{folder_data}/{file}',skiprows=3,sheet_name='ЦК',dtype=str)
            temp_df.columns = list(map(str,temp_df.columns))

            # Проверка на соответствие колонок
            diff_cols = set(etalon_cols).difference(set(temp_df.columns))
            if len(diff_cols) !=0:
                temp_error_df = pd.DataFrame(columns=['Файл', 'Ошибка'], data=[[file, f'Отсутствует колонки {diff_cols}']])
                error_df = pd.concat([error_df, temp_error_df])
                continue

            temp_df = temp_df[etalon_cols]

            # Проверка на пустоту
            temp_df.dropna(subset=['3'],inplace=True)

            if len(temp_df) == 0:
                temp_error_df = pd.DataFrame(columns=['Файл', 'Ошибка'], data=[[file, 'Пустой файл, не заполнена колонка 3']])
                error_df = pd.concat([error_df, temp_error_df])
                continue

            temp_df.columns = etalon_cols
            temp_df.insert(0,'Название файла',poo)
            main_df = pd.concat([main_df,temp_df])

    return main_df,error_df


def check_inn(value):
    if len(value) == 10:
        return value
    elif len(value) == 9:
        return f'0{value}'
    else:
        return f'Проверьте указанный ИНН {value}'



def create_svod_bck_2026(folder_data:str, end_folder:str):

    error_df = error_df = pd.DataFrame(columns=['Файл', 'Ошибка'])
    t = time.localtime()
    current_time = time.strftime('%H_%M_%S', t)
    current_date = time.strftime('%d_%m_%Y', t)


    df,error_df = merge_file(folder_data, error_df)

    df['2'] = df['2'].apply(check_inn)

    print(error_df)


    with pd.ExcelWriter(f'{end_folder}/Свод {current_time}.xlsx') as writer:
        df.to_excel(writer,sheet_name='Свод',index=False)
        error_df.to_excel(writer,sheet_name='Ошибки',index=False)











if __name__ == '__main__':
    main_data_folder = 'data/БЦК'
    main_end_folder = 'data/БЦК Результат'

    create_svod_bck_2026(main_data_folder, main_end_folder)

    print('Lindy Booth')



