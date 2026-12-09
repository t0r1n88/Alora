"""
Скрипт для создания сводов по наличию канала в max
"""

import pandas as pd
import time
import re
from alora_support_functions import write_df_aligment_to_zero_column_b_excel,del_sheet


def check_url(row:pd.Series):
    inn = row[0][1:]
    url_max = row[1]

    result = re.search(r'^https?://max\.ru/id\d+_gos\d?$',url_max)
    if result:
        return 'Корректная ссылка'
    else:
        return f'Некорректная ссылка'




def create_svod_canal_max(data_file:str, end_folder:str):
    t = time.localtime()
    current_date = time.strftime('%d_%m', t)
    current_time = time.strftime('%H_%M_%S', t)

    df = pd.read_excel(data_file,dtype=str)
    # df['Ссылка на официальный канал в мессенджере МАХ'] = df['Ссылка на официальный канал в мессенджере МАХ'].apply(lambda x:str(x).strip())
    df['Ссылка на официальный канал в мессенджере МАХ'] = df['Ссылка на официальный канал в мессенджере МАХ'] .astype(str).str.replace(r'[\s\u200b\ufeff\xa0]+', '', regex=True)

    df['Правильная ссылка'] = df[['ИНН организации','Ссылка на официальный канал в мессенджере МАХ']].apply(check_url,axis=1)
    df.to_excel('data/res.xlsx')


    correct_df = df[df['Правильная ссылка'] == 'Корректная ссылка']
    not_correct_df = df[df['Правильная ссылка'] == 'Некорректная ссылка']

    # без дубликатов по ИНН
    no_dupl_not_correct = not_correct_df.drop_duplicates(subset=['ИНН организации'])






    main_svod_df = pd.DataFrame(index=['Баргузинский район','Баунтовский (эвенкийский) муниципальный район',
                                         'Бичурский район','Джидинский район',
                                         'Еравнинский район','Заиграевский район',
                                         'Закаменский район','Иволгинский район',
                                         'Кабанский район','Кижингинский район',
                                         'Курумканский район','Кяхтинский район',
                                         'Муйский район','Мухоршибирский район',
                                         'Окинский район','Прибайкальский район',
                                         'Северо - Байкальский район','Селенгинский район',
                                         'Тарбагатайский район','Тункинский район',
                                         'Хоринский район','город Улан-Удэ',
                                         'город Северобайкальск','Итого'])

    # Сколько из каждого муниципалитета заполнило
    all_mun_svod = pd.pivot_table(df,index=['Муниципалитет'],
                                  values=['ИНН организации'],
                                  aggfunc='count',margins=True,margins_name='Итого')

    main_svod_df = main_svod_df.join(all_mun_svod, lsuffix='_left', rsuffix='_right')

    # Сколько заполнило правильно
    correct_mun_svod = pd.pivot_table(correct_df,index=['Муниципалитет'],
                                  values=['ИНН организации'],
                                  aggfunc='count',margins=True,margins_name='Итого')

    main_svod_df = main_svod_df.join(correct_mun_svod, lsuffix='_left', rsuffix='_right')

    # Сколько с неправильной ссылкой
    not_correct_mun_svod = pd.pivot_table(not_correct_df,index=['Муниципалитет'],
                                  values=['ИНН организации'],
                                  aggfunc='count',margins=True,margins_name='Итого')

    main_svod_df = main_svod_df.join(not_correct_mun_svod, lsuffix='_left', rsuffix='_right')




    main_svod_df = main_svod_df.reset_index()
    main_svod_df.columns = ['Муниципалитет','Количество школ заполнивших Яндекс-форму','Количество школ с правильными ссылками на канал','Количество школ с неправильными ссылками на канал']
    main_svod_df.fillna(0,inplace=True)

    svod__wb = write_df_aligment_to_zero_column_b_excel(
        {'Свод': main_svod_df,'Список школ Некорректные ссылки':no_dupl_not_correct,
         }, write_index=False)
    svod__wb = del_sheet(svod__wb, ['Sheet', 'Sheet1', 'Для подсчета'])
    svod__wb.save(f'{end_folder}/Свод каналы Школы_{current_time}.xlsx')



if __name__ == '__main__':
    main_data_file = 'data/max_canal.xlsx'
    main_end_folder = 'data/Result'
    create_svod_canal_max(main_data_file,main_end_folder)
    print('Lindy Booth')
