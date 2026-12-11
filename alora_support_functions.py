"""
Вспомогательные функции
"""

import re
import os
import pandas as pd
import openpyxl
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, PatternFill


def del_sheet(wb: openpyxl.Workbook, lst_name_sheet: list) -> openpyxl.Workbook:
    """
    Функция для удаления лишних листов из файла
    :param wb: объект таблицы
    :param lst_name_sheet: список удаляемых листов
    :return: объект таблицы без удаленных листов
    """
    for del_sheet in lst_name_sheet:
        if del_sheet in wb.sheetnames:
            del wb[del_sheet]

    return wb


def write_df_aligment_to_excel(dct_df: dict, write_index: bool) -> openpyxl.Workbook:
    """
    Функция для записи датафрейма c отчетом по контингенту в файл Excel
    :param dct_df: словарь где ключе это название создаваемого листа а значение датафрейм который нужно записать
    :param write_index: нужно ли записывать индекс датафрейма True or False
    :return: объект Workbook с записанными датафреймами
    """
    wb = openpyxl.Workbook()  # создаем файл
    count_index = 0  # счетчик индексов создаваемых листов
    used_name_sheet = set()  # множество для хранения значений которые уже были использованы
    for name_sheet, df in dct_df.items():
        short_name_sheet = name_sheet[:20]  # получаем обрезанное значение
        short_name_sheet = re.sub(r'[\[\]\'+()<> :"?*|\\/]', '_', short_name_sheet)
        if short_name_sheet.lower() in used_name_sheet:
            short_name_sheet = f'{short_name_sheet}_{count_index}'  # добавляем окончание

        wb.create_sheet(title=short_name_sheet, index=count_index)  # создаем лист
        used_name_sheet.add(short_name_sheet.lower()) # добавляем в список использованных названий
        # записываем данные в лист
        none_check = None  # чекбокс для проверки наличия пустой первой строки, такое почему то иногда бывает
        for row in dataframe_to_rows(df, index=write_index, header=True):
            if len(row) == 1 and not row[0]:  # убираем пустую строку
                none_check = True
                wb[short_name_sheet].append(row)
            else:
                wb[short_name_sheet].append(row)
        if none_check:
            wb[short_name_sheet].delete_rows(2)

        ws = wb[short_name_sheet]

        # ширина по содержимому
        # сохраняем по ширине колонок
        # Проходим по всем колонкам
        for col_idx, column in enumerate(ws.columns, start=1):
            column_letter = get_column_letter(col_idx)

            # Проверяем: есть ли в колонке (кроме заголовка) нечисловые значения
            is_numeric_column = True
            max_length = 0
            header_length = 0

            for row_idx, cell in enumerate(column, start=1):
                value = cell.value

                # Пропускаем пустые
                if value is None:
                    continue

                # Первая строка — заголовок, его длину запоминаем отдельно,
                # но не используем для числовых колонок
                if row_idx == 1:
                    header_length = len(str(value))
                    continue

                # Проверяем, является ли значение числом
                if not isinstance(value, (int, float)):
                    is_numeric_column = False

                # Считаем длину для текстовых колонок
                if len(str(value)) > max_length:
                    max_length = len(str(value))

            # Настраиваем ширину и выравнивание
            if is_numeric_column:
                # Колонка только с числами → фиксированная ширина 10
                ws.column_dimensions[column_letter].width = 10
                # Включаем перенос текста для заголовка
                ws.cell(row=1, column=col_idx).alignment = Alignment(
                    horizontal='center', vertical='center', wrap_text=True
                )
            else:
                # Текстовая колонка → ширина по содержимому или по заголовку
                adjusted_width = max(max_length, header_length, 10) + 2
                if adjusted_width > 60:
                    adjusted_width = 40
                ws.column_dimensions[column_letter].width = adjusted_width
                # Для заголовка тоже можно включить перенос
                ws.cell(row=1, column=col_idx).alignment = Alignment(
                    horizontal='center', vertical='center', wrap_text=True
                )

        # Отдельно настраиваем колонку A (если нужно 30)
        ws.column_dimensions['A'].width = 30
        for row in range(2, len(df) + 2):
            ws[f'A{row}'].alignment = Alignment(horizontal='left', wrap_text=True)


        count_index += 1

        column_number = 0  # номер колонки
        # Создаем стиль шрифта и заливки
        font = Font(color='FF000000')  # Черный цвет
        fill = PatternFill(fill_type='solid', fgColor='ffa500')  # Оранжевый цвет
        for row in wb[short_name_sheet].iter_rows(min_row=1, max_row=wb[short_name_sheet].max_row,
                                            min_col=column_number, max_col=df.shape[1] + 1):  # Перебираем строки
            if 'Итого' in str(row[column_number].value):  # делаем ячейку строковой и проверяем наличие слова Статус_
                for cell in row:  # применяем стиль если условие сработало
                    cell.font = font
                    cell.fill = fill

    return wb


def write_df_aligment_to_zero_column_b_excel(dct_df: dict, write_index: bool) -> openpyxl.Workbook:
    """
    Функция для записи датафрейма c отчетом по контингенту в файл Excel
    :param dct_df: словарь где ключе это название создаваемого листа а значение датафрейм который нужно записать
    :param write_index: нужно ли записывать индекс датафрейма True or False
    :return: объект Workbook с записанными датафреймами
    """
    wb = openpyxl.Workbook()  # создаем файл
    count_index = 0  # счетчик индексов создаваемых листов
    used_name_sheet = set()  # множество для хранения значений которые уже были использованы
    for name_sheet, df in dct_df.items():
        short_name_sheet = name_sheet[:20]  # получаем обрезанное значение
        short_name_sheet = re.sub(r'[\[\]\'+()<> :"?*|\\/]', '_', short_name_sheet)
        if short_name_sheet.lower() in used_name_sheet:
            short_name_sheet = f'{short_name_sheet}_{count_index}'  # добавляем окончание

        wb.create_sheet(title=short_name_sheet, index=count_index)  # создаем лист
        used_name_sheet.add(short_name_sheet.lower()) # добавляем в список использованных названий
        # записываем данные в лист
        none_check = None  # чекбокс для проверки наличия пустой первой строки, такое почему то иногда бывает
        for row in dataframe_to_rows(df, index=write_index, header=True):
            if len(row) == 1 and not row[0]:  # убираем пустую строку
                none_check = True
                wb[short_name_sheet].append(row)
            else:
                wb[short_name_sheet].append(row)
        if none_check:
            wb[short_name_sheet].delete_rows(2)

        ws = wb[short_name_sheet]

        # ширина по содержимому
        # сохраняем по ширине колонок
        # Проходим по всем колонкам
        for col_idx, column in enumerate(ws.columns, start=1):
            column_letter = get_column_letter(col_idx)

            # Проверяем: есть ли в колонке (кроме заголовка) нечисловые значения
            is_numeric_column = True
            max_length = 0
            header_length = 0

            for row_idx, cell in enumerate(column, start=1):
                value = cell.value

                # Пропускаем пустые
                if value is None:
                    continue

                # Первая строка — заголовок, его длину запоминаем отдельно,
                # но не используем для числовых колонок
                if row_idx == 1:
                    header_length = len(str(value))
                    continue

                # Проверяем, является ли значение числом
                if not isinstance(value, (int, float)):
                    is_numeric_column = False

                # Считаем длину для текстовых колонок
                if len(str(value)) > max_length:
                    max_length = len(str(value))

            # Настраиваем ширину и выравнивание
            if is_numeric_column:
                # Колонка только с числами → фиксированная ширина 10
                ws.column_dimensions[column_letter].width = 10
                # Включаем перенос текста для заголовка
                ws.cell(row=1, column=col_idx).alignment = Alignment(
                    horizontal='center', vertical='center', wrap_text=True
                )
            else:
                # Текстовая колонка → ширина по содержимому или по заголовку
                adjusted_width = max(max_length, header_length, 10) + 2
                if adjusted_width > 60:
                    adjusted_width = 40
                ws.column_dimensions[column_letter].width = adjusted_width
                # Для заголовка тоже можно включить перенос
                ws.cell(row=1, column=col_idx).alignment = Alignment(
                    horizontal='center', vertical='center', wrap_text=True
                )

        # Отдельно настраиваем колонку A (если нужно 30)
        ws.column_dimensions['A'].width = 30
        for row in range(2, len(df) + 2):
            ws[f'A{row}'].alignment = Alignment(horizontal='left', wrap_text=True)


        count_index += 1

        column_number = 0  # номер колонки
        # Создаем стиль шрифта и заливки
        font = Font(color='FF000000')  # Черный цвет

        fill = PatternFill(fill_type='solid', fgColor='ffa500')  # Оранжевый цвет
        for row in wb[short_name_sheet].iter_rows(min_row=1, max_row=wb[short_name_sheet].max_row,
                                            min_col=column_number, max_col=df.shape[1] + 1):  # Перебираем строки
            if 'Итого' in str(row[column_number].value):  # делаем ячейку строковой и проверяем наличие слова Статус_
                for cell in row:  # применяем стиль если условие сработало
                    cell.font = font
                    cell.fill = fill

        # Находим индекс колонки B (по заголовку) — на случай, если порядок другой
        yellow = PatternFill(start_color='FF0000', end_color='FF0000', fill_type='solid')
        col_b = 2
        for r in range(2, ws.max_row + 1):
            val = ws.cell(row=r, column=col_b).value
            if val == 0 or str(val).strip() == '0':  # ловим и число, и текст
                for c in range(1, ws.max_column + 1):
                    ws.cell(row=r, column=c).fill = yellow


    return wb



def merge_file(folder_data:str,error_df:pd.DataFrame,etalon_cols,name_file_column,skip_rows,drop_cols):
    """
    Для слияния файлов
    :param folder_data:
    :param error_df
    :return:
    """

    main_cols = [name_file_column]
    main_cols.extend(etalon_cols)
    main_df = pd.DataFrame(columns=main_cols)

    for file in os.listdir(folder_data):
        if not file.startswith('~$') and file.endswith('.xlsx'):
            print(file)
            poo = file.split('.xlsx')[0]
            temp_df = pd.read_excel(f'{folder_data}/{file}',skiprows=skip_rows)
            if len(temp_df) == 0:
                temp_error_df = pd.DataFrame(columns=['Файл', 'Ошибка'], data=[[file, 'Пустой файл']])
                error_df = pd.concat([error_df, temp_error_df])
                continue

            temp_df = temp_df.drop(columns=drop_cols,errors='ignore')
            temp_df.columns = etalon_cols
            temp_df.insert(0,name_file_column,poo)
            main_df = pd.concat([main_df,temp_df])

    return main_df,error_df