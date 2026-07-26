import main
import os
import re
import sys
import shutil
from openpyxl import load_workbook

def check_and_remove_files(directory):
    # Получаем список всех файлов в указанной директории
    files = os.listdir(directory)
    
    # Создаем множества для хранения файлов с разными суффиксами
    f_files = set()
    f25_files = set()
    w_files = set()

    # Разделяем файлы по суффиксам
    for file in files:
        if file.endswith('.jpg'): 
            if '_f25' in file:
                f25_files.add(file)
            elif '_f' in file:
                f_files.add(file)
            elif '_w' in file:
                w_files.add(file)

    # Удаляем файлы с _f25, если есть соответствующий _f
    for f_file in f_files:
        base_name = f_file[:-6]  # Убираем '_f'
        f25_file = base_name + '_f25.jpg'  # Добавляем '_f25' и расширение
        if f25_file in f25_files:
            print(f"Удаляем файл: {f25_file}")
            os.remove(os.path.join(directory, f25_file))

    # Удаляем файлы с _w, если есть соответствующий _f
    for f_file in f_files:
        base_name = f_file[:-6]  # Убираем '_f'
        w_file = base_name + '_w.jpg'  # Добавляем '_w' и расширение
        if w_file in w_files:
            print(f"Удаляем файл: {w_file}")
            os.remove(os.path.join(directory, w_file))


def rename_images(directory):
    files = [f for f in os.listdir(directory) if f.endswith('.jpg')]
    files.sort()  # на всякий случай

    # Группируем файлы по артикулу (уникальному номеру)
    article_groups = {}
    pattern = re.compile(r'^(\d+-\d+-\d+)(.*)\.jpg$')

    for file in files:
        match = pattern.match(file)
        if match:
            article = match.group(1)
            suffix = match.group(2)
            article_groups.setdefault(article, []).append((suffix, file))

    for article, variants in article_groups.items():
        counter = 0
        used_names = set()
        renamed_files = []

        # Упрощаем доступ к файлам
        suffix_map = {suffix: file for suffix, file in variants}

        # 1. Если есть артикул.jpg — оставляем
        if '' in suffix_map:
            used_names.add(f"{article}.jpg")
            print(f"Оставляем: {article}.jpg")
        else:
            # 2. Ищем _f
            f_file = suffix_map.get('_f')
            if f_file:
                new_name = f"{article}.jpg"
                old_path = os.path.join(directory, f_file)
                new_path = os.path.join(directory, new_name)
                os.rename(old_path, new_path)
                used_names.add(new_name)
                counter += 1
                print(f"Переименовываем: {f_file} -> {new_name}")

        # 3. Ищем _1_f ... _10_f
        for i in range(1, 11):
            key = f"_{i}_f"
            if key in suffix_map:
                file = suffix_map[key]
                new_name = f"{article}.jpg" if counter == 0 else f"{article}_{counter}.jpg"
                old_path = os.path.join(directory, file)
                new_path = os.path.join(directory, new_name)
                os.rename(old_path, new_path)
                used_names.add(new_name)
                print(f"Переименовываем: {file} -> {new_name}")
                counter += 1

        # 4. Ищем все *_v
        for suffix, file in variants:
            if '_v' in suffix and file not in renamed_files:
                new_name = f"{article}_{counter}.jpg"
                old_path = os.path.join(directory, file)
                new_path = os.path.join(directory, new_name)
                if new_name not in used_names:
                    os.rename(old_path, new_path)
                    print(f"Переименовываем: {file} -> {new_name}")
                    used_names.add(new_name)
                    counter += 1

        # 5. Ищем все *_m
        for suffix, file in variants:
            if '_m' in suffix and file not in renamed_files:
                new_name = f"{article}_{counter}.jpg"
                old_path = os.path.join(directory, file)
                new_path = os.path.join(directory, new_name)
                if new_name not in used_names:
                    os.rename(old_path, new_path)
                    print(f"Переименовываем: {file} -> {new_name}")
                    used_names.add(new_name)
                    counter += 1


def copy_files_from_column():

    # === НАСТРОЙКИ ===
    excel_path = r'D:\Dropbox\SHOP\Rosenthal\Rosenthal 2025-04.xlsx'  # Путь к Excel-файлу
    column_letter = 'A'               # Буква столбца с кодами
    folder_a = r'D:\Dropbox\SHOP\Rosenthal\new images\be'       # Путь к папке с исходными фото
    folder_b = r'D:\Dropbox\SHOP\Rosenthal\new images\be\be'       # Путь, куда копировать найденные фото

    # === ЗАГРУЗКА КОДОВ ИЗ EXCEL ===
    wb = load_workbook(excel_path)
    ws = wb.active

    codes = set()
    for row in ws[column_letter]:
        if row.value:
            codes.add(str(row.value).strip())

    # === СОЗДАНИЕ ПАПКИ Б, ЕСЛИ НУЖНО ===
    os.makedirs(folder_b, exist_ok=True)

    # === ПОИСК И КОПИРОВАНИЕ ФАЙЛОВ ===
    for filename in os.listdir(folder_a):
        for code in codes:
            if filename.lower().startswith(code.lower()):
                source_path = os.path.join(folder_a, filename)
                target_path = os.path.join(folder_b, filename)
                shutil.move(source_path, target_path)
                break  # файл уже найден по коду, нет смысла проверять другие


def check_existing_file_from_column():
    # === НАСТРОЙКИ ===
    excel_path = r'D:\Dropbox\SHOP\Rosenthal\Rosenthal 2025-04.xlsx'  # Путь к Excel-файлу
    column_letter = 'A'               # Буква столбца с кодами
    folder_a = r'D:\Dropbox\SHOP\Rosenthal\new images\be'       # Путь к папке с исходными фото
    
    wb = load_workbook(excel_path)
    ws = wb.active

    files_in_a = os.listdir(folder_a)
    codes = set()
    for row in ws[column_letter]:
        if row.value:
            codes.add(str(row.value).strip())
    for code in codes:
        found = False
        for filename in files_in_a:
            if filename.lower().startswith(code.lower()):
                found = True
                break
        if not found:
            print(f'⚠️ Нет фото для кода: {code}')


def Fmain():
    directory = r'D:\Dropbox\SHOP\Rosenthal\new images\einzel\archive'
    check_existing_file_from_column()
    #check_and_remove_files(directory)
