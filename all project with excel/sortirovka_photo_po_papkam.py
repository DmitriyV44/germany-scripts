import os
import re
import shutil
from openpyxl import load_workbook


# ===== НАСТРОЙКИ =====
excel_file = r"D:\GitHub\Germany\Luxury AI\excel\royal kopengagen\royal.xlsx"

folder_einzel = "D:\FTP\SHOP\Royal Copenhagen\einzel"
folder_be = r"D:\FTP\SHOP\Royal Copenhagen\be"
folder_final = r"D:\FTP\SHOP\Royal Copenhagen\final"

output_1 = r"D:\GitHub\Germany\Luxury AI\excel\royal kopengagen\einzel"   # копии из einzel
output_2 = r"D:\GitHub\Germany\Luxury AI\excel\royal kopengagen\be"   # копии из be
output_3 = r"D:\GitHub\Germany\Luxury AI\excel\royal kopengagen\final"   # копии из final
output_4 = r"C:\Users\Dima\Desktop\B-Photo"   # недостающие в final из be




def create_folders():
    """Создает выходные папки, если их нет"""
    for folder in [output_1, output_2, output_3, output_4]:
        os.makedirs(folder, exist_ok=True)


def get_matching_files(article, folder):

    pattern = re.compile(rf"^{re.escape(str(article))}(?:_(10|[1-9]))?\.jpg$", re.IGNORECASE)

    matches = []
    if not os.path.exists(folder):
        return matches

    for file in os.listdir(folder):
        if pattern.match(file):
            matches.append(file)

    return matches


def copy_files(files, source_folder, destination_folder):
    for file in files:
        src = os.path.join(source_folder, file)
        dst = os.path.join(destination_folder, file)
        shutil.copy2(src, dst)


def main():
    create_folders()

    wb = load_workbook(excel_file)
    ws = wb.active

    for row in ws.iter_rows(min_row=1, max_col=1):
        article = row[0].value

        if article is None:
            continue

        article = str(article).strip()
        print(f"\nОбработка товара: {article}")

        # ===== EINZEL =====
        einzel_files = get_matching_files(article, folder_einzel)

        if not einzel_files:
            print(f"Фото для товара {article} в папке EINZEL не найдены")
            continue

        copy_files(einzel_files, folder_einzel, output_1)

        # ===== BE =====
        be_files = get_matching_files(article, folder_be)

        if be_files:
            copy_files(be_files, folder_be, output_2)
        else:
            print(f"BE: фото не найдены")

        # ===== FINAL =====
        final_files = get_matching_files(article, folder_final)

        if final_files:
            copy_files(final_files, folder_final, output_3)
        else:
            print(f"FINAL: фото не найдены")

        # ===== Сравнение BE vs FINAL =====
        missing_in_final = set(be_files) - set(final_files)

        if missing_in_final:
            copy_files(missing_in_final, folder_be, output_4)
            print(f"Недостающих файлов в FINAL: {len(missing_in_final)}")
