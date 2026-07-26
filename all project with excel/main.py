from openpyxl import Workbook
from openpyxl import load_workbook
import os
import re
import christoflePhotoPars
import villeroyParcPrice
import villeroyParsImage
import virtualCrossArray
import generateMediaArray
import custom_position
import photoParsing
import small_task
import sortirovka_photo_po_papkam
import odnodnevki

class Excel:
    def __init__(self, path, read_only):
        if not os.path.isfile(path):
            self.wb = Workbook()
            self.wb.save(path)
        self.wb = load_workbook(path, read_only=read_only)
        self.file_name = path
        self.ws = self.wb.active
        self.listrow = list()
        self.table = dict()

    def getCellValue(self, cell):
        return self.ws[cell].value

    def setCellValue(self, cell, value):
        self.ws[cell].value = value

    def setCellValueOnCord(self, row, col, value):
        self.ws.cell(row=row, column=col).value = value

    def setListrow(self, ot, do):
        for row in self.ws[ot:do]:
            tmpList = list()
            for cell in row:
                if cell.value != None:
                    tmpList.append(cell.value)
            if len(tmpList) > 0:
                self.listrow.append(tmpList)
    def setListrowWithNone(self, ot, do):
        for row in self.ws[ot:do]:
            tmpList = list()
            for cell in row:
                if cell.value is None:
                    cell.value = ''
                tmpList.append(cell.value)
            if len(tmpList) > 0:
                self.listrow.append(tmpList)
    def save_and_close_file(self, name):
        self.wb.save(name)

    def setDict(self, ot, do):
        title_list = list()
        for title_row in self.ws["A1":"AK1"]:
            for cell in title_row:
                if cell.value is None:
                    cell.value = ''
                title_list.append(cell.value[cell.value.find('<')+1:cell.value.find('>')].lower())
        title_list[0] = 'sku_pers'
        title_list[2] = 'english_name'
        for i in range(len(title_list)):
            self.table.setdefault(title_list[i], [])
        for row in self.ws[ot:do]:
            tmpList = list()
            for cell in row:
                if cell.value is None:
                    cell.value = ''
                tmpList.append(cell.value)
            for i in range(len(title_list)):
                self.table[title_list[i]].append(tmpList[i])

def auto_replace_category_ids_to_folder_path(category_ids):
    def standart_replaces(old_str):
        new_str = old_str.replace('Сервизы', '1.) Сервизы')
        new_str = new_str.replace('Аксессуары / Интерьер', '2.) Аксессуары')
        new_str = new_str.replace('Бокалы', '3.) Бокалы')
        new_str = new_str.replace('Столовые приборы', '4.) Столовые приборы')
        return new_str

    pattern = re.compile(r'^Default Category\|([^|]+)\|([^|]+)\|(.*)$')
    m = pattern.match(category_ids)
    if not m:
        return category_ids

    attrib, brand, other = m.groups()
    attrib = standart_replaces(attrib)
    if brand.lower not in ('christofle', 'robbe & berking', 'richard ginori'):
        other = other.replace('"', '')
    match brand.lower():
        case 'baccarat':
            other = other.replace('Baccarat|', '')
            other = other.replace('Аксессуары|', '1.) Аксессуары|')
            other = other.replace('Освещение|', '2.) Освещение|')
        case 'christofle':
            other = other.replace('Christofle|', '')
            other = other.replace('Уход и хранение|', '9.) Уход и хранение|')
            other = other.replace('4.) Столовые приборы|Exclusive|', '4.) Столовые приборы|8.) Exclusive|')

            if 'Посеребрение с позолотой' in other:
                other = other.replace('Посеребрение с позолотой|Jardin d''Eden Посеребрение + узорная позолота|',
                                      'Посеребрение с позолотой|7.) Посеребрение с узорной позолотой|Jardin D''Eden|')
                other = other.replace(
                    'Посеребрение с позолотой|Jardin d''Eden Посеребрение + узорная розовая позолота|',
                    'Посеребрение с позолотой|7.) Посеребрение с узорной позолотой|Jardin D''Eden розовая позолота|')
                other = other.replace(
                    'Посеребрение с позолотой|Jardin d''Eden Посеребрение + узорная желтая и розовая позолота|',
                    'Посеребрение с позолотой|7.) Посеребрение с узорной позолотой|Jardin D''Eden комбинированная позолота|')
                if '+ узорная' in other:
                    other = other.replace('Посеребрение с позолотой|', '7.) Посеребрение с узорной позолотой|')
                else:
                    other = other.replace('Посеребрение с позолотой|', '6.) Посеребрение с позолотой|')
            elif 'Серебро с позолотой' in other:
                other = other.replace('Серебро с позолотой|Jardin d''Eden Посеребрение + узорная позолота|',
                                      'Серебро с позолотой|5.) Серебро с узорной позолотой|Jardin D''Eden|')
                other = other.replace('Серебро с позолотой|Jardin d''Eden Посеребрение + узорная розовая позолота|',
                                      'Серебро с позолотой|5.) Серебро с узорной позолотой|Jardin D''Eden розовая позолота|')
                other = other.replace(
                    'Серебро с позолотой|Jardin d''Eden Посеребрение + узорная желтая и розовая позолота|',
                    'Серебро с позолотой|5.) Серебро с узорной позолотой|Jardin D''Eden комбинированная позолота|')
                if '+ узорная' in other:
                    other = other.replace('Серебро с позолотой|', '5.) Серебро с узорной позолотой|')
                else:
                    other = other.replace('Серебро с позолотой|', '4.) Серебро с позолотой|')

            other = re.sub(r'"[^"]*"', '', other)
            other = other.replace('Сталь|', '3.) Сталь|')
            other = other.replace('Посеребрение|', '2.) Посеребрение|')
            other = other.replace('Серебро|', '1.) Серебро|')

        case 'daum':
            other = other.replace('Аксессуары|', '1.) Аксессуары|')
            other = other.replace('Статуэтки|', '2.) Статуэтки|')
            other = other.replace('Дизайнеры|', '3.) Дизайнеры|')
            other = other.replace('Интерьер|', '4.) Интерьер|')
        case 'dibbern':
            if attrib == '2.) Аксессуары':
                other = other.replace('Dibbern|', '')
            other = other.replace('Excelsior|Excelsior - ', 'Excelsior|')
            other = other.replace('Impression|Impression - ', 'Impression|')
            other = other.replace('Pastell|Pastell - ', 'Pastell|')
            other = other.replace('Silhouette|Silhouette - ', 'Silhouette|')
            other = other.replace('Simplicity|Simplicity - ', 'Simplicity|')
            other = other.replace('Solid Color|Solid Color - ', 'Solid Color|')
        case 'gien':
            if attrib == '2.) Аксессуары':
                other = other.replace('Gien|', '')
        case 'hermes':
            other = other.replace('Attelage "посеребрение"|', 'Attelage - silver-plated|')
            other = other.replace('Attelage "сталь"|', 'Attelage - stainless steel|')
            other = other.replace('Grand Attelage "сплошная позолота"|', 'Grand Attelage - gold plated|')
            other = other.replace('Deco "Rouge"|', 'Deco Rouge|')
            other = other.replace('Mosaique au 24 "Or"|', 'Mosaique au 24 or|')
            other = other.replace('Mosaique au 24 "Platine"|', 'Mosaique au 24 platine|')
            other = other.replace('Hermes|', '')
        case 'hutschenreuther':
            if attrib == '1.) Сервизы':
                other = other.replace('Hutschenreuther|', '')
        case 'lalique':
            if attrib == '3.) Бокалы':
                other = other.replace('Lalique|', '')
            other = other.replace('Аксессуары|', '1.) Аксессуары|')
            other = other.replace('Статуэтки|', '2.) Статуэтки|')
            other = other.replace('Дизайнеры|', '3.) Дизайнеры|')
            other = other.replace('Интерьер|', '4.) Интерьер|')

        case 'lladro':
            other = other.replace('Статуэтки|', '1.) Статуэтки|')
            other = other.replace('Аксессуары|', '2.) Аксессуары|')
            other = other.replace('Интерьер|', '3.) Интерьер|')
        case 'richard ginori':
            other = other.replace('Catene|Catene - ', 'Catene|')
            other = other.replace('Corona|Corona - ', 'Corona|')
            other = other.replace('Corona Monogram|Corona Monogram - ', 'Corona Monogram|')
            other = other.replace('Diva|Diva - ', 'Diva|')
            other = other.replace('Labirinto|Labirinto - ', 'Labirinto|')
            other = other.replace('Oriente Italiano|Oriente Italiano - ', 'Oriente Italiano|')
            other = other.replace('Oro Di Doccia|Oro Di Doccia - ', 'Oro Di Doccia|')
            other = re.sub(r'"[^"]*"', '', other)
        case 'riedel':
            if attrib == '3.) Бокалы':
                other = other.replace('Riedel|', '')
        case 'robbe & berking':
            pass
        case 'rosenthal':
            other = other.replace('Rosenthal Classic|', 'Classic|')
            other = other.replace('Rosenthal Studio-line|', 'Studio-line|')
        case 'rosenthal versace':
            if attrib != '1.) Сервизы':
                other = other.replace('Rosenthal Versace|', '')
            other = other.replace('Rosenthal Versace|', 'Versace|')

        case 'saint Louis':
            other = other.replace('Saint Louis|', '')
        case 'sieger by fürstenberg':
            other = other.replace('Sieger by Fürstenberg|', '')
        case 'zalto':
            other = other.replace('Zalto|', '')

    return f"{brand}|{attrib}|{other}"



def main():
    #sortirovka_photo_po_papkam.main()
    #custom_position.create_custom_type()
    #input('Нажмите любую кнопку для закрытия программы')
    #generateMediaArray.Fmain(r'D:\Dropbox\SHOP\Richard Ginori\Ginori 2025.xlsx')
    #generateMediaArray.Fmain(r'C:\Users\Dima\Desktop\media.xlsx')
    #photoParsing.daum(r'C:\Users\Dima\Desktop\daum.xlsx')
    #custom_position.create_custom_type()
    #villeroyParcPrice.Fmain(r'D:\GitHub\Germany\Luxury AI\excel\Daum\daum.xlsx')
    christoflePhotoPars.Fmain(r'D:\GitHub\Germany\Luxury AI\excel\Daum\Daum.xlsx')
    #villeroyParsImage.Fmain(r'D:\FTP\SHOP\Richard Ginori\Книга1.xlsx')
    #virtualCrossArray.Fmain(r'C:\Users\Dima\Desktop\tmp.xlsx')
    #small_task.Fmain()
    #print(auto_replace_category_ids_to_folder_path('Default Category|Аксессуары / Интерьер|Rosenthal Versace|Rosenthal Versace|Versace Frames'))
    #odnodnevki.proverka_dyrok_v_final()
    pass

def create_media_gallery_array(excel_file, last_cell, image_dir):
    media_array = list()
    file_list = os.listdir(image_dir)
    excel = Excel(excel_file, False, last_cell)
    for i in range(2, excel.lastCell+1):
        sku = excel.get_cell_value('G{0}'.format(i))
        media_array.append(sku+';')
        start_index = file_list.index(sku[5:]+'.jpg') #чтобы убрать буквы, имена папок
        for j in range(1, 11):
            if file_list[start_index+j].startswith(sku[5:]):
                media_array.append(f'{sku}_{j}.jpg;')
            else:
                break
        excel.set_cell_value('J{0}'.format(i), ''.join(media_array))
        media_array.clear()
        print(f'{i} of {last_cell}')
    excel.close_file(excel_file)


if __name__ == '__main__':
    main()


