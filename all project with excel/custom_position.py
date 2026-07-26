import main
import os


def create_custom_type():
    # try:
    file_name = ''
    file_list = next(os.walk(os.curdir), (None, None, []))[2]
    for file in file_list:
        if file.endswith('.xlsx'):
            file_name = file
            break
    if file_name == '':
        print('Excel файл не найден')
        return ()
    else:
        print('Открытие Excel файла')
    virtual_list, group_list, simple_list = list(), list(), list()
    brand_id, name_id, position_id, dekor_id, custom_type_id, category_id, custom_position, sub_brand_id = -1, -1, -1, -1, -1, -1, -1, -1
    excel_file = main.Excel(file_name, False)
    print('Сортировка файла началась')
    i = 1
    while excel_file.getCellValue("A{0}".format(str(i))) is not None:
        i += 1

    excel_file.setListrowWithNone("A1", "AL{0}".format(str(i - 1)))
    field_name_list = excel_file.listrow[0]
    data_list = excel_file.listrow[1:]
    for i in range(len(field_name_list)):
        if '<name>' in field_name_list[i]:
            name_id = i
        elif '<exf_brand>' in field_name_list[i]:
            brand_id = i
        elif '<category_positions>' in field_name_list[i]:
            position_id = i
        elif '<exf_form_dekor>' in field_name_list[i]:
            dekor_id = i
        elif '<custom_type>' in field_name_list[i]:
            custom_type_id = i
        elif '<category_ids>' in field_name_list[i]:
            category_id = i
        elif '<custom_position>' in field_name_list[i]:
            custom_position = i
        elif '<exf_filter_sub_brand>' in field_name_list[i]:
            sub_brand_id = i

    if min(brand_id, name_id, position_id, dekor_id, custom_type_id, category_id, custom_position, sub_brand_id) < 0:
        print(
            'Не хватает всех необходимых полей (<name>, <exf_brand>, <category_positions>, <exf_form_dekor>, <custom_type>, <custom_position>, <exf_filter_sub_brand>)')
        return ()
    file_name = 'sorted - ' + file_name
    excel_file = main.Excel(file_name, False)
    excel_file.ws.append(field_name_list)
    excel_file.ws.insert_cols(len(field_name_list), amount=2)
    for row in data_list:
        if row[position_id] is None:
            row.append(999)
            row.append('z')
        else:
            if str(row[position_id]) == '':
                row[position_id] = '0'
            else:
                row[position_id] = str(row[position_id])

            if '|' in row[position_id]:
                split_row = list()
                split_row.append(row[position_id].split('|'))
                split_row[0] = [int(x) for x in split_row[0]]
                split_row.append(row[category_id].split('||'))
                while 'Default Category|Скидки' in split_row[1]:
                    split_row[0].pop(split_row[1].index('Default Category|Скидки'))
                    split_row[1].pop(split_row[1].index('Default Category|Скидки'))
                row.append(min(split_row[0]))
                row.append(split_row[1][split_row[0].index(min(split_row[0]))])
            else:
                row.append(int(row[position_id]))
                row.append(str(row[category_id]))
            if str(row[len(row) - 1]).startswith('Default Category|Сервизы'):
                row[len(row) - 1] = '1' + row[len(row) - 1]
            elif str(row[len(row) - 1]).startswith('Default Category|Аксессуары'):
                row[len(row) - 1] = '2' + row[len(row) - 1]
            elif str(row[len(row) - 1]).startswith('Default Category|Бокалы'):
                row[len(row) - 1] = '3' + row[len(row) - 1]
            elif str(row[len(row) - 1]).startswith('Default Category|Столовые приборы'):
                row[len(row) - 1] = '4' + row[len(row) - 1]


            if str(row[len(row) - 1]).startswith('1Default Category|Сервизы|Villeroy & Boch|Villeroy & Boch'):
                row[len(row) - 1] = str(row[len(row) - 1]).replace('Villeroy & Boch|Villeroy & Boch', '1Villeroy & Boch|Villeroy & Boch', 1)
            elif str(row[len(row) - 1]).startswith('1Default Category|Сервизы|Villeroy & Boch|Signature'):
                row[len(row) - 1] = str(row[len(row) - 1]).replace('Signature', '2Signature', 1)
            elif str(row[len(row) - 1]).startswith('1Default Category|Сервизы|Villeroy & Boch|Рождество'):
                row[len(row) - 1] = str(row[len(row) - 1]).replace('Рождество', '3Рождество', 1)
            elif str(row[len(row) - 1]).startswith('1Default Category|Сервизы|Wedgwood|Wedgwood'):
                row[len(row) - 1] = str(row[len(row) - 1]).replace('Wedgwood|Wedgwood', 'Wedgwood|1Wedgwood', 1)
            elif str(row[len(row) - 1]).startswith('1Default Category|Сервизы|Wedgwood|Jasper Conran'):
                row[len(row) - 1] = str(row[len(row) - 1]).replace('Jasper Conran', '2Jasper Conran', 1)
            elif str(row[len(row) - 1]).startswith('1Default Category|Сервизы|Wedgwood|Vera Wang'):
                row[len(row) - 1] = str(row[len(row) - 1]).replace('Vera Wang', '3Vera Wang', 1)
            elif str(row[len(row) - 1]).startswith('1Default Category|Сервизы|Gien|Gien'):
                row[len(row) - 1] = str(row[len(row) - 1]).replace('Gien|Gien', 'Gien|1Gien', 1)
            elif str(row[len(row) - 1]).startswith('1Default Category|Сервизы|Gien|Filet'):
                row[len(row) - 1] = str(row[len(row) - 1]).replace('Gien|Filet', 'Gien|2Filet', 1)

            elif str(row[len(row) - 1]).startswith('2Default Category|Аксессуары / Интерьер|Lladro|Статуэтки'):
                row[len(row) - 1] = str(row[len(row) - 1]).replace('Статуэтки', '1Статуэтки', 1)
            elif str(row[len(row) - 1]).startswith('2Default Category|Аксессуары / Интерьер|Lladro|Аксессуары'):
                row[len(row) - 1] = str(row[len(row) - 1]).replace('Lladro|Аксессуары', 'Lladro|2Аксессуары', 1)
            elif str(row[len(row) - 1]).startswith('2Default Category|Аксессуары / Интерьер|Lladro|Интерьер'):
                row[len(row) - 1] = str(row[len(row) - 1]).replace('Lladro|Интерьер', 'Lladro|3Интерьер', 1)
            elif str(row[len(row) - 1]).startswith('2Default Category|Аксессуары / Интерьер|Wedgwood|Wedgwood'):
                row[len(row) - 1] = str(row[len(row) - 1]).replace('Wedgwood|Wedgwood', 'Wedgwood|1Wedgwood', 1)
            elif str(row[len(row) - 1]).startswith('2Default Category|Аксессуары / Интерьер|Wedgwood|Jasper Conran'):
                row[len(row) - 1] = str(row[len(row) - 1]).replace('Jasper Conran', '2Jasper Conran', 1)
            elif str(row[len(row) - 1]).startswith('2Default Category|Аксессуары / Интерьер|Wedgwood|Vera Wang'):
                row[len(row) - 1] = str(row[len(row) - 1]).replace('Vera Wang', '3Vera Wang', 1)
            elif str(row[len(row) - 1]).startswith('2Default Category|Аксессуары / Интерьер|Lalique|Аксессуары'):
                row[len(row) - 1] = str(row[len(row) - 1]).replace('Lalique|Аксессуары', 'Lalique|1Аксессуары', 1)
            elif str(row[len(row) - 1]).startswith('2Default Category|Аксессуары / Интерьер|Lalique|Статуэтки'):
                row[len(row) - 1] = str(row[len(row) - 1]).replace('Статуэтки', '2Статуэтки', 1)
            elif str(row[len(row) - 1]).startswith('2Default Category|Аксессуары / Интерьер|Lalique|Дизайнеры'):
                row[len(row) - 1] = str(row[len(row) - 1]).replace('Дизайнеры', '3Дизайнеры', 1)
            elif str(row[len(row) - 1]).startswith('2Default Category|Аксессуары / Интерьер|Lalique|Интерьер'):
                row[len(row) - 1] = str(row[len(row) - 1]).replace('Lalique|Интерьер', 'Lalique|4Интерьер', 1)
            elif str(row[len(row) - 1]).startswith('2Default Category|Аксессуары / Интерьер|Daum|Аксессуары'):
                row[len(row) - 1] = str(row[len(row) - 1]).replace('Daum|Аксессуары', 'Daum|1Аксессуары', 1)
            elif str(row[len(row) - 1]).startswith('2Default Category|Аксессуары / Интерьер|Daum|Статуэтки'):
                row[len(row) - 1] = str(row[len(row) - 1]).replace('Статуэтки', '2Статуэтки', 1)
            elif str(row[len(row) - 1]).startswith('2Default Category|Аксессуары / Интерьер|Daum|Дизайнеры'):
                row[len(row) - 1] = str(row[len(row) - 1]).replace('Дизайнеры', '3Дизайнеры', 1)
            elif str(row[len(row) - 1]).startswith('2Default Category|Аксессуары / Интерьер|Daum|Интерьер'):
                row[len(row) - 1] = str(row[len(row) - 1]).replace('Daum|Интерьер', 'Daum|4Интерьер', 1)
            elif str(row[len(row) - 1]).startswith('2Default Category|Аксессуары / Интерьер|Villeroy & Boch|Villeroy & Boch'):
                row[len(row) - 1] = str(row[len(row) - 1]).replace('Villeroy & Boch|Villeroy & Boch', '1Villeroy & Boch|Villeroy & Boch', 1)
            elif str(row[len(row) - 1]).startswith('2Default Category|Аксессуары / Интерьер|Villeroy & Boch|Signature'):
                row[len(row) - 1] = str(row[len(row) - 1]).replace('Signature', '2Signature', 1)
            elif str(row[len(row) - 1]).startswith('2Default Category|Аксессуары / Интерьер|Villeroy & Boch|Рождество'):
                row[len(row) - 1] = str(row[len(row) - 1]).replace('Рождество', '3Рождество', 1)
            elif str(row[len(row) - 1]).startswith('2Default Category|Аксессуары / Интерьер|Villeroy & Boch|Освещение'):
                row[len(row) - 1] = str(row[len(row) - 1]).replace('Освещение', '4Освещение', 1)

            elif str(row[len(row) - 1]).startswith('3Default Category|Бокалы|Wedgwood|Wedgwood'):
                row[len(row) - 1] = str(row[len(row) - 1]).replace('Wedgwood|Wedgwood', 'Wedgwood|1Wedgwood', 1)
            elif str(row[len(row) - 1]).startswith('3Default Category|Бокалы|Wedgwood|Vera Wang'):
                row[len(row) - 1] = str(row[len(row) - 1]).replace('Vera Wang', '2Vera Wang', 1)
            elif str(row[len(row) - 1]).startswith('3Default Category|Бокалы|Villeroy & Boch|Villeroy & Boch'):
                row[len(row) - 1] = str(row[len(row) - 1]).replace('Villeroy & Boch|Villeroy & Boch', '1Villeroy & Boch|Villeroy & Boch', 1)
            elif str(row[len(row) - 1]).startswith('3Default Category|Бокалы|Villeroy & Boch|Signature'):
                row[len(row) - 1] = str(row[len(row) - 1]).replace('Signature', '2Signature', 1)

            elif str(row[len(row) - 1]).startswith('4Default Category|Столовые приборы|Christofle|Сталь') or \
                    str(row[len(row) - 1]).startswith('4Default Category|Столовые приборы|Robbe & Berking|Сталь'):
                row[len(row) - 1] = str(row[len(row) - 1]).replace('Сталь', '3Сталь', 1)
            elif str(row[len(row) - 1]).startswith('4Default Category|Столовые приборы|Christofle|Серебро с позолотой') or \
                    str(row[len(row) - 1]).startswith('4Default Category|Столовые приборы|Robbe & Berking|Серебро с позолотой'):
                row[len(row) - 1] = str(row[len(row) - 1]).replace('Серебро с позолотой', '5Серебро с позолотой', 1)
            elif str(row[len(row) - 1]).startswith('4Default Category|Столовые приборы|Christofle|Посеребрение с позолотой') or \
                    str(row[len(row) - 1]).startswith('4Default Category|Столовые приборы|Robbe & Berking|Посеребрение с позолотой'):
                row[len(row) - 1] = str(row[len(row) - 1]).replace('Посеребрение с позолотой', '4Посеребрение с позолотой', 1)
            elif str(row[len(row) - 1]).startswith('4Default Category|Столовые приборы|Christofle|Серебро') or \
                    str(row[len(row) - 1]).startswith('4Default Category|Столовые приборы|Robbe & Berking|Серебро'):
                row[len(row) - 1] = str(row[len(row) - 1]).replace('Серебро', '2Серебро', 1)
            elif str(row[len(row) - 1]).startswith('4Default Category|Столовые приборы|Christofle|Посеребрение') or \
                    str(row[len(row) - 1]).startswith('4Default Category|Столовые приборы|Robbe & Berking|Посеребрение'):
                row[len(row) - 1] = str(row[len(row) - 1]).replace('Посеребрение', '1Посеребрение', 1)

        row[len(row) - 1] = str(row[len(row) - 1]).lower()
        if row[custom_type_id] == 'Virtual':
            virtual_list.append(row)
        elif row[custom_type_id] == 'Grouped':
            group_list.append(row)
        elif row[custom_type_id] == 'Simple':
            simple_list.append(row)
    i = 1
    for row in sorted(virtual_list, key=lambda x: (x[brand_id], x[len(row) - 1], x[sub_brand_id], x[name_id])):
        row[custom_position] = i
        excel_file.ws.append(row)
        i += 1
    for row in sorted(group_list, key=lambda x: (x[brand_id], x[dekor_id], x[position_id], x[name_id])):
        row[custom_position] = i
        excel_file.ws.append(row)
        i += 1
    for row in sorted(simple_list,
                      key=lambda x: (x[brand_id],  x[len(row) - 1], x[dekor_id], x[len(row) - 2], x[name_id])):
        row[custom_position] = i
        excel_file.ws.append(row)
        i += 1
    excel_file.save_and_close_file(file_name)
    print('Файл успешно отсортирован!')
    # except Exception as e: print(e)
