import main
import os
import  shutil
from transliterate import translit
import string
import requests


def position_media_gallery(exc):
    exc.setListrowWithNone("U2", "V2429")
    cnt = 0
    for row in enumerate(exc.listrow):
        if row[1][0] == '':
            cnt = 0
            continue
        else:
            cnt += 1
        exc.setCellValue("V{0}".format(row[0] + 2), str(cnt))

def get_image_link(dekor, attr):
    if attr == 'Фарфор':
        return 'd/i/dibbern-{0}-service-virtual.jpg'.format(dekor)
    if attr == 'Аксессуары':
        return 'd/i/dibbern-{0}-accessories-virtual.jpg'.format(dekor)
    if attr == 'Бокалы':
        return 'd/i/dibbern-{0}-bokaly-virtual.jpg'.format(dekor)

def replace_deutchland_literal(string:str):
    return string.replace('ß', 'ss').replace('ä', 'a').replace('ö', 'o').replace('ü', 'u')

def get_category_url_from_name(txt:str):
    return txt.replace(' ', '-').lower().replace('---', '-')


def virtual_product_create(exc):
    count_of_virtual = 1
    exc.setDict("A2", "AK2429")
    if 'Virtual' in exc.wb.sheetnames:
        exc.wb.remove(exc.wb['Virtual'])
    exc.wb.create_sheet('Virtual')
    exc.ws = exc.wb['Virtual']
    for i in range(len(exc.table['sku'])):
        if exc.table['sku'][i] == '':
            count_of_virtual += 1
            full_url_dekor = str(exc.table['category_ids'][i-1])
            url_dekor = replace_deutchland_literal(get_category_url_from_name(full_url_dekor[full_url_dekor.rfind('|')+1:]))
            if exc.table['attribute_set_name'][i-1] == 'Фарфор':
                exc.setCellValue("A{0}".format(count_of_virtual), 'v-di-service-{0}'.format(url_dekor))
                exc.setCellValue("B{0}".format(count_of_virtual), 'v-di-service-{0}'.format(url_dekor))
            elif exc.table['attribute_set_name'][i-1] == 'Аксессуары':
                exc.setCellValue("A{0}".format(count_of_virtual), 'v-di-accessories-{0}'.format(url_dekor))
                exc.setCellValue("B{0}".format(count_of_virtual), 'v-di-accessories-{0}'.format(url_dekor))

            else:
                exc.setCellValue("A{0}".format(count_of_virtual), 'v-di-bokaly-{0}'.format(url_dekor))
                exc.setCellValue("B{0}".format(count_of_virtual), 'v-di-bokaly-{0}'.format(url_dekor))
            exc.setCellValue("D{0}".format(count_of_virtual), exc.table['exf_filter_dekor'][i-1])
            exc.setCellValue("G{0}".format(count_of_virtual), exc.table['exf_filter_dekor'][i-1])
            exc.setCellValue("H{0}".format(count_of_virtual), exc.table['exf_filter_dekor'][i-1])
            exc.setCellValue("J{0}".format(count_of_virtual), exc.table['exf_material2'][i-1])
            exc.setCellValue("N{0}".format(count_of_virtual), 1)
            exc.setCellValue("O{0}".format(count_of_virtual), 1)
            exc.setCellValue("P{0}".format(count_of_virtual), exc.table['exf_filter_color'][i - 1])
            exc.setCellValue("R{0}".format(count_of_virtual), exc.table['attribute_set_name'][i - 1])
            exc.setCellValue("S{0}".format(count_of_virtual), 'simple')
            exc.setCellValue("T{0}".format(count_of_virtual), 'Virtual')
            exc.setCellValue("U{0}".format(count_of_virtual), exc.table['category_ids'][i - 1])
            exc.setCellValue("V{0}".format(count_of_virtual), '0')
            exc.setCellValue("W{0}".format(count_of_virtual), get_image_link(url_dekor, exc.table['attribute_set_name'][i-1]))
            if exc.getCellValue("W{0}".format(count_of_virtual)) is None:
                print(exc.getCellValue("A{0}".format(count_of_virtual)), i)
            exc.setCellValue("Y{0}".format(count_of_virtual), get_image_link(url_dekor, exc.table['attribute_set_name'][i-1]))
            exc.setCellValue("Z{0}".format(count_of_virtual), get_image_link(url_dekor, exc.table['attribute_set_name'][i-1]))
            exc.setCellValue("AA{0}".format(count_of_virtual), get_image_link(url_dekor, exc.table['attribute_set_name'][i-1]))
            exc.setCellValue("AE{0}".format(count_of_virtual), 'Dibbern')
            exc.setCellValue("AF{0}".format(count_of_virtual), 'Dibbern')
            exc.setCellValue("AG{0}".format(count_of_virtual), 'Dibbern')
            exc.setCellValue("AH{0}".format(count_of_virtual), 'Германия')
            exc.setCellValue("AI{0}".format(count_of_virtual), '{0} - {1} Купить в Москве, по фабричной цене!'.format(exc.table['exf_filter_dekor'][i-1], exc.table['exf_brand'][i-1]))
            exc.setCellValue("AJ{0}".format(count_of_virtual), '{0} {1} ✦индивидуалная консультация ✦оплата при получении ✦полный ассортимент \
                                                                ✦10 лет на рынке ✦доставка по всей россии бесплатно ✦заходите!\
                                                                '.format(exc.table['exf_brand'][i-1], exc.table['exf_filter_dekor'][i-1]))
            virtual_product_dir = exc.table['category_path'][i-1]
            virtual_product_subdir = os.path.join(virtual_product_dir, 'dekorvorschau')
            virtual_product_new_name = exc.getCellValue("W{0}".format(count_of_virtual))[4:-4]
            copy_and_rename_virtual_photo(virtual_product_subdir, os.listdir(virtual_product_subdir), virtual_product_new_name)
            virtual_product_subdir = os.path.join(virtual_product_dir, 'gallerie')
            copy_and_rename_virtual_photo(virtual_product_subdir, os.listdir(virtual_product_subdir), virtual_product_new_name, 1)



def copy_and_rename_virtual_photo(dir, files, rename, start_index = 0):
    for file in files:
        if str(file).endswith('.jpg') or str(file).endswith('.png'):
            if start_index == 0:
                shutil.copy(os.path.join(dir, file), os.path.join(dir.replace('dekorvorschau', 'einzel final'), rename+'.jpg'))
                return
            else:
                shutil.copy(os.path.join(dir, file), os.path.join(dir.replace('gallerie', 'einzel final'), rename+f'_{start_index}'+'.jpg'))
                start_index += 1


def get_file_name(files):
    return files[:str(files).rfind('.')]

def sort_images_by_size(exc):
    exc.setDict("A2", "AJ2429")
    for i in range(len(exc.table['sku'])):
        if exc.table['sku'][i] != '':
            if '|' in exc.table['exf_type1'][i]:
                exf_type = exc.table['exf_type1'][i][:str(exc.table['exf_type1'][i]).find('|')]
            else:
                exf_type = exc.table['exf_type1'][i]
            tmp_path = os.path.join(r'D:\Dropbox\SHOP\Dibbern\python', exf_type)
            if not os.path.exists(tmp_path):
                os.mkdir(tmp_path)
            if not os.path.exists(os.path.join(tmp_path, exc.table['exf_grosse_volumen'][i])):
                os.mkdir(os.path.join(tmp_path, exc.table['exf_grosse_volumen'][i]))
            if os.path.isfile(os.path.join(r'D:\Dropbox\SHOP\Dibbern\be', exc.table['sku_pers'][i]+'.jpg')):
                shutil.copy(os.path.join(r'D:\Dropbox\SHOP\Dibbern\be', exc.table['sku_pers'][i]+'.jpg'),
                            os.path.join(os.path.join(tmp_path, exc.table['exf_grosse_volumen'][i]), exc.table['sku_pers'][i]+'.jpg'))
            else:
                print(exc.table['sku_pers'][i])


def check_not_exitst_photo():
    for files in os.listdir(r'D:\Dropbox\SHOP\Dibbern\be'):
        if not os.path.isfile(os.path.join(r'C:\Users\Dima\Desktop\B-Photo', files)):
            shutil.copy(os.path.join(r'D:\Dropbox\SHOP\Dibbern\be', files), os.path.join(r'D:\Dropbox\SHOP\Dibbern', files))

def get_short_description():
    return translate_text('Solid Scwarz')

def translate_text(txt):
    return translit(txt, 'ru')


def generate_next_photo_index_name(path, sku):
    file_list = os.listdir(path)
    if sku+'.jpg' in file_list:
        for i in range(1, 100):
            if f'{sku}_{str(i)}.jpg' not in file_list:
                return f'{sku}_{str(i)}.jpg'
    return ''

def dubllicate_gallerie_photo():
    original_path = r'D:\Dropbox\SHOP\Dibbern\original'
    server_path = r'D:\Dropbox\SHOP\Dibbern\server'
    final_path = ''
    while True:
        sku = input()
        if 'Dropbox' in sku:
            final_path = sku
            continue
        photo_list = os.listdir(original_path)
        for photo in photo_list:
            new_photo_name = generate_next_photo_index_name(server_path, sku)
            shutil.copy(os.path.join(original_path, photo), os.path.join(server_path, new_photo_name))
            shutil.copy(os.path.join(original_path, photo), os.path.join(final_path, new_photo_name))


def create_media_gallerie_list_and_position(exc):
    #exc.setDict("A2", "AK3")
    exc.setDict("A2", "AK2427")
    server_path = r'D:\Dropbox\SHOP\Dibbern\server'
    images_list = os.listdir(server_path)
    dir_suffix = 'd/i/'
    for i in range(len(exc.table['sku'])):
        if exc.table['sku'][i] != '':
            cnt = 1
            url_list = dir_suffix + exc.table['image'][i][4:]
            position_list = '1'
            image_full_name = exc.table['image'][i][4:]
            image_name = get_file_name(image_full_name)
            for image in images_list:
                if image_name in image:
                    if cnt > 1:
                        url_list = url_list+';' + dir_suffix + image_full_name.replace('.', '_{0}.'.format(cnt-1))
                        position_list = position_list + ';' + str(cnt)
                    cnt += 1
            exc.setCellValue('N{0}'.format(i+2), url_list)
            exc.setCellValue('O{0}'.format(i+2), position_list)





def test():
    exit()

def Fmain(path):
    #check_not_exitst_photo()
    exc = main.Excel(path, False)
    #sort_images_by_size(exc)
    #dubllicate_gallerie_photo()
    create_media_gallerie_list_and_position(exc)
    #position_media_gallery(exc)
    exc.save_and_close_file(path)

