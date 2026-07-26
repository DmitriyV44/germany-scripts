from builtins import str
from os import mkdir

from openpyxl import Workbook
from openpyxl import load_workbook
import os
import re
import shutil
from PIL import Image
from PIL import ImageChops

def create_basic_folder(listrow):
    for address, dirs, file in os.walk(r'D:\Хранилище\Работа\Exclusive\Заготовка'):
        for dir in dirs:
            for newDir in listrow:
                if not os.path.exists(newDir[0]):
                    os.makedirs(newDir[0], 0o777)
                if not os.path.exists(os.path.join(newDir[0], dir)):
                    mkdir(os.path.join(newDir[0], dir))

def create_excel_massiv(ot, do):
    for row in ws[ot:do]:
        tmpList = list()
        for cell in row:
            if cell.value!= None:
                tmpList.append(str(cell.value).strip())
        if len(tmpList)>0:
            listrow.append(tmpList)
    return(listrow)


def file_transfer(listrow, basicDir, finalDir):
    listImages = os.listdir(basicDir)
    for row in listrow:
        path, sku = row
        len_sku = len(sku)
        for img in listImages:
            if (str(sku) in img) and (img[len_sku:len_sku+1] == '_' or img[len_sku:len_sku+1] == '.'):
                #try:
                shutil.copy(os.path.join(basicDir, img), os.path.join(path, finalDir))
                #except:
                #    shutil.copy(os.path.join(basicDir, img), os.path.join(path+'-', finalDir))


def rename_files(listrow):
    uniqueListPath = list()
    for row in listrow:
        path, sku, rename = row
        if not path in uniqueListPath:
            uniqueListPath.append(path)
    for finishPath in uniqueListPath:
        try:
            listImages = os.listdir(os.path.join(finishPath, 'einzel final'))
        except:
            listImages = os.listdir(os.path.join(finishPath+'-', 'einzel final'))
        for img in listImages:
            img = img.lower()
            for row in listrow:
                path, sku, rename = row
                len_sku = len(sku)
                sku = sku.lower()
                rename = rename.lower()
                if (str(sku) in img) and (img[len_sku:len_sku+1] == '_' or img[len_sku:len_sku+1] == '.'):
                    try:
                        os.rename(os.path.join(finishPath, 'einzel final', img), os.path.join(finishPath, 'einzel final', rename[rename.rfind('/')+1:rename.find(sku)])+img)
                        #os.rename(os.path.join(finishPath, 'einzel final', img), os.path.join(finishPath, 'einzel final', re.sub('[0-9\-]+.jpg', '-', rename[rename.rfind('/')+1:])+img))
                    except:
                        os.rename(os.path.join(finishPath+'-', 'einzel final', img), os.path.join(finishPath+'-', 'einzel final', re.sub('[0-9\-]+.jpg', '-', rename[rename.rfind('/')+1:])+img))
                    break
def imageCompare():
    path1 = r'D:\GitHub\Germany\Luxury AI\excel\Daum\gallerie'
    path2 = r'D:\GitHub\Germany\Luxury AI\excel\Daum\gallerie2'
    listImages = os.listdir(path1)
    if not os.path.exists(path2):
        os.makedirs(path2, 0o777)
    i = 0
    for img in listImages:
        i += 1
        print(f'{i} of {len(listImages)}')
        f1 = Image.open(os.path.join(path1, img))
        exists = False
        finishListImages = os.listdir(path2)
        if len(finishListImages)>0:
            for imgExists in finishListImages:
                f2 = Image.open(os.path.join(path2, imgExists))
                resultCompare = ImageChops.difference(f1, f2).getbbox()
                if resultCompare==None:
                    exists = True
            if not exists:
                shutil.copy(os.path.join(path1, img), path2)
        else:
            shutil.copy(os.path.join(path1, img), path2)


wb = load_workbook(r'D:\GitHub\Germany\Luxury AI\excel\Daum\Daum 2026-07.xlsx')
ws = wb.active
listrow = list ()
create_basic_folder(create_excel_massiv("A2","B41"))
file_transfer(create_excel_massiv("A2","B41"), r'D:\GitHub\Germany\Luxury AI\excel\Daum\einzel', 'einzel')
file_transfer(create_excel_massiv("A2","B41"), r'D:\GitHub\Germany\Luxury AI\excel\Daum\be', 'einzel beschnitten')
file_transfer(create_excel_massiv("A2","B41"), r'D:\GitHub\Germany\Luxury AI\excel\Daum\final', 'einzel final')
file_transfer(create_excel_massiv("A2","B41"), r'D:\GitHub\Germany\Luxury AI\excel\Daum\gallerie', 'gallerie')
listrow.clear()
rename_files(create_excel_massiv("A2","C41"))

#imageCompare()







