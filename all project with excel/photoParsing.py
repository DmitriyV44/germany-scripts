import requests
import os
import main
import re
from PIL import Image
from PIL import ImageChops


def dibbern(path):
    exc = main.Excel(path, False)
    exc.setListrow("a2", "a274")
    urlList = list()
    f = open(r'D:\Dropbox\SHOP\Dibbern\dibbern.txt', 'w')
    for imageName in exc.listrow:
        for i in range(1, 100):
            url = 'https://dibbern.de/out/pictures/master/product/{0}/{1}{2}.png'.format(str(i), *imageName, '_'+str(i))
            if i == 1:
                url=url.replace('_1.png', '.png')
            imgContent = requests.get(url, verify=False)
            if imgContent.status_code == 200:
                if i == 1:
                    imgFile = open(os.path.join(r'D:\python\!project\all project with excel\images', str(*imageName)) + '.jpg', "wb")
                else:
                    imgFile = open(os.path.join(r'images', str(*imageName)) + '_' + str(i-1) + '.jpg', "wb")
                imgFile.write(imgContent.content)
                imgFile.close()
            else:
                if i == 1:
                    f.write('Артикль {0} не найден'.format(*imageName))
                break
    f.close()


def daum(path):
    def download(suffix):
        imgContent = requests.get('https://daum.fr/cdn/shop/files/' +sku + f'_{str(i)}' + suffix, verify=False)
        if imgContent.status_code == 200:
            nonlocal index
            if index == 0:
                imgFile = open(os.path.join(full_saving_path, str(sku)) + suffix, "wb")
            else:
                imgFile = open(os.path.join(full_saving_path, str(sku)) + '_' + str(index) + suffix, "wb")
            imgFile.write(imgContent.content)
            imgFile.close()
            if not imageCompare(imgFile.name, sku):
                index += 1

    full_saving_path = r'D:\FTP\SHOP\Daum\update'
    if not os.path.exists(full_saving_path):
        os.makedirs(full_saving_path)
    exc = main.Excel(path, False)
    exc.setListrow("a301", "a599")
    for id, excelRow in enumerate(exc.listrow, start=101):
        sku = str(excelRow[0])
        index = 0
        for i in range(1, 11):
            download('.png')
        for i in range(1, 11):
            download('.jpg')
        exc.setCellValue(f'B{id}', str(index))
    exc.save_and_close_file(path)


def imageCompare(last_download_name, sku):
    pattern = re.compile(rf"^{sku}(?:_\d+)?\.(jpg|png)$", re.IGNORECASE)
    listImages = [
        f for f in os.listdir(r'D:\FTP\SHOP\Daum\update')
        if pattern.match(f)
    ]
    f1 = Image.open(last_download_name)
    exists = False
    for imgExists in listImages:
        full_path = os.path.join(r'D:\FTP\SHOP\Daum\update', imgExists)
        if full_path == last_download_name:
            continue
        f2 = Image.open(full_path)
        f1 = f1.convert("RGB")
        f2 = f2.convert("RGB")
        if f1.size != f2.size:
            continue
        resultCompare = ImageChops.difference(f1, f2).getbbox()
        if resultCompare==None:
            exists = True
        if exists:
            os.remove(last_download_name)
            return True
    else:
        return False