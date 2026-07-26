import requests
import os
import main
import time


def Fmain(path):
    urlList = list()
    exc = main.Excel(path, False)
    exc.setListrow("a1", "g37")
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    }
    for id, excelRow in enumerate(exc.listrow, start=1):
        #imageName = str(excelRow[0]).replace(' ', '-')
        imageName = str(excelRow[0])
        #full_saving_path = os.path.join(r'D:\Dropbox\SHOP\Riedel', get_dekor_dir(excelRow))
        full_saving_path = r'D:\GitHub\Germany\Luxury AI\excel\Daum\einzel'
        if not os.path.exists(full_saving_path):
            os.makedirs(full_saving_path)
        for i in range(1, len(excelRow)):
            urlList.append(excelRow[i])
        for i in range(len(urlList)):
            imgContent = requests.get(urlList[i], headers=headers, verify=False)
            if imgContent.status_code == 200:
                if i == 0:
                    imgFile = open(os.path.join(full_saving_path, str(imageName)) + '.jpg', "wb")
                else:
                    imgFile = open(os.path.join(full_saving_path, str(imageName)) + '_' + str(i) + '.jpg', "wb")
                imgFile.write(imgContent.content)
                imgFile.close()
        urlList.clear()

#proxies = {
#    'http': '45.94.38.227:8000',
#}


def get_dekor_dir(excel_row):
    path = str(excel_row[5])
    return os.path.join(path[path.find('|')+1:path.find('|', path.find('|')+1)], excel_row[4])

