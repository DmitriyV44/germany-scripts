import main
import os
import shutil

def Fmain(path):
    dir = r'D:\Dropbox\SHOP\!luxury-media-galerie\Dmitriy\virtual\all'
    excel = main.Excel(path, False)
    excel.setListrow("A2", "B1159")
    imageList = os.listdir(dir)
    for i in range(2, 1160):
        imageName = excel.getCellValue(f'B{i}')
        finishPath = excel.getCellValue(f'A{i}')
        os.makedirs(finishPath, exist_ok=True)
        for image in imageList:
            if not os.path.isfile(os.path.join(finishPath, image)):
                print(imageName)

