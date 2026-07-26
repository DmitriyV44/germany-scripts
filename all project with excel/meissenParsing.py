import requests
import os
import main
import datetime
import sys

def Fmain(path):
    start=21797
    exc = main.Excel(path, True)
    exc.setListrow("a"+str(start), "t22507")
    cnt=start
    def pars_image(row, cell):
        for i in range(cell+1, cell+11, 9):
            try:
                imgContent = requests.get(row[i])
                if imgContent.status_code == 200:
                    imgFile = open(os.path.join('images', str(row[i]).replace('https://www.meissen.com/images/marketinghigh/', '')), "wb")
                    imgFile.write(imgContent.content)
                    imgFile.close()
            except:
                sys.exit(excelRow[0] + '_' + str(i))

    for excelRow in exc.listrow:
        cnt += 1
        print(cnt)
        for i in range(1, 10):
            if (os.path.isfile(os.path.join(r'D:\Dropbox\Bilder\Meissen\2023', str(excelRow[0])+'_'+str(i)+'.jpg'))) or (os.path.isfile(os.path.join(r'D:\Dropbox\Bilder\Meissen\2023', excelRow[0]+'_'+str(i)+'.png'))):
                continue
            else:
                pars_image(excelRow, i)

a = []
a.s



