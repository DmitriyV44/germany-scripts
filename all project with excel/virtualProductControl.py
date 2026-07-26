import main
import os

def getFileList(path):
    return os.listdir(path)


def checkChainFiles(fileList, name):
    try:
        counter = 1
        index = fileList.index(name+'.jpg')
        if index == -1:
            return 0, False
        for i in range(1, 11):
            nextVal = fileList[index+i]
            if nextVal.startswith(name):
                if nextVal == name+'_{:03}.jpg'.format(i):
                    counter += 1
                else:
                    return counter, True
        else:
            return counter, False
    except:
        return 999, True




def Fmain(path):
    exc = main.Excel(path, False)
    fileList = getFileList(r'D:\Dropbox\SHOP\!luxury-media-galerie\Dmitriy\virtual\all')
    for excelNumRow in range(2, 1155+1):
        photoCounter, chainError = checkChainFiles(fileList, exc.getCellValue("E{0}".format(excelNumRow)))
        exc.setCellValue("F{0}".format(excelNumRow), photoCounter)
        exc.setCellValue("G{0}".format(excelNumRow), chainError)
        print(excelNumRow-1, 'of', 1155, 'rows')
    exc.wb.save(path)




