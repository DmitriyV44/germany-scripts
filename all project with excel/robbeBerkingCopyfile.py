import os
import shutil
import re
import main



def main():
    def create_dublicate_images(listrow):
        for row in listrow:
            sku, filename = row
            sku = str(sku)
            if os.path.exists(os.path.join('rb besteck', filename)):
                shutil.copy(os.path.join('rb besteck', filename), 'new')
                if filename.find('_') > 0:
                    newName = filename[:filename.find('_')] + '-' + sku + '_0' + filename[filename.find('_') + 2:]
                else:
                    newName = filename[:filename.find('.')] + '-' + sku + '_0' + filename[filename.find('.'):]
                newName = newName.replace('besteck-', '')
                os.rename(os.path.join('new', filename), os.path.join('new', newName))
            else:
                print(sku)

    def getFileNameToExcelColumn():
        listFiles = os.listdir('new')
        for i in range(2, 773):
            sku = main.ws["A{0}".format(i)].value
            for file in listFiles:
                if file.find(str(sku)) > 0:
                    main.ws["B{0}".format(i)].value = file
                    break
        main.wb.save("Robbe & Berking2023.xlsx")

    def copySecondFile():
        for i in range(32, 57):
            shutil.copy(r"D:\Dropbox\SHOP\Rosenthal\update images\\all\Новая папка\\19335-403731-15505_1.jpg",
                        r"D:\Dropbox\SHOP\Rosenthal\update images\\all\Новая папка\\new")
            shutil.copy(r"D:\Dropbox\SHOP\Rosenthal\update images\\all\Новая папка\\19335-403731-15505_2.jpg",
                        r"D:\Dropbox\SHOP\Rosenthal\update images\\all\Новая папка\\new2")
            os.rename(r"D:\Dropbox\SHOP\Rosenthal\update images\\all\Новая папка\\new",
                      r"D:\Dropbox\SHOP\Rosenthal\update images\\all\Новая папка\\19335-4037" + str(i) + '-15505_1.jpg')
            os.rename(r"D:\Dropbox\SHOP\Rosenthal\update images\\all\Новая папка\\new2",
                      r"D:\Dropbox\SHOP\Rosenthal\update images\\all\Новая папка\\19335-4037" + str(i) + '-15505_2.jpg')
    #getFileNameToExcelColumn()
    #create_dublicate_images(create_excel_massiv("A2", "B702"))
    #copySecondFile()

