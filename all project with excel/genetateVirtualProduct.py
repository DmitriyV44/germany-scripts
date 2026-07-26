import os
import main


def Fmain(path):
    exc = main.Excel(path, False)
    exc.setListrow("A1", "C1300")
    rows = 1401
    for item in exc.listrow:
        sku, category = item
        dekor = str(category)[str(category).rfind('|')+1:]
        newSku = str(sku)[0:3]+dekor.lower().replace(' ', '-')+'-'+getAttr(category)+'-virtual'
        exc.setCellValue("A{0}".format(rows), newSku)
        exc.setCellValue("B{0}".format(rows), dekor)
        exc.setCellValue("E{0}".format(rows), dekor)
        exc.setCellValue("C{0}".format(rows), category)
        newUrl = '/'+sku[0:1]+'/'+sku[1:2]+'/'+newSku
        exc.setCellValue("D{0}".format(rows), newUrl)
        rows += 1
    exc.wb.save(path)
    exc.wb.close()

def getAttr(category):
    if 'Сервизы' in category:
        return 'service'
    elif 'Аксессуары' in category:
        return 'accessories'
    elif 'Бокалы' in category:
        return 'bokaly'
    elif 'приборы' in category:
        return 'stolovye-pribory'
    else:
        return 'stolovoe-serebro'
