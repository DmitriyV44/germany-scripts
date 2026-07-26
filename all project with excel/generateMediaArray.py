import os
import main

def Fmain(path):
    exc = main.Excel(path, False)
    exc.setListrow("A1", "C43")
    for item in exc.listrow:
        if len(item)<3:
            continue
        id, sku, fullsku = item
        for i in range(20):
            if i == 0:
                exc.setCellValue("D{0}".format(str(id)), fullsku+'.jpg;')
                exc.setCellValue("E{0}".format(str(id)), '1;')
            else:
                if os.path.exists(os.path.join(r'D:\Dropbox\SHOP\Hermes\new images\server s', sku+'_'+str(i)+'.jpg')):
                    exc.setCellValue("D{0}".format(str(id)),
                                           exc.getCellValue("D{0}".format(str(id)))+fullsku+'_'+str(i) + '.jpg;')
                    exc.setCellValue("E{0}".format(str(id)), exc.getCellValue("E{0}".format(str(id)))+str(i+1)+';')
                else:
                    break

    exc.wb.save(path)

