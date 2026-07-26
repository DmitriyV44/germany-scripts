import main

def Fmain(path):
    excel = main.Excel(path, False, 361)
    excel.setListrow("A2", "B30064")
    excel.ws = excel.wb['grouped']
    for i in range(2, excel.lastCell+1):
        virtual_sku = excel.getCellValue(f'A{i}')
        try:
            cross_product_list = excel.getCellValue(f'C{i}').split(',')
            virtual_material = []
            for cross_product in cross_product_list:
                for simple_product in excel.listrow:
                    if str(simple_product[0]) == str(cross_product) and len(simple_product)>1:
                        for material in simple_product[1].split('|'):
                            if (material not in virtual_material):
                                virtual_material.append(material)
                        break
            excel.setCellValue(f'B{i}', '|'.join(virtual_material))
        except:
            print(f'ERROR ----------- {virtual_sku}')
        print(f'{i-1} of {excel.lastCell-1}')
    excel.save_and_close_file(path)

