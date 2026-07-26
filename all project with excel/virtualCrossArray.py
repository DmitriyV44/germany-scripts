import main


def Fmain(path):
    dct = dict()
    exc = main.Excel(path, False)
    exc.setListrow("A207", "C9239")
    for item in exc.listrow: # сбор инфы по ключам товаров
        categories = str(item[1]).split('||')
        positions = str(item[2]).split('|')
        for idx, category in enumerate(categories):

            if category in dct.keys():
                dct[category].append((str(item[0]), int(positions[idx])))
            else:
                dct[category] = [(str(item[0]), int(positions[idx]))]
    sorted_dict = {
        k: [idx for idx, _ in sorted(pos, key=lambda x: x[1])] for k, pos in dct.items()    }
    for i in range(2, 207): #пропись id виртуалкам
        if str(exc.getCellValue("B{0}".format(i))) in sorted_dict:
            exc.setCellValue("D{0}".format(i), ', '.join(sorted_dict[str(exc.getCellValue("B{0}".format(i)))]))
            tmp = ''
            #for j in range(1, str(dct[str(exc.getCellValue("B{0}".format(i)))]).count(',')+2):
            #    tmp += str(j)+','
            tmp = ', '.join(map(str, range(1, len(sorted_dict[str(exc.getCellValue("B{0}".format(i)))])+1)))
            #tmp = tmp[:-1]
            exc.setCellValue("E{0}".format(i), tmp)

    exc.save_and_close_file(path)

