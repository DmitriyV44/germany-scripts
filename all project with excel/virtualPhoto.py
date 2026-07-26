import os
import main
import shutil

def Fmain(path):
    exc = main.Excel(path, False)
    exc.setListrow("B1", "C45")
    for item in exc.listrow:
        if os.path.exists(os.path.join(r'', ))
