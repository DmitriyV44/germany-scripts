import sqlite3
from tkinter import *
from tkinter import ttk
import os
from openpyxl import Workbook
from openpyxl import load_workbook
conn = sqlite3.connect('db.sqlite3')
curs = conn.cursor()
curs.execute(""" create table if not exists product(
                id integer primary key AUTOINCREMENT NOT NULL,
                article text,
                price text);""")
conn.commit()
curs.execute(""" create table if not exists subproduct(
                id integer primary key AUTOINCREMENT NOT NULL,
                art_id text,
                article text);""")
conn.commit()
root = Tk()
root.title("Приложение для Димончика")
root.geometry("300x250")

articleEntry = ttk.Entry()
subArticle1Entry = ttk.Entry()
subArticle2Entry = ttk.Entry()
subArticle3Entry = ttk.Entry()
subArticle4Entry = ttk.Entry()
subArticle5Entry = ttk.Entry()
subArticle6Entry = ttk.Entry()
subArticle7Entry = ttk.Entry()


def btnPostClick():
    curs = conn.cursor()
    curs.execute("INSERT INTO product (article) VALUES (:article);", {"article": articleEntry.get()})
    conn.commit()
    if subArticle1Entry.get() != '':
        insSubproduct(curs.lastrowid, subArticle1Entry)
    if subArticle2Entry.get() != '':
        insSubproduct(curs.lastrowid, subArticle2Entry)
    if subArticle3Entry.get() != '':
        insSubproduct(curs.lastrowid, subArticle3Entry)
    if subArticle4Entry.get() != '':
        insSubproduct(curs.lastrowid, subArticle4Entry)
    if subArticle5Entry.get() != '':
        insSubproduct(curs.lastrowid, subArticle5Entry)
    if subArticle6Entry.get() != '':
        insSubproduct(curs.lastrowid, subArticle6Entry)
    if subArticle7Entry.get() != '':
        insSubproduct(curs.lastrowid, subArticle7Entry)
    articleEntry.delete(0, END)

def btnCalcClick():
    wb = load_workbook('Price.xlsx')
    ws = wb.active
    curs.execute("select id from product where price is null;")
    selectResult = curs.fetchall()
    for resultRecord in selectResult:
        for dbId in resultRecord:
            price = 0.0
            curs.execute("select article, cnt from subproduct where art_id = :id;", {"id": dbId})
            subProductResult = curs.fetchall()
            for subResultRecord in subProductResult:
                subArticle, subCount = subResultRecord
                for excelCell in range(2, 5193):
                    if str(ws.cell(row=excelCell, column=1).value) == str(subArticle):
                        price = price + int(subCount)*float(ws.cell(row=excelCell, column=2).value)
                        break
            curs.execute("update product set price = :pprice where id = :pid", {"pprice": price, "pid": dbId})
            conn.commit()

def insSubproduct(art_id, entry):
    if entry in (subArticle1Entry, subArticle2Entry, subArticle3Entry):
        curs.execute("INSERT INTO subproduct (art_id, article, cnt) VALUES (:art_id, :article, 6);",
                 {"art_id": art_id, "article": entry.get()})
    else:
        curs.execute("INSERT INTO subproduct (art_id, article, cnt) VALUES (:art_id, :article, 1);",
                     {"art_id": art_id, "article": entry.get()})
    conn.commit()
    entry.delete(0, END)

articleEntry.pack(anchor = NW, padx = 6, pady = 6)
subArticle1Entry.pack(anchor = NE, padx = 6, pady = 0)
subArticle2Entry.pack(anchor = NE, padx = 6, pady = 0)
subArticle3Entry.pack(anchor = NE, padx = 6, pady = 0)
subArticle4Entry.pack(anchor = NE, padx = 6, pady = 0)
subArticle5Entry.pack(anchor = NE, padx = 6, pady = 0)
subArticle6Entry.pack(anchor = NE, padx = 6, pady = 0)
subArticle7Entry.pack(anchor = NE, padx = 6, pady = 0)
btnPost = ttk.Button(text = "Post", command = btnPostClick)
btnCalc = ttk.Button(text = "Calculation", command = btnCalcClick)
btnPost.pack(anchor = NW)
btnCalc.pack(anchor = NE)

root.mainloop()




def disconnectDB(con):
    con.close()

