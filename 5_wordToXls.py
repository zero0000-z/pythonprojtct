# -*- coding: GBK -*-
# -*- coding: utf-8 -*-
# author：zhangYi
# python 3.10

import win32com
from win32com.client import Dispatch
from docx import Document
import pandas as pd
import os
import shutil

# 所有文件夹都需存在
startDir = r'C:\Users\Administrator\Desktop\doc'  # 对应（1）中保存word的文件夹路径
docToDocxDir = r'C:\Users\Administrator\Desktop\docToDocx'  # doc转docx时，新docx文件存放的目录
cleanDir = r'C:\Users\Administrator\Desktop\docToXls'  # 保存excel的文件夹
errorDoc = r'C:\Users\Administrator\Desktop\errorDoc'  # 保存错误的doc，一般是里面不是表格

'''
(5） 将word转为xlsx
'''


#  **如果遇到加密的word文档，手动点击桌面弹窗的取消
def wordToXls(startDir=startDir, cleanDir=cleanDir):
    count = 0
    for item in os.listdir(startDir):
        try:
            word = os.path.join(startDir, item)
            if item.split('.')[-1] == "doc":
                wd = win32com.client.DispatchEx('Word.Application')
                # 后台运行
                wd.Visible = 0
                wd.DisplayAlerts = 0
                doc = wd.Documents.Open(word)
                doc.SaveAs(docToDocxDir + "\\" + item + r"x", 12)  # 12表示docx格式
                doc.Close()
                #  退出后台的进程
                wd.Quit()
                word = docToDocxDir + "\\" + item + r"x"
            doc = Document(word)
            excel = cleanDir + "\\" + word.split("\\")[-1].split(".doc")[-2] + ".xlsx"
            count = count + 1

            print(count, ": ", excel)

            xls = pd.ExcelWriter(excel)  # 用来写入 excel
            tables = doc.tables  # word 中所有 tables
            for i, tb in enumerate(tables):
                mat = []  # 用 list 套 list 的方法装二维表格内容
                for r in range(0, len(tb.rows)):
                    row = []
                    for c in range(0, len(tb.columns)):
                        cell = tb.cell(r, c)
                        txt = cell.text if cell.text != '' else ' '  # 无内容用空格占位
                        row.append(txt)
                    mat.append(row)

                # 用 mat 创建 DataFrame
                df = pd.DataFrame(mat)
                # print(df)
                # DataFrame 写入 excel 中的某张 sheet
                # 并且不要首列 index 和首行的 header（默认会有，比如数字标号）
                df.to_excel(xls, sheet_name='sheet1', index=False, header=False)

            xls.save()
            xls.close()
        except:
            shutil.copy(word, errorDoc)


# word不合法它的excel还是会被创建，内容为空，需要删除
def deleteErrXls():
    print("正在删除不合法的excel")
    for item in os.listdir(errorDoc):
        path = cleanDir + "\\" + item.split(".docx")[-2] + ".xlsx"
        try:
            os.remove(path)
        except:
            print(path, " :不存在")
    print("运行结束！")


if __name__ == '__main__':
    wordToXls(startDir, cleanDir)
    deleteErrXls()
