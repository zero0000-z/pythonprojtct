# -*- coding:utf-8 -*-


import os
import shutil
import win32com.client as win32


# 输入目录
inputdir = r'F:\壁虎爬虫\附件\extract\xls'
# 输出目录
outputdir1 = r'F:\壁虎爬虫\附件\extract\new_xls'
outputdir2 = r'F:\壁虎爬虫\附件\extract\zip'

if not os.path.exists(outputdir1):
    os.mkdir(outputdir1)
if not os.path.exists(outputdir2):
    os.mkdir(outputdir2)

count = 0

# 三个参数：父目录；所有文件夹名（不含路径）；所有文件名
for parent, dirnames, filenames in os.walk(inputdir):
    for fn in filenames:
        count = count + 1
        try:
            # if fn.split('.')[-1] == "xlsx":
            filedir = os.path.join(parent, fn)
            outputfile = os.path.join(outputdir1, fn.replace('xlsx', 'xls'))
            print(str(count) + ": " + outputfile)
            excel = win32.gencache.EnsureDispatch('Excel.Application')
            wb = excel.Workbooks.Open(filedir)
            # xlsx: FileFormat=51
            # xls:  FileFormat=56
            wb.SaveAs(outputfile, FileFormat=56)
            wb.Close()
            excel.Application.Quit()
            # if fn.split('.')[-1] == "xls":
            #     item_path = os.path.join(inputdir,fn)
            #     xlsPath = os.path.join(outputdir2,fn)
            #     print(str(count) + ": " + xlsPath)
            #     shutil.copy(item_path, xlsPath)
        except: 
            item_path = os.path.join(inputdir,fn)
            xlsPath = os.path.join(outputdir2, fn.replace('xlsx', 'doc').replace('xls', 'doc'))
            print(str(count) + ": " + xlsPath)
            shutil.copy(item_path, xlsPath)
            print("11")

print("完成！")


