# -*- coding:utf-8 -*-
import os
import re
import shutil
# import win32com.client as win32
import xlrd
from xlwt import *


def list_allfile(path,all_files=[]):
    if os.path.exists(path):
        files=os.listdir(path)
    else:
        print('this path not exist')
    for file in files:
        if os.path.isdir(os.path.join(path,file)):
            list_allfile(os.path.join(path,file),all_files)
        else:
            all_files.append(os.path.join(path,file))
    return all_files


# xlsx转换成xls
def xlsxToxls(filenames):
    count = 0
    for filename in filenames:
        # break
        if '~$' in filename:                # 临时文件跳过
            break
        fname = filename.split('\\')[-1]
        count = count + 1
        print(str(count) + ": " + filename)
        try:
            if filename.endswith(".xlsx"):              # 如果是xlsx文件先转成xls文件
                outfile = os.path.join(outDir,fname.replace('xlsx', 'xls'))
                excel = win32.gencache.EnsureDispatch('Excel.Application')
                wb = excel.Workbooks.Open(filename)
                # xlsx: FileFormat=51
                # xls:  FileFormat=56
                wb.SaveAs(outfile, FileFormat=56)
                wb.Close()
                excel.Application.Quit()
            if filename.endswith(".xls"):
                outfile = os.path.join(outDir, fname)
                shutil.copy(filename, outfile)

        except Exception as ex:
            print("出现如下异常%s"%ex)
            errorfile = os.path.join(errorDir, fname)
            shutil.copy(filename, errorfile)




# 拆分合并单元格
def get_cell_type(sheet, row_index, col_index):
    """既能得到合并单元格也能得到普通单元格"""
    merged = sheet.merged_cells  # 结果：[(1,5,0,1),(5,9,0,1)]
    cell_value = None
    for (rlow, rhigh, clow, chigh) in merged:  # 遍历表格中所有合并单元格位置信息

        # 如果是在合并单元格起始行，起始列，则直接返回值
        if (row_index == rlow and col_index == clow):
            return sheet.cell_value(row_index, col_index)

        # 在合并单元格内，
        if (row_index >= rlow and row_index < rhigh and col_index >= clow and col_index < chigh):  # 行坐标判断
            return sheet.cell_value(rlow, clow)

    # 最终没有匹配到单元格，直接返回索引单元格的值
    return sheet.cell_value(row_index, col_index)



def xlsClean(item_path, cleanDir):
    import pandas as pd
    # count = 0
    # for item in os.listdir(startDir):
    item = re.split(r"\\|/", item_path)[-1]

    # item_path = os.path.join(startDir, item)
    cleanFile = os.path.join(cleanDir, item)
    # data = xlrd.open_workbook(item_path,formatting_info=True)
    data = xlrd.open_workbook(item_path)
    table = data.sheets()[0]
    rows = table.nrows  # 行数
    cols = table.ncols  # 列数
    sheet = data.sheet_by_index(0)
    book = Workbook(encoding='utf-8')
    sh = book.add_sheet('sheet1')

    for i in range(0, rows):
        for j in range(0, cols):
            data1 = get_cell_type(sheet, i, j)
            sh.write(i, j, data1)
    data_df = pd.DataFrame(book)
    print(data_df)
    book.save(cleanFile)

    return 0


if __name__ == '__main__':
    # outDir = r'F:\壁虎爬虫\附件\原数据与效果20220525\new_xls'  # xlsx转xls格式的结果文件
    # errorDir = r'F:\壁虎爬虫\附件\原数据与效果20220525\error_xls'  # xlsx转xls格式出错的文件
    # errorDir2 = r'F:\壁虎爬虫\附件\原数据与效果20220525\error_xls2'  # 拆分合并单元格出错的文件
    # cleanDir = r'F:\壁虎爬虫\附件\原数据与效果20220525\clean_xls'  # 拆分合并单元格的结果文件（最终使用）
    #
    # if not os.path.exists(outDir):
    #     os.mkdir(outDir)
    # if not os.path.exists(errorDir):
    #     os.mkdir(errorDir)
    # if not os.path.exists(errorDir2):
    #     os.mkdir(errorDir2)
    # if not os.path.exists(cleanDir):
    #     os.mkdir(cleanDir)


    # xlrd版本2.0.1

    # xlsx转xls格式，会跳出弹窗，点继续即可
    # filenames = list_allfile(r'E:\工作资料\大数据平台\4.考试报告\1.考前分析\原数据与效果20220525\【原数据】2021附件打包\2021')
    # xlsxToxls(filenames)
    # print("转换done!")

    # 拆分合并单元格
    # item_path=r"D:\关键词提取\原始数据\1\4\4dbd728a2624407a.xlsx"
    item_path = r"D:\关键词提取\原始数据\1\4\9b2b6ac418dca47d.xls"
    cleanDir = r'D:\关键词提取\处理数据\xls_clean'
    xlsClean(item_path, cleanDir)
    print("拆分单元格done！")



