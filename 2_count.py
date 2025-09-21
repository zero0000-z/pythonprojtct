# -*- coding: GBK -*-
# -*- coding: utf-8 -*-
# author：zhangYi
# python 3.10

import xlrd
from xlwt import *
import os
import pandas as pd
import xlsxwriter

startDir = r'F:\壁虎爬虫\附件\extract\xls2'  # 对应(1)里面保存excel的文件夹
#  下面绝对路径里面的"字段优化"文件夹需要手动创建
writeXls = r'F:\壁虎爬虫\附件\extract\字段优化\（1）所有符合条件的字段.xlsx'
errTxt = r'F:\壁虎爬虫\附件\extract\字段优化\err.txt'  # 记录出错文件的绝对路径
countCsv = r'F:\壁虎爬虫\附件\extract\字段优化\（2）字段统计.csv'  # 统计字段次数
countXls = r'F:\壁虎爬虫\附件\extract\字段优化\（2）字段统计.xlsx'  # 统计字段次数
cleanXls = r'F:\壁虎爬虫\附件\extract\字段优化\（3）字段分类.xlsx'  # 字段分类

'''
（2） 字段优化
先把模糊匹配的字段都写到excel里面，再统计里面各字段出现的次数，对字段进行分类
'''


# 模糊记录字段
def field(startDir=startDir):
    xlsBook = Workbook(encoding='utf-8')
    xlsSh = xlsBook.add_sheet('sheet1')
    xlsSh.write(0, 0, "统计")
    xlsBook.save(writeXls)
    xlsData = xlrd.open_workbook(writeXls)
    xlsTable = xlsData.sheets()[0]
    xlsRows = xlsTable.nrows
    newRows = xlsRows - 1
    count = 0
    for item in os.listdir(startDir):
        try:
            item_path = os.path.join(startDir, item)
            count += 1
            print(count, ":", item_path)
            data = xlrd.open_workbook(item_path)
            table = data.sheets()[0]
            rows = table.nrows  # 行数
            cols = table.ncols  # 列数
            sheet = data.sheet_by_index(0)

            # 读取前4行的数据，后面的行作为字段的概率太小，减少时间
            if rows >= 5:
                row = 5
            else:
                row = rows
            for i in range(0, row):
                for j in range(0, cols):
                    temp = sheet.cell(i, j)
                    # 去掉字符串里面的空格
                    if temp != "":
                        data = str(temp.value).replace(" ", "")
                    else:
                        data = str(temp.value)
                    if '招聘' in str(data):
                        newRows += 1
                        xlsSh.write(newRows, 0, data)
                    if '单位' in str(data):
                        newRows += 1
                        xlsSh.write(newRows, 0, data)
                    if '部门' in str(data):
                        newRows += 1
                        xlsSh.write(newRows, 0, data)
                    if '要求' in str(data):
                        newRows += 1
                        xlsSh.write(newRows, 0, data)
                    if '专业' in str(data):
                        newRows += 1
                        xlsSh.write(newRows, 0, data)
                    if '岗位' in str(data):
                        newRows += 1
                        xlsSh.write(newRows, 0, data)
                    if '科目' in str(data):
                        newRows += 1
                        xlsSh.write(newRows, 0, data)
                    if '代码' in str(data):
                        newRows += 1
                        xlsSh.write(newRows, 0, data)
                    if '名称' in str(data):
                        newRows += 1
                        xlsSh.write(newRows, 0, data)
                    if '条件' in str(data):
                        newRows += 1
                        xlsSh.write(newRows, 0, data)
                    if '面试' in str(data):
                        newRows += 1
                        xlsSh.write(newRows, 0, data)
                    if '考试' in str(data):
                        newRows += 1
                        xlsSh.write(newRows, 0, data)
                    if '工作' in str(data):
                        newRows += 1
                        xlsSh.write(newRows, 0, data)
                    if '类型' in str(data):
                        newRows += 1
                        xlsSh.write(newRows, 0, data)

            xlsBook.save(writeXls)
        except Exception as ex:
            print("出现如下异常%s"%ex)
            with open(errTxt, "a") as f:
                print(item_path, file=f)


# 统计字段保存到csv，再转xlsx
# pd读到xls数据不完整，所以先存csv
def count(writeXls=writeXls):
    print("正在统计字段数")
    data = pd.read_excel(writeXls)
    pd.set_option("display.max_rows", None)
    d = data['统计'].value_counts()
    d.to_csv(countCsv, mode='a')

    df = pd.read_csv(countCsv, encoding='utf-8')
    df.to_excel(countXls, engine='xlsxwriter', index=False, encoding='utf-8')
    print("统计完毕")


def display():
    data = xlrd.open_workbook(countXls)
    table = data.sheets()[0]
    rows = table.nrows  # 行数
    cols = table.ncols  # 列数
    sheet = data.sheet_by_index(0)
    book = Workbook(encoding='utf-8')
    sh = book.add_sheet('sheet1')

    sh.write(0, 0, '岗位')
    sh.write(0, 2, "招聘")
    sh.write(0, 4, "单位")
    sh.write(0, 6, '部门')
    sh.write(0, 8, '要求')
    sh.write(0, 10, '专业')
    sh.write(0, 12, '类型')
    sh.write(0, 14, '科目')
    sh.write(0, 16, '代码')
    sh.write(0, 18, '名称')
    sh.write(0, 20, '条件')
    sh.write(0, 22, '面试')
    sh.write(0, 24, '考试')
    sh.write(0, 26, '工作')

    countPost = 0
    countType = 0
    countRecruit = 0
    countUnit = 0
    countDept = 0
    countRequirement = 0
    countSubject = 0
    countMajor = 0
    countCode = 0
    countName = 0
    countCondition = 0
    countInterview = 0
    countExamination = 0
    countWork = 0
    for i in range(0, rows):
        data = sheet.cell(i, 0)
        print(data.value)
        if '岗位' in data.value:
            countPost += 1
            sh.write(countPost, 0, data.value)
            sh.write(countPost, 1, sheet.cell_value(i, 1))
        if '招聘' in data.value:
            countRecruit += 1
            sh.write(countRecruit, 2, data.value)
            sh.write(countRecruit, 3, sheet.cell_value(i, 1))
        if '单位' in data.value:
            countUnit += 1
            sh.write(countUnit, 4, data.value)
            sh.write(countUnit, 5, sheet.cell_value(i, 1))
        if '部门' in data.value:
            countDept += 1
            sh.write(countDept, 6, data.value)
            sh.write(countDept, 7, sheet.cell_value(i, 1))
        if '要求' in data.value:
            countRequirement += 1
            sh.write(countRequirement, 8, data.value)
            sh.write(countRequirement, 9, sheet.cell_value(i, 1))
        if '专业' in data.value:
            countMajor += 1
            sh.write(countMajor, 10, data.value)
            sh.write(countMajor, 11, sheet.cell_value(i, 1))
        if '类型' in data.value:
            countType += 1
            sh.write(countType, 12, data.value)
            sh.write(countType, 13, sheet.cell_value(i, 1))
        if '科目' in data.value:
            countSubject += 1
            sh.write(countSubject, 14, data.value)
            sh.write(countSubject, 15, sheet.cell_value(i, 1))
        if '代码' in data.value:
            countCode += 1
            sh.write(countCode, 16, data.value)
            sh.write(countCode, 17, sheet.cell_value(i, 1))
        if '名称' in data.value:
            countName += 1
            sh.write(countName, 18, data.value)
            sh.write(countName, 19, sheet.cell_value(i, 1))
        if '条件' in data.value:
            countCondition += 1
            sh.write(countCondition, 20, data.value)
            sh.write(countCondition, 21, sheet.cell_value(i, 1))
        if '面试' in data.value:
            countInterview += 1
            sh.write(countInterview, 22, data.value)
            sh.write(countInterview, 23, sheet.cell_value(i, 1))
        if '考试' in data.value:
            countExamination += 1
            sh.write(countExamination, 24, data.value)
            sh.write(countExamination, 25, sheet.cell_value(i, 1))
        if '工作' in data.value:
            countWork += 1
            sh.write(countWork, 26, data.value)
            sh.write(countWork, 27, sheet.cell_value(i, 1))

        book.save(cleanXls)

    print("运行结束")


'''
先执行field()和count()函数之后注释掉这两个函数，执行display()函数
count()和display()所需的版本冲突，运行时先按"alt"+"f12"输入对应的pip命令
'''
if __name__ == '__main__':
    field(startDir)
    # ImportError: Pandas requires version '2.0.1' or newer of 'xlrd' (version '1.2.0' currently installed)
    # pip install --upgrade xlrd
    count(writeXls)

    # xlrd.biffh.XLRDError: Excel xlsx file; not supported
    # pip3 install xlrd==1.2.0   'xlrd==1.2.0'不能有空格

    # display()
