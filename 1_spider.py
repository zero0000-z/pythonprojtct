# -*- coding: GBK -*-
# -*- coding: utf-8 -*-
# author：zhangYi
# python 3.10

import os
import shutil

#  所有文件夹都需存在
startDir = r'C:\Users\Administrator\Desktop\公告附件'  # 指定要爬取的文件夹
newXlsDir = r'C:\Users\Administrator\Desktop\xls'  # 保存excel的文件夹
newDocDir = r'C:\Users\Administrator\Desktop\doc'  # 保存word的文件夹
xlsSuffix = ".xls"
docSuffix = ".doc"

'''
(1） 爬取指定文件夹下所有的excel和word文件并保存到新的文件夹下
'''


# item: 文件名含后缀
# item_path: 文件绝对路径
def search(startDir=startDir, xlsSuffix="", docSuffix=""):
    for item in os.listdir(startDir):
        item_path = os.path.join(startDir, item)
        # 如果文件夹下还有文件夹
        if os.path.isdir(item_path):
            search(item_path, xlsSuffix, docSuffix)
        elif os.path.isfile(item_path):
            # 筛选文件名带"岗位"和"职位"的文件
            if "岗位" in item or "职位" in item:
                if xlsSuffix in item:  # excel
                    xlsDirName = item_path.split("\\")[-2]
                    xlsName = item_path.split("\\")[-1]
                    xlsPath = newXlsDir + "\\" + xlsDirName + "_" + xlsName
                    shutil.copy(item_path, xlsPath)
                    # print(xlsPath)
                if docSuffix in item:  # word
                    docDirName = item_path.split("\\")[-2]
                    docName = item_path.split("\\")[-1]
                    docPath = newDocDir + "\\" + docDirName + "_" + docName
                    shutil.copy(item_path, docPath)
                    # print(docPath)


if __name__ == '__main__':
    search(startDir, xlsSuffix, docSuffix)
