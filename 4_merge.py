# -*- coding: GBK -*-
# -*- coding: utf-8 -*-
# author：zhangYi
# python 3.10

import pandas as pd
import os
import time

dir = r'F:\壁虎爬虫\附件\extract\xls_clean'  # 对应（3）获取数据后文件保存的路径
xls = r'F:\壁虎爬虫\附件\extract\marge\excel合并结果.xlsx'  # 合并的excel的路径

# ImportError: Pandas requires version '2.0.1' or newer of 'xlrd' (version '1.2.0' currently installed).
# pip install --upgrade xlrd
'''
(4） 合并excel数据
合并后再excel表最后添加一列序号，作为主键，开始-》排序-》序列-》设置步长和终止值

注： 数据库里面是数据为手动导入excel，一共78万条数据最后成功导入的只有64万条
'''

#  所有文件夹都需存在
start_time = time.time()

DFs = []

count = 0
for root, dirs, files in os.walk(dir):  # 第一个为起始路径，第二个为起始路径下的文件夹，第三个是起始路径下的文件。
    for file in files:
        count += 1
        file_path = os.path.join(root, file)  # 将路径名和文件名组合成一个完整路径
        df = pd.read_excel(file_path)  # excel转换成DataFrame
        print(count, ":", file_path)
        DFs.append(df)

alldata = pd.concat(DFs)  # sort='False'

print("正在合成excel，请耐心等待")
alldata.to_excel(xls, index=False)
end_time = time.time()
times = round(end_time - start_time, 2)
print('合并完成，耗时{}秒'.format(times))
