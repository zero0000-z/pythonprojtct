# -*- coding: GBK -*-
# -*- coding: utf-8 -*-
# author：zhangYi
# python 3.10

import xlrd
from xlwt import *
import os
import shutil

# 所有文件夹都需存在
startDir = r'C:\Users\Administrator\Desktop\xls'  # 对应（1）中excel保存的路径
cleanDir = r'C:\Users\Administrator\Desktop\xls_clean'  # 获取数据后文件保存的路径
errTxt = r"C:\Users\Administrator\Desktop\errClean.txt"  # 记录不符合的excel文件
errXls = r"C:\Users\Administrator\Desktop\errXls"  # 保存出错的文件
cleanFile = ''
xlrd.Book.encoding = "utf-8"

'''
(3） 按字段名获取数据
'''


# xlrd.biffh.XLRDError: Excel xlsx file; not supported 执行下面的pip代码
# pip3 install xlrd==1.2.0
def xlsClean(startDir=startDir, cleanDir=cleanDir, errTxt=errTxt):
    count = 0
    for item in os.listdir(startDir):
        try:
            item_path = os.path.join(startDir, item)
            count += 1
            print(count, ":", item_path)
            announceId = item.split("_")[-2]
            cleanFile = cleanDir + "\\" + item
            data = xlrd.open_workbook(item_path)
            table = data.sheets()[0]
            rows = table.nrows  # 行数
            cols = table.ncols  # 列数
            # print(rows, cols)
            sheet = data.sheet_by_index(0)
            book = Workbook(encoding='utf-8')
            sh = book.add_sheet('sheet1')

            countCharge = 0
            countCompanyName = 0
            countCompanyCode = 0
            countCompanyType = 0
            countDepartment = 0
            countDepartmentCode = 0
            countPostName = 0
            countPostCode = 0
            countPostType = 0
            countPostLevel = 0
            countPostDesc = 0
            countRequirement = 0
            countOther = 0
            countEmployCounts = 0
            countCandidate = 0
            countPersonType = 0
            countEmployMethod = 0
            countFundsType = 0
            countMajor = 0
            countMajorCode = 0
            countEducation = 0
            countDegree = 0
            countAge = 0
            countGender = 0
            countExperience = 0
            countHouseHold = 0
            countNation = 0
            countPay = 0
            countWorkAddress = 0
            countExamMethod = 0
            countInterviewType = 0
            countInterviewRatio = 0
            countPhone = 0
            countEmail = 0
            countRemark = 0

            if rows >= 4:
                row = 4
            else:
                row = rows
            for i in range(0, row):
                for j in range(0, cols):
                    temp = sheet.cell(i, j)
                    # 去掉含空格的字符串的空格
                    if temp != "":
                        data = str(temp.value).replace(" ", "")
                    else:
                        data = str(temp.value)
                    if '表' not in str(data):
                        if countCharge == 0:
                            if '主管部门' in str(data):
                                countCharge += 1
                                chargeRow = i
                                chargeCol = j
                        if countCompanyName == 0 or countCompanyCode == 0 or countCompanyType == 0:
                            if '单位' in str(data):
                                if '代码' in str(data):
                                    countCompanyCode += 1
                                    companyCodeRow = i
                                    companyCodeCol = j
                                elif '类' in str(data) or '性质' in str(data):
                                    countCompanyType += 1
                                    companyTypeRow = i
                                    companyTypeCol = j
                                else:
                                    if '地' not in str(data):
                                        countCompanyName += 1
                                        companyNameRow = i
                                        companyNameCol = j
                        if countDepartment == 0 or countDepartmentCode == 0:
                            if '部门' in str(data):
                                if '代码' in str(data):
                                    countDepartmentCode += 1
                                    DepartmentCodeRow = i
                                    DepartmentCodeCol = j
                                else:
                                    countDepartment += 1
                                    DepartmentRow = i
                                    DepartmentCol = j
                        if countPostName == 0:
                            if '岗位名称' in str(data) or '招聘职位' in str(data) or '管理岗位' in str(data) or str(data) in [
                                "岗位"] or '招聘岗位' in str(data):
                                countPostName += 1
                                postNameRow = i
                                postNameCol = j
                        if countPostCode == 0:
                            if '岗位代码' in str(data) or '职位代码' in str(data):
                                countPostCode += 1
                                postCodeRow = i
                                postCodeCol = j
                        if countPostType == 0:
                            if '岗位类型' in str(data) or '岗位类别' in str(data) or '招聘类别' in str(data):
                                countPostType += 1
                                postTypeRow = i
                                postTypeCol = j
                        if countPostLevel == 0:
                            if '等级' in str(data):
                                countPostLevel += 1
                                postLevelRow = i
                                postLevelCol = j
                        if countPostDesc == 0:
                            if '岗位描述' in str(data) or '岗位职责' in str(data) or '工作内容' in str(data):
                                countPostDesc += 1
                                postDescRow = i
                                postDescCol = j
                        if countOther == 0 or countRequirement == 0:
                            if '其他' in str(data):
                                countOther += 1
                                otherRow = i
                                otherCol = j
                            else:
                                if '条件' in str(data) or '资格' in str(data) or '岗位要求' in str(data) or '任职要求' in str(
                                        data) or '职位要求' in str(data):
                                    countRequirement += 1
                                    requirementRow = i
                                    requirementCol = j
                        if countEmployCounts == 0:
                            if '数' in str(data) or '计划' in str(data) or '名额' in str(data):
                                if '合计' not in str(data) and '共' not in str(data):
                                    countEmployCounts += 1
                                    employCountsRow = i
                                    employCountsCol = j
                        if countCandidate == 0:
                            if '招聘对象' in str(data) or '招聘范围' in str(data):
                                countCandidate += 1
                                candidateRow = i
                                candidateCol = j
                        if countPersonType == 0:
                            if '人员类型' in str(data):
                                countPersonType += 1
                                personTypeRow = i
                                personTypeCol = j
                        if countEmployMethod == 0:
                            if '方式' in str(data):
                                countEmployMethod += 1
                                employMethodRow = i
                                employMethodCol = j
                        if countFundsType == 0:
                            if '经费' in str(data):
                                countFundsType += 1
                                fundsTypeRow = i
                                fundsTypeCol = j
                        if countMajor == 0 or countMajorCode == 0:
                            if '专业' in str(data):
                                if '代码' in str(data):
                                    countMajorCode += 1
                                    majorCodeRow = i
                                    majorCodeCol = j
                                else:
                                    countMajor += 1
                                    majorRow = i
                                    majorCol = j
                        if countEducation == 0:
                            if '学历' in str(data):
                                countEducation += 1
                                educationRow = i
                                educationCol = j
                        if countDegree == 0:
                            if '学位' in str(data):
                                countDegree += 1
                                degreeRow = i
                                degreeCol = j
                        if countAge == 0:
                            if '年龄' in str(data):
                                countAge += 1
                                ageRow = i
                                ageCol = j
                        if countGender == 0:
                            if '性别' in str(data):
                                countGender += 1
                                genderRow = i
                                genderCol = j
                        if countExperience == 0:
                            if '经历' in str(data) or '经验' in str(data):
                                countExperience += 1
                                experienceRow = i
                                experienceCol = j
                        if countHouseHold == 0:
                            if '户籍' in str(data):
                                countHouseHold += 1
                                houseHoldRow = i
                                houseHoldCol = j
                        if countNation == 0:
                            if '名族' in str(data):
                                countNation += 1
                                nationRow = i
                                nationCol = j
                        if countPay == 0:
                            if '酬' in str(data):
                                countPay += 1
                                payRow = i
                                payCol = j
                        if countWorkAddress == 0:
                            if '地址' in str(data) or '地点' in str(data) or '位置' in str(data):
                                countWorkAddress += 1
                                workAddressRow = i
                                workAddressCol = j
                        if countExamMethod == 0:
                            if '考试' in str(data):
                                if '类' not in str(data) or '科目' not in str(data):
                                    countExamMethod += 1
                                    examMethodRow = i
                                    examMethodCol = j
                        if countInterviewRatio == 0 or countInterviewType == 0:
                            if '面试' in str(data):
                                if '比' in str(data):
                                    countInterviewRatio += 1
                                    interviewRatioRow = i
                                    interviewRatioCol = j
                                else:
                                    countInterviewType += 1
                                    interviewTypeRow = i
                                    interviewTypeCol = j
                        if countPhone == 0:
                            if '电话' in str(data) or '联系' in str(data):
                                countPhone += 1
                                phoneRow = i
                                phoneCol = j
                        if countEmail == 0:
                            if '邮箱' in str(data):
                                countEmail += 1
                                emailRow = i
                                emailCol = j
                        if countRemark == 0:
                            if '备注' in str(data):
                                countRemark += 1
                                remarkRow = i
                                remarkCol = j

            sh.write(0, 0, '公告id')
            sh.write(0, 1, "主管部门")
            sh.write(0, 2, '招聘单位')
            sh.write(0, 3, "单位代码")
            sh.write(0, 4, "单位类型")
            sh.write(0, 5, "招聘部门")
            sh.write(0, 6, "部门代码")
            sh.write(0, 7, "招聘岗位")
            sh.write(0, 8, "岗位代码")
            sh.write(0, 9, "岗位类别")
            sh.write(0, 10, "岗位等级")
            sh.write(0, 11, "岗位描述")
            sh.write(0, 12, "招聘要求")
            sh.write(0, 13, "其他要求")
            sh.write(0, 14, "招聘人数")
            sh.write(0, 15, "招聘对象")
            sh.write(0, 16, "人员类型")
            sh.write(0, 17, "招聘方式")
            sh.write(0, 18, "经费性质")
            sh.write(0, 19, "专业要求")
            sh.write(0, 20, "专业代码")
            sh.write(0, 21, "学历要求")
            sh.write(0, 22, "学位要求")
            sh.write(0, 23, "年龄要求")
            sh.write(0, 24, "性别要求")
            sh.write(0, 25, "工作经历要求")
            sh.write(0, 26, "户籍要求")
            sh.write(0, 27, "名族要求")
            sh.write(0, 28, "薪酬")
            sh.write(0, 29, "工作地点")
            sh.write(0, 30, "考试方式及成绩计算")
            sh.write(0, 31, "面试方式")
            sh.write(0, 32, "面试入围比例")
            sh.write(0, 33, "联系电话")
            sh.write(0, 34, "邮箱地址")
            sh.write(0, 35, "备注")

            # 根据位置获取单元格下面的内容
            if ('chargeRow' in dir()):
                for i in range(1, rows - chargeRow):
                    data = sheet.cell(i + chargeRow, chargeCol)
                    if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 1, data.value)
                del (chargeRow, chargeCol)
            if ('companyNameRow' in dir()):
                for i in range(1, rows - companyNameRow):
                    data = sheet.cell(i + companyNameRow, companyNameCol)
                    if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 2, data.value)
                del (companyNameRow, companyNameCol)
            if ('companyCodeRow' in dir()):
                for i in range(1, rows - companyCodeRow):
                    data = sheet.cell(i + companyCodeRow, companyCodeCol)
                    if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 3, data.value)
                del (companyCodeRow, companyCodeCol)
            if ('companyTypeRow' in dir()):
                for i in range(1, rows - companyTypeRow):
                    data = sheet.cell(i + companyTypeRow, companyTypeCol)
                    if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 4, data.value)
                del (companyTypeRow, companyTypeCol)
            if ('DepartmentRow' in dir()):
                for i in range(1, rows - DepartmentRow):
                    data = sheet.cell(i + DepartmentRow, DepartmentCol)
                    if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 5, data.value)
                del (DepartmentRow, DepartmentCol)
            if ('DepartmentCodeRow' in dir()):
                for i in range(1, rows - DepartmentCodeRow):
                    data = sheet.cell(i + DepartmentCodeRow, DepartmentCodeCol)
                    if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 6, data.value)
                del (DepartmentCodeRow, DepartmentCodeCol)
            if ('postNameRow' in dir()):
                for i in range(1, rows - postNameRow):
                    data = sheet.cell(i + postNameRow, postNameCol)
                    if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 7, data.value)
                del (postNameRow, postNameCol)
            if ('postCodeRow' in dir()):
                for i in range(1, rows - postCodeRow):
                    data = sheet.cell(i + postCodeRow, postCodeCol)
                    if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 8, data.value)
                del (postCodeRow, postCodeCol)
            if ('postTypeRow' in dir()):
                for i in range(1, rows - postTypeRow):
                    data = sheet.cell(i + postTypeRow, postTypeCol)
                    if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 9, data.value)
                del (postTypeRow, postTypeCol)
            if ('postLevelRow' in dir()):
                for i in range(1, rows - postLevelRow):
                    data = sheet.cell(i + postLevelRow, postLevelCol)
                    if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 10, data.value)
                del (postLevelRow, postLevelCol)
            if ('postDescRow' in dir()):
                for i in range(1, rows - postDescRow):
                    data = sheet.cell(i + postDescRow, postDescCol)
                    if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 11, data.value)
                del (postDescRow, postDescCol)
            if ('requirementRow' in dir()):
                for i in range(1, rows - requirementRow):
                    data = sheet.cell(i + requirementRow, requirementCol)
                    if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 12, data.value)
                del (requirementRow, requirementCol)
            if ('otherRow' in dir()):
                for i in range(1, rows - otherRow):
                    data = sheet.cell(i + otherRow, otherCol)
                    if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 13, data.value)
                del (otherRow, otherCol)
            if ('employCountsRow' in dir()):
                for i in range(1, rows - employCountsRow):
                    data = sheet.cell(i + employCountsRow, employCountsCol)
                    if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 14, data.value)
                del (employCountsRow, employCountsCol)
            if ('candidateRow' in dir()):
                for i in range(1, rows - candidateRow):
                    data = sheet.cell(i + candidateRow, candidateCol)
                    if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 15, data.value)
                del (candidateRow, candidateCol)
            if ('personTypeRow' in dir()):
                for i in range(1, rows - personTypeRow):
                    data = sheet.cell(i + personTypeRow, personTypeCol)
                    if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 16, data.value)
                del (personTypeRow, personTypeCol)
            if ('employMethodRow' in dir()):
                for i in range(1, rows - employMethodRow):
                    data = sheet.cell(i + employMethodRow, employMethodCol)
                    if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 17, data.value)
                del (employMethodRow, employMethodCol)
            if ('fundsTypeRow' in dir()):
                for i in range(1, rows - fundsTypeRow):
                    data = sheet.cell(i + fundsTypeRow, fundsTypeCol)
                    if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 18, data.value)
                del (fundsTypeRow, fundsTypeCol)
            if ('majorRow' in dir()):
                for i in range(1, rows - majorRow):
                    data = sheet.cell(i + majorRow, majorCol)
                    if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 19, data.value)
                del (majorRow, majorCol)
            if ('majorCodeRow' in dir()):
                for i in range(1, rows - majorCodeRow):
                    data = sheet.cell(i + majorCodeRow, majorCodeCol)
                    if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 20, data.value)
                del (majorCodeRow, majorCodeCol)
            if ('educationRow' in dir()):
                for i in range(1, rows - educationRow):
                    data = sheet.cell(i + educationRow, educationCol)
                    if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 21, data.value)
                del (educationRow, educationCol)
            if ('degreeRow' in dir()):
                for i in range(1, rows - degreeRow):
                    data = sheet.cell(i + degreeRow, degreeCol)
                    if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 22, data.value)
                del (degreeRow, degreeCol)
            if ('ageRow' in dir()):
                for i in range(1, rows - ageRow):
                    data = sheet.cell(i + ageRow, ageCol)
                    if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 23, data.value)
                del (ageRow, ageCol)
            if ('genderRow' in dir()):
                for i in range(1, rows - genderRow):
                    data = sheet.cell(i + genderRow, genderCol)
                    if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 24, data.value)
                del (genderRow, genderCol)
            if ('experienceRow' in dir()):
                for i in range(1, rows - experienceRow):
                    data = sheet.cell(i + experienceRow, experienceCol)
                    if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 25, data.value)
                del (experienceRow, experienceCol)
            if ('houseHoldRow' in dir()):
                for i in range(1, rows - houseHoldRow):
                    data = sheet.cell(i + houseHoldRow, houseHoldCol)
                    if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 26, data.value)
                del (houseHoldRow, houseHoldCol)
            if ('nationRow' in dir()):
                for i in range(1, rows - nationRow):
                    data = sheet.cell(i + nationRow, nationCol)
                    if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 27, data.value)
                del (nationRow, nationCol)
            if ('payRow' in dir()):
                for i in range(1, rows - payRow):
                    data = sheet.cell(i + payRow, payCol)
                    if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 28, data.value)
                del (payRow, payCol)
            if ('workAddressRow' in dir()):
                for i in range(1, rows - workAddressRow):
                    data = sheet.cell(i + workAddressRow, workAddressCol)
                    if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 29, data.value)
                del (workAddressRow, workAddressCol)
            if ('examMethodRow' in dir()):
                for i in range(1, rows - examMethodRow):
                    data = sheet.cell(i + examMethodRow, examMethodCol)
                    if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 30, data.value)
                del (examMethodRow, examMethodCol)
            if ('interviewTypeRow' in dir()):
                for i in range(1, rows - interviewTypeRow):
                    data = sheet.cell(i + interviewTypeRow, interviewTypeCol)
                    if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 31, data.value)
                del (interviewTypeRow, interviewTypeCol)
            if ('interviewRatioRow' in dir()):
                for i in range(1, rows - interviewRatioRow):
                    data = sheet.cell(i + interviewRatioRow, interviewRatioCol)
                    if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 32, data.value)
                del (interviewRatioRow, interviewRatioCol)
            if ('phoneRow' in dir()):
                for i in range(1, rows - phoneRow):
                    data = sheet.cell(i + phoneRow, phoneCol)
                    if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 33, data.value)
                del (phoneRow, phoneCol)
            if ('emailRow' in dir()):
                for i in range(1, rows - emailRow):
                    data = sheet.cell(i + emailRow, emailCol)
                    if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 34, data.value)
                del (emailRow, emailCol)
            if ('remarkRow' in dir()):
                for i in range(1, rows - remarkRow):
                    data = sheet.cell(i + remarkRow, remarkCol)
                    if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 35, data.value)
                del (remarkRow, remarkCol)

            book.save(cleanFile)

            dataClean = xlrd.open_workbook(cleanFile)
            tableClean = dataClean.sheets()[0]
            cleanRows = tableClean.nrows  # 行数
            if ('announceId' in dir()):
                for i in range(1, cleanRows):
                    sh.write(i, 0, announceId)
                del (announceId)

            book.save(cleanFile)



        except:
            with open(errTxt, "a") as f:
                print(item_path, file=f)
            shutil.copy(item_path, errXls)

    print("运行结束！")


if __name__ == '__main__':
    xlsClean(startDir, cleanDir, errTxt)
