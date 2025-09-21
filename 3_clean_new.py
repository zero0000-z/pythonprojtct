# -*- coding:utf-8 -*-

import xlrd
from xlwt import *
import os
import re
import shutil

# 所有文件夹都需存在
startDir = r'F:\壁虎爬虫\附件\extract\new_xls'  # 对应（1）中excel保存的路径
cleanDir = r'F:\壁虎爬虫\附件\extract\xls_clean'  # 获取数据后文件保存的路径
errTxt = r"F:\壁虎爬虫\附件\extract\errClean.txt"  # 记录不符合的excel文件
errXls = r"F:\壁虎爬虫\附件\extract\errXls"  # 保存出错的文件
cleanFile = ''
xlrd.Book.encoding = "utf-8"

'''
(3） 按字段名获取数据
'''

isMerged = 0         # 标识是否是合并单元格，0否，1是
# 对应关系

zgbm=["主管部门", "主管部门", "主管单位", "招聘单位主管部门", "主管单位名称", "主管部门单位", "招聘主管单位", "主管部门名称", "选调入单位主管部门", "地区主管部门", "招聘单位主管单位", "招聘单位主管部门名称", "主管局", "招考单位名称", "所属主管部门", "招考单位主管部门名称", "所属部门", "招聘主管部门", "行政主管部门", "业务主管部门", "招考单位主管部门", "主管单位或区县", "主管部门名称厅局", "事业单位主管部门", "用人单位单位全称", "单位主管部门", "引进单位主管部门", "考调单位主管部门", "主管部门厅局", "主管部门举办单位", "主管部门及网址", "主管部门县区", "招聘主管单位名称", "主管单位或者区县", "用人单位或主管单位", "招聘单位主管局", "隶属单位", "选调聘主管部门", "主管部门全称", "行政主管部门名称", "主管代管部门", "遴选单位主管部门", "主管机关"]
zpdw=["招聘单位", "招聘单位", "单位名称", "具体用人单位", "事业单位名称", "选调单位", "用人单位", "招聘单位名称", "单位", "用人单位名称", "招考单位", "学校", "考核招聘单位", "事业单位", "拟聘学系", "招聘单位单位全称", "选调入单位名称", "用人单位全称", "招录单位", "招聘单位及总数", "选聘单位", "招聘单位及岗位简介", "所属事业单位", "引进单位", "招聘单位及类别", "进人单位", "学校名称", "设岗单位", "招聘聘单位", "引进单位名称", "需求单位", "引才单位", "招聘学校", "招录机关", "具体招聘单位", "聘用单位", "招聘单位全称", "招录单位名称", "拟聘研究所及中心", "遴选单位", "街道名称", "用人科室单位", "招聘事业单位", "事业单位名称全称", "人才引进单位", "招聘单位及咨询电话", "选调机关", "招聘部门学院", "选调单位名称", "录用单位", "考录单位", "招聘单位及人数", "选调聘单位", "招聘单位和岗位名称", "考聘单位", "招聘事业单位名称", "报考单位", "引进人才单位全称", "考调单位", "引进单位全称", "需求单位名称", "应聘单位", "用人单位部门", "招聘学校名称", "设岗机构", "招聘学校名称全称", "招聘单位及地址", "引进学校名称", "申报单位", "引才单位名称", "设岗乡镇及学校", "医院名称", "事业用人单位", "招聘单位规范名称", "选聘学校", "引进人才单位", "招聘选聘单位", "招聘单位单位性质", "聘用学校", "遴选选调单位名称", "学校单位", "选岗单位", "单位名称全称", "单位全称", "聘用单位名称", "招聘机关", "选调单位全称", "遴选职位名称", "遴选机关", "招聘岗位所属招聘单位", "单位名称及联系方式", "需求岗位所属机构名称", "拟选聘单位名称", "招聘单位及单位地址", "学校名称规范全称", "招聘单位及招聘人数"]
zpbm=["招聘部门", "招聘部门", "科室", "部门", "用人部门", "需求科室", "学院", "教学单位", "部门名称", "学院部", "招聘学院", "所在部门", "学院部门名称", "招聘院系", "招聘科室", "工作部门", "需求部门", "学院部门", "院系", "院部", "招考部门", "科室名称", "用人科室", "部门岗位", "部门院系", "系部", "内设机构名称", "院系名称", "系室", "处室", "学院名称", "学部", "招聘科室学系", "科室或病区", "教学学院", "招聘单位部门", "招聘部门名称", "选调部门", "部门科室", "拟聘部门", "单位部门", "二级学院", "部门或科室", "学校招聘部门二级学院", "用人处科室", "用人处室及职位名称", "科室岗位名称", "岗位科室名称", "引进部门", "招聘处室"]
gwlx=["岗位类型", "岗位类型", "岗位类别", "岗位类别及其等级", "岗位类别管理岗位/专业技术岗位", "岗位性质", "岗位类别及等级", "岗位类别及级别", "招聘岗位及等级", "类别", "编制", "岗位类型等级", "拟聘岗位类别", "岗位类型及等级", "编制类别", "岗位类别和等级", "拟招聘岗位类别", "进入类别", "招聘岗位类别及等级", "职位类别", "岗位类别与等级", "编制类型", "引进职位类别", "招聘岗位类别", "岗位类别及序号", "招聘职位类别", "选调岗位类别", "招聘岗位性质", "机构性质", "岗位类别及层次", "拟聘岗位类别及等级", "遴选岗位类型", "职位分类", "公益类别", "招聘岗位类型", "岗位类别名称", "岗位性质及等级", "考调岗位类别", "岗位类型或等级", "使用编制情况", "岗位属性", "拟聘用岗位类别", "职位类型", "职位岗位类别", "所属类别", "考调职岗位类别", "岗位编制", "人员编制", "定向招聘人员类别", "岗位分类", "编制形式", "岗位类型与等级", "选聘岗位类别", "招聘岗位管理专技", "岗位管理专技", "招录岗位类别", "遴选职位类别", "选聘岗位类别及等级", "岗位类型及级别", "聘用岗位类别和等级", "拟招聘岗位类别及等级", "类别等级", "岗位需求类别", "招聘岗位岗位类别", "招聘学校类别", "引才岗位类别", "岗位类别和级别"]
gwdj=["岗位等级", "岗位等级", "岗位类别等级", "岗位级别", "招聘岗位等级", "拟聘用岗位类别及等级", "级别", "拟聘岗位等级", "拟招聘岗位等级", "专业技术等级", "等级", "具体岗位级别", "岗位职级", "聘用等级", "岗位分级", "拟聘任岗位等级", "招聘岗位级别", "职务层次", "拟用岗位等级", "选调岗位等级", "职位层级", "招聘类别及等级", "层级", "拟聘用级别", "职级", "拟聘岗位等級", "职位岗位等级", "类别及等级", "招聘等级", "职位等级", "选聘岗位等级", "职级或职称序列", "职务层次岗位等级", "职级职称", "选调职位岗位等级", "拟任职级", "职位层次"]
gwmc=["岗位名称", "教师岗位", "岗位名称招聘岗位", "岗位名称", "招聘岗位", "招聘岗位专业", "招聘岗位名称", "拟安排岗位", "所需岗位", "招聘职位", "补充岗位名称", "聘用岗位", "岗位及等级", "岗位", "职务", "职位名称", "考聘岗位", "招考岗位", "工作岗位", "名称", "岗位及职位名称", "职位岗位", "岗位及职责", "需求岗位", "职位", "招考职位", "拟聘岗位", "拟任职岗位", "招聘岗位及代码", "专业岗位名称", "选聘岗位", "拟安排职位", "岗位代码及名称", "职位岗位名称", "用人单位及岗位", "招录职位", "拟招聘职位名称", "岗位及性质", "拟聘岗位名称", "报考岗位", "拟招聘岗位名称", "引进岗位", "岗位名称简介", "报考职位", "计划招聘职位名称", "拟聘工作岗位", "岗位需求", "引进人员拟聘岗位", "具体岗位", "岗位名称类别", "录用岗位", "选聘岗位名称", "考调职位岗位名称", "选调职位", "拟招考岗位", "招聘岗位及单位", "招聘岗位名称及级别", "拟任职务", "招聘岗位及职位", "选调岗位名称", "选调职位岗位名称", "岗位名称及编号", "分类招聘岗位", "引进人才岗位名称", "招聘岗位管理专技工勤", "招引岗位", "招考岗位名称", "招聘职位及代码", "引进职位名称", "岗位名称及类别", "引进岗位名称", "拟招岗位名称", "具体岗位名称", "拟聘职务", "招聘岗位及人数", "空缺岗位名称", "需求岗位名称", "考核招聘岗位", "引才岗位名称", "录用职位", "聘任岗位", "拟招聘岗位", "引进人员拟从事岗位", "招录岗位", "岗位及代码", "考调岗位名称", "选聘职位职务职称", "拟聘用岗位", "拟聘岗位及岗位等级", "安排岗位", "公开选拔职位", "选调岗位", "招聘职位名称", "拟引进名额", "项目职位", "岗位类别及名称", "引才岗位", "拟招职位名称", "选调聘职岗位", "拟招岗位", "选聘岗位专业", "考聘岗位类别", "拟招聘职位", "岗位设置", "拟聘职位", "引进人才岗位", "考调岗位", "职位名称及具体职责", "科室或岗位名称", "应聘职位", "招聘学科岗位", "引进定位岗位", "职位名称学科", "岗职位名称", "招聘岗位及级别", "定向招聘岗位", "具体岗位分配", "提供职位", "岗位名称及简介", "遴选需求岗位", "岗位名称及代码", "招聘职位岗位", "设定岗位", "遴选岗位", "选调职位名称", "选调职位岗位", "招聘岗位及编码", "需求职位", "招考职位名称", "招聘人员岗位"]
nprs=["拟聘人数", "进人数", "拟聘人数", "招聘人数", "拟招聘人数", "人数", "拟调人数", "计划招聘人数", "需求数", "数量", "数额", "补充人数", "招聘计划", "计划人数", "岗位数量", "计划数", "招聘名额", "聘用人数", "主管部门招聘人数", "需求人数", "选调人数", "名额", "考聘名额", "拟招聘岗位人数", "需求数量", "招考人数", "岗位计划数", "专业要求及人数分配人", "人数分配", "招聘数量名", "招录人数", "招考职数", "招聘计划数", "选调计划", "拟录用数各岗位数", "招聘数量", "招聘单位名额", "计划数人", "选聘数额", "岗位数", "拟录用人数", "招聘计划人", "招聘指标", "选聘名额", "引进数量", "拟招聘岗位数", "拟选调人数", "增人计划数", "计划招聘总人数", "岗位招聘计划数", "计划招聘数", "人数名", "专项招聘人数", "定向招聘人数", "各岗位招聘人数", "拟选拔人数", "岗位分配计划", "选聘数量", "岗位计划录聘数", "岗位招录数", "事业编制教师招聘计划数", "管理岗位招聘人数", "数量名", "岗位计划", "拟选聘教师人数", "补充计划数", "选调计划人", "需求个数", "2021年招聘人数人", "引进数额", "各岗位招聘数", "岗位总名额", "本年招聘人数", "引才数量", "引进计划数", "招聘职位数", "招引人数", "拟聘总数", "遴选计划", "遴选人数", "学科招聘计划数", "计划招聘岗位人数", "招聘人数总计", "招聘岗位人数", "聘用名额", "招考计划", "岗位名额", "选调名额", "分类招聘人数", "引才名额", "选聘计划", "职位人数", "选聘计划数", "名额人", "各职位录用数", "引进人才人数", "选调计划数", "计划数量", "遴选计划数", "拟聘用人数", "公招人数", "需求人数人", "招聘数额", "需求计划人", "考调名额", "岗位职数", "岗位职数分配", "计划引才数", "签约名额", "需求人", "计划数额", "岗位招聘人数", "单位招聘人数", "拟计划招聘总数", "拟选用人数", "拟选调岗位数", "考核聘用人数", "引才计划", "考调岗位名额", "工勤岗位", "申报计划数人", "拟引进数量", "招聘职位人数", "拟招聘人数人", "岗位拟聘数", "招聘数人", "考选计划数", "考聘人数", "选调人数人", "考核招聘计划数", "现招聘名额", "需求人数名", "招聘名额名", "拟选聘名额", "招聘单位需求人数", "拟选调数", "岗位招聘数", "公开选调人数", "用人需求人", "人才数量", "计划招聘数量", "拟聘人数人", "拟招聘名额", "招聘总数", "拟招人数", "招聘计划人数", "选聘人数", "计划", "招聘职数", "岗位个数", "引进人数", "职位数", "拟引才人数", "录用计划人", "录用计划", "岗位数量个", "招聘计划个", "计划引才人数", "招引计划", "岗位及数量", "计划招录总人数", "指标人数", "计划引进人数", "招聘数", "招考名额", "招聘计划数人", "岗位需求人数", "引进计划", "引进名额", "拟引进人数", "录用人数", "考核招聘名额", "计划引进数", "引才人数", "聘用岗位等级", "招考计划数字", "聘用计划", "职数", "岗位人数", "本年计划招聘人数", "招录计划", "招聘人数人", "考调人数", "计划遴选数", "选调岗位数", "招聘人数合计", "拟录用数", "引进数", "需求计划数", "2021年计划招聘人数", "单位计划招聘人数", "拟招聘计划数", "计划聘用数", "所需人数", "拟聘名额", "拟招聘数", "选调聘人数", "招聘岗位计划", "选聘人数人", "公开招聘人数", "各职位聘用数", "拟招录数", "职位名额", "需求计划", "选调计划名", "拟聘职数", "专业技术岗位招聘人数", "人数人", "招选聘人数", "拟选人数", "选聘职位", "招录名额", "21年计划招聘人数", "考核名额", "招聘计划数个", "引进计划人数", "拟需人数", "要求人数", "合计", "拟进人数", "引进计划人", "选录人数", "引进人才计划", "小计", "岗位招聘数量", "选调数量", "招聘岗位数", "选调计划数个", "选调计划数人", "计划选调数", "计划选调数个", "计划选调数人", "引进人数名", "引进人数个", "计划选调人数", "调入人数", "选招人数", "引进招聘数", "计划招聘"]
zprylx=["招聘人员类型", "招聘人员类型", "招聘对象", "考生类别", "人员类别", "人才类别", "招聘类别", "招聘人员类别", "人员性质", "需求人员类别", "考生类型", "考生类别要求", "招聘人才类型", "招聘类型"]
zyyq=["专业要求", "专业及代码要求_中专", "专业中专", "中专含中等职业教育", "专业要求中专", "中专专业要求", "中专代码", "专业及专业代码中专", "中专专业名称及代码", "专业及代码2", "专业及代码要求_大专", "专业大专", "专科专业及代码", "大专含高等职业教育", "专业要求大专", "大专专业代码", "专科专业要求", "大专代码", "专业及专业代码大专", "以专科学历报考的", "专科名称及代码", "专业要求专科", "大专专业名称及代码", "专科专业代码要求", "大专学历专业和代码", "大专专业代码及名称", "专业及代码要求大专", "专业名称及代码大专", "专业名称及代码研究生", "专业及代码3", "专业", "专业及代码要求_本科", "所学专业", "专业要求", "需求专业", "所学专业要求", "招聘专业", "岗位所在专业", "学科、专业方向", "学科专业", "所需专业", "学科专业要求", "专业名称", "所需专业科目", "学科专业门类", "学科", "专业及相近专业名称", "专业类", "专业要求研究方向", "专业条件要求", "专业要求及代码", "专业条件", "专业方向", "报考专业", "本科专业及代码", "本科专业要求及代码", "专业方向代码", "学科专业及方向", "学科专业方向", "招聘专业及代码", "所需专业及要求", "所需学科专业", "需求专业名称", "岗位专业名称", "招考岗位专业名称及代码", "学科及专业", "专业或研究方向", "需求专业及方向", "专业名称及代码", "专业方向要求", "岗位所需专业", "专业研究方向", "学科或专业要求", "本科阶段专业", "报考岗位所需专业", "本科阶段专业要求", "专业及研究方向", "学段学科", "需求学科及专业", "可报考专业", "学科专业或方向", "专业要求或方向", "专业要求及研究方向", "专业及代码本科", "以本科学历报考的", "学科门类或专业", "专业类别或名称", "专业名称和代码", "本科专业代码要求", "专业及专业代码", "岗位专业需求", "要求专业", "本科生专业名称及代码", "本科学历招聘专业", "专业岗位条件及要求", "专业要求本科", "专业及方向要求", "专业要求方向", "学科或专业", "拟引进的学科专业", "专业专业代码", "专业学科类别", "所学专业本科", "本科专业名称", "所需专业要求", "专业及其他条件", "需求专业及代码", "专业及代码", "岗位所需学科专业", "专业种类", "所学专业及方向", "专业学科及代码", "专业代码本科", "本科专业名称及代码", "本科专业代码", "选调专业", "需求专业学科及方向", "学科门类或专业名称", "专业或专业类别", "本科专业要求", "招聘学科", "专业及相近专业", "需求专业或类别", "需求专业方向", "本科学历专业名称和代码", "专业含代码", "学科或专业及代码", "专业及方向", "学科和专业", "专业名称代码", "具体专业", "专业名称及代码本科", "本科-专业", "专业需求", "专业及相关要求", "专业学位", "专业代码及名称", "招考专业", "本科代码", "岗位专业要求", "招聘专业要求", "专业或方向", "所需学科", "专业名称专业方向", "专业类要求", "专业学科名称", "招聘岗位学科", "用人专业学科", "学科方向及其他要求", "岗位所需专业或研究方向", "所需专业方向", "专业及专业代码本科", "本科所学专业要求", "本科名称及代码", "学科专业研究方向", "招聘招选岗位专业", "所学专业及方向要求", "招聘专业方向", "本科专业代码及名称", "专业技术资格或执业职业资格要求", "专业条件和要求", "招聘需求专业", "专业及代码要求本科", "专业要求本科学历", "专业及代码4", "专业要求研究生", "研究生-专业", "专业名称硕士", "专业研究生", "研究生专业及代码", "研究生专业名称及代码", "研究生专业名称", "专业及专业代码研究生", "专业及代码研究生", "研究生及以上", "以研究生学历报考的", "研究生名称及代码", "研究生专业代码", "硕士研究生专业要求专业代码", "研究生专业代码要求", "研究生学历专业名称和代码", "研究生专业代码及名称", "研究生学历招聘专业", "专业及代码要求研究生", "专业要求研究生学历", "硕士专业要求", "专业要求：一级目录", "一级目录", "二级目录", "三级目录", "学历所对应的专业"]
xlyq=["学历要求", "学历要求", "学历", "学历/学位", "学历学位", "学位学历", "学历层次", "学历学位要求", "最低学历", "学历及学位", "学位及学历", "最低学历要求", "文化程度", "报考学历学位", "学历类别", "报考学历", "招聘学历学位", "学历学位条件", "学历学位或职称", "学历学位低限", "学历下限", "学历或学位要求", "学历或职称要求", "学历学位及相关要求", "学历或职称", "学历职称要求", "学历及类别", "学历条件", "学历及年龄", "最低学历学位", "学历及其他", "学历学位及职称要求", "最低学历学位要求", "学历学位最低要求", "学历低限", "学历学位相关要求", "学历学位职称等要求", "学历底限", "学历专业", "学历和专业要求", "学历职称条件", "学历学位职称要求", "学历及条件", "最高学历专业", "学历学位职称", "需求学历", "学历职称", "学历低限要求", "学历学位和职称要求", "学历及学位要求", "学历学位专业技术职务", "招聘学历", "学历学位职务要求", "学历学位及有关要求", "学历学位及职称", "学历学位职称或技术资格要求", "学历及职称", "学历或学位", "学历层次最低要求", "学历起点", "学历及其他条件要求", "学历学位等条件", "学历学位或职称要求", "起点学历学位", "学历学位职称及年龄条件", "学历与专业要求", "学历和专业技术资格", "受教育程度", "最高学历学位", "学历职称专业", "招聘专业及学历学位要求", "学历基本要求", "招聘对象及学历学位要求", "全日制普通教育学历", "学历及专业要求", "学历学位及岗位要求", "全日制学历", "学历层次及要求", "学历需求", "学历学位层次", "学历专业要求", "学历学位下限", "学历学历要求", "最低学历学历", "学历、学位", "学历学位及学业成绩等要求必须符合下列条件之一"]
xlxz=["学历性质", "是否全日制", "学历性质", "学历类型", "学历性质要求", "是否全日制普通高等教育", "普通高中等学校全日制"]
xwyq=["学位要求", "学位要求", "学位", "最低学位", "学位条件", "学位下限", "最低学位要求", "学位低限", "学位学位要求", "学位底限", "学位最低要求", "全日制学位", "学位需求"]
nlyq=["年龄要求", "年龄要求", "年龄", "年龄周岁", "年龄上限", "年龄条件", "年龄上限周岁", "最高年龄要求", "最高年龄要求周岁", "最高年龄", "出生时间", "最高年龄年月", "出生年月", "出生日期", "年龄以下", "招聘年龄", "年龄含当日", "年龄下限", "最高年龄以下年月日后出生", "年龄最高限额周岁", "最大年龄", "年龄限制", "最高年龄要求岁", "年龄以周岁计", "年龄条件周岁内", "最高年龄限制", "年龄周岁以下", "年龄周岁及以下", "年龄要求周岁以下", "具体年龄要求", "年龄及其他条件", "年龄及其他要求", "最高年龄周岁", "最大年龄要求"]
hjxzzpfw=["户籍限制招聘范围", "户籍限制招聘范围", "户籍限制", "招聘范围", "户籍", "户籍所在地", "考生户籍", "户籍要求", "招聘对象范围", "选调范围", "招聘范围户籍", "户籍条件要求", "户口要求", "生源或户口要求", "户口", "户籍生源地", "生源要求", "户籍条件", "户籍地", "地域要求", "户籍生源", "生源地", "户籍或生源要求", "户籍或生源", "生源", "生源地或户籍要求", "户籍范围", "招聘范围及对象", "生源要求及招聘范围", "户籍生源要求", "招聘对象及范围", "户口所在地", "面向地区", "生源地或户籍条件", "生源地或户籍所在地", "户籍或生源地", "生源或户籍", "户籍或生源地要求", "户籍或原籍", "户籍及其它条件", "户籍含生源", "对生源地或常住户口有何要求"]
jsrzzg=["技术任职资格", "技术任职资格", "专业技术资格", "资格条件", "专业技术职务资格", "专业技术资格或职业资格", "职业资格", "专业技术职务", "专业技术资格要求", "专业技术资格职称", "执业资格技术资格技术等级", "技术或执业资格证件", "专业技术职务任职资格", "学位和职称要求", "专业技术职称", "专业技术职务资格要求", "专业技术任职资格", "任职资格要求", "专业技术职务要求"]
kskm=["考试科目", "考试科目", "笔试科目", "考试类别", "笔试类别", "专业科目测试", "笔试内容", "招聘部门单位考试形式和所占比例", "考试形式", "专业考试科目", "专业科目", "笔试专业", "笔试课目", "试卷分类", "学科专业知识考核", "科目", "考试内容", "专业科目笔试", "考核科目", "试题类型", "笔试类型", "考试种类", "岗位考试类别", "专业测试类型", "专业知识笔试科目", "笔试科目及内容", "专业测试科目", "专业科目笔试内容", "笔试内容及分值", "专业科目测试主要内容", "笔试范围", "考试专业", "专业笔试考试方向", "专业科目考试", "参加考试科目", "笔试专业知识考试内容", "笔试测试类别", "专业考试类别", "考试内容及方式", "考试试卷类型", "试卷类型", "专业知识笔试方向", "岗位专业知识笔试科目", "招聘科目", "测试科目", "岗位笔试类别", "试卷类别", "专业考试科目测试方向", "考试科目类别", "参加考试类别", "笔试专业类别", "笔试科目类别"]
zyzgzj=["执业资格证件", "执业资格证件", "职执业资格", "执业资格证要求", "职称要求", "执业资格要求", "职称资格执业资格", "职称", "执业资格", "教师资格证书或执业资格", "职称或职执业资格", "职称或职业资格", "资格证条件", "职称及其他条件", "职称及其它条件", "职称及其他要求", "职业资格要求", "执业职业资格", "职称资格", "执职业资格", "资格证书要求", "职称技术职务", "专业技术资格职业资格要求", "专业技术职称要求", "执业资格证具体要求", "职位资格条件", "职称职业资格要求", "职称职业资格", "教师资格证书", "职称资格职业资格", "职业执业资格要求", "职称或执业资格证", "职称技工等级", "职称学科", "职称执业资格", "职称资格条件", "职称及执业职业资格", "职称或技术等级", "需求专业职称", "执业资格上岗证", "职称资质", "执业要求", "执业资格条件", "职业类别", "职称及执业资格", "教师资格证要求", "教师资格证专业要求", "职称及职执业资格要求", "职业资格证要求", "执业资格或职称", "职称及职执业资格", "资格证书", "最低专业技术资格", "与职位相应的教师资格证书", "与职位相应的职称证书", "教师资格证", "执业职业资格条件", "资格证", "教师资格证及学科要求", "职称持证", "职称学科要求", "职业资格或职称", "专业技术资格或执业资格", "教师资格", "执业资格下限", "职称资格证或技能证要求", "职称等其它要求", "执业资格或职称资格", "职业资格证书等要求", "其他要求职称执业资格等", "职称或执业资格", "职称资格证技能证或执业资格证要求", "按教师资格证报名", "教师资格证及其他条件", "专业资格要求", "教师资格证及其他要求", "职称要求及岗位条件", "资格证要求", "职称类别及等级", "职称及职业资格", "执业职业资格证要求", "职业资格证件", "职称或执业资格要求", "其他执业资格", "职业资格证书要求", "职称技能资格", "职称或职业资格要求", "执业资格专业技术资格要求", "职称学历要求", "职称或资格", "教师资格证种类", "职称职执业资格", "职称从业执业资格", "职执业资格证书要求", "相关执业技术资格条件", "执业资格证书"]
zzmm=["政治面貌", "政治面貌", "政治面貌要求", "党派要求", "党派"]
qtyq=["其它要求", "其它要求", "其他要求", "其它资格条件", "其他说明", "其他条件", "其他", "学历、学位、专业技术职务", "岗位要求", "其它条件", "报名条件", "招聘岗位资格条件", "岗位个性化要求", "其他资格条件", "岗位资格条件", "其它", "选调条件", "其他条件及说明", "专业要求及条件", "资历", "其它条件要求", "具体条件", "相关条件", "其他条件要求及说明", "报考时其他要求", "相关要求", "其他条件要求", "招考资格条件", "条件", "其他招聘条件", "其他条件及要求", "具体要求", "任职条件", "资格要求", "其它要求或说明", "其他资格证条件", "其他条件和说明", "其它引进条件", "招聘条件", "其他报考条件", "岗位其它要求", "其他招聘要求", "年龄及其它条件", "有关要求", "其他岗位要求", "职称年龄", "备注要求", "其它招考条件要求", "与岗位有关的其它条件", "资格", "学历及其他要求", "履历要求", "招聘条件或要求", "岗位所需条件", "备注其他要求", "报考条件", "教师资格条件", "其他所需条件", "招聘资格条件", "应聘条件", "资历要求其他要求", "岗位其他要求", "招聘岗位其他说明", "资格条件要求", "其他资格条件要求", "招考要求", "其它资格条件和说明", "其他条件及备注", "其他招聘条件要求", "其他需具备条件", "教师资格要求", "其它条件及要求", "其他相关要求", "其他情况", "其他要求条件", "岗位相关要求", "其他要求和有关说明", "岗位其他条件", "其它说明", "其他报考资格条件", "其它招聘条件", "其他资格条件及要求", "基层工作经历要求", "其他具体要求", "其他资格要求", "其他招录条件", "学历职称技术等级要求", "岗位所需其他条件", "所需资格条件", "其他要求条件要求", "生源地学历学位及相关要求", "学历学位及其他要求", "其他资格条件及说明", "备注", "备注说明",'岗位要求']
hylb=["行业类别", "行业类别"]
zyks=["专业考试", "是否组织专业考试", "专业考试", "加试专业科目情况", "专业知识考试内容", "专业科目测试内容", "专业技能测试", "专业技能考查", "加试", "专业技能", "进入专业技能测试环节"]
mskm=["面试科目", "面试科目", "面试", "面试内容"]
msxs=["面试形式", "面试形式", "面试方式及内容", "面试方式"]
bs=["笔试", "笔试", "公共科目", "公共科目笔试", "公共知识考核", "教育公共知识", "公共科目笔试内容", "公共科目内容", "公共科目考试", "第一轮考试内容", "公共科目笔试名称"]
zpcj=["招聘层级", "招聘层级", "招聘学段", "招聘岗位学段", "学段"]
xbyq=["性别要求", "性别要求", "性别条件", "性别", "性别指引", "性别理由"]
kkbl=["计划聘用人数与面试人选的确定比例", "计划聘用人数与面试人选的确定比例", "笔试比例", "开考比例倍", "开考比例", "笔试开考比例", "报名开考比例"]
jrmsbl=["进入面试比例", "进入面试比例", "面试比例", "面试入围比例", "面试人选比例", "入围面试比例招聘人数：入围人数", "计划聘用人数与面试人选确定比例", "笔试后进入面试比例", "招聘计划数与进入面试人数的比例", "进入面试环节比例", "计划录用人数与面试人选确定比例", "计划招聘人数与进入面试人选比例", "计划聘用人员与面试人选的确定比例", "入围面试人选比例", "面试人员比例", "计划录用人数与面试人选的确定比例"]
zpfs=["招聘方式", "招聘方式", "考试形式和所占比", "考试方式", "引进方式", "招聘形式", "考核方式", "考试考核方式", "考察方式", "笔试形式", "招聘部门单位考试形式", "考试形式和所占比例", "考评方式", "考评形式", "拟聘用方式", "考试方法", "聘用方式"]
gzjl=["工作经历", "工作经历", "工作经历要求", "工作经历及其他要求", "工作经验", "工作经验年限", "专业工作年限", "工作经验要求"]
zdfwnx=["最低服务年限", "最低服务年限", "服务期限", "最低服务年限周年", "对服务年限有何要求", "服务年限", "最低服务限周年", "最低服务年限年", "岗位最低服务年限", "服务年限要求", "服务最低年限", "最低工作年限", "服务期要求", "服务期", "对服务年限要求", "最低服务期限", "最低服务年限要求"]
zdhgfsx=["最低合格分数线", "最低合格分数线"]
yjyq=["应届要求", "应届要求", "是否仅限应届生报考", "是否限应届毕业生", "是否应届"]
sczpzs=["首次招聘总数", "首次招聘总数"]
ksfs=["考试方式及成绩计算", "考试方式及成绩计算", "考试考核方式及成绩计算", "笔试面试成绩合成比例", "考试环节成绩折算比例", "笔试面试含技能测试成绩折算比例", "考试及成绩计算方式", "总成绩中笔试面试成绩占比", "成绩计算方式", "笔试面试成绩比例", "考试形式和成绩所占比例", "总成绩计算", "笔试面试成绩各占比例", "最终成绩计算方法", "成绩比例", "面试占比", "笔试占比", "面试和笔试成绩比例"]


# xlrd.biffh.XLRDError: Excel xlsx file; not supported 执行下面的pip代码
# pip3 install xlrd==1.2.0
def xlsClean(startDir=startDir, cleanDir=cleanDir, errTxt=errTxt):
    count = 0
    global isMerged
    for item in os.listdir(startDir):
        try:
            item_path = os.path.join(startDir, item)
            count += 1
            print(count, ":", item_path)
            announceId = item.split("-")[-2]
            cleanFile = cleanDir + "\\" + item
            # pip install xlrd==1.2.0 弃用
            # data = xlrd.open_workbook(item_path)
            # pip install xlrd==2.0.1
            data = xlrd.open_workbook(item_path,formatting_info=True)
            table = data.sheets()[0]
            rows = table.nrows  # 行数
            cols = table.ncols  # 列数
            # print(rows, cols)
            sheet = data.sheet_by_index(0)
            book = Workbook(encoding='utf-8')
            sh = book.add_sheet('sheet1')

            if announceId == "619713bc9d99000001a96fd5":
                print("111")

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

            flag = 0                # 是否为单元格
            tmp_flag = 0
            judge_flag = 0          # 0：是第一个单元格，1：不是第一个单元格
            row_list=[]             # 记录识别的行，用于找出开始的最小行
            end_row_list=[]             # 记录识别的列，用于找出结束的最小行
            test_i0 = ''
            test_i1 = ''
            test_j0 = ''
            test_j1 = ''
            pattern = re.compile(r'[^\u4e00-\u9fa5]')
            
            isMerged = 0

            if rows >= 6:
                row = 6
            else:
                row = rows
            for i in range(0, row):

                for j in range(0, cols):
                    temp = get_cell_type(sheet, i, j)
                    # 去掉含空格的字符串的空格
                    if temp != "":
                        data = str(temp).replace(" ", "")
                    else:
                        data = str(temp)
                    if '表' not in str(data):
                        data1 = re.sub(pattern, '', str(data))
                        # data1 = str(data).replace('\r','').replace('\n','').replace('\t','')
                        if any(word if word == data1 else False for word in zgbm):              # str(data)是否”包含“列表中的关键字
                            zgbmRow = i
                            zgbmCol = j
                            row_list.append(i)

                        if any(word if word == data1 else False for word in zpdw):
                            zpdwRow = i
                            zpdwCol = j
                            row_list.append(i)

                        if any(word if word == data1 else False for word in zpbm):
                            zpbmRow = i
                            zpbmCol = j
                            row_list.append(i)

                        if any(word if word == data1 else False for word in gwlx):
                            gwlxRow = i
                            gwlxCol = j
                            row_list.append(i)

                        if any(word if word == data1 else False for word in gwdj):
                            gwdjRow = i
                            gwdjCol = j
                            row_list.append(i)

                        if any(word if word == data1 else False for word in gwmc):
                            gwmcRow = i
                            gwmcCol = j
                            row_list.append(i)

                        if any(word if word == data1 else False for word in nprs):
                            nprsRow = i
                            nprsCol = j
                            row_list.append(i)

                        if any(word if word == data1 else False for word in zprylx):
                            zprylxRow = i
                            zprylxCol = j
                            row_list.append(i)

                        if any(word if word == data1 else False for word in zyyq):
                            zyyqRow = i
                            zyyqCol = j
                            row_list.append(i)

                        if any(word if word == data1 else False for word in xlyq):
                            xlyqRow = i
                            xlyqCol = j
                            row_list.append(i)

                        if any(word if word == data1 else False for word in xlxz):
                            xlxzRow = i
                            xlxzCol = j
                            row_list.append(i)

                        if any(word if word == data1 else False for word in xwyq):
                            xwyqRow = i
                            xwyqCol = j
                            row_list.append(i)

                        if any(word if word == data1 else False for word in nlyq):
                            nlyqRow = i
                            nlyqCol = j
                            row_list.append(i)

                        if any(word if word == data1 else False for word in hjxzzpfw):
                            hjxzzpfwRow = i
                            hjxzzpfwCol = j
                            row_list.append(i)

                        if any(word if word == data1 else False for word in jsrzzg):
                            jsrzzgRow = i
                            jsrzzgCol = j
                            row_list.append(i)

                        if any(word if word == data1 else False for word in kskm):
                            kskmRow = i
                            kskmCol = j
                            row_list.append(i)

                        if any(word if word == data1 else False for word in zyzgzj):
                            zyzgzjRow = i
                            zyzgzjCol = j
                            row_list.append(i)

                        if any(word if word == data1 else False for word in zzmm):
                            zzmmRow = i
                            zzmmCol = j
                            row_list.append(i)

                        if any(word if word == data1 else False for word in qtyq):
                            qtyqRow = i
                            qtyqCol = j
                            row_list.append(i)

                        if any(word if word == data1 else False for word in hylb):
                            hylbRow = i
                            hylbCol = j
                            row_list.append(i)

                        if any(word if word == data1 else False for word in zyks):
                            zyksRow = i
                            zyksCol = j
                            row_list.append(i)

                        if any(word if word == data1 else False for word in mskm):
                            mskmRow = i
                            mskmCol = j
                            row_list.append(i)

                        if any(word if word == data1 else False for word in msxs):
                            msxsRow = i
                            msxsCol = j
                            row_list.append(i)

                        if any(word if word == data1 else False for word in bs):
                            bsRow = i
                            bsCol = j
                            row_list.append(i)

                        if any(word if word == data1 else False for word in zpcj):
                            zpcjRow = i
                            zpcjCol = j
                            row_list.append(i)

                        if any(word if word == data1 else False for word in xbyq):
                            xbyqRow = i
                            xbyqCol = j
                            row_list.append(i)

                        if any(word if word == data1 else False for word in kkbl):
                            kkblRow = i
                            kkblCol = j
                            row_list.append(i)

                        if any(word if word == data1 else False for word in jrmsbl):
                            jrmsblRow = i
                            jrmsblCol = j
                            row_list.append(i)

                        if any(word if word == data1 else False for word in zpfs):
                            zpfsRow = i
                            zpfsCol = j
                            row_list.append(i)

                        if any(word if word == data1 else False for word in gzjl):
                            gzjlRow = i
                            gzjlCol = j
                            row_list.append(i)

                        if any(word if word == data1 else False for word in zdfwnx):
                            zdfwnxRow = i
                            zdfwnxCol = j
                            row_list.append(i)

                        if any(word if word == data1 else False for word in zdhgfsx):
                            zdhgfsxRow = i
                            zdhgfsxCol = j
                            row_list.append(i)

                        if any(word if word == data1 else False for word in yjyq):
                            yjyqRow = i
                            yjyqCol = j
                            row_list.append(i)

                        if any(word if word == data1 else False for word in sczpzs):
                            sczpzsRow = i
                            sczpzsCol = j
                            row_list.append(i)

                        if any(word if word == data1 else False for word in ksfs):
                            ksfsRow = i
                            ksfsCol = j
                            row_list.append(i)


            for i in range(0, rows):
                for j in range(0,cols):
                    data2 = re.sub(pattern, '', str(get_cell_type(sheet,i,j)))
                    if any(word if word == data2 else False for word in ["合计","合集","总计"]):
                        end_row_list.append(i)

            sh.write(0, 0, 'path')
            sh.write(0, 1, '主管部门')
            sh.write(0, 2, '招聘单位')
            sh.write(0, 3, '招聘部门')
            sh.write(0, 4, '岗位类型')
            sh.write(0, 5, '岗位等级')
            sh.write(0, 6, '岗位名称')
            sh.write(0, 7, '拟聘人数')
            sh.write(0, 8, '招聘人员类型')
            sh.write(0, 9, '专业要求')
            sh.write(0, 10, '学历要求')
            sh.write(0, 11, '学历性质')
            sh.write(0, 12, '学位要求')
            sh.write(0, 13, '年龄要求')
            sh.write(0, 14, '户籍限制招聘范围')
            sh.write(0, 15, '技术任职资格')
            sh.write(0, 16, '考试科目')
            sh.write(0, 17, '执业资格证件')
            sh.write(0, 18, '政治面貌')
            sh.write(0, 19, '其它要求')
            sh.write(0, 20, '行业类别')
            sh.write(0, 21, '专业考试')
            sh.write(0, 22, '面试科目')
            sh.write(0, 23, '面试形式')
            sh.write(0, 24, '笔试')
            sh.write(0, 25, '招聘层级')
            sh.write(0, 26, '性别要求')
            sh.write(0, 27, '计划聘用人数与面试人选的确定比例')
            sh.write(0, 28, '进入面试比例')
            sh.write(0, 29, '招聘方式')
            sh.write(0, 30, '工作经历')
            sh.write(0, 31, '最低服务年限')
            sh.write(0, 32, '最低合格分数线')
            sh.write(0, 33, '应届要求')
            sh.write(0, 34, '首次招聘总数')
            sh.write(0, 35, '考试方式及成绩计算')

            if row_list !=[]:
                maxRow = max(row_list)
            if end_row_list !=[]:
                rows = min(end_row_list)

            # 根据位置获取单元格下面的内容
            if ('zgbmRow' in dir()):
                for i in range(1, rows - maxRow):
                    data = get_cell_type(sheet, i + maxRow, zgbmCol)
                    if '注' not in str(data):   #if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 1, data)
                del (zgbmRow, zgbmCol)
            if ('zpdwRow' in dir()):
                for i in range(1, rows - maxRow):
                    data = get_cell_type(sheet, i + maxRow, zpdwCol)
                    if '注' not in str(data):   #if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 2, data)
                del (zpdwRow, zpdwCol)
            if ('zpbmRow' in dir()):
                for i in range(1, rows - maxRow):
                    data = get_cell_type(sheet, i + maxRow, zpbmCol)
                    if '注' not in str(data):   #if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 3, data)
                del (zpbmRow, zpbmCol)
            if ('gwlxRow' in dir()):
                for i in range(1, rows - maxRow):
                    data = get_cell_type(sheet, i + maxRow, gwlxCol)
                    if '注' not in str(data):   #if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 4, data)
                del (gwlxRow, gwlxCol)
            if ('gwdjRow' in dir()):
                for i in range(1, rows - maxRow):
                    data = get_cell_type(sheet, i + maxRow, gwdjCol)
                    if '注' not in str(data):   #if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 5, data)
                del (gwdjRow, gwdjCol)
            if ('gwmcRow' in dir()):
                for i in range(1, rows - maxRow):
                    data = get_cell_type(sheet, i + maxRow, gwmcCol)
                    if '注' not in str(data):   #if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 6, data)
                del (gwmcRow, gwmcCol)
            if ('nprsRow' in dir()):
                for i in range(1, rows - maxRow):
                    data = get_cell_type(sheet, i + maxRow, nprsCol)
                    if '注' not in str(data):   #if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 7, data)
                del (nprsRow, nprsCol)
            if ('zprylxRow' in dir()):
                for i in range(1, rows - maxRow):
                    data = get_cell_type(sheet, i + maxRow, zprylxCol)
                    if '注' not in str(data):   #if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 8, data)
                del (zprylxRow, zprylxCol)
            if ('zyyqRow' in dir()):
                for i in range(1, rows - maxRow):
                    data = get_cell_type(sheet, i + maxRow, zyyqCol)
                    if '注' not in str(data):   #if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 9, data)
                del (zyyqRow, zyyqCol)
            if ('xlyqRow' in dir()):
                for i in range(1, rows - maxRow):
                    data = get_cell_type(sheet, i + maxRow, xlyqCol)
                    if '注' not in str(data):   #if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 10, data)
                del (xlyqRow, xlyqCol)
            if ('xlxzRow' in dir()):
                for i in range(1, rows - maxRow):
                    data = get_cell_type(sheet, i + maxRow, xlxzCol)
                    if '注' not in str(data):   #if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 11, data)
                del (xlxzRow, xlxzCol)
            if ('xwyqRow' in dir()):
                for i in range(1, rows - maxRow):
                    data = get_cell_type(sheet, i + maxRow, xwyqCol)
                    if '注' not in str(data):   #if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 12, data)
                del (xwyqRow, xwyqCol)
            if ('nlyqRow' in dir()):
                for i in range(1, rows - maxRow):
                    data = get_cell_type(sheet, i + maxRow, nlyqCol)
                    if '注' not in str(data):   #if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 13, data)
                del (nlyqRow, nlyqCol)
            if ('hjxzzpfwRow' in dir()):
                for i in range(1, rows - maxRow):
                    data = get_cell_type(sheet, i + maxRow, hjxzzpfwCol)
                    if '注' not in str(data):   #if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 14, data)
                del (hjxzzpfwRow, hjxzzpfwCol)
            if ('jsrzzgRow' in dir()):
                for i in range(1, rows - maxRow):
                    data = get_cell_type(sheet, i + maxRow, jsrzzgCol)
                    if '注' not in str(data):   #if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 15, data)
                del (jsrzzgRow, jsrzzgCol)
            if ('kskmRow' in dir()):
                for i in range(1, rows - maxRow):
                    data = get_cell_type(sheet, i + maxRow, kskmCol)
                    if '注' not in str(data):   #if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 16, data)
                del (kskmRow, kskmCol)
            if ('zyzgzjRow' in dir()):
                for i in range(1, rows - maxRow):
                    data = get_cell_type(sheet, i + maxRow, zyzgzjCol)
                    if '注' not in str(data):   #if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 17, data)
                del (zyzgzjRow, zyzgzjCol)
            if ('zzmmRow' in dir()):
                for i in range(1, rows - maxRow):
                    data = get_cell_type(sheet, i + maxRow, zzmmCol)
                    if '注' not in str(data):   #if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 18, data)
                del (zzmmRow, zzmmCol)
            if ('qtyqRow' in dir()):
                for i in range(1, rows - maxRow):
                    data = get_cell_type(sheet, i + maxRow, qtyqCol)
                    if '注' not in str(data):   #if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 19, data)
                del (qtyqRow, qtyqCol)
            if ('hylbRow' in dir()):
                for i in range(1, rows - maxRow):
                    data = get_cell_type(sheet, i + maxRow, hylbCol)
                    if '注' not in str(data):   #if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 20, data)
                del (hylbRow, hylbCol)
            if ('zyksRow' in dir()):
                for i in range(1, rows - maxRow):
                    data = get_cell_type(sheet, i + maxRow, zyksCol)
                    if '注' not in str(data):   #if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 21, data)
                del (zyksRow, zyksCol)
            if ('mskmRow' in dir()):
                for i in range(1, rows - maxRow):
                    data = get_cell_type(sheet, i + maxRow, mskmCol)
                    if '注' not in str(data):   #if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 22, data)
                del (mskmRow, mskmCol)
            if ('msxsRow' in dir()):
                for i in range(1, rows - maxRow):
                    data = get_cell_type(sheet, i + maxRow, msxsCol)
                    if '注' not in str(data):   #if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 23, data)
                del (msxsRow, msxsCol)
            if ('bsRow' in dir()):
                for i in range(1, rows - maxRow):
                    data = get_cell_type(sheet, i + maxRow, bsCol)
                    if '注' not in str(data):   #if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 24, data)
                del (bsRow, bsCol)
            if ('zpcjRow' in dir()):
                for i in range(1, rows - maxRow):
                    data = get_cell_type(sheet, i + maxRow, zpcjCol)
                    if '注' not in str(data):   #if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 25, data)
                del (zpcjRow, zpcjCol)
            if ('xbyqRow' in dir()):
                for i in range(1, rows - maxRow):
                    data = get_cell_type(sheet, i + maxRow, xbyqCol)
                    if '注' not in str(data):   #if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 26, data)
                del (xbyqRow, xbyqCol)
            if ('kkblRow' in dir()):
                for i in range(1, rows - maxRow):
                    data = get_cell_type(sheet, i + maxRow, kkblCol)
                    if '注' not in str(data):   #if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 27, data)
                del (kkblRow, kkblCol)
            if ('jrmsblRow' in dir()):
                for i in range(1, rows - maxRow):
                    data = get_cell_type(sheet, i + maxRow, jrmsblCol)
                    if '注' not in str(data):   #if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 28, data)
                del (jrmsblRow, jrmsblCol)
            if ('zpfsRow' in dir()):
                for i in range(1, rows - maxRow):
                    data = get_cell_type(sheet, i + maxRow, zpfsCol)
                    if '注' not in str(data):   #if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 29, data)
                del (zpfsRow, zpfsCol)
            if ('gzjlRow' in dir()):
                for i in range(1, rows - maxRow):
                    data = get_cell_type(sheet, i + maxRow, gzjlCol)
                    if '注' not in str(data):   #if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 30, data)
                del (gzjlRow, gzjlCol)
            if ('zdfwnxRow' in dir()):
                for i in range(1, rows - maxRow):
                    data = get_cell_type(sheet, i + maxRow, zdfwnxCol)
                    if '注' not in str(data):   #if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 31, data)
                del (zdfwnxRow, zdfwnxCol)
            if ('zdhgfsxRow' in dir()):
                for i in range(1, rows - maxRow):
                    data = get_cell_type(sheet, i + maxRow, zdhgfsxCol)
                    if '注' not in str(data):   #if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 32, data)
                del (zdhgfsxRow, zdhgfsxCol)
            if ('yjyqRow' in dir()):
                for i in range(1, rows - maxRow):
                    data = get_cell_type(sheet, i + maxRow, yjyqCol)
                    if '注' not in str(data):   #if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 33, data)
                del (yjyqRow, yjyqCol)
            if ('sczpzsRow' in dir()):
                for i in range(1, rows - maxRow):
                    data = get_cell_type(sheet, i + maxRow, sczpzsCol)
                    if '注' not in str(data):   #if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 34, data)
                del (sczpzsRow, sczpzsCol)
            if ('ksfsRow' in dir()):
                for i in range(1, rows - maxRow):
                    data = get_cell_type(sheet, i + maxRow, ksfsCol)
                    if '注' not in str(data):   #if '注' not in str(data) and '合计' not in str(data) and '表' not in str(data):
                        sh.write(i, 35, data)
                del (ksfsRow, ksfsCol)

            book.save(cleanFile)

            dataClean = xlrd.open_workbook(cleanFile)
            tableClean = dataClean.sheets()[0]
            cleanRows = tableClean.nrows  # 行数
            if ('announceId' in dir()):
                for i in range(1, cleanRows):
                    sh.write(i, 0, announceId)
                del (announceId)

            book.save(cleanFile)



        except Exception as ex:
            print("出现如下异常%s"%ex)
            with open(errTxt, "a") as f:
                print(item_path, file=f)
            shutil.copy(item_path, errXls)

    print("运行结束！")



def get_cell_type(sheet, row_index, col_index):
  """既能得到合并单元格也能得到普通单元格"""
  global isMerged
  merged = sheet.merged_cells #结果：[(1,5,0,1),(5,9,0,1)] 
  cell_value = None
  for (rlow, rhigh, clow, chigh) in merged: # 遍历表格中所有合并单元格位置信息

    # 如果是在合并单元格起始行，起始列，则直接返回值
    if (row_index == rlow and col_index == clow):
        isMerged = 1
        return sheet.cell_value(row_index, col_index)

    # 在合并单元格内，
    if (row_index >= rlow and row_index < rhigh and col_index >= clow and col_index < chigh): # 行坐标判断
        cell_value = sheet.cell_value(rlow, clow)
        isMerged = 1
        return cell_value

  # 最终没有匹配到单元格，直接返回索引单元格的值
  cell_value = sheet.cell_value(row_index, col_index)
  isMerged = 0
 
  return cell_value




if __name__ == '__main__':
    xlsClean(startDir, cleanDir, errTxt)
